from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
from pptx import Presentation
import io
import zipfile
import re
import os

app = Flask(__name__)

@app.route('/')
def index():
    return render_template('index.html')

def get_pptx_text_matches(prs):
    """Scan a PPTX for placeholders."""
    text_runs = []
    placeholders = set()
    
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                # We join the text of the paragraph to find matches
                # Note: This is simple regex. If a placeholder is split across runs, this might fail.
                # But usually {placeholder} is typed in one go.
                text = paragraph.text
                matches = re.findall(r"\{[^{}]+\}", text)
                for m in matches:
                    placeholders.add(m)
                    
    return sorted(list(placeholders))

def replace_text_in_paragraph(paragraph, replacements):
    """
    Replace text in a paragraph while preserving formatting.
    Handles cases where placeholders are split across multiple 'runs'.
    """
    # 1. fast check: if no placeholders in the full text, skip
    if not any(ph in paragraph.text for ph in replacements):
        return

    # 2. Try simple run-based replacement first (preserves mixed formatting best)
    # This works if the user typed {brand} without clicking away or changing styles mid-word.
    for run in paragraph.runs:
        for ph, val in replacements.items():
            if ph in run.text:
                run.text = run.text.replace(ph, val)

    # 3. Fallback: Split Runs
    # If we still have placeholders in the paragraph text, they are likely split across runs.
    # We must consolidate them or do a full replace.
    # To preserve formatting, we'll copy the style of the FIRST run, do the replace, and apply it.
    for ph, val in replacements.items():
        if ph in paragraph.text:
            # It's still there, meaning it wasn't in a single run.
            # We have to fix it.
            
            # Capture style from the first run (or the run containing the start of the text)
            # For simplicity, we take the first run's style.
            style_run = paragraph.runs[0] if paragraph.runs else None
            font_name = style_run.font.name if style_run else None
            font_size = style_run.font.size if style_run else None
            font_color = style_run.font.color.rgb if style_run and hasattr(style_run.font.color, 'rgb') else None
            bold = style_run.font.bold if style_run else None
            italic = style_run.font.italic if style_run else None
            
            # Do the destructive replace
            paragraph.text = paragraph.text.replace(ph, val)
            
            # Re-apply style to the whole paragraph (now a single run)
            # Note: This makes the whole paragraph uniform. This is usually what we want for headers.
            if paragraph.runs:
                new_run = paragraph.runs[0]
                if font_name: new_run.font.name = font_name
                if font_size: new_run.font.size = font_size
                if font_color: new_run.font.color.rgb = font_color
                if bold is not None: new_run.font.bold = bold
                if italic is not None: new_run.font.italic = italic

@app.route('/analyze', methods=['POST'])
def analyze():
    try:
        if 'template' not in request.files:
            return jsonify({'error': 'No Template uploaded'}), 400
            
        file = request.files['template']
        # Load PPTX
        prs = Presentation(file)
        
        placeholders = get_pptx_text_matches(prs)
        
        return jsonify({
            'placeholders': placeholders,
            'raw_text_preview': "PowerPoint loaded successfully. Found slides: " + str(len(prs.slides))
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/generate', methods=['POST'])
def generate():
    try:
        if 'csv' not in request.files or 'template' not in request.files:
            return jsonify({'error': 'Missing files'}), 400
            
        csv_file = request.files['csv']
        template_file = request.files['template']
        
        # Read Data
        df = pd.read_csv(csv_file)
        df = df.fillna("")
        
        # Read Template into memory buffer to copy from
        template_bytes = io.BytesIO(template_file.read())
        
        # Get mappings
        mappings = {}
        for key, value in request.form.items():
            if key.startswith("map_"):
                ph = key.replace("map_", "")
                mappings[ph] = value

        # Generate ZIP
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w") as zf:
            for index, row in df.iterrows():
                # Reload template from bytes
                template_bytes.seek(0)
                prs = Presentation(template_bytes)
                
                # Build replacement dict for this row
                row_replacements = {}
                for ph, col_name in mappings.items():
                    if col_name in row:
                        row_replacements[ph] = str(row[col_name])
                
                # Perform Replacement
                for slide in prs.slides:
                    for shape in slide.shapes:
                        if not shape.has_text_frame:
                            continue
                        for paragraph in shape.text_frame.paragraphs:
                            replace_text_in_paragraph(paragraph, row_replacements)
                
                # Filename
                name_col = None
                for c in df.columns:
                    if any(x in c.lower() for x in ['brand', 'company', 'name']):
                        name_col = c
                        break
                
                if name_col:
                    safe_name = "".join([c for c in str(row[name_col]) if c.isalnum() or c in (' ', '-', '_')]).strip()
                    filename = f"{safe_name}_adalore_onepager.pptx"
                else:
                    filename = f"document_{index}_adalore_onepager.pptx"
                
                # Save to stream
                out_ppt = io.BytesIO()
                prs.save(out_ppt)
                zf.writestr(filename, out_ppt.getvalue())
                
        zip_buffer.seek(0)
        return send_file(
            zip_buffer,
            mimetype='application/zip',
            as_attachment=True,
            download_name='adalore_onepagers_pptx.zip'
        )

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    app.run(debug=True, port=5000)
