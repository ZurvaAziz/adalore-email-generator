from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
from pptx import Presentation
import io
import zipfile
import re
import os
import subprocess
import tempfile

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
                # But usually {placeholder} istyped in one go.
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
        # 1. Get Files & Form Data
        if 'csv' not in request.files:
            return jsonify({'error': 'Missing CSV file'}), 400
            
        csv_file = request.files['csv']
        
        # Email Draft Fields
        subject_template_a = request.form.get('subject_template_a', '')
        subject_template_b = request.form.get('subject_template_b', '')
        body_template = request.form.get('body_template', '')
        
        if not subject_template_a.strip() and not body_template.strip():
            return jsonify({'error': 'Please provide at least Subject A or Email Body'}), 400
        
        print(f"DEBUG: SubjA='{subject_template_a[:50]}...', SubjB='{subject_template_b[:50]}...', BodyLen={len(body_template)}")
        
        # 2. Parse Data
        df = pd.read_csv(csv_file)
        df = df.fillna("")
        
        # Debug: Show CSV columns
        print(f"DEBUG: CSV Columns found: {list(df.columns)}")
        
        # Generate ZIP with email drafts only
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w") as zf:
            for index, row in df.iterrows():
                # Filename from Brand/Name column + row index for uniqueness
                name_col = None
                for c in df.columns:
                    if any(x in c.lower() for x in ['brand', 'company', 'name']):
                        name_col = c
                        break
                
                # Create unique filename using brand name + row number
                if name_col:
                    brand_part = "".join([c for c in str(row[name_col]) if c.isalnum() or c in (' ', '-', '_')]).strip()
                    safe_name = f"{brand_part}_{index+1}"  # Add 1-indexed row number
                else:
                    safe_name = f"prospect_{index+1}"
                
                # A/B Logic for Subject
                curr_subject = ""
                variant = "A"
                if subject_template_b.strip() and (index % 2 != 0):
                    curr_subject = subject_template_b
                    variant = "B"
                else:
                    curr_subject = subject_template_a
                
                curr_body = body_template
                
                # Replace placeholders with CSV data (using {{ }} format)
                replacements_made = []
                for col in df.columns:
                    col_clean = col.strip()  # Remove any whitespace
                    val = str(row[col])
                    placeholder = "{{" + col_clean + "}}"
                    if placeholder in curr_subject or placeholder in curr_body:
                        curr_subject = curr_subject.replace(placeholder, val)
                        curr_body = curr_body.replace(placeholder, val)
                        replacements_made.append(f"{col_clean}→{val}")
                
                print(f"Row {index} ({safe_name}): Replaced {len(replacements_made)} placeholders")
                
                # Create HTML email draft with proper formatting
                html_body = curr_body.replace("\n", "<br>\n")
                
                html_content = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <style>
        body {{
            font-family: Arial, sans-serif;
            line-height: 1.6;
            color: #333;
            max-width: 600px;
            margin: 0 auto;
            padding: 20px;
        }}
        .subject {{
            background: #f0f9ff;
            padding: 10px;
            border-left: 4px solid #2563eb;
            margin-bottom: 20px;
        }}
        .variant {{
            display: inline-block;
            background: #dbeafe;
            color: #1e40af;
            padding: 4px 12px;
            border-radius: 4px;
            font-size: 12px;
            font-weight: bold;
            margin-bottom: 10px;
        }}
    </style>
</head>
<body>
    <div class="variant">Variant: {variant}</div>
    <div class="subject"><strong>Subject:</strong> {curr_subject}</div>
    <div class="body">{html_body}</div>
</body>
</html>"""
                
                zf.writestr(f"{safe_name}_email_draft.html", html_content)
                
                print(f"Generated draft for: {safe_name} (Variant {variant})")

        zip_buffer.seek(0)
        return send_file(
            zip_buffer,
            mimetype='application/zip',
            as_attachment=True,
            download_name='email_drafts.zip'
        )

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


# For Vercel serverless deployment
app_handler = app

if __name__ == '__main__':
    app.run(debug=True, port=5000)
