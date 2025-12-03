on run {inputPath, outputPath}
    set inputPOSIX to POSIX file inputPath
    set outputPOSIX to POSIX file outputPath
    
    tell application "Keynote"
        activate
        try
            set theDoc to open inputPOSIX
            export theDoc to outputPOSIX as PDF
            close theDoc saving no
        on error errMsg
            -- Try to close if something went wrong
            try
                close theDoc saving no
            end try
            error errMsg
        end try
    end tell
end run
