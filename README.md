# PowerPoint to PDF Converter

A Python script that automatically converts all PowerPoint presentations (`.ppt`, `.pptx`) in a folder to PDF format using the Windows COM interface.

## Features
- **Batch Conversion**: Converts all presentation files in the current directory.
- **Native Quality**: Uses the actual PowerPoint application (via COM) to ensure perfect rendering.
- **Automation**: No manual interaction required.

## Requirements
- Windows OS (Required for COM/ActiveX)
- Microsoft PowerPoint installed
- Python 3.x
- `comtypes` library (`pip install comtypes`)

## Usage
1. Place the script in the same folder as your PowerPoint files.
2. Run the script:
   ```bash
   python pptxtopdf.py
   ```
3. It will open PowerPoint in the background and generate a `.pdf` for every presentation found.
