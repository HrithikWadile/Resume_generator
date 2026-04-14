# ATS-Optimized Resume Generator

A robust Python script to automatically generate 1-page, ATS-friendly, and German-market optimized CVs strictly adhering to clean formatting requirements (no icons, clear sections, single-column layout).

## Features
- **Germany-Ready**: Focuses on professional spacing, Calibri fonts, and clean sections without graphics. Includes required Work Authorization and Location details.
- **ATS-Optimized**: Ensures plain text layouts so applicant tracking systems can correctly parse the details.
- **Automated Text Cleaning**: Strips out emojis and formats custom bullets cleanly.
- **Keyword Injection**: Tailor your resume summary with the `--role` CLI flag. Useful for getting past ATS keyword filters!
- **Exports to PDF**: Can export straight to PDF layout alongside the raw generic DOCX format (on Windows/macOS where Word is installed).

## Setup Instructions

1. **Install python requirements**:
   Ensure you have Python 3.8+ installed, then install the dependencies:
   ```bash
   pip install -r requirements.txt
   ```

2. **Prepare Input Data**:
   Check `data/sample_input.json`. Modify this file with your own experience and details. Keep to the schema format provided.

## Usage

Run the generate script from the terminal:

```bash
# Basic Generation (Outputs to resume.docx)
python generate_cv.py data/sample_input.json

# Specify an output filename
python generate_cv.py data/sample_input.json -o my_cv.docx

# Tailor Summary for a specific role and export to PDF
python generate_cv.py data/sample_input.json --role "AI Engineer" --pdf
```

### CLI Arguments:
- `input_file`: Path to your JSON data dictionary.
- `--output`, `-o`: The filename to save the DOCX output (default: `resume.docx`).
- `--role`, `-r`: A specific role target, which injects ATS-friendly keywords into the Professional Summary.
- `--pdf`: Also export an immaculate PDF format generated via Microsoft Word.

## Project Structure
- `generate_cv.py`: Main CLI tool orchestrating the build.
- `generator.py`: Core logic for assembling sections into a python-docx `Document`.
- `templates.py`: Typography sizes, professional color constants, and custom layout margins.
- `formatter.py`: Text sanitization, role-keyword mapping, and string helpers.
- `data/sample_input.json`: A standard JSON payload reflecting the schema required.
