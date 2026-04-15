# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Commands

```bash
# Install dependencies
pip install flask xlrd xlutils xlwt
# Or use the batch file
install_requirements.bat

# Run the application
python app.py
# Or use the batch file
start_app.bat

# Access the web interface at http://localhost:5000
```

## Architecture

This is a Flask-based HR application that automatically replaces employee ID numbers ("matricules") in Excel timesheet files with standardized "MAT" codes from a reference CSV file.

**Main components:**

- `app.py` - Flask web application with embedded HTML template. Handles file upload, processes Excel files via `process_pointage()`, and returns the modified file for download. The UI is a single-page app with drag-and-drop file upload.

- `update_matricule.py` - Standalone script version of the same functionality. Uses hardcoded input file paths and generates timestamped output files.

**Data flow:**
1. User uploads `.xls` timesheet via web interface (or script uses hardcoded path)
2. Application loads `MATRICULES.csv` (MAT, NOMS, PRENOMS columns) into a dictionary with multiple key formats for flexible matching
3. For each row, finds matching MAT code using fuzzy matching (normalization, soundex-like comparison, name order variations)
4. Writes modified Excel file preserving original formatting via `xlutils.copy`
5. Returns download link with statistics (replaced/not found counts)

**Key functions in `app.py`:**
- `load_matricules()` - Loads CSV with multiple key formats per employee
- `find_matricule()` - Multi-strategy matching (exact, combined names, inverted order, partial matches)
- `process_pointage()` - Main processing logic using xlrd/xlutils
- `normalize_text()` - Text normalization (lowercase, accent removal, space handling)

**Dependencies:** flask, xlrd, xlutils, xlwt (legacy Excel .xls format only)

## Streamlit Cloud Deployment

The application can be deployed on Streamlit Cloud using `streamlit_app.py`.

**Required files in repository:**
- `streamlit_app.py` - Main Streamlit application (entry point for Streamlit Cloud)
- `MATRICULES.csv` - Reference file with employee MAT codes (must be committed to repo)
- `requirements.txt` - Python dependencies

**Deploy on Streamlit Cloud:**
1. Push this repository to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Click "New app" and select your repository
4. Set **Main file path** to `streamlit_app.py`
5. Click "Deploy!"

**Local testing:**
```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

**Important:** The `MATRICULES.csv` file must be committed to the repository for Streamlit Cloud to access it. If this file contains sensitive data, consider using Streamlit's secrets management or upload it manually after deployment.
