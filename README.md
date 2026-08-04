# Project Document Formatter

Turn a rough draft into a **submission-ready college / industry project report**.

Upload a `.docx` or `.txt` file. The app applies academic report geometry (margins, header/footer clearance, page size), typography, indentation, heading styles, image sizing, and special-character cleanup — then gives you a downloadable Word document.

## Features

- **Standards presets**: College Project Report, IEEE / Technical, Thesis
- **Page setup**: A4 or Letter, binding-aware left margin, header & footer distances
- **Typography**: Times New Roman, justified body, 1.5× (or double) spacing, first-line indent
- **Running header / footer**: college + project title, automatic page numbers
- **Cover page**: optional title page from project metadata
- **Images & tables**: preserved from `.docx`; figures scaled to content width
- **Special characters**: smart quotes, soft wraps, and encoding noise cleaned; academic symbols kept

## Quick start

```bash
python -m venv .venv
.\.venv\Scripts\activate          # Windows
# source .venv/bin/activate       # macOS / Linux

pip install -r requirements.txt
streamlit run app.py
```

Open the URL Streamlit prints (usually http://localhost:8501).

## Usage

1. Choose a formatting standard in the sidebar.
2. Fill in project title, college, student name (optional but used on cover/header).
3. Upload your draft (`.docx` preferred if you have images).
4. Click **Format for submission** and download the result.
5. Open once in Word/Google Docs so page-number fields refresh, then submit.

## Project layout

```
app.py                 Streamlit UI
formatter/
  standards.py         Report presets (margins, fonts, spacing)
  text_utils.py        Special-char & heading heuristics
  engine.py            DOCX / plain-text formatting engine
requirements.txt
```
