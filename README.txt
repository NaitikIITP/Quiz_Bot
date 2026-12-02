NO-API SLIDE-TO-QUIZ BOT

1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Run: py -m pip install -r requirements.txt
4. Run: py -m streamlit run app.py

No OpenAI account or API key is needed.

Supported input:
- Text-based PDF files
- PowerPoint .pptx files
- Optional PYQ PDFs

Older .ppt files should be opened in PowerPoint and saved as .pptx.
Scanned PDFs need OCR before upload.

This is a rule-based generator, not a generative AI model. Notes are extractive,
and quiz questions use templates. It may produce fewer questions than requested
when the source does not contain enough suitable text.
