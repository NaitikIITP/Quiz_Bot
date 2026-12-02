# Slide-to-Quiz Bot (No API Key)

## Run locally
1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Install dependencies:
   `py -m pip install -r requirements.txt`
4. Start the app:
   `py -m streamlit run app.py`

No OpenAI account or API key is required.

## Quiz interface updates
- Quiz opens in a separate screen after clicking **Start Quiz**.
- Only one question is shown at a time.
- Submit an answer to see correctness, the correct answer, and explanation.
- Click **Next Question** to continue.
- A score and answer review appear at the end.
- Question cards use different layouts based on question type and wording.
- Embedded or recognizable C/C++ code is shown in a separate syntax-highlighted code block.

## Inputs
- Text-based PDF files
- PowerPoint `.pptx` files
- Optional PYQ PDFs

Scanned PDFs need OCR before upload. Older `.ppt` files should be converted to `.pptx`.

## Important limitation
This is a rule-based generator, not a generative AI model. Notes are extractive and questions are template-based. It can format code included in a question, but it does not reliably reason about arbitrary programs or calculate their output. Diagrams and images are not interpreted.
