# Slide-to-Quiz AI

A Streamlit study assistant that turns uploaded PDFs and PowerPoint slides into revision notes, exam-focused quizzes, or both.

## Features

- Three study-material input choices: PDFs only, slides only, or both PDFs and slides.
- Separate optional upload area for previous-year question (PYQ) PDFs.
- Three study modes: Notes only, Quiz only, and Notes + Quiz.
- Notes formats: 5-minute notes, 15-minute notes, and full-length notes.
- Quiz difficulty: Easy, Moderate, Hard, or a balanced mix of all levels.
- The user types the desired question count manually; the count field appears only for quiz modes.
- Practice mode reveals the answer and explanation after each question.
- Exam mode reveals answers and explanations only after the complete quiz is submitted.
- Optional topic focus and selectable question types.
- Download generated notes as Markdown and quizzes as JSON.
- Dark study-themed interface with hover effects.

## 1. Requirements

- Python 3.10 or newer
- An OpenAI API key with API access and billing enabled

## 2. Install and run (Windows)

Open VS Code's terminal in the extracted project folder and run:

```bash
python -m venv .venv
.venv\\Scripts\\activate
pip install -r requirements.txt
streamlit run app.py
```

The app opens in your browser, usually at `http://localhost:8501`.

For macOS/Linux, activate the environment with `source .venv/bin/activate` instead.

## 3. Use it

1. Enter your OpenAI API key in the left sidebar.
2. Choose PDFs only, slides only, or both PDFs and slides, then upload the study material.
3. Optionally upload PYQ PDFs in the separate PYQ section. PYQs are not required.
4. Choose Notes only, Quiz only, or Notes + Quiz.
5. Select a notes length if notes are part of the selected mode.
6. Select quiz difficulty, type the number of questions, and choose answer-reveal mode if a quiz is part of the selected mode.
7. Optionally select question types and enter a topic focus.
8. Click **Generate study material**.

## Important notes

- Each uploaded file has a 50 MB limit.
- PDF is recommended for presentations containing diagrams, charts, or images. Non-PDF presentation inputs may be processed primarily as text; export slides to PDF when visual diagrams matter.
- The AI is instructed to avoid unsupported questions and to return fewer questions rather than padding with irrelevant or invented questions when the material is insufficient. Review generated content before relying on it for an exam.
- The API model field defaults to `gpt-4.1`; change it to a model enabled for your API account if necessary.
- The API key is entered at runtime and is not saved by this app. API usage may cost money.
- Uploaded files are sent to the AI provider for processing. Avoid uploading confidential or sensitive documents unless you are comfortable with the provider's data-handling terms.
- Study PDFs/slides are sent to the model as study sources; PYQs are supplied separately and are treated as exam-pattern references.

## Troubleshooting

- **Incorrect API key:** check the key and ensure API access is enabled.
- **Model not found:** change the model field in the sidebar to a model available to your API account.
- **Rate limit or insufficient quota:** check API usage and billing.
- **Output parsing error:** retry with fewer files or a shorter document.
