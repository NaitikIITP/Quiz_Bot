import json
import os
import re
from typing import List, Tuple

import streamlit as st
from openai import OpenAI

st.set_page_config(page_title="Slide-to-Quiz AI", page_icon="🧠", layout="wide")

# Dark study-room theme with photographic study imagery and subtle hover motion.
st.markdown("""
<style>
:root { color-scheme: dark; }
.stApp {
  background: linear-gradient(115deg, rgba(7,12,22,.96), rgba(10,18,31,.91) 48%, rgba(7,12,22,.96)),
    url("https://images.unsplash.com/photo-1507842217343-583bb7270b66?auto=format&fit=crop&w=2200&q=85") center/cover fixed;
  color: #edf2f7;
}
[data-testid="stHeader"] { background: rgba(5,10,18,.35); }
[data-testid="stSidebar"] { background: rgba(9,16,28,.96); border-right: 1px solid rgba(148,163,184,.16); }
.block-container { padding-top: 2rem; max-width: 1180px; }
h1, h2, h3, p, label, [data-testid="stMarkdownContainer"] { color: #edf2f7; }
[data-testid="stFileUploader"], [data-testid="stExpander"], [data-testid="stForm"],
[data-testid="stMetric"], [data-testid="stAlert"] {
  background: rgba(15,25,42,.82); border: 1px solid rgba(148,163,184,.19);
  border-radius: 16px; backdrop-filter: blur(12px);
}
[data-testid="stFileUploader"] section { background: rgba(18,30,49,.72); border-radius: 12px; }
.stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] button {
  border-radius: 12px; border: 1px solid rgba(96,165,250,.45);
  background: linear-gradient(120deg,#2563eb,#0f766e); color: white; font-weight: 650;
  transition: transform .18s ease, box-shadow .18s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover, [data-testid="stFormSubmitButton"] button:hover {
  transform: translateY(-2px); box-shadow: 0 10px 28px rgba(37,99,235,.25); color: white;
}
[data-baseweb="input"] input, [data-baseweb="select"] > div, textarea {
  background: rgba(9,18,32,.9) !important; color: #f8fafc !important;
}
.study-hero { padding: 28px 30px; margin: 8px 0 22px; border: 1px solid rgba(148,163,184,.24);
  border-radius: 22px; background: linear-gradient(90deg,rgba(7,13,24,.97),rgba(7,13,24,.78) 58%,rgba(7,13,24,.35));
  box-shadow: 0 18px 55px rgba(0,0,0,.28); }
.study-hero h1 { font-size: clamp(1.8rem,4vw,2.7rem); margin: 0 0 8px; }
.study-hero p { color: #cbd5e1; margin: 0; max-width: 700px; }
.study-tiles { display:grid; grid-template-columns:repeat(3,1fr); gap:12px; margin: 0 0 24px; }
.study-tile { min-height:105px; display:flex; align-items:end; padding:14px; border-radius:16px;
  border:1px solid rgba(203,213,225,.22); background-size:cover; background-position:center;
  box-shadow: inset 0 -55px 45px rgba(2,6,23,.78); transition:transform .22s ease, filter .22s ease; }
.study-tile:hover { transform:translateY(-5px) scale(1.012); filter:brightness(1.12); }
.study-tile span { font-weight:700; color:#fff; text-shadow:0 2px 8px #000; }
@media(max-width:700px){.study-tiles{grid-template-columns:1fr}.study-tile{min-height:85px}.study-hero{padding:22px}}
</style>
<div class="study-hero">
  <h1>🧠 Slide-to-Quiz AI</h1>
  <p>Turn your lecture PDFs and slides into clear revision notes and exam-focused practice.</p>
</div>
<div class="study-tiles">
  <div class="study-tile" style="background-image:url('https://images.unsplash.com/photo-1507842217343-583bb7270b66?auto=format&fit=crop&w=700&q=80')"><span>📚 Learn with focus</span></div>
  <div class="study-tile" style="background-image:url('https://images.unsplash.com/photo-1498050108023-c5249f4df085?auto=format&fit=crop&w=700&q=80')"><span>💻 Organise your study</span></div>
  <div class="study-tile" style="background-image:url('https://images.unsplash.com/photo-1455390582262-044cdead277a?auto=format&fit=crop&w=700&q=80')"><span>✍️ Revise & practise</span></div>
</div>
""", unsafe_allow_html=True)

st.caption("Upload your study material, optionally add PYQs, and choose how you want to prepare.")

with st.sidebar:
    st.header("API settings")
    api_key = st.text_input("OpenAI API key", type="password", help="Used only during this app session; it is not saved by this app.")
    model = st.text_input("API model", value=os.getenv("OPENAI_MODEL", "gpt-4.1"), help="Use a model name enabled for your API account.")
    st.caption("API usage may incur charges on your OpenAI account.")

st.subheader("1. Upload your study material")
material_kind = st.radio(
    "What would you like to upload?",
    ["PDFs only", "Slides only", "Both PDFs and slides"],
    horizontal=True,
)

pdf_files, slide_files = [], []
if material_kind in ("PDFs only", "Both PDFs and slides"):
    pdf_files = st.file_uploader(
        "Upload study PDFs",
        type=["pdf"],
        accept_multiple_files=True,
        key="study_pdfs",
        help="You can select multiple PDFs. PDFs are recommended for material containing diagrams or scanned pages.",
    ) or []
if material_kind in ("Slides only", "Both PDFs and slides"):
    slide_files = st.file_uploader(
        "Upload lecture slides",
        type=["pptx", "ppt"],
        accept_multiple_files=True,
        key="study_slides",
        help="Upload PowerPoint slide files. If your slides contain complex diagrams, exporting them as PDF can preserve their appearance.",
    ) or []

st.subheader("2. Upload previous-year questions (optional)")
pyq_files = st.file_uploader(
    "Upload PYQ PDFs (optional)",
    type=["pdf"],
    accept_multiple_files=True,
    key="pyq_pdfs",
    help="Keep PYQs separate from study material. They help the AI identify exam patterns and commonly tested topics.",
) or []
if not pyq_files:
    st.caption("No PYQs uploaded? No problem — the AI will create relevant content from your PDFs and slides alone.")

st.subheader("3. Choose what you want to generate")
study_mode = st.radio(
    "Select a study mode",
    ["Notes only", "Quiz only", "Notes + Quiz"],
    horizontal=True,
)

notes_length = None
quiz_count = None
difficulty = None
answer_mode = None
question_types = ["Single-correct MCQ", "Multiple-correct MCQ", "True/False"]
focus = st.text_input("Optional topic focus", placeholder="e.g. important definitions, derivations, applications, key formulas")

if study_mode in ("Notes only", "Notes + Quiz"):
    st.markdown("#### Notes format")
    notes_length = st.radio("How detailed should the notes be?", ["5-minute notes", "15-minute notes", "Full-length notes"], horizontal=True)

if study_mode in ("Quiz only", "Notes + Quiz"):
    st.markdown("#### Quiz settings")
    difficulty = st.radio("Choose question difficulty", ["Easy", "Moderate", "Hard", "All difficulty levels"], horizontal=True)
    quiz_count = st.number_input("Enter the number of questions", min_value=1, value=20, step=1)
    answer_mode = st.radio(
        "When should answers be shown?",
        ["After every question (practice mode)", "After finishing the whole quiz (exam mode)"],
        horizontal=False,
    )
    question_types = st.multiselect(
        "Question types",
        ["Single-correct MCQ", "Multiple-correct MCQ", "True/False"],
        default=["Single-correct MCQ"],
    )

st.divider()

NOTES_INSTRUCTIONS = """You are an expert university study-notes writer. Create accurate, well-organised notes from the uploaded study material. Treat the study PDFs/slides as the source of truth. Use PYQs, if supplied, only to identify exam emphasis and recurring themes; do not treat a PYQ as proof of a factual answer. Cover important definitions, concepts, formulas, assumptions, diagrams described in the source, examples, applications, and relationships. Do not invent missing facts. Use clear headings, bullets, tables where useful, and explain technical terms simply. Cite page/slide/section locations when identifiable. If a detail is unclear or absent, say so rather than guessing."""

QUIZ_INSTRUCTIONS = """You are an expert university-level exam setter. Create a highly relevant quiz grounded in the uploaded study PDFs/slides. PYQs, when supplied, are a separate exam-pattern reference: analyse recurring topics, question styles, depth, and emphasis, but do not merely copy old questions. If no PYQs are supplied, derive the quiz from important concepts in the study material. Do not invent unsupported facts. Avoid duplicates and trivial wording-only questions. Questions must be self-contained, unambiguous, and answerable from the study material. Include a concise explanation and source page/slide/section for each question when possible. Generate the requested number only if the source supports that many distinct good questions; otherwise return fewer and explain the limitation. Return ONLY valid JSON with this structure:
{
 "title": "short quiz title",
 "source_summary": ["important finding"],
 "questions": [
  {"type":"single", "question":"...", "options":["...","...","...","..."], "answer":["exact option text"], "explanation":"...", "source_location":"..."},
  {"type":"multiple", "question":"...", "options":["...","...","...","..."], "answer":["...","..."], "explanation":"...", "source_location":"..."},
  {"type":"true_false", "question":"...", "options":["True","False"], "answer":["True"], "explanation":"...", "source_location":"..."}
 ],
 "limitations":"empty string if none; otherwise explain any source limitation"
}
For single, exactly four plausible options and exactly one correct answer. For multiple, four plausible options and at least two correct answers. For true_false, exactly True and False options and one correct answer. Keep answer values identical to their option text. Never reveal the answer in the question."""

MIME_TYPES = {
    "pdf": "application/pdf",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "ppt": "application/vnd.ms-powerpoint",
}


def parse_json(raw: str):
    raw = raw.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw)
    raw = re.sub(r"\s*```$", "", raw)
    return json.loads(raw)


def upload_inputs(client: OpenAI, files) -> Tuple[List[dict], List[str]]:
    content = []
    uploaded_ids = []
    for file in files:
        ext = file.name.rsplit(".", 1)[-1].lower()
        if ext not in MIME_TYPES:
            raise ValueError(f"Unsupported file type: {file.name}")
        if file.size > 50 * 1024 * 1024:
            raise ValueError(f"{file.name} is larger than 50 MB. Please upload a smaller file.")
        result = client.files.create(file=(file.name, file.getvalue(), MIME_TYPES[ext]), purpose="user_data")
        uploaded_ids.append(result.id)
        content.append({"type": "input_file", "file_id": result.id})
    return content, uploaded_ids


def call_model(client: OpenAI, model_name: str, file_content: List[dict], prompt: str) -> str:
    content = list(file_content)
    content.append({"type": "input_text", "text": prompt})
    response = client.responses.create(
        model=model_name,
        input=[{"role": "user", "content": content}],
    )
    return response.output_text


def render_notes(notes_text: str):
    st.markdown(notes_text)
    st.download_button(
        "Download notes (.md)",
        data=notes_text,
        file_name="study_notes.md",
        mime="text/markdown",
        use_container_width=False,
    )


def normalise_answers(answer):
    if isinstance(answer, str):
        return [answer]
    return answer if isinstance(answer, list) else []


def show_question_feedback(question, selected, index):
    correct = normalise_answers(question.get("answer", []))
    is_correct = bool(correct) and set(selected) == set(correct)
    st.success("Correct!" if is_correct else "Not quite. Review the answer below.")
    st.write("**Correct answer:** " + ", ".join(correct))
    if question.get("explanation"):
        st.info(question["explanation"])
    if question.get("source_location"):
        st.caption("Source: " + str(question["source_location"]))
    st.session_state.setdefault("practice_checked", {})[str(index)] = True


def render_practice_quiz(questions):
    st.caption("Practice mode: submit each question to see its answer and explanation immediately.")
    for i, question in enumerate(questions):
        with st.container(border=True):
            st.markdown(f"### Question {i + 1}")
            st.write(question.get("question", ""))
            options = question.get("options", [])
            qtype = question.get("type", "single")
            key = f"practice_answer_{i}"
            if qtype == "multiple":
                selected = st.multiselect("Select all correct answers", options, key=key)
            else:
                chosen = st.radio("Choose one answer", options, key=key, index=None)
                selected = [chosen] if chosen else []
            if st.button("Check answer", key=f"check_{i}"):
                if not selected:
                    st.warning("Please select an answer first.")
                else:
                    st.session_state.setdefault("practice_checked", {})[str(i)] = True
                    st.session_state.setdefault("practice_submissions", {})[str(i)] = selected
            if st.session_state.get("practice_checked", {}).get(str(i)):
                show_question_feedback(question, st.session_state.get("practice_submissions", {}).get(str(i), selected), i)


def render_exam_quiz(questions):
    st.caption("Exam mode: answers and explanations stay hidden until you submit the complete quiz.")
    if "exam_submitted" not in st.session_state:
        st.session_state["exam_submitted"] = False
    with st.form("complete_exam_form"):
        for i, question in enumerate(questions):
            st.markdown(f"### Question {i + 1}")
            st.write(question.get("question", ""))
            options = question.get("options", [])
            if question.get("type") == "multiple":
                st.multiselect("Select all correct answers", options, key=f"exam_{i}")
            else:
                st.radio("Choose one answer", options, key=f"exam_{i}", index=None)
            if question.get("source_location"):
                st.caption("Source: " + str(question["source_location"]))
        submitted = st.form_submit_button("Submit complete quiz", type="primary", use_container_width=True)
    if submitted:
        st.session_state["exam_submitted"] = True
    if st.session_state.get("exam_submitted"):
        score = 0
        st.divider()
        st.subheader("Quiz results")
        for i, question in enumerate(questions):
            value = st.session_state.get(f"exam_{i}")
            selected = value if isinstance(value, list) else ([value] if value else [])
            correct = normalise_answers(question.get("answer", []))
            is_correct = bool(correct) and set(selected) == set(correct)
            score += int(is_correct)
            st.markdown(f"**Q{i + 1}: {'✅ Correct' if is_correct else '❌ Incorrect'}**")
            st.write("Your answer: " + (", ".join(selected) if selected else "Not answered"))
            st.write("Correct answer: " + ", ".join(correct))
            if question.get("explanation"):
                st.info(question["explanation"])
            if question.get("source_location"):
                st.caption("Source: " + str(question["source_location"]))
        st.metric("Your score", f"{score} / {len(questions)}", f"{score / len(questions) * 100:.1f}%")


if st.button("Generate study material", type="primary", use_container_width=True):
    study_files = list(pdf_files) + list(slide_files)
    if not study_files:
        st.error("Please upload at least one study PDF or slide file.")
        st.stop()
    if not api_key.strip():
        st.error("Enter your OpenAI API key in the sidebar.")
        st.stop()
    if study_mode in ("Quiz only", "Notes + Quiz") and not question_types:
        st.error("Select at least one question type.")
        st.stop()

    client = OpenAI(api_key=api_key.strip())
    uploaded_ids = []
    try:
        with st.spinner("Uploading and analysing your study material..."):
            study_content, ids = upload_inputs(client, study_files)
            uploaded_ids.extend(ids)
            pyq_content = []
            if pyq_files:
                pyq_content, ids = upload_inputs(client, pyq_files)
                uploaded_ids.extend(ids)

            all_content = study_content + pyq_content
            pyq_note = (
                "Separate PYQ files have been supplied after the study material. Analyse them as exam-pattern references: identify recurring topics, style, and depth. Do not treat old questions as the only possible questions."
                if pyq_files else
                "No PYQs were supplied. Base all notes and questions on the uploaded study material, selecting important concepts and likely exam-relevant ideas from that material."
            )
            focus_note = focus.strip() or "No special focus; cover the most important material in a balanced way."

            generated_notes = None
            if study_mode in ("Notes only", "Notes + Quiz"):
                notes_prompt = f"""{NOTES_INSTRUCTIONS}\n\nCreate {notes_length.lower()}.\nUser focus: {focus_note}\n{pyq_note}\n\nFor 5-minute notes, prioritise only the highest-value revision points. For 15-minute notes, explain the main concepts with enough detail to revise effectively. For full-length notes, cover the uploaded study material comprehensively without unnecessary repetition. Format the result in readable Markdown."""
                generated_notes = call_model(client, model, all_content, notes_prompt)
                st.session_state["generated_notes"] = generated_notes

            generated_quiz = None
            if study_mode in ("Quiz only", "Notes + Quiz"):
                difficulty_prompt = {
                    "Easy": "Use straightforward recall, definitions, and basic understanding questions.",
                    "Moderate": "Use application, interpretation, conceptual comparisons, and multi-step understanding questions.",
                    "Hard": "Use challenging conceptual reasoning, deeper applications, and carefully designed questions that require connecting ideas in the source.",
                    "All difficulty levels": "Use a balanced mix of easy, moderate, and hard questions, distributed across the requested total.",
                }[difficulty]
                notes_context = f"\n\nThe following notes were generated first. Use them as an organised guide, but verify question facts against the original uploaded study material:\n{generated_notes}" if generated_notes else ""
                quiz_prompt = f"""{QUIZ_INSTRUCTIONS}\n\nRequested number of questions: {int(quiz_count)}.\nDifficulty: {difficulty}. {difficulty_prompt}\nAllowed question types: {', '.join(question_types)}.\nUser focus: {focus_note}\n{pyq_note}\n{notes_context}\n\nReturn the requested number when supported by the source. If it is not possible to create that many distinct, reliable questions, return fewer and explain why in limitations."""
                generated_quiz = parse_json(call_model(client, model, all_content, quiz_prompt))
                if not isinstance(generated_quiz, dict) or not isinstance(generated_quiz.get("questions"), list):
                    raise ValueError("The AI response did not contain a valid quiz question list.")
                st.session_state["generated_quiz"] = generated_quiz
                st.session_state["practice_checked"] = {}
                st.session_state["practice_submissions"] = {}
                st.session_state["exam_submitted"] = False
                for i in range(100):
                    st.session_state.pop(f"practice_answer_{i}", None)
                    st.session_state.pop(f"exam_{i}", None)

            st.session_state["last_study_mode"] = study_mode
            st.session_state["last_answer_mode"] = answer_mode
            st.success("Your study content is ready!")
    except Exception as exc:
        st.error(f"Could not generate your content: {exc}")
        st.stop()

if st.session_state.get("generated_notes") and st.session_state.get("last_study_mode") in ("Notes only", "Notes + Quiz"):
    st.divider()
    st.subheader("Your study notes")
    render_notes(st.session_state["generated_notes"])

if st.session_state.get("generated_quiz") and st.session_state.get("last_study_mode") in ("Quiz only", "Notes + Quiz"):
    quiz = st.session_state["generated_quiz"]
    st.divider()
    st.subheader(quiz.get("title", "Your generated quiz"))
    if quiz.get("source_summary"):
        with st.expander("Important topics identified by AI", expanded=True):
            for point in quiz.get("source_summary", []):
                st.write("• " + str(point))
    if quiz.get("limitations"):
        st.warning(quiz["limitations"])
    questions = quiz.get("questions", [])
    if not questions:
        st.warning("The uploaded material did not support any reliable quiz questions.")
    else:
        st.write(f"**{len(questions)} questions generated**")
        if st.session_state.get("last_answer_mode", "").startswith("After every question"):
            render_practice_quiz(questions)
        else:
            render_exam_quiz(questions)
        st.download_button(
            "Download quiz JSON",
            data=json.dumps(quiz, indent=2, ensure_ascii=False),
            file_name="generated_quiz.json",
            mime="application/json",
        )

st.divider()
st.caption("Privacy: uploaded files are sent to the AI provider for processing. Avoid uploading confidential or sensitive documents. This app does not save your API key, but files uploaded to the API may be retained according to your provider's file-retention policies.")
