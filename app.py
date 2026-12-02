import json
import random
import re
from collections import Counter
from io import BytesIO

import streamlit as st
from pypdf import PdfReader
from pptx import Presentation

st.set_page_config(page_title="Slide-to-Quiz", page_icon="🧠", layout="wide")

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
}
[data-baseweb="input"] input, [data-baseweb="select"] > div, textarea {
  background: rgba(9,18,32,.9) !important; color: #f8fafc !important;
}
.study-hero { padding: 28px 30px; margin: 8px 0 22px; border: 1px solid rgba(148,163,184,.24);
  border-radius: 22px; background: linear-gradient(90deg,rgba(7,13,24,.97),rgba(7,13,24,.78) 58%,rgba(7,13,24,.35)); }
.study-hero h1 { font-size: clamp(1.8rem,4vw,2.7rem); margin: 0 0 8px; }
.study-hero p { color: #cbd5e1; margin: 0; max-width: 700px; }
</style>
<div class="study-hero">
  <h1>🧠 Slide-to-Quiz</h1>
  <p>Turn lecture PDFs and PowerPoint slides into revision notes and practice questions — no API key required.</p>
</div>
""", unsafe_allow_html=True)

st.caption("This version uses local Python rules and templates. It does not send your documents to an AI provider.")

STOP_WORDS = set("""
a an the and or but if then than so of in on at to for from by with as is are was were be been being
it its this that these those into about over under between through during which who what when where why
how can could may might will would should have has had do does did not no we you they them their our
your i he she his her also such more most less very many much some any each other both all one two
""".split())

def clean_text(text):
    text = text.replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

def extract_pdf(uploaded_file):
    reader = PdfReader(BytesIO(uploaded_file.getvalue()))
    chunks = []
    for page_no, page in enumerate(reader.pages, start=1):
        text = clean_text(page.extract_text() or "")
        if text:
            chunks.append({"text": text, "location": f"{uploaded_file.name}, page {page_no}"})
    return chunks

def extract_pptx(uploaded_file):
    prs = Presentation(BytesIO(uploaded_file.getvalue()))
    chunks = []
    for slide_no, slide in enumerate(prs.slides, start=1):
        parts = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                value = shape.text.strip()
                if value:
                    parts.append(value)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    parts.append(" | ".join(cell.text.strip() for cell in row.cells))
        text = clean_text("\n".join(parts))
        if text:
            chunks.append({"text": text, "location": f"{uploaded_file.name}, slide {slide_no}"})
    return chunks

def split_sentences(text):
    # Keep reasonably complete sentences; bullets and headings are also retained.
    raw = re.split(r"(?<=[.!?])\s+|\n+", text)
    out = []
    for item in raw:
        item = re.sub(r"^[\s•\-–*#\d.)]+", "", item).strip()
        if 7 <= len(item.split()) <= 55 and len(item) >= 35:
            out.append(item)
    return out

def words(text):
    return re.findall(r"[A-Za-z][A-Za-z'-]{2,}", text.lower())

def keywords(text, limit=80):
    counts = Counter(w for w in words(text) if w not in STOP_WORDS and len(w) > 3)
    return [w for w, _ in counts.most_common(limit)]

def sentence_score(sentence, global_terms):
    ws = words(sentence)
    if not ws:
        return 0
    unique = set(w for w in ws if w not in STOP_WORDS)
    return sum(global_terms.get(w, 0) for w in unique) / (len(unique) ** 0.5)

def build_notes(chunks, length, focus):
    all_text = "\n".join(c["text"] for c in chunks)
    sentences = []
    for chunk in chunks:
        for sentence in split_sentences(chunk["text"]):
            sentences.append((sentence, chunk["location"]))
    if not sentences:
        return "No selectable text was found. If this is a scanned PDF, run OCR on it and upload the searchable PDF."
    freq = Counter(w for w in words(all_text) if w not in STOP_WORDS)
    focus_terms = set(words(focus)) if focus else set()
    ranked = sorted(
        sentences,
        key=lambda item: sentence_score(item[0], freq) + (2.0 if focus_terms.intersection(words(item[0])) else 0),
        reverse=True
    )
    limits = {"5-minute notes": 12, "15-minute notes": 28, "Full-length notes": 55}
    selected = ranked[:limits[length]]
    # Restore source order for readable notes.
    selected_ids = {id(x) for x in selected}
    ordered = [x for x in sentences if x in selected]
    lines = ["# Study Notes", "", "> Extractive notes created from the uploaded material. Review the cited source locations for context.", ""]
    for sentence, location in ordered:
        lines.append(f"- {sentence}  ")
        lines.append(f"  *Source: {location}*")
    return "\n".join(lines)

def make_distractors(answer, pool, count=3):
    candidates = []
    for item in pool:
        item = item.strip().rstrip(".")
        if item and item.lower() != answer.lower() and item.lower() not in [x.lower() for x in candidates]:
            candidates.append(item)
    random.shuffle(candidates)
    return candidates[:count]

def create_questions(chunks, count, difficulty, selected_types, focus, pyq_text=""):
    source_sentences = []
    for chunk in chunks:
        for sentence in split_sentences(chunk["text"]):
            source_sentences.append({"text": sentence, "location": chunk["location"]})
    if not source_sentences:
        return {"title": "Study Quiz", "source_summary": [], "questions": [], "limitations": "No readable text was extracted from the uploaded files."}

    all_text = "\n".join(c["text"] for c in chunks)
    terms = keywords(all_text, 120)
    pyq_terms = set(keywords(pyq_text, 40)) if pyq_text else set()
    focus_terms = set(words(focus)) if focus else set()
    freq = Counter(words(all_text))
    ranked = sorted(
        source_sentences,
        key=lambda x: sentence_score(x["text"], freq)
        + (2.5 if focus_terms.intersection(words(x["text"])) else 0)
        + (1.2 if pyq_terms.intersection(words(x["text"])) else 0),
        reverse=True
    )
    # Remove near-duplicate sentences.
    unique = []
    seen = set()
    for item in ranked:
        norm = re.sub(r"\W+", "", item["text"].lower())
        if norm not in seen:
            seen.add(norm)
            unique.append(item)

    term_pool = [t for t in terms if t not in STOP_WORDS]
    questions = []
    used = set()
    type_cycle = [t for t in selected_types]
    random.shuffle(type_cycle)

    def add_question(q):
        signature = re.sub(r"\W+", "", q["question"].lower())
        if signature not in used:
            used.add(signature)
            questions.append(q)

    for item in unique:
        if len(questions) >= count:
            break
        sentence = item["text"].strip().rstrip(".")
        loc = item["location"]
        sentence_words = words(sentence)
        if len(sentence_words) < 7:
            continue

        # A keyword blank question, where the answer is present verbatim in the source.
        if "Single-correct MCQ" in selected_types and len(questions) < count:
            candidates = [w for w in re.findall(r"\b[A-Za-z][A-Za-z'-]{3,}\b", sentence)
                          if w.lower() not in STOP_WORDS and w.lower() in term_pool]
            if candidates:
                if difficulty == "Easy":
                    answer_word = max(candidates, key=lambda w: freq[w.lower()])
                elif difficulty == "Hard":
                    answer_word = min(candidates, key=lambda w: freq[w.lower()])
                elif difficulty == "All difficulty levels":
                    answer_word = random.choice(candidates)
                else:
                    ordered_candidates = sorted(candidates, key=lambda w: freq[w.lower()])
                    answer_word = ordered_candidates[len(ordered_candidates) // 2]
                pattern = re.compile(re.escape(answer_word), re.I)
                stem = pattern.sub("________", sentence, count=1)
                distractors = make_distractors(answer_word, [t for t in term_pool if t.lower() != answer_word.lower()], 3)
                if len(distractors) == 3:
                    options = [answer_word] + distractors
                    random.shuffle(options)
                    add_question({
                        "type": "single",
                        "question": f"Complete the statement from the study material: {stem}.",
                        "options": options,
                        "answer": [answer_word],
                        "explanation": f"The uploaded material states: “{sentence}.”",
                        "source_location": loc
                    })

        if len(questions) >= count:
            break

        # True/False: statements are direct paraphrase-free extracts and therefore marked True.
        if "True/False" in selected_types and len(questions) < count:
            add_question({
                "type": "true_false",
                "question": f"According to the uploaded material, the following statement is correct: {sentence}.",
                "options": ["True", "False"],
                "answer": ["True"],
                "explanation": f"This statement is taken directly from the source: “{sentence}.”",
                "source_location": loc
            })

        # Definition / concept recognition MCQ using other source sentences as distractors.
        if "Single-correct MCQ" in selected_types and len(questions) < count and len(sentence.split()) >= 9:
            first = re.match(r"^([A-Z][A-Za-z0-9-]*(?:\s+[A-Za-z][A-Za-z0-9-]*){0,2})\s+(?:is|are|refers to|means|can be defined as)\s+(.+)$", sentence)
            if first:
                concept = first.group(1)
                distractors = make_distractors(sentence, [x["text"] for x in unique if x["text"] != sentence], 3)
                if len(distractors) == 3:
                    options = [sentence] + distractors
                    random.shuffle(options)
                    add_question({
                        "type": "single",
                        "question": f"Which statement best describes {concept}, according to the uploaded material?",
                        "options": options,
                        "answer": [sentence],
                        "explanation": f"The source defines/describes {concept} as: {sentence}.",
                        "source_location": loc
                    })

    # Multiple-correct questions are created only when a source sentence explicitly lists items.
    if "Multiple-correct MCQ" in selected_types and len(questions) < count:
        for item in unique:
            if len(questions) >= count:
                break
            match = re.search(r"\b(?:include|includes|such as|consists of|composed of|are)\b(.+)", item["text"], re.I)
            if not match:
                continue
            parts = [p.strip(" .;,:") for p in re.split(r",| and ", match.group(1)) if len(p.strip().split()) <= 5]
            parts = [p for p in parts if 1 <= len(p.split()) <= 5]
            if len(parts) >= 2:
                correct = parts[:min(3, len(parts))]
                wrong = make_distractors(" ".join(correct), term_pool, 4-len(correct))
                opts = list(dict.fromkeys(correct + wrong))
                if len(opts) >= 4:
                    opts = opts[:4]
                    add_question({
                        "type": "multiple",
                        "question": f"Which of the following items are identified in this source statement? (Select all that apply.) {item['text']}",
                        "options": opts,
                        "answer": correct,
                        "explanation": f"The relevant source statement is: {item['text']}",
                        "source_location": item["location"]
                    })

    # If selected types did not yield enough safe questions, explain rather than fabricate.
    limitations = ""
    if len(questions) < count:
        limitations = (
            f"The source supported {len(questions)} distinct template-based questions, fewer than the "
            f"{count} requested. Add more searchable text or select more question types. This rule-based "
            "generator deliberately avoids inventing unsupported answers."
        )
    questions = questions[:count]
    return {
        "title": "Study Material Quiz",
        "source_summary": [f"Frequently occurring source terms: {', '.join(terms[:12])}"] if terms else [],
        "questions": questions,
        "limitations": limitations
    }

def render_notes(notes_text):
    st.markdown(notes_text)
    st.download_button("Download notes (.md)", data=notes_text, file_name="study_notes.md",
                       mime="text/markdown")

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
            key = f"practice_answer_{i}"
            if question.get("type") == "multiple":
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
        st.metric("Your score", f"{score} / {len(questions)}",
                  f"{score / len(questions) * 100:.1f}%" if questions else "0%")

st.sidebar.header("About this version")
st.sidebar.success("No API key • No AI API charges")
st.sidebar.caption("Question generation is rule-based. Output quality depends on how much readable text is in your files.")

st.subheader("1. Upload your study material")
material_kind = st.radio("What would you like to upload?",
                         ["PDFs only", "Slides only", "Both PDFs and slides"], horizontal=True)

pdf_files, slide_files = [], []
if material_kind in ("PDFs only", "Both PDFs and slides"):
    pdf_files = st.file_uploader("Upload study PDFs", type=["pdf"], accept_multiple_files=True,
                                 key="study_pdfs") or []
if material_kind in ("Slides only", "Both PDFs and slides"):
    slide_files = st.file_uploader("Upload lecture slides", type=["pptx"], accept_multiple_files=True,
                                   key="study_slides",
                                   help="Upload .pptx files. Convert older .ppt files to .pptx first.") or []

st.subheader("2. Upload previous-year questions (optional)")
pyq_files = st.file_uploader("Upload PYQ PDFs (optional)", type=["pdf"], accept_multiple_files=True,
                             key="pyq_pdfs") or []

st.subheader("3. Choose what you want to generate")
study_mode = st.radio("Select a study mode", ["Notes only", "Quiz only", "Notes + Quiz"], horizontal=True)
notes_length = None
quiz_count = None
difficulty = None
answer_mode = None
question_types = ["Single-correct MCQ"]
focus = st.text_input("Optional topic focus", placeholder="e.g. definitions, applications, formulas")

if study_mode in ("Notes only", "Notes + Quiz"):
    st.markdown("#### Notes format")
    notes_length = st.radio("How detailed should the notes be?",
                            ["5-minute notes", "15-minute notes", "Full-length notes"], horizontal=True)

if study_mode in ("Quiz only", "Notes + Quiz"):
    st.markdown("#### Quiz settings")
    difficulty = st.radio("Choose question difficulty", ["Easy", "Moderate", "Hard", "All difficulty levels"],
                          horizontal=True)
    quiz_count = st.number_input("Enter the number of questions", min_value=1, value=20, step=1)
    answer_mode = st.radio("When should answers be shown?",
                           ["After every question (practice mode)", "After finishing the whole quiz (exam mode)"])
    question_types = st.multiselect("Question types",
                                    ["Single-correct MCQ", "Multiple-correct MCQ", "True/False"],
                                    default=["Single-correct MCQ"])

st.divider()

if st.button("Generate study material", type="primary", use_container_width=True):
    study_files = list(pdf_files) + list(slide_files)
    if not study_files:
        st.error("Please upload at least one study PDF or PowerPoint slide file.")
        st.stop()
    if study_mode in ("Quiz only", "Notes + Quiz") and not question_types:
        st.error("Select at least one question type.")
        st.stop()

    try:
        with st.spinner("Extracting text and preparing your study material..."):
            study_chunks = []
            for file in pdf_files:
                study_chunks.extend(extract_pdf(file))
            for file in slide_files:
                study_chunks.extend(extract_pptx(file))
            if not any(c["text"].strip() for c in study_chunks):
                st.error("No readable text was found. Scanned PDFs need OCR before upload.")
                st.stop()

            pyq_chunks = []
            for file in pyq_files:
                pyq_chunks.extend(extract_pdf(file))
            pyq_text = "\n".join(c["text"] for c in pyq_chunks)

            generated_notes = None
            if study_mode in ("Notes only", "Notes + Quiz"):
                generated_notes = build_notes(study_chunks, notes_length, focus.strip())
                st.session_state["generated_notes"] = generated_notes

            generated_quiz = None
            if study_mode in ("Quiz only", "Notes + Quiz"):
                generated_quiz = create_questions(study_chunks, int(quiz_count), difficulty,
                                                  question_types, focus.strip(), pyq_text)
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
        st.error(f"Could not process your files: {exc}")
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
        with st.expander("Important topics identified from your files", expanded=True):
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
        st.download_button("Download quiz JSON", data=json.dumps(quiz, indent=2, ensure_ascii=False),
                           file_name="generated_quiz.json", mime="application/json")

st.divider()
st.caption("Privacy: files are processed in this app session for text extraction. No OpenAI API is used. "
           "Scanned PDFs require OCR; diagrams and images are not interpreted by this rule-based version.")
