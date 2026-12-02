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
[data-testid="stCode"] pre {
  border: 1px solid rgba(96,165,250,.35);
  border-radius: 12px;
  padding: 1rem 1.15rem;
  line-height: 1.65;
  font-size: .96rem;
}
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


def classify_question_frame(question):
    """Choose a visual layout from the wording and any embedded code."""
    prompt = str(question.get("question", ""))
    low = prompt.lower()
    if re.search(r"```|#include\s*<|int\s+main\s*\(|printf\s*\(|scanf\s*\(|cout\s*<<|for\s*\(", prompt):
        return "code"
    if question.get("type") == "true_false":
        return "true_false"
    if question.get("type") == "multiple":
        return "multi"
    if re.search(r"_{3,}|\bcomplete the statement\b|\bfill in the blank\b", low):
        return "fill"
    if re.search(r"\b(define|what is|which statement best describes|meaning of)\b", low):
        return "concept"
    if re.search(r"\b(consider|suppose|given|assume|predict|output of)\b", low):
        return "scenario"
    return "standard"


def render_question_prompt(prompt):
    """Render fenced or recognizable C/C++ snippets as separately highlighted code."""
    prompt = str(prompt)
    fenced = re.compile(r"```(?P<lang>[A-Za-z0-9_+-]*)\s*\n(?P<code>.*?)```", re.S)
    matches = list(fenced.finditer(prompt))
    if matches:
        cursor = 0
        for match in matches:
            before = prompt[cursor:match.start()].strip()
            if before:
                st.markdown(before)
            language = match.group("lang").lower() or "c"
            st.code(match.group("code").strip("\n"), language=language)
            cursor = match.end()
        after = prompt[cursor:].strip()
        if after:
            st.markdown(after)
        return

    lines = prompt.splitlines()
    code_start = None
    for i, line in enumerate(lines):
        stripped = line.strip()
        if (stripped.startswith("#include") or stripped.startswith("#define")
                or re.match(r"(int|void|char|float|double|long|short)\s+\\w+\s*\\(", stripped)
                or re.match(r"(if|else|for|while|switch)\s*\\(", stripped)):
            code_start = i
            break
    if code_start is not None:
        before = "\n".join(lines[:code_start]).strip()
        code_lines = lines[code_start:]
        if before:
            st.markdown(before)
        st.code("\n".join(code_lines).strip(), language="cpp")
    else:
        st.markdown(prompt)


def render_one_question(questions):
    """Single-question quiz flow with immediate feedback and a final score."""
    total = len(questions)
    idx = st.session_state.get("quiz_index", 0)
    answers = st.session_state.setdefault("quiz_answers", {})
    submitted = st.session_state.get("quiz_question_submitted", False)

    if idx >= total:
        score = sum(
            set(normalise_answers(questions[i].get("answer", [])))
            == set(answers.get(str(i), []))
            for i in range(total)
        )
        st.markdown("## Quiz completed")
        st.success("You have completed all the questions!")
        st.metric("Your score", f"{score} / {total}",
                  f"{score / total * 100:.1f}%" if total else "0%")
        st.progress(1.0)
        with st.expander("Review all answers"):
            for i, q in enumerate(questions):
                selected = answers.get(str(i), [])
                correct = normalise_answers(q.get("answer", []))
                ok = set(selected) == set(correct)
                st.markdown(f"**Question {i + 1} — {'Correct' if ok else 'Incorrect'}**")
                render_question_prompt(q.get("question", ""))
                st.write("Your answer: " + (", ".join(selected) if selected else "Not answered"))
                st.write("Correct answer: " + ", ".join(correct))
                if q.get("explanation"):
                    st.info(q["explanation"])
        if st.button("Restart Quiz", type="primary", use_container_width=True):
            st.session_state["quiz_index"] = 0
            st.session_state["quiz_answers"] = {}
            st.session_state["quiz_question_submitted"] = False
            for i in range(total):
                st.session_state.pop(f"quiz_response_{i}", None)
            st.rerun()
        if st.button("Back to Study Material"):
            st.session_state["quiz_active"] = False
            st.rerun()
        return

    question = questions[idx]
    frame = classify_question_frame(question)
    labels = {
        "code": ("💻 Programming question", "C/C++ code is displayed separately with syntax highlighting."),
        "concept": ("📘 Concept check", "Focus on the definition or central idea."),
        "fill": ("✍️ Complete the statement", "Choose the term that correctly completes the statement."),
        "true_false": ("⚖️ True or false", "Decide whether the statement is correct."),
        "multi": ("☑️ Select all that apply", "More than one option may be correct."),
        "scenario": ("🧩 Apply your understanding", "Read the situation carefully before answering."),
        "standard": ("📝 Knowledge check", "Read the question and choose the best answer.")
    }
    label, hint = labels[frame]
    st.progress((idx) / total)
    st.caption(f"QUESTION {idx + 1} OF {total}  •  {round(idx / total * 100)}% completed")
    with st.container(border=True):
        st.markdown(f"### {label}")
        st.caption(hint)
        st.divider()
        render_question_prompt(question.get("question", ""))
        options = question.get("options", [])
        key = f"quiz_response_{idx}"

        if not submitted:
            if question.get("type") == "multiple":
                selected = st.multiselect("Select all correct answers", options, key=key)
            else:
                chosen = st.radio("Choose your answer", options, key=key, index=None)
                selected = [chosen] if chosen else []
            if st.button("Submit Answer", type="primary", use_container_width=True,
                         key=f"submit_quiz_{idx}"):
                if not selected:
                    st.warning("Please select an answer first.")
                else:
                    answers[str(idx)] = selected
                    st.session_state["quiz_answers"] = answers
                    st.session_state["quiz_question_submitted"] = True
                    st.rerun()
        else:
            selected = answers.get(str(idx), [])
            correct = normalise_answers(question.get("answer", []))
            is_correct = set(selected) == set(correct)
            st.markdown("**Your answer**")
            st.write(", ".join(selected))
            if is_correct:
                st.success("Correct! Well done.")
            else:
                st.error("Not quite. Here's the correct answer.")
            st.markdown("**Correct answer**")
            st.write(", ".join(correct))
            if question.get("explanation"):
                st.info(question["explanation"])
            if question.get("source_location"):
                st.caption("Source: " + str(question["source_location"]))

            button_label = "Finish Quiz" if idx == total - 1 else "Next Question"
            if st.button(button_label, type="primary", use_container_width=True,
                         key=f"next_quiz_{idx}"):
                st.session_state["quiz_index"] = idx + 1
                st.session_state["quiz_question_submitted"] = False
                st.rerun()


def render_quiz_screen(quiz):
    st.markdown("## Your quiz")
    st.caption("One question at a time • Instant feedback • Track your progress")
    if quiz.get("limitations"):
        st.warning(quiz["limitations"])
    questions = quiz.get("questions", [])
    if not questions:
        st.warning("No suitable questions were generated from the uploaded material.")
        if st.button("Back"):
            st.session_state["quiz_active"] = False
            st.rerun()
        return
    render_one_question(questions)

if st.session_state.get("quiz_active") and st.session_state.get("generated_quiz"):
    render_quiz_screen(st.session_state["generated_quiz"])
    st.stop()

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
    answer_mode = "After every question (practice mode)"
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
                st.session_state["quiz_active"] = False
                st.session_state["quiz_index"] = 0
                st.session_state["quiz_answers"] = {}
                st.session_state["quiz_question_submitted"] = False
                for i in range(100):
                    st.session_state.pop(f"quiz_response_{i}", None)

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
        st.caption("Your quiz will open in a separate, one-question-at-a-time interface.")
        if st.button("🚀 Start Quiz", type="primary", use_container_width=True):
            st.session_state["quiz_active"] = True
            st.session_state["quiz_index"] = 0
            st.session_state["quiz_answers"] = {}
            st.session_state["quiz_question_submitted"] = False
            for i in range(len(questions)):
                st.session_state.pop(f"quiz_response_{i}", None)
            st.rerun()
        st.download_button("Download quiz JSON", data=json.dumps(quiz, indent=2, ensure_ascii=False),
                           file_name="generated_quiz.json", mime="application/json")

st.divider()
st.caption("Privacy: files are processed in this app session for text extraction. No OpenAI API is used. "
           "Scanned PDFs require OCR; diagrams and images are not interpreted by this rule-based version.")
