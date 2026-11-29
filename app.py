import os
import re
import requests
import docx
import markdown
import pdfplumber
from dotenv import load_dotenv
from flask import Flask, render_template, request, session
from pptx import Presentation

load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "fallback-dev-key")

API_KEY = os.getenv("GROQ_API_KEY")
API_URL = "https://api.groq.com/openai/v1/chat/completions"
MODEL = "openai/gpt-oss-20b"
MAX_CHARS = 12000


def extract_text(file):
    """Pull plain text out of an uploaded file."""
    name = file.filename.lower()

    if name.endswith(".txt"):
        return file.read().decode("utf-8", errors="ignore")

    if name.endswith(".docx"):
        document = docx.Document(file.stream)
        return "\n".join(paragraph.text for paragraph in document.paragraphs)

    if name.endswith(".pptx"):
        presentation = Presentation(file.stream)
        lines = []
        for number, slide in enumerate(presentation.slides, start=1):
            lines.append(f"--- Slide {number} ---")
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        lines.append(paragraph.text)
        return "\n".join(lines)

    if name.endswith(".pdf"):
        with pdfplumber.open(file.stream) as pdf:
            pages = [page.extract_text() or "" for page in pdf.pages]
        return "\n".join(pages)

    return ""


def get_revision_material(text):
    """Send the notes to the AI and return the revision material."""
    instructions = (
        "Rewrite the notes below as simple revision notes.\n\n"
        "First, identify the main topics covered in the notes. "
        "If there is only one topic, treat everything as one topic. "
        "If there are multiple distinct topics, split them up.\n\n"
        "Rules you must follow:\n"
        "- Write for someone aged 15 who has never studied this topic before.\n"
        "- Use short, everyday words. If you must use a technical word, "
        "explain it in the same sentence.\n"
        "- Keep every sentence under 20 words.\n"
        "- Never use tables. Never use the | character.\n"
        "- Leave a blank line between a heading and the text under it.\n\n"
        "For EACH topic, use exactly this structure:\n\n"
        "## Topic: [Name of the topic]\n\n"
        "### Summary\n\n"
        "One paragraph of four to six sentences. Explain what this topic "
        "is about, why it matters, and where it fits into the bigger picture.\n\n"
        "### Key Points\n\n"
        "Six to ten bullet points. One idea per bullet. Each bullet "
        "should be one to two sentences.\n\n"
        "### Key Words\n\n"
        "Four to eight bullet points. Write each one as "
        "**the word** followed by a dash and a plain English meaning.\n\n"
        "If there is only one topic, still use the same structure above "
        "with one ## Topic heading.\n\n"
        "Here are the notes:\n\n"
    )

    payload = {
        "model": MODEL,
        "messages": [
            {
                "role": "system",
                "content": (
                    "You are a revision assistant. You write short, simple notes "
                    "that are easy to read. You never pad your answers."
                ),
            },
            {
                "role": "user",
                "content": instructions + text[:MAX_CHARS],
            },
        ],
        "max_tokens": 4000,
    }
    headers = {"Authorization": f"Bearer {API_KEY}"}

    response = requests.post(API_URL, headers=headers, json=payload, timeout=60)
    response.raise_for_status()
    return response.json()["choices"][0]["message"]["content"]


def get_quiz_questions(text):
    instructions = (
        "You are a quiz maker. Read the notes below and create "
        "exactly 5 multiple-choice questions to test the reader.\n\n"
        "Rules:\n"
        "- Each question should test understanding, not just memory.\n"
        "- Write four options labelled A, B, C and D.\n"
        "- Only one option should be correct.\n"
        "- Keep the language simple.\n"
        "- After the answer, write a one to two sentence explanation "
        "of why the correct answer is right.\n\n"
        "You must reply using EXACTLY this format for every question, "
        "with no extra text before or after:\n\n"
        "Q1: What is the question?\n"
        "A) First option\n"
        "B) Second option\n"
        "C) Third option\n"
        "D) Fourth option\n"
        "ANSWER: B\n"
        "EXPLANATION: This is correct because...\n\n"
        "Here are the notes:\n\n"
    )

    payload = {
        "model": MODEL,
        "messages": [
            {
                "role": "system",
                "content": "You write short, clear quiz questions. Follow the format exactly.",
            },
            {
                "role": "user",
                "content": instructions + text[:MAX_CHARS],
            },
        ],
        "max_tokens": 2000,
    }
    headers = {"Authorization": f"Bearer {API_KEY}"}

    response = requests.post(API_URL, headers=headers, json=payload, timeout=60)
    response.raise_for_status()
    return response.json()["choices"][0]["message"]["content"]


def parse_quiz(raw_text):
    """Turn the AI's quiz text into a list of question dictionaries."""
    questions = []
    current = None

    for line in raw_text.strip().splitlines():
        line = line.strip()
        if not line:
            continue

        if line.upper().startswith(("Q1:", "Q2:", "Q3:", "Q4:", "Q5:")):
            if current:
                questions.append(current)
            current = {"question": line[3:].strip(), "options": [], "answer": "", "explanation": ""}

        elif current and line[:2] in ("A)", "B)", "C)", "D)"):
            current["options"].append(line)

        elif current and line.upper().startswith("ANSWER:"):
            current["answer"] = line.split(":")[1].strip().upper()

        elif current and line.upper().startswith("EXPLANATION:"):
            current["explanation"] = line.split(":", 1)[1].strip()

    if current:
        questions.append(current)

    return questions


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/revise", methods=["POST"])
def revise():
    uploaded_file = request.files.get("file_input")
    pasted_text = request.form.get("text_input", "").strip()

    try:
        if not API_KEY:
            raise ValueError("No Groq API key found. Check your .env file.")

        if pasted_text:
            text = pasted_text
        elif uploaded_file and uploaded_file.filename != "":
            text = extract_text(uploaded_file)
        else:
            text = ""

        if not text.strip():
            return render_template(
                "result.html",
                error="No text found. Please upload a file or paste some notes.",
            )

        session["notes"] = text[:MAX_CHARS]
        revision = get_revision_material(text)
        revision_html = markdown.markdown(revision, extensions=["tables"])
        return render_template("result.html", revision_html=revision_html, notes=text[:MAX_CHARS])

    except requests.exceptions.HTTPError as err:
        error = f"AI service error {err.response.status_code}: {err.response.text}"
    except Exception as err:
        error = f"Something went wrong: {err}"

    return render_template("result.html", error=error)


@app.route("/quiz", methods=["POST"])
def quiz():
    notes = request.form.get("notes", "")
    if not notes:
        return render_template(
            "result.html",
            error="No notes found. Please upload a file first.",
        )

    try:
        raw = get_quiz_questions(notes)
        questions = parse_quiz(raw)

        if not questions:
            return render_template(
                "result.html",
                error="Could not generate questions. Please try again.",
            )

        session["questions"] = questions
        return render_template("quiz.html", questions=questions)

    except requests.exceptions.HTTPError as err:
        error = f"AI service error {err.response.status_code}: {err.response.text}"
    except Exception as err:
        error = f"Something went wrong: {err}"

    return render_template("result.html", error=error)


@app.route("/submit-quiz", methods=["POST"])
def submit_quiz():
    questions = session.get("questions", [])
    if not questions:
        return render_template(
            "result.html",
            error="No quiz found. Please start again.",
        )

    score = 0
    results = []

    for i, q in enumerate(questions):
        user_answer = request.form.get(f"q{i}", "").strip().upper()
        correct = q["answer"]
        is_correct = user_answer == correct
        if is_correct:
            score += 1
        results.append({
            "question": q["question"],
            "options": q["options"],
            "user_answer": user_answer,
            "correct_answer": correct,
            "is_correct": is_correct,
            "explanation": q.get("explanation", ""),
        })

    return render_template(
        "score.html",
        score=score,
        total=len(questions),
        results=results,
    )


if __name__ == "__main__":
    app.run(debug=True)