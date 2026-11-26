import os
import requests
import docx
import markdown
import pdfplumber
from dotenv import load_dotenv
from flask import Flask, render_template, request
from pptx import Presentation

load_dotenv()

app = Flask(__name__)

API_KEY = os.getenv("GROQ_API_KEY")
API_URL = "https://api.groq.com/openai/v1/chat/completions"
MODEL = "openai/gpt-oss-20b"
MAX_CHARS = 12000


def extract_text(file):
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
    payload = {
        "model": MODEL,
        "messages": [
            {
                "role": "system",
                "content": "You are a friendly revision assistant for students of any age and level.",
            },
            {
                "role": "user",
                "content": (
                    "Turn the following notes into clear revision material. "
                    "Give a short summary, then the key points as bullet points, "
                    "then a list of key terms with one-line definitions.\n\n"
                    "Notes:\n" + text[:MAX_CHARS]
                ),
            },
        ],
        "max_tokens": 3000,
    }
    headers = {"Authorization": f"Bearer {API_KEY}"}

    response = requests.post(API_URL, headers=headers, json=payload, timeout=60)
    response.raise_for_status()
    return response.json()["choices"][0]["message"]["content"]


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

        revision = get_revision_material(text)
        revision_html = markdown.markdown(revision, extensions=["tables"])
        return render_template("result.html", revision_html=revision_html)

    except requests.exceptions.HTTPError as err:
        error = f"AI service error {err.response.status_code}: {err.response.text}"
    except Exception as err:
        error = f"Something went wrong: {err}"

    return render_template("result.html", error=error)


if __name__ == "__main__":
    app.run(debug=True)