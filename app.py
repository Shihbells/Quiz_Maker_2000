"""
app.py - Retro Quiz Maker
-------------------------
Run with:  python app.py
Then open: http://127.0.0.1:5000

Upload a .pdf, .pptx, or .docx file, pick how many questions (20-100) and
which question types to include, and get back a printable quiz + answer key
rendered in a cheerful early-2000s website style.
"""

import os
import uuid
from flask import Flask, render_template, request, redirect, url_for, flash

from quiz_generator import build_quiz

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
ALLOWED_EXT = {"pdf", "pptx", "docx"}

os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__)
app.secret_key = "retro-quiz-maker-2000"  # only used for flash messages
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB upload cap


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXT


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/generate", methods=["POST"])
def generate():
    file = request.files.get("source_file")
    if not file or file.filename == "":
        flash("Please choose a PDF, PowerPoint, or Word file first!")
        return redirect(url_for("index"))

    if not allowed_file(file.filename):
        flash("Sorry, only .pdf, .pptx, and .docx files are supported.")
        return redirect(url_for("index"))

    try:
        num_questions = int(request.form.get("num_questions", 20))
    except ValueError:
        num_questions = 20
    num_questions = max(20, min(100, num_questions))

    types = request.form.getlist("qtypes")
    if not types:
        types = ["mcq", "fill_blank", "true_false", "identification"]

    use_ai = bool(request.form.get("use_ai"))

    # Save upload with a unique name so simultaneous users don't collide
    ext = file.filename.rsplit(".", 1)[1].lower()
    saved_name = f"{uuid.uuid4().hex}.{ext}"
    saved_path = os.path.join(UPLOAD_DIR, saved_name)
    file.save(saved_path)

    try:
        questions, mode = build_quiz(saved_path, num_questions, types, use_ai=use_ai)
    except Exception as exc:
        flash(f"Oops! Could not build a quiz from that file: {exc}")
        return redirect(url_for("index"))
    finally:
        # Clean up the uploaded file - we only needed its text
        try:
            os.remove(saved_path)
        except OSError:
            pass

    if not questions:
        flash("Couldn't generate any questions from that file. Try a different document.")
        return redirect(url_for("index"))

    return render_template(
        "quiz.html",
        questions=questions,
        source_name=file.filename,
        mode=mode,
        total=len(questions),
    )


if __name__ == "__main__":
    app.run(debug=True)
