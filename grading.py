"""
grading.py
----------
Takes a stored quiz (list of question dicts, each with the correct "answer")
plus the answers a user typed/selected in the browser, and scores it.
"""

import re
import string


def _normalize_text(s: str) -> str:
    """Loose normalization for fill-in-the-blank / identification answers so
    minor differences (case, punctuation, a/an/the, extra spaces) don't
    unfairly mark a correct answer wrong."""
    s = (s or "").strip().lower()
    s = s.translate(str.maketrans("", "", string.punctuation))
    s = re.sub(r"\s+", " ", s).strip()
    s = re.sub(r"^(a|an|the)\s+", "", s)
    return s


def _mcq_letter(answer_field: str) -> str:
    """'A. Newton' -> 'A'"""
    m = re.match(r"\s*([A-D])\b", answer_field or "", re.IGNORECASE)
    return m.group(1).upper() if m else ""


def grade_quiz(questions, submitted: dict):
    """
    questions : list of question dicts as produced by quiz_generator
                (each includes the correct "answer")
    submitted : dict mapping str(question_number) -> the value the user
                submitted for that question (radio value or typed text)

    Returns a list of result dicts (one per question, in original order)
    plus the overall score.
    """
    results = []
    correct_count = 0

    for q in questions:
        qnum = q["number"]
        user_raw = submitted.get(str(qnum), "").strip()
        qtype = q["type"]

        if qtype == "Multiple Choice":
            correct_letter = _mcq_letter(q["answer"])
            is_correct = bool(user_raw) and user_raw.upper() == correct_letter
            user_display = (
                f"{user_raw.upper()}. {q['options'].get(user_raw.upper(), '')}".strip(". ")
                if user_raw else "(no answer)"
            )
        elif qtype == "True or False":
            is_correct = bool(user_raw) and user_raw.upper() == q["answer"].upper()
            user_display = user_raw.upper() if user_raw else "(no answer)"
        else:  # Fill in the Blank / Identification
            is_correct = bool(user_raw) and _normalize_text(user_raw) == _normalize_text(q["answer"])
            user_display = user_raw if user_raw else "(no answer)"

        if is_correct:
            correct_count += 1

        results.append({
            "number": qnum,
            "type": qtype,
            "question": q["question"],
            "options": q.get("options"),
            "your_answer": user_display,
            "correct_answer": q["answer"],
            "is_correct": is_correct,
        })

    total = len(questions)
    score_pct = round((correct_count / total) * 100, 1) if total else 0.0

    return {
        "results": results,
        "correct_count": correct_count,
        "total": total,
        "score_pct": score_pct,
    }
