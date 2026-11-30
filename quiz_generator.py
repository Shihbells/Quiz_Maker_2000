"""
quiz_generator.py
------------------
Turns a PDF, PPTX, or DOCX file into a quiz (Multiple Choice, True/False,
Fill in the Blank, Identification) plus a matching answer key.

Two modes:
  1. Heuristic mode (default, fully offline, no API key needed).
  2. AI mode (optional) - if ANTHROPIC_API_KEY is set in the environment,
     the extracted text is sent to Claude to produce higher quality
     questions. Falls back to heuristic mode automatically on any error.

No external network access is required for heuristic mode.
"""

import os
import re
import json
import random
import string

# ----------------------------------------------------------------------
# 1. TEXT EXTRACTION
# ----------------------------------------------------------------------

def extract_text(filepath: str) -> str:
    """Pull plain text out of a .pdf, .pptx, or .docx file."""
    ext = os.path.splitext(filepath)[1].lower()

    if ext == ".pdf":
        return _extract_pdf(filepath)
    elif ext == ".pptx":
        return _extract_pptx(filepath)
    elif ext == ".docx":
        return _extract_docx(filepath)
    else:
        raise ValueError(f"Unsupported file type: {ext}. Use .pdf, .pptx, or .docx")


def _extract_pdf(filepath: str) -> str:
    from pypdf import PdfReader
    reader = PdfReader(filepath)
    chunks = []
    for page in reader.pages:
        text = page.extract_text() or ""
        chunks.append(text)
    return "\n".join(chunks)


def _extract_pptx(filepath: str) -> str:
    from pptx import Presentation
    prs = Presentation(filepath)
    chunks = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    line = "".join(run.text for run in para.runs)
                    if line.strip():
                        chunks.append(line)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            chunks.append(cell.text)
    return "\n".join(chunks)


def _extract_docx(filepath: str) -> str:
    import docx
    doc = docx.Document(filepath)
    chunks = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    chunks.append(cell.text)
    return "\n".join(chunks)


# ----------------------------------------------------------------------
# 2. HEURISTIC QUESTION GENERATION (offline, no AI needed)
# ----------------------------------------------------------------------

_STOPWORDS = set("""
a an the and or but if then else when while of to in on at by for with
about against between into through during before after above below from
up down out off over under again further here there all any both each
few more most other some such no nor not only own same so than too very
is are was were be been being have has had do does did doing will would
should could can may might must shall this that these those it its as
you your yours he him his she her hers they them their theirs we us our
i me my mine also which who whom what where why how
""".split())


def _clean_sentences(text: str):
    """Normalise whitespace and split raw extracted text into sentences."""
    text = re.sub(r"\s+", " ", text).strip()
    # Split on sentence-ending punctuation, keeping reasonable sentence length
    raw = re.split(r"(?<=[.!?])\s+", text)
    sentences = []
    for s in raw:
        s = s.strip()
        words = s.split()
        if 6 <= len(words) <= 32 and s[-1:] in ".!?":
            # Skip sentences that are mostly numbers/symbols or bullet junk
            letters = sum(c.isalpha() for c in s)
            if letters / max(len(s), 1) > 0.55:
                sentences.append(s)
    return sentences


def _candidate_keyterms(sentence: str):
    """Pick plausible 'key terms' (answers) out of a sentence."""
    words = re.findall(r"[A-Za-z][A-Za-z\-']{2,}", sentence)
    candidates = []
    for w in words:
        base = w.strip(string.punctuation)
        if len(base) < 4:
            continue
        if base.lower() in _STOPWORDS:
            continue
        candidates.append(base)
    # Prefer capitalized (proper-noun-like) or longer words first
    candidates.sort(key=lambda w: (not w[0].isupper(), -len(w)))
    return candidates


def _build_term_pool(sentences):
    """Collect a global pool of key terms across the whole document, used
    to build multiple choice distractors."""
    pool = set()
    for s in sentences:
        for t in _candidate_keyterms(s):
            pool.add(t)
    return list(pool)


def _make_blank(sentence: str, term: str) -> str:
    pattern = re.compile(re.escape(term))
    return pattern.sub("_____________", sentence, count=1)


def _distractors(term: str, pool, n=3):
    """Pick n distractor words similar in nature to the answer term."""
    others = [w for w in pool if w.lower() != term.lower()]
    random.shuffle(others)
    # Prefer distractors of similar length (+/- 3 chars) for plausibility
    similar = [w for w in others if abs(len(w) - len(term)) <= 3]
    chosen = similar[:n] if len(similar) >= n else (similar + others)[:n]
    # Pad if the document simply doesn't have enough unique terms
    filler = ["None of the above", "Not mentioned in the text", "Cannot be determined"]
    i = 0
    while len(chosen) < n:
        chosen.append(filler[i % len(filler)])
        i += 1
    return chosen


def _negate_or_swap(sentence: str, pool):
    """Create a plausible FALSE statement from a TRUE sentence by swapping
    a key term for a different one from the document's term pool."""
    terms = _candidate_keyterms(sentence)
    if not terms:
        return None
    term = random.choice(terms)
    swaps = [w for w in pool if w.lower() != term.lower() and abs(len(w) - len(term)) <= 4]
    if not swaps:
        return None
    swap = random.choice(swaps)
    pattern = re.compile(re.escape(term))
    return pattern.sub(swap, sentence, count=1)


# ----------------------------------------------------------------------
# 3. ITEM BUILDERS (one per question type)
# ----------------------------------------------------------------------

def _item_mcq(sentence, pool, qnum):
    terms = _candidate_keyterms(sentence)
    if not terms:
        return None
    answer = terms[0]
    stem = _make_blank(sentence, answer)
    choices = _distractors(answer, pool, 3) + [answer]
    random.shuffle(choices)
    letters = ["A", "B", "C", "D"]
    options = {letters[i]: choices[i] for i in range(4)}
    correct_letter = [k for k, v in options.items() if v == answer][0]
    return {
        "number": qnum,
        "type": "Multiple Choice",
        "question": stem,
        "options": options,
        "answer": f"{correct_letter}. {answer}",
    }


def _item_fill_blank(sentence, pool, qnum):
    terms = _candidate_keyterms(sentence)
    if not terms:
        return None
    answer = terms[0]
    stem = _make_blank(sentence, answer)
    return {
        "number": qnum,
        "type": "Fill in the Blank",
        "question": stem,
        "answer": answer,
    }


def _item_true_false(sentence, pool, qnum):
    make_false = random.choice([True, False])
    if make_false:
        altered = _negate_or_swap(sentence, pool)
        if not altered:
            return None
        return {
            "number": qnum,
            "type": "True or False",
            "question": altered,
            "answer": "FALSE",
        }
    return {
        "number": qnum,
        "type": "True or False",
        "question": sentence,
        "answer": "TRUE",
    }


def _item_identification(sentence, pool, qnum):
    terms = _candidate_keyterms(sentence)
    if not terms:
        return None
    answer = terms[0]
    stem = _make_blank(sentence, answer)
    stem = f"Identify the missing term: {stem}"
    return {
        "number": qnum,
        "type": "Identification",
        "question": stem,
        "answer": answer,
    }


_BUILDERS = {
    "mcq": _item_mcq,
    "fill_blank": _item_fill_blank,
    "true_false": _item_true_false,
    "identification": _item_identification,
}


# ----------------------------------------------------------------------
# 4. HEURISTIC GENERATOR ENTRY POINT
# ----------------------------------------------------------------------

def generate_quiz_heuristic(text: str, num_questions: int, types):
    """
    text          : extracted plain text of the source document
    num_questions : how many questions to produce (20-100)
    types         : list of keys from _BUILDERS the user wants included,
                    e.g. ["mcq", "true_false"]
    """
    if not types:
        types = list(_BUILDERS.keys())

    sentences = _clean_sentences(text)
    random.shuffle(sentences)
    pool = _build_term_pool(sentences)

    if len(sentences) == 0:
        raise ValueError(
            "Couldn't find enough readable sentences in this file to build a quiz. "
            "Try a document with more plain text content."
        )

    questions = []
    qnum = 1
    type_cycle = types[:]
    random.shuffle(type_cycle)
    idx = 0
    sent_idx = 0

    # Keep cycling through sentences & question types until we hit the
    # requested count or run out of usable sentences.
    attempts = 0
    max_attempts = max(num_questions * 8, 200)
    while len(questions) < num_questions and attempts < max_attempts:
        attempts += 1
        if sent_idx >= len(sentences):
            sent_idx = 0
            random.shuffle(sentences)
        sentence = sentences[sent_idx]
        sent_idx += 1

        qtype = type_cycle[idx % len(type_cycle)]
        idx += 1

        builder = _BUILDERS[qtype]
        item = builder(sentence, pool, qnum)
        if item:
            questions.append(item)
            qnum += 1

    return questions


# ----------------------------------------------------------------------
# 5. OPTIONAL AI-POWERED GENERATOR (used only if ANTHROPIC_API_KEY is set)
# ----------------------------------------------------------------------

def generate_quiz_ai(text: str, num_questions: int, types):
    """
    Higher-quality quiz generation using the Anthropic API.
    Requires the `anthropic` package and an ANTHROPIC_API_KEY env var.
    Raises on any failure so the caller can fall back to heuristic mode.
    """
    import anthropic

    client = anthropic.Anthropic()  # reads ANTHROPIC_API_KEY from env

    type_labels = {
        "mcq": "Multiple Choice",
        "fill_blank": "Fill in the Blank",
        "true_false": "True or False",
        "identification": "Identification",
    }
    wanted = [type_labels[t] for t in types] if types else list(type_labels.values())

    # Trim very long documents to keep the request reasonable
    trimmed = text[:30000]

    prompt = f"""You are a test-writing assistant. Based ONLY on the source
material below, write exactly {num_questions} quiz questions, mixing these
question types: {", ".join(wanted)}.

Return ONLY valid JSON (no markdown fences, no commentary) as a list of
objects. Each object must have:
  "number": int
  "type": one of {wanted}
  "question": string (for Multiple Choice, embed nothing extra; put choices
              in "options")
  "options": object with keys "A","B","C","D" (ONLY for Multiple Choice,
             omit this key entirely for other types)
  "answer": string (for Multiple Choice use "A. <text>" style; for True or
            False use "TRUE" or "FALSE"; otherwise the correct word/phrase)

SOURCE MATERIAL:
{trimmed}
"""

    response = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=8000,
        messages=[{"role": "user", "content": prompt}],
    )

    raw = "".join(block.text for block in response.content if getattr(block, "type", "") == "text")
    raw = raw.strip()
    raw = re.sub(r"^```json|```$", "", raw, flags=re.MULTILINE).strip()
    data = json.loads(raw)
    return data


# ----------------------------------------------------------------------
# 6. PUBLIC ENTRY POINT
# ----------------------------------------------------------------------

def build_quiz(filepath: str, num_questions: int, types, use_ai=False):
    text = extract_text(filepath)

    if use_ai and os.environ.get("ANTHROPIC_API_KEY"):
        try:
            questions = generate_quiz_ai(text, num_questions, types)
            mode = "ai"
            return questions, mode
        except Exception:
            pass  # silently fall back to heuristic mode

    questions = generate_quiz_heuristic(text, num_questions, types)
    mode = "heuristic"
    return questions, mode
