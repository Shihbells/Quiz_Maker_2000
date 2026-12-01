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


_BULLET_RE = re.compile(r"^\s*([\u2022\u25E6\u25AA\-\*\u2013\u2014]|\d+[\.\)]|[a-zA-Z][\.\)])\s+")


def _dewrap_pdf_text(text: str) -> str:
    """PDF text extractors insert a newline wherever a line visually wraps
    on the page - NOT just at the end of a sentence or paragraph. Left
    alone, that chops real sentences in half (e.g. "...became the first" /
    "Roman emperor." end up as two separate fragments). This stitches
    wrapped lines back into full paragraphs, while still keeping real
    paragraph breaks, bullet points, and already-finished sentences on
    their own lines."""
    text = text.replace("\t", " ")
    lines = text.split("\n")
    out_lines = []
    buffer = ""

    for raw_line in lines:
        stripped = re.sub(r"\s+", " ", raw_line).strip()

        if not stripped:
            if buffer:
                out_lines.append(buffer)
                buffer = ""
            out_lines.append("")
            continue

        if not buffer:
            buffer = stripped
            continue

        prev_ends_sentence = buffer[-1:] in ".!?:;"
        this_is_bullet = bool(_BULLET_RE.match(raw_line))

        if prev_ends_sentence or this_is_bullet:
            out_lines.append(buffer)
            buffer = stripped
        else:
            buffer = buffer + " " + stripped

    if buffer:
        out_lines.append(buffer)

    return "\n".join(out_lines)


def _decrypt_if_needed(reader):
    """Some PDFs are flagged encrypted but only to block editing, not
    reading - an empty password unlocks those. If a real password is
    required this just fails quietly and extraction falls through to the
    next method."""
    try:
        if reader.is_encrypted:
            reader.decrypt("")
    except Exception:
        pass


def _ocr_pdf(filepath: str, max_pages: int = 75, dpi: int = 200) -> str:
    """Last-resort extraction for scanned / photographed / image-only PDFs
    that have no selectable text layer at all: rasterize each page and run
    Tesseract OCR on it. This is the "simplify an unreadable PDF" feature -
    it runs automatically whenever normal text extraction comes up empty,
    no user action required. Needs the system packages `poppler-utils` and
    `tesseract-ocr` installed (see README) plus the `pdf2image` and
    `pytesseract` pip packages; raises if any of those aren't available so
    the caller can fall back to a clear error message."""
    from pdf2image import convert_from_path
    import pytesseract

    images = convert_from_path(filepath, dpi=dpi)
    texts = []
    for img in images[:max_pages]:
        texts.append(pytesseract.image_to_string(img))
    return "\n".join(texts)


def _extract_pdf(filepath: str) -> str:
    """Extract text from a PDF, trying progressively heavier-duty methods
    until one works:
      1. pypdf (fast, handles the vast majority of normal PDFs)
      2. pdfplumber (a different parsing engine; often succeeds on PDFs
         with unusual fonts/encodings or complex layouts that trip up pypdf)
      3. OCR via Tesseract (for scanned pages / photographed documents /
         flattened images with no selectable text layer at all)
    Each method only runs if the previous one came back too thin, so a
    normal, healthy PDF never pays the cost of OCR."""
    text = ""

    try:
        from pypdf import PdfReader
        reader = PdfReader(filepath)
        _decrypt_if_needed(reader)
        chunks = [page.extract_text() or "" for page in reader.pages]
        text = "\n".join(chunks)
    except Exception:
        text = ""

    if len(text.strip()) < 200:
        try:
            import pdfplumber
            chunks = []
            with pdfplumber.open(filepath) as pdf:
                for page in pdf.pages:
                    chunks.append(page.extract_text() or "")
            alt_text = "\n".join(chunks)
            if len(alt_text.strip()) > len(text.strip()):
                text = alt_text
        except Exception:
            pass

    ocr_error = None
    if len(text.strip()) < 200:
        try:
            ocr_text = _ocr_pdf(filepath)
            if len(ocr_text.strip()) > len(text.strip()):
                text = ocr_text
        except Exception as exc:
            ocr_error = exc

    if len(text.strip()) < 50:
        if ocr_error is not None:
            raise ValueError(
                "This PDF has no selectable text (it looks scanned or image-based), "
                "and automatic OCR could not run on this machine "
                f"({ocr_error}). Install Tesseract OCR and poppler (see the README's "
                "'Reading scanned / unreadable PDFs' section), or try converting the "
                "file to a text-based PDF or Word document first."
            )
        raise ValueError(
            "This PDF has no selectable text, even after trying OCR - it may be "
            "blank, password-protected with a real password, or too low-resolution "
            "to read. Try a different file, or re-export/re-scan it at a higher "
            "quality."
        )

    return _dewrap_pdf_text(text)


def _extract_pptx(filepath: str) -> str:
    try:
        from pptx import Presentation
        prs = Presentation(filepath)
    except Exception as exc:
        raise ValueError(
            f"Couldn't open this PowerPoint file ({exc}). It may be corrupted, "
            "password-protected, or an old .ppt file (only .pptx is supported - "
            "re-save it as .pptx and try again)."
        )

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
            # Speaker notes often contain the richest explanatory text -
            # pull those in too so image-heavy slide decks still have
            # something quiz-worthy to work with.
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes = slide.notes_slide.notes_text_frame.text
                if notes.strip():
                    chunks.append(notes)
    return "\n".join(chunks)


def _extract_docx(filepath: str) -> str:
    try:
        import docx
        doc = docx.Document(filepath)
    except Exception as exc:
        raise ValueError(
            f"Couldn't open this Word file ({exc}). It may be corrupted, "
            "password-protected, or an old .doc file (only .docx is supported - "
            "re-save it as .docx and try again)."
        )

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

# A reasonably broad set of common verb forms. Real, content-bearing
# sentences almost always contain one of these; titles, headings, author
# bylines, and reference-list entries almost never do.
_VERB_WORDS = set("""
is are was were be been being has have had do does did
includes include included occurs occur occurred produces produce produced
creates create created causes cause caused forms form formed develops
develop developed results result resulted contains contain contained
consists consist consisted located locates locate began begins begin
ended ends end found finds find known knows know called calls call
used uses use requires require required allows allow allowed leads lead
led makes make made means mean meant represents represent represented
describes describe described shows show showed indicates indicate
indicated provides provide provided involves involve involved affects
affect affected changes change changed moves move moved grows grow grew
increases increase increased decreases decrease decreased states state
stated explains explain explained helps help helped works work worked
acts act acted functions function functioned appears appear appeared
remains remain remained becomes become became gives give gave takes take
took brings bring brought plays play played serves serve served exists
exist existed stands stand stood runs run ran depends depend depended
refers refer referred relates relate related varies vary varied measures
measure measured can could will would should must may might shall
""".split())

_VERB_PATTERN = re.compile(r"\b(" + "|".join(_VERB_WORDS) + r")\b", re.IGNORECASE)

_REFERENCE_SECTION_NAMES = {
    "references", "bibliography", "works cited", "cited works",
    "literature cited", "sources", "endnotes", "footnotes",
}


def _truncate_before_reference_section(text: str) -> str:
    """Documents (papers, reports) often end with a References /
    Bibliography section full of citations. Cut everything from that
    heading onward so citations never become quiz material."""
    lines = re.split(r"[\r\n]+", text)
    for i, line in enumerate(lines):
        norm = line.strip().strip(string.punctuation + " ").lower()
        if norm in _REFERENCE_SECTION_NAMES:
            return "\n".join(lines[:i])
    return text


def _stopword_count(sentence: str) -> int:
    words = [w.strip(string.punctuation).lower() for w in sentence.split()]
    return sum(1 for w in words if w in _STOPWORDS)


_VERB_SUFFIX_PATTERN = re.compile(r".+(ed|ized|ised|izes|ises|ifies|ates|ening)$", re.IGNORECASE)


def _has_verb(sentence: str) -> bool:
    if _VERB_PATTERN.search(sentence):
        return True
    # The curated verb list above can't cover every verb in every possible
    # document. As a fallback, accept common inflected-verb endings (e.g.
    # "formulated", "established", "organized") on non-stopword words, so
    # good factual sentences aren't discarded just for using a less common
    # verb.
    for w in re.findall(r"[A-Za-z]+", sentence):
        lw = w.lower()
        if lw in _STOPWORDS or len(lw) <= 4:
            continue
        if _VERB_SUFFIX_PATTERN.match(lw):
            return True
    return False


def _looks_like_heading_or_title(sentence: str, had_terminal_punct: bool) -> bool:
    """Catches slide titles, section headings, and document titles - short,
    capitalized, punctuation-less lines that aren't real sentences."""
    words = sentence.split()
    if len(words) > 12:
        return False

    alpha_chars = [c for c in sentence if c.isalpha()]
    if alpha_chars and (sum(c.isupper() for c in alpha_chars) / len(alpha_chars)) > 0.7:
        return True  # ALL CAPS HEADING

    if not had_terminal_punct:
        non_stop = [w for w in words if w.strip(string.punctuation).lower() not in _STOPWORDS]
        if non_stop:
            cap_ratio = sum(1 for w in non_stop if w[:1].isupper()) / len(non_stop)
            if cap_ratio > 0.8:
                return True  # Title Case heading, e.g. "Chapter Three: The Roman Empire"

    if re.match(r"^\s*(figure|fig\.|table|chapter|section|appendix|exercise|unit|lesson)\s*\d*\b",
                sentence, re.IGNORECASE):
        return True

    return False


def _looks_like_reference_or_citation(sentence: str) -> bool:
    low = sentence.lower()
    if re.search(r"\bdoi\b", low) or "isbn" in low:
        return True
    if re.search(r"https?://|www\.", low):
        return True
    if re.search(r"\(\d{4}[a-z]?\)", sentence):          # e.g. "(2020)"
        return True
    if re.search(r"\bpp\.\s?\d", low) or re.search(r"\bvol\.\s?\d", low):
        return True
    if re.search(r"\bet al\.?\b", low):
        return True
    if re.match(r"^\s*\[\d+\]", sentence):               # "[12] Smith et al..."
        return True
    if re.match(r"^\s*[A-Z][a-z]+,\s*[A-Z]\.", sentence):  # "Smith, J." citation style
        return True
    return False


def _looks_like_author_or_boilerplate(sentence: str) -> bool:
    low = sentence.lower()
    if re.search(r"\b\S+@\S+\.\S+\b", sentence):          # email address
        return True
    if re.search(r"\buniversity\b|\bdepartment\b|\baffiliation\b|\bcorrespondence\b", low):
        return True
    if "©" in sentence or "all rights reserved" in low:
        return True
    if re.match(r"^\s*(by|author[s]?:?)\s+[A-Z]", sentence):
        return True
    return False


def _clean_sentences(text: str):
    """Split raw extracted text into clean, quiz-worthy sentences, filtering
    out references, headings, titles, author lines, and other structural
    clutter so only real factual statements remain."""
    text = _truncate_before_reference_section(text)

    # Split on line breaks first (catches unpunctuated slide bullets),
    # then further split each line on sentence-ending punctuation.
    raw_chunks = []
    for line in re.split(r"[\r\n]+", text):
        line = line.strip()
        if not line:
            continue
        for part in re.split(r"(?<=[.!?])\s+", line):
            part = part.strip()
            if part:
                raw_chunks.append(part)

    sentences = []
    seen = set()
    for s in raw_chunks:
        s = re.sub(r"\s+", " ", s).strip()
        words = s.split()
        if not (6 <= len(words) <= 40):
            continue

        letters = sum(c.isalpha() for c in s)
        if letters / max(len(s), 1) < 0.5:
            continue

        had_terminal_punct = s[-1:] in ".!?"

        if _looks_like_reference_or_citation(s):
            continue
        if _looks_like_author_or_boilerplate(s):
            continue
        if _looks_like_heading_or_title(s, had_terminal_punct):
            continue
        if _stopword_count(s) < 2:
            continue
        if not _has_verb(s):
            continue

        key = s.lower()
        if key in seen:
            continue
        seen.add(key)

        if not had_terminal_punct:
            s = s + "."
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

    if len(sentences) < 3:
        raise ValueError(
            "Couldn't find enough quiz-worthy sentences in this file. This can happen if "
            "the file is mostly headings, references/citations, images, or (for PDFs) a "
            "scanned document with no selectable text. Try a file with more descriptive "
            "paragraph-style content."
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
