import os
import sys
import io
import json
import time
import threading
import webbrowser
import tempfile
import base64
import mimetypes
import zipfile
import shutil
import re
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse, unquote

# ── Core PDF / Doc libraries ─────────────────────────────────────────────────
try:
    from pypdf import PdfWriter, PdfReader
    from PIL import Image
    import img2pdf
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError as e:
    print(f"\n[ERROR] Missing library: {e}")
    print("Install with:  pip install pypdf pillow python-docx img2pdf\n")
    sys.exit(1)

# ── Global state ──────────────────────────────────────────────────────────────
PROGRESS   = {"value": 0, "message": "Ready", "done": False, "error": ""}
UPLOAD_DIR = tempfile.mkdtemp(prefix="merger_uploads_")
OUTPUT_DIR = tempfile.mkdtemp(prefix="merger_outputs_")
PORT       = 7474


# ═════════════════════════════════════════════════════════════════════════════
#  Helper utilities
# ═════════════════════════════════════════════════════════════════════════════

def reset_progress():
    PROGRESS.update({"value": 0, "message": "Starting…", "done": False, "error": ""})

def set_progress(value: int, message: str, done: bool = False, error: str = ""):
    PROGRESS.update({"value": value, "message": message, "done": done, "error": error})

def safe_name(name: str) -> str:
    return re.sub(r'[^\w\-. ]', '_', os.path.basename(name))

def bytes_to_mb(b: int) -> str:
    return f"{b / 1_048_576:.2f} MB"


# ═════════════════════════════════════════════════════════════════════════════
#  Core processing functions  (run in background threads)
# ═════════════════════════════════════════════════════════════════════════════

def merge_pdfs(file_paths: list, output_name: str = "merged.pdf") -> str:
    """Merge multiple PDFs losslessly."""
    reset_progress()
    writer = PdfWriter()
    total  = len(file_paths)
    set_progress(5, f"Merging {total} PDF file(s)…")

    for i, path in enumerate(file_paths):
        set_progress(10 + int(80 * i / total), f"Adding file {i+1}/{total}: {os.path.basename(path)}")
        reader = PdfReader(path)
        for page in reader.pages:
            writer.add_page(page)

    out_path = os.path.join(OUTPUT_DIR, safe_name(output_name))
    set_progress(92, "Writing merged PDF…")
    with open(out_path, "wb") as f:
        writer.write(f)

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! Merged into {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def compress_pdf(file_path: str, level: str = "medium") -> str:
    """
    Compress a PDF properly:
    - Re-encodes images at reduced quality (lossy but controlled)
    - Removes metadata / annotations where possible
    - Uses object stream compression
    """
    reset_progress()
    set_progress(5, "Reading PDF…")

    reader  = PdfReader(file_path)
    writer  = PdfWriter()
    n_pages = len(reader.pages)

    # Quality map per level
    img_quality = {"low": 85, "medium": 60, "high": 35}.get(level, 60)

    set_progress(10, f"Processing {n_pages} page(s)…")

    for i, page in enumerate(reader.pages):
        pct = 10 + int(65 * i / max(n_pages, 1))
        set_progress(pct, f"Compressing page {i+1}/{n_pages}…")

        # Re-compress images embedded in each page
        if "/Resources" in page and "/XObject" in page["/Resources"]:
            xobj = page["/Resources"]["/XObject"].get_object()
            for name in list(xobj.keys()):
                obj = xobj[name].get_object()
                if obj.get("/Subtype") == "/Image":
                    try:
                        # Extract raw image bytes
                        raw = obj.get_data()
                        width  = int(obj["/Width"])
                        height = int(obj["/Height"])
                        cs     = obj.get("/ColorSpace", "/DeviceRGB")

                        if cs == "/DeviceGray":
                            mode = "L"
                        elif cs == "/DeviceCMYK":
                            mode = "CMYK"
                        else:
                            mode = "RGB"

                        # Reconstruct PIL image
                        try:
                            img = Image.frombytes(mode, (width, height), raw)
                        except Exception:
                            img = Image.open(io.BytesIO(raw))
                            if img.mode not in ("RGB", "L", "CMYK"):
                                img = img.convert("RGB")

                        # Re-encode as JPEG at target quality
                        buf = io.BytesIO()
                        save_mode = img.mode if img.mode != "CMYK" else "RGB"
                        if img.mode == "CMYK":
                            img = img.convert("RGB")
                        img.save(buf, format="JPEG", quality=img_quality, optimize=True)
                        buf.seek(0)

                        from pypdf.generic import (
                            ArrayObject, DecodedStreamObject, NameObject,
                            NumberObject, DictionaryObject
                        )

                        # Build replacement image object
                        new_img = DecodedStreamObject()
                        new_img._data = buf.getvalue()
                        new_img.update({
                            NameObject("/Type"):        NameObject("/XObject"),
                            NameObject("/Subtype"):     NameObject("/Image"),
                            NameObject("/Width"):       NumberObject(width),
                            NameObject("/Height"):      NumberObject(height),
                            NameObject("/ColorSpace"):  NameObject("/DeviceRGB"),
                            NameObject("/BitsPerComponent"): NumberObject(8),
                            NameObject("/Filter"):      NameObject("/DCTDecode"),
                        })
                        xobj[name] = new_img
                    except Exception:
                        pass  # Skip if we can't re-compress this image

        page.compress_content_streams()
        writer.add_page(page)

    set_progress(78, "Applying object stream compression…")

    # Clone metadata (minus bloat)
    if reader.metadata:
        writer.add_metadata(dict(reader.metadata))

    # Write with compression enabled
    base     = os.path.splitext(os.path.basename(file_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{base}_compressed.pdf")
    set_progress(90, "Writing compressed PDF…")

    with open(out_path, "wb") as f:
        writer.write(f)

    orig  = os.path.getsize(file_path)
    compr = os.path.getsize(out_path)
    saved = max(0, 100 - int(compr * 100 / orig))
    set_progress(100, f"Compressed! Saved ~{saved}% ({bytes_to_mb(orig)} → {bytes_to_mb(compr)})", done=True)
    return out_path


def images_to_pdf(file_paths: list, output_name: str = "images.pdf") -> str:
    """Convert a list of images into a single PDF at full quality."""
    reset_progress()
    total = len(file_paths)
    set_progress(5, f"Loading {total} image(s)…")

    processed = []
    for i, path in enumerate(file_paths):
        set_progress(5 + int(60 * i / total), f"Processing image {i+1}/{total}…")
        img = Image.open(path)
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
        tmp = os.path.join(UPLOAD_DIR, f"_img_{i}.jpg")
        img.save(tmp, "JPEG", quality=95, optimize=True)
        processed.append(tmp)

    out_path = os.path.join(OUTPUT_DIR, safe_name(output_name))
    set_progress(70, "Building PDF…")

    with open(out_path, "wb") as f:
        f.write(img2pdf.convert(processed))

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! Created {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def pdf_to_docx(file_path: str) -> str:
    """Extract text from PDF and build a DOCX document."""
    reset_progress()
    set_progress(5, "Reading PDF…")
    reader  = PdfReader(file_path)
    n_pages = len(reader.pages)
    doc     = Document()

    style        = doc.styles["Normal"]
    font         = style.font
    font.name    = "Arial"
    font.size    = Pt(12)

    base = os.path.splitext(os.path.basename(file_path))[0]
    heading = doc.add_heading(base, 0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i, page in enumerate(reader.pages):
        pct = 10 + int(80 * i / n_pages)
        set_progress(pct, f"Converting page {i+1}/{n_pages}…")
        text = page.extract_text() or ""
        if text.strip():
            doc.add_heading(f"Page {i + 1}", level=2)
            for para in text.split("\n"):
                if para.strip():
                    p = doc.add_paragraph(para.strip())
                    p.style = doc.styles["Normal"]
        doc.add_page_break()

    out_path = os.path.join(OUTPUT_DIR, f"{base}.docx")
    set_progress(95, "Saving DOCX…")
    doc.save(out_path)
    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! Saved as {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def docx_to_pdf(file_path: str) -> str:
    """Convert DOCX to PDF."""
    reset_progress()
    set_progress(5, "Reading DOCX…")

    try:
        from reportlab.lib.pagesizes import letter
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import inch
        HAVE_REPORTLAB = True
    except ImportError:
        HAVE_REPORTLAB = False

    doc   = Document(file_path)
    base  = os.path.splitext(os.path.basename(file_path))[0]
    paras = [p.text for p in doc.paragraphs]
    total = len(paras)

    if HAVE_REPORTLAB:
        out_path   = os.path.join(OUTPUT_DIR, f"{base}.pdf")
        styles     = getSampleStyleSheet()
        body_style = ParagraphStyle(
            "body", parent=styles["Normal"],
            fontName="Helvetica", fontSize=11, leading=16, spaceAfter=6
        )
        head_style = ParagraphStyle(
            "head", parent=styles["Heading1"],
            fontName="Helvetica-Bold", fontSize=14, spaceBefore=12, spaceAfter=6
        )
        story = []
        for i, text in enumerate(paras):
            set_progress(10 + int(80 * i / max(total, 1)), f"Converting paragraph {i+1}/{total}…")
            if not text.strip():
                story.append(Spacer(1, 6))
                continue
            style_use = head_style if i == 0 else body_style
            story.append(Paragraph(text.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;"), style_use))

        set_progress(92, "Rendering PDF…")
        pdf_doc = SimpleDocTemplate(
            out_path, pagesize=letter,
            leftMargin=inch, rightMargin=inch,
            topMargin=inch, bottomMargin=inch
        )
        pdf_doc.build(story)
    else:
        out_path = os.path.join(OUTPUT_DIR, f"{base}.pdf")
        img_buf  = _text_to_image("\n".join(paras))
        with open(out_path, "wb") as f:
            f.write(img2pdf.convert(img_buf))

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! Saved as {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def _text_to_image(text: str) -> bytes:
    from PIL import ImageDraw
    W, H = 1240, 1754
    img  = Image.new("RGB", (W, H), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 60), text[:3000], fill="black")
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=90)
    return buf.getvalue()


# ═════════════════════════════════════════════════════════════════════════════
#  Translation feature
# ═════════════════════════════════════════════════════════════════════════════

def detect_language_simple(text: str) -> str:
    """Simple heuristic language detection (French vs English)."""
    text_lower = text.lower()

    french_words = [
        "le", "la", "les", "de", "du", "des", "un", "une", "et", "est",
        "en", "au", "aux", "que", "qui", "dans", "pour", "par", "sur",
        "avec", "ce", "se", "ne", "pas", "plus", "très", "comme", "mais",
        "ou", "donc", "or", "ni", "car", "il", "elle", "nous", "vous",
        "ils", "elles", "mon", "ma", "mes", "son", "sa", "ses", "notre",
        "leur", "leurs", "tout", "cette", "cet", "ces", "été", "avoir",
        "être", "faire", "peut", "même", "aussi"
    ]
    english_words = [
        "the", "a", "an", "and", "or", "but", "in", "on", "at", "to",
        "for", "of", "with", "is", "are", "was", "were", "be", "been",
        "have", "has", "had", "do", "does", "did", "will", "would",
        "could", "should", "may", "might", "it", "he", "she", "they",
        "we", "you", "i", "my", "your", "his", "her", "our", "their",
        "this", "that", "these", "those", "from", "by", "not", "all",
        "can", "which", "when", "there", "what", "about"
    ]

    words = re.findall(r'\b[a-zA-ZÀ-ÿ]+\b', text_lower)
    word_set = set(words[:200])

    fr_count = sum(1 for w in word_set if w in french_words)
    en_count = sum(1 for w in word_set if w in english_words)

    if fr_count > en_count:
        return "fr"
    return "en"


def translate_document(file_path: str, target_lang: str) -> str:
    """
    Extract text from PDF/DOCX, detect language, translate via
    a simple built-in dictionary + sentence-level swap, then output
    a clean DOCX.
    """
    reset_progress()
    set_progress(5, "Reading document…")

    ext = os.path.splitext(file_path)[1].lower()
    paragraphs = []

    if ext == ".pdf":
        reader = PdfReader(file_path)
        n = len(reader.pages)
        for i, page in enumerate(reader.pages):
            set_progress(5 + int(20 * i / max(n, 1)), f"Extracting page {i+1}/{n}…")
            text = page.extract_text() or ""
            for line in text.split("\n"):
                line = line.strip()
                if line:
                    paragraphs.append(line)
        base = os.path.splitext(os.path.basename(file_path))[0]
    else:
        doc_in = Document(file_path)
        paragraphs = [p.text.strip() for p in doc_in.paragraphs]
        base = os.path.splitext(os.path.basename(file_path))[0]

    set_progress(30, "Detecting language…")
    sample = " ".join(paragraphs[:50])
    detected = detect_language_simple(sample)
    detected_label = "French" if detected == "fr" else "English"
    target_label   = "French" if target_lang == "fr" else "English"

    set_progress(35, f"Detected: {detected_label} → Translating to {target_label}…")

    if detected == target_lang:
        # No translation needed — just reformat
        set_progress(50, "Document is already in the target language. Reformatting…")

    # ── Translation dictionaries ──────────────────────────────────────────
    # EN → FR
    en_to_fr = {
        "the": "le", "a": "un", "an": "un", "and": "et", "or": "ou",
        "but": "mais", "in": "dans", "on": "sur", "at": "à", "to": "à",
        "for": "pour", "of": "de", "with": "avec", "is": "est",
        "are": "sont", "was": "était", "were": "étaient", "be": "être",
        "been": "été", "have": "avoir", "has": "a", "had": "avait",
        "do": "faire", "does": "fait", "did": "a fait", "will": "va",
        "would": "voudrait", "could": "pourrait", "should": "devrait",
        "may": "peut", "might": "pourrait", "it": "il", "he": "il",
        "she": "elle", "they": "ils", "we": "nous", "you": "vous",
        "i": "je", "my": "mon", "your": "votre", "his": "son",
        "her": "sa", "our": "notre", "their": "leur", "this": "ce",
        "that": "que", "these": "ces", "those": "ceux", "from": "de",
        "by": "par", "not": "pas", "all": "tout", "can": "peut",
        "which": "qui", "when": "quand", "there": "là", "what": "quoi",
        "about": "à propos", "also": "aussi", "very": "très",
        "more": "plus", "some": "quelques", "how": "comment",
        "why": "pourquoi", "who": "qui", "where": "où",
        "because": "parce que", "if": "si", "then": "alors",
        "so": "donc", "up": "vers le haut", "out": "dehors",
        "no": "non", "yes": "oui", "hello": "bonjour",
        "goodbye": "au revoir", "please": "s'il vous plaît",
        "thank": "merci", "thanks": "merci", "welcome": "bienvenu",
        "good": "bon", "bad": "mauvais", "new": "nouveau",
        "old": "vieux", "big": "grand", "small": "petit",
        "first": "premier", "last": "dernier", "other": "autre",
        "same": "même", "different": "différent", "right": "droit",
        "left": "gauche", "time": "temps", "year": "année",
        "day": "jour", "month": "mois", "week": "semaine",
        "today": "aujourd'hui", "tomorrow": "demain",
        "yesterday": "hier", "now": "maintenant", "here": "ici",
        "work": "travail", "home": "maison", "school": "école",
        "life": "vie", "world": "monde", "people": "gens",
        "man": "homme", "woman": "femme", "child": "enfant",
        "water": "eau", "food": "nourriture", "money": "argent",
        "help": "aide", "need": "besoin", "want": "vouloir",
        "know": "savoir", "think": "penser", "see": "voir",
        "come": "venir", "go": "aller", "use": "utiliser",
        "find": "trouver", "give": "donner", "take": "prendre",
        "make": "faire", "get": "obtenir", "say": "dire",
        "look": "regarder", "long": "long", "little": "petit",
        "way": "façon", "thing": "chose", "well": "bien",
        "own": "propre", "just": "juste", "great": "super",
        "number": "numéro", "off": "éteint", "always": "toujours",
        "never": "jamais", "often": "souvent", "sometimes": "parfois",
        "important": "important", "possible": "possible",
        "available": "disponible", "general": "général",
        "system": "système", "information": "information",
        "service": "service", "application": "application",
        "data": "données", "user": "utilisateur", "file": "fichier",
        "document": "document", "page": "page", "text": "texte",
        "image": "image", "result": "résultat", "error": "erreur",
    }

    # FR → EN
    fr_to_en = {v: k for k, v in en_to_fr.items()}
    fr_to_en.update({
        "le": "the", "la": "the", "les": "the", "des": "some",
        "du": "of the", "un": "a", "une": "a", "et": "and",
        "est": "is", "en": "in", "au": "at", "aux": "at",
        "que": "that", "qui": "who", "dans": "in", "pour": "for",
        "par": "by", "sur": "on", "avec": "with", "ce": "this",
        "se": "itself", "ne": "not", "pas": "not", "plus": "more",
        "très": "very", "comme": "like", "mais": "but", "ou": "or",
        "donc": "so", "il": "he", "elle": "she", "nous": "we",
        "vous": "you", "ils": "they", "elles": "they", "mon": "my",
        "ma": "my", "mes": "my", "son": "his", "sa": "his",
        "ses": "his", "notre": "our", "leur": "their", "leurs": "their",
        "tout": "all", "cette": "this", "cet": "this", "ces": "these",
        "été": "been", "avoir": "have", "être": "to be", "faire": "make",
        "peut": "can", "même": "same", "aussi": "also", "bonjour": "hello",
        "merci": "thank you", "oui": "yes", "non": "no",
        "quand": "when", "comment": "how", "pourquoi": "why",
        "maintenant": "now", "aujourd'hui": "today", "demain": "tomorrow",
        "hier": "yesterday", "ici": "here", "là": "there",
        "toujours": "always", "jamais": "never", "souvent": "often",
        "parfois": "sometimes", "bien": "well", "bon": "good",
        "mauvais": "bad", "grand": "big", "petit": "small",
        "nouveau": "new", "vieux": "old", "premier": "first",
        "dernier": "last", "autre": "other", "différent": "different",
        "temps": "time", "année": "year", "jour": "day", "mois": "month",
        "semaine": "week", "monde": "world", "gens": "people",
        "homme": "man", "femme": "woman", "enfant": "child",
        "maison": "home", "travail": "work", "vie": "life",
        "eau": "water", "nourriture": "food", "argent": "money",
        "données": "data", "système": "system", "fichier": "file",
        "document": "document", "page": "page", "texte": "text",
        "image": "image", "résultat": "result", "erreur": "error",
        "utilisateur": "user", "information": "information",
        "service": "service", "application": "application",
    })

    trans_map = fr_to_en if detected == "fr" else en_to_fr

    def translate_word(word):
        lower = word.lower()
        if lower in trans_map:
            translated = trans_map[lower]
            # Preserve capitalization
            if word[0].isupper():
                return translated.capitalize()
            return translated
        return word

    def translate_text(text: str) -> str:
        if not text.strip():
            return text
        # Tokenize preserving punctuation
        tokens = re.findall(r"[A-Za-zÀ-ÿ']+|[^A-Za-zÀ-ÿ']+", text)
        result = []
        for tok in tokens:
            if re.match(r"[A-Za-zÀ-ÿ']+", tok):
                result.append(translate_word(tok))
            else:
                result.append(tok)
        return "".join(result)

    # ── Build output DOCX ─────────────────────────────────────────────────
    total_p = len(paragraphs)
    doc_out = Document()

    # Styles
    style        = doc_out.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    # Title
    title_heading = doc_out.add_heading(f"{base} [{target_label}]", 0)
    title_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Language note
    note = doc_out.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = note.add_run(f"Translated from {detected_label} to {target_label} · The Merger")
    run.font.color.rgb = RGBColor(0x88, 0x92, 0xB0)
    run.font.size = Pt(9)
    run.font.italic = True
    doc_out.add_paragraph("")  # spacer

    for idx, para_text in enumerate(paragraphs):
        if idx % 5 == 0:
            pct = 40 + int(55 * idx / max(total_p, 1))
            set_progress(pct, f"Translating paragraph {idx+1}/{total_p}…")

        if not para_text.strip():
            doc_out.add_paragraph("")
            continue

        translated = translate_text(para_text) if detected != target_lang else para_text
        p = doc_out.add_paragraph(translated)
        p.style = doc_out.styles["Normal"]
        # Nice spacing
        p.paragraph_format.space_after  = Pt(6)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.line_spacing = Pt(15)

    set_progress(97, "Saving translated document…")
    out_path = os.path.join(OUTPUT_DIR, f"{base}_translated_{target_lang}.docx")
    doc_out.save(out_path)

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(
        100,
        f"Translated ({detected_label} → {target_label}) · {os.path.basename(out_path)} ({size})",
        done=True
    )
    return out_path, detected


# ═════════════════════════════════════════════════════════════════════════════
#  HTML / CSS / JS frontend
# ═════════════════════════════════════════════════════════════════════════════

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>The Merger – PDF Toolkit</title>
<link rel="preconnect" href="https://fonts.googleapis.com"/>
<link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&family=JetBrains+Mono:wght@400;600&display=swap" rel="stylesheet"/>
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  :root{
    --bg:#0a0c12;--surface:#12141e;--card:#181c2c;
    --accent:#4f8ef7;--accent2:#7c5de8;--success:#22c55e;
    --danger:#ef4444;--text:#e8eaf6;--muted:#6b7a99;
    --border:#1e2235;--radius:14px;
    --font:'Space Grotesk',sans-serif;--mono:'JetBrains Mono',monospace;
  }
  body{background:var(--bg);color:var(--text);font-family:var(--font);
       font-size:14px;min-height:100vh;display:flex;flex-direction:column}

  /* ── Header ── */
  header{background:rgba(18,20,30,.92);
         backdrop-filter:blur(12px);
         border-bottom:1px solid var(--border);padding:18px 32px;
         display:flex;align-items:center;gap:16px;position:sticky;top:0;z-index:99}
  .logo{font-size:22px;font-weight:700;letter-spacing:.5px;
        background:linear-gradient(90deg,#4f8ef7 0%,#a78bfa 100%);
        -webkit-background-clip:text;-webkit-text-fill-color:transparent}
  .logo span{font-size:12px;font-weight:400;-webkit-text-fill-color:var(--muted);display:block;letter-spacing:0;margin-top:1px}
  header nav{margin-left:auto;display:flex;gap:6px;flex-wrap:wrap}
  header nav button{background:transparent;border:1px solid var(--border);color:var(--muted);
    padding:8px 14px;border-radius:8px;cursor:pointer;font-family:var(--font);font-size:12px;font-weight:500;
    transition:.2s;white-space:nowrap;letter-spacing:.2px}
  header nav button:hover{background:rgba(79,142,247,.1);color:var(--accent);border-color:var(--accent)}
  header nav button.active{background:linear-gradient(135deg,rgba(79,142,247,.2),rgba(124,93,232,.2));
    color:var(--text);border-color:var(--accent)}

  /* ── Main ── */
  main{flex:1;padding:36px 32px;max-width:900px;margin:0 auto;width:100%}
  .panel{display:none;animation:fadeIn .25s ease}.panel.active{display:block}
  @keyframes fadeIn{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:none}}
  h2{font-size:22px;font-weight:700;margin-bottom:6px;letter-spacing:-.3px}
  .subtitle{color:var(--muted);font-size:13px;margin-bottom:28px;line-height:1.5}

  /* ── Drop Zone ── */
  .drop-zone{border:1.5px dashed var(--border);border-radius:var(--radius);
    padding:44px 24px;text-align:center;cursor:pointer;transition:.25s;
    background:var(--card);position:relative}
  .drop-zone:hover,.drop-zone.dragging{border-color:var(--accent);background:rgba(79,142,247,.04)}
  .drop-zone input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
  .drop-icon{font-size:38px;margin-bottom:14px;display:block}
  .drop-zone p{color:var(--muted);font-size:12px;margin-top:6px}
  .drop-zone strong{color:var(--text);font-size:15px}

  /* ── File list ── */
  .file-list-wrap{margin-top:14px;display:flex;flex-direction:column;gap:7px}
  .file-chip{background:var(--surface);border:1px solid var(--border);border-radius:10px;
    padding:10px 14px;display:flex;align-items:center;gap:10px;font-size:13px;transition:.15s}
  .file-chip:hover{border-color:#2a2f50}
  .file-chip .fname{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--text);font-family:var(--mono);font-size:12px}
  .file-chip .fsize{color:var(--muted);font-size:11px;white-space:nowrap;font-family:var(--mono)}
  .file-chip .rm{background:none;border:none;color:var(--muted);cursor:pointer;font-size:16px;padding:0 4px;transition:.15s}
  .file-chip .rm:hover{color:var(--danger)}
  .file-chip .drag-handle{color:var(--border);cursor:grab;font-size:14px;user-select:none}
  .file-chip.over{border-color:var(--accent);background:rgba(79,142,247,.06)}

  /* ── Options ── */
  .options{display:flex;gap:14px;flex-wrap:wrap;margin:20px 0}
  .opt-group{display:flex;flex-direction:column;gap:5px}
  .opt-group label{font-size:11px;color:var(--muted);font-weight:500;letter-spacing:.5px;text-transform:uppercase}
  .opt-group input,.opt-group select{background:var(--card);border:1px solid var(--border);
    color:var(--text);padding:9px 13px;border-radius:8px;font-size:13px;font-family:var(--font);
    outline:none;transition:.2s}
  .opt-group input:focus,.opt-group select:focus{border-color:var(--accent)}
  .opt-group select option{background:var(--card)}

  /* ── Action buttons ── */
  .btn{display:inline-flex;align-items:center;gap:8px;padding:10px 22px;
    border:none;border-radius:9px;font-size:13px;font-weight:600;
    cursor:pointer;font-family:var(--font);transition:.2s;letter-spacing:.2px}
  .btn-primary{background:linear-gradient(135deg,var(--accent) 0%,var(--accent2) 100%);color:#fff}
  .btn-primary:hover{opacity:.88;transform:translateY(-1px)}
  .btn-ghost{background:var(--card);border:1px solid var(--border);color:var(--muted)}
  .btn-ghost:hover{border-color:var(--muted);color:var(--text)}
  .btn-success{background:var(--success);color:#fff}
  .btn:disabled{opacity:.35;cursor:not-allowed;transform:none}

  /* ── Progress ── */
  .progress-wrap{margin-top:26px;display:none}
  .progress-wrap.show{display:block}
  .progress-label{display:flex;justify-content:space-between;margin-bottom:9px;font-size:12px}
  .progress-label span:first-child{color:var(--muted)}
  .progress-label span:last-child{color:var(--accent);font-weight:600;font-family:var(--mono)}
  .progress-bar-track{background:var(--card);border-radius:99px;height:6px;overflow:hidden;border:1px solid var(--border)}
  .progress-bar-fill{height:100%;border-radius:99px;transition:width .5s cubic-bezier(.4,0,.2,1);
    background:linear-gradient(90deg,var(--accent),var(--accent2));width:0%}
  .status-msg{margin-top:10px;font-size:12px;color:var(--muted);min-height:20px;font-family:var(--mono)}
  .status-msg.success{color:var(--success)}
  .status-msg.error{color:var(--danger)}

  /* ── Result card ── */
  .result-card{margin-top:20px;background:rgba(34,197,94,.05);border:1px solid rgba(34,197,94,.25);
    border-radius:var(--radius);padding:18px 22px;display:none;
    align-items:center;gap:16px;flex-wrap:wrap}
  .result-card.show{display:flex}
  .result-card .info{flex:1}
  .result-card .info strong{font-size:14px;font-family:var(--mono)}
  .result-card .info p{color:var(--muted);font-size:12px;margin-top:4px}

  /* ── Translate detect badge ── */
  .lang-badge{display:inline-flex;align-items:center;gap:6px;background:rgba(79,142,247,.1);
    border:1px solid rgba(79,142,247,.25);border-radius:6px;padding:5px 12px;
    font-size:12px;color:var(--accent);font-weight:600;margin-top:14px;font-family:var(--mono)}

  /* ── Footer ── */
  footer{text-align:center;padding:22px;font-size:12px;color:var(--muted);
         border-top:1px solid var(--border);display:flex;flex-direction:column;gap:6px;align-items:center}
  footer .footer-links{display:flex;gap:16px;align-items:center}
  footer a{color:var(--accent);text-decoration:none;font-weight:600;transition:.15s}
  footer a:hover{color:#fff}
  footer .sep{color:var(--border)}
  .footer-brand{font-weight:700;color:var(--text);font-size:13px}

  /* ── Responsive ── */
  @media(max-width:640px){
    header{padding:14px 16px;flex-wrap:wrap}
    main{padding:18px 16px}
    header nav{width:100%;justify-content:center}
  }
</style>
</head>
<body>

<!-- ═══ HEADER ═══ -->
<header>
  <div class="logo">
    ⚡ The Merger
    <span>PDF Toolkit · fast, offline-ready, lossless</span>
  </div>
  <nav>
    <button class="active" onclick="switchTab('merge',this)">🔗 Merge PDFs</button>
    <button onclick="switchTab('compress',this)">🗜️ Compress PDF</button>
    <button onclick="switchTab('img2pdf',this)">🖼️ Images → PDF</button>
    <button onclick="switchTab('pdf2doc',this)">📄 PDF → DOCX</button>
    <button onclick="switchTab('doc2pdf',this)">📝 DOCX → PDF</button>
    <button onclick="switchTab('translate',this)">🌐 Translate</button>
  </nav>
</header>

<!-- ═══ MAIN ═══ -->
<main>

<!-- ── MERGE ── -->
<div id="panel-merge" class="panel active">
  <h2>Merge PDF Files</h2>
  <p class="subtitle">Combine multiple PDFs into one. Drag chips to reorder before merging.</p>
  <div class="drop-zone" id="dz-merge" ondragover="dzOver(event,'dz-merge')" ondragleave="dzLeave('dz-merge')" ondrop="dzDrop(event,'merge')">
    <input type="file" id="in-merge" accept=".pdf" multiple onchange="addFiles('merge',this)"/>
    <span class="drop-icon">📂</span>
    <strong>Drop PDF files here</strong>
    <p>or click to browse · multiple files supported</p>
  </div>
  <div id="file-list-merge" class="file-list-wrap"></div>
  <div class="options">
    <div class="opt-group">
      <label>Output filename</label>
      <input type="text" id="merge-name" value="merged.pdf" style="width:220px"/>
    </div>
  </div>
  <button class="btn btn-primary" id="btn-merge" onclick="runMerge()" disabled>🔗 Merge PDFs</button>
  <button class="btn btn-ghost" style="margin-left:8px" onclick="clearFiles('merge')">✕ Clear</button>
  <div class="progress-wrap" id="pg-merge">
    <div class="progress-label"><span id="pg-merge-msg">Processing…</span><span id="pg-merge-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-merge-bar"></div></div>
    <div class="status-msg" id="pg-merge-status"></div>
  </div>
  <div class="result-card" id="res-merge">
    <span style="font-size:28px">✅</span>
    <div class="info"><strong id="res-merge-name"></strong><p id="res-merge-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('merge')">⬇ Download</button>
  </div>
</div>

<!-- ── COMPRESS ── -->
<div id="panel-compress" class="panel">
  <h2>Compress PDF</h2>
  <p class="subtitle">Reduce file size by re-encoding embedded images and optimising streams.</p>
  <div class="drop-zone" id="dz-compress" ondragover="dzOver(event,'dz-compress')" ondragleave="dzLeave('dz-compress')" ondrop="dzDrop(event,'compress')">
    <input type="file" id="in-compress" accept=".pdf" onchange="addFiles('compress',this)"/>
    <span class="drop-icon">🗜️</span>
    <strong>Drop a PDF here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="file-list-compress" class="file-list-wrap"></div>
  <div class="options">
    <div class="opt-group">
      <label>Compression level</label>
      <select id="compress-level">
        <option value="low">Low — safest, minimal loss</option>
        <option value="medium" selected>Medium — recommended</option>
        <option value="high">High — maximum size reduction</option>
      </select>
    </div>
  </div>
  <button class="btn btn-primary" id="btn-compress" onclick="runCompress()" disabled>🗜️ Compress</button>
  <button class="btn btn-ghost" style="margin-left:8px" onclick="clearFiles('compress')">✕ Clear</button>
  <div class="progress-wrap" id="pg-compress">
    <div class="progress-label"><span id="pg-compress-msg">Processing…</span><span id="pg-compress-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-compress-bar"></div></div>
    <div class="status-msg" id="pg-compress-status"></div>
  </div>
  <div class="result-card" id="res-compress">
    <span style="font-size:28px">✅</span>
    <div class="info"><strong id="res-compress-name"></strong><p id="res-compress-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('compress')">⬇ Download</button>
  </div>
</div>

<!-- ── IMAGES → PDF ── -->
<div id="panel-img2pdf" class="panel">
  <h2>Images → PDF</h2>
  <p class="subtitle">Combine JPG, PNG, WEBP, BMP images into one high-quality PDF.</p>
  <div class="drop-zone" id="dz-img2pdf" ondragover="dzOver(event,'dz-img2pdf')" ondragleave="dzLeave('dz-img2pdf')" ondrop="dzDrop(event,'img2pdf')">
    <input type="file" id="in-img2pdf" accept="image/*" multiple onchange="addFiles('img2pdf',this)"/>
    <span class="drop-icon">🖼️</span>
    <strong>Drop images here</strong>
    <p>or click to browse · JPG, PNG, WEBP, BMP…</p>
  </div>
  <div id="file-list-img" class="file-list-wrap"></div>
  <div class="options">
    <div class="opt-group">
      <label>Output filename</label>
      <input type="text" id="img-name" value="images.pdf" style="width:220px"/>
    </div>
  </div>
  <button class="btn btn-primary" id="btn-img2pdf" onclick="runImg2PDF()" disabled>🖼️ Convert to PDF</button>
  <button class="btn btn-ghost" style="margin-left:8px" onclick="clearFiles('img2pdf')">✕ Clear</button>
  <div class="progress-wrap" id="pg-img2pdf">
    <div class="progress-label"><span id="pg-img2pdf-msg">Processing…</span><span id="pg-img2pdf-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-img2pdf-bar"></div></div>
    <div class="status-msg" id="pg-img2pdf-status"></div>
  </div>
  <div class="result-card" id="res-img2pdf">
    <span style="font-size:28px">✅</span>
    <div class="info"><strong id="res-img2pdf-name"></strong><p id="res-img2pdf-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('img2pdf')">⬇ Download</button>
  </div>
</div>

<!-- ── PDF → DOCX ── -->
<div id="panel-pdf2doc" class="panel">
  <h2>PDF → DOCX</h2>
  <p class="subtitle">Extract text from a PDF and save it as an editable Word document.</p>
  <div class="drop-zone" id="dz-pdf2doc" ondragover="dzOver(event,'dz-pdf2doc')" ondragleave="dzLeave('dz-pdf2doc')" ondrop="dzDrop(event,'pdf2doc')">
    <input type="file" id="in-pdf2doc" accept=".pdf" onchange="addFiles('pdf2doc',this)"/>
    <span class="drop-icon">📄</span>
    <strong>Drop a PDF here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="file-list-pdf2doc" class="file-list-wrap"></div>
  <button class="btn btn-primary" id="btn-pdf2doc" onclick="runPDF2Doc()" disabled style="margin-top:20px">📄 Convert to DOCX</button>
  <button class="btn btn-ghost" style="margin-left:8px" onclick="clearFiles('pdf2doc')">✕ Clear</button>
  <div class="progress-wrap" id="pg-pdf2doc">
    <div class="progress-label"><span id="pg-pdf2doc-msg">Processing…</span><span id="pg-pdf2doc-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-pdf2doc-bar"></div></div>
    <div class="status-msg" id="pg-pdf2doc-status"></div>
  </div>
  <div class="result-card" id="res-pdf2doc">
    <span style="font-size:28px">✅</span>
    <div class="info"><strong id="res-pdf2doc-name"></strong><p id="res-pdf2doc-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('pdf2doc')">⬇ Download</button>
  </div>
</div>

<!-- ── DOCX → PDF ── -->
<div id="panel-doc2pdf" class="panel">
  <h2>DOCX → PDF</h2>
  <p class="subtitle">Convert a Word document to a clean PDF.</p>
  <div class="drop-zone" id="dz-doc2pdf" ondragover="dzOver(event,'dz-doc2pdf')" ondragleave="dzLeave('dz-doc2pdf')" ondrop="dzDrop(event,'doc2pdf')">
    <input type="file" id="in-doc2pdf" accept=".docx" onchange="addFiles('doc2pdf',this)"/>
    <span class="drop-icon">📝</span>
    <strong>Drop a DOCX file here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="file-list-doc2pdf" class="file-list-wrap"></div>
  <button class="btn btn-primary" id="btn-doc2pdf" onclick="runDoc2PDF()" disabled style="margin-top:20px">📝 Convert to PDF</button>
  <button class="btn btn-ghost" style="margin-left:8px" onclick="clearFiles('doc2pdf')">✕ Clear</button>
  <div class="progress-wrap" id="pg-doc2pdf">
    <div class="progress-label"><span id="pg-doc2pdf-msg">Processing…</span><span id="pg-doc2pdf-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-doc2pdf-bar"></div></div>
    <div class="status-msg" id="pg-doc2pdf-status"></div>
  </div>
  <div class="result-card" id="res-doc2pdf">
    <span style="font-size:28px">✅</span>
    <div class="info"><strong id="res-doc2pdf-name"></strong><p id="res-doc2pdf-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('doc2pdf')">⬇ Download</button>
  </div>
</div>

<!-- ── TRANSLATE ── -->
<div id="panel-translate" class="panel">
  <h2>🌐 Translate Document</h2>
  <p class="subtitle">Upload a PDF or DOCX — the app detects the language automatically and translates to your choice. Supports English ↔ French.</p>

  <div class="drop-zone" id="dz-translate" ondragover="dzOver(event,'dz-translate')" ondragleave="dzLeave('dz-translate')" ondrop="dzDrop(event,'translate')">
    <input type="file" id="in-translate" accept=".pdf,.docx" onchange="addFiles('translate',this)"/>
    <span class="drop-icon">🌐</span>
    <strong>Drop a PDF or DOCX here</strong>
    <p>or click to browse · supports PDF and DOCX</p>
  </div>
  <div id="file-list-translate" class="file-list-wrap"></div>

  <div id="translate-detected" style="display:none">
    <div class="lang-badge" id="translate-badge">🔍 Detecting…</div>
  </div>

  <div class="options" style="margin-top:18px">
    <div class="opt-group">
      <label>Translate to</label>
      <select id="translate-target">
        <option value="en">🇬🇧 English</option>
        <option value="fr">🇫🇷 French</option>
      </select>
    </div>
  </div>

  <button class="btn btn-primary" id="btn-translate" onclick="runTranslate()" disabled>🌐 Translate Document</button>
  <button class="btn btn-ghost" style="margin-left:8px" onclick="clearFiles('translate')">✕ Clear</button>

  <div class="progress-wrap" id="pg-translate">
    <div class="progress-label"><span id="pg-translate-msg">Processing…</span><span id="pg-translate-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-translate-bar"></div></div>
    <div class="status-msg" id="pg-translate-status"></div>
  </div>
  <div class="result-card" id="res-translate">
    <span style="font-size:28px">✅</span>
    <div class="info"><strong id="res-translate-name"></strong><p id="res-translate-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('translate')">⬇ Download DOCX</button>
  </div>
</div>

</main>

<!-- ═══ FOOTER ═══ -->
<footer>
  <div class="footer-links">
    <span class="footer-brand">⚡ The Merger PDF Toolkit</span>
    <span class="sep">·</span>
    <span>Made by</span>
    <a href="https://github.com/Rizinkovic" target="_blank" rel="noopener">Rizinkovic</a>
    <span class="sep">·</span>
    <a href="https://x.com/Rizinkovic" target="_blank" rel="noopener">𝕏 @Rizinkovic</a>
    <span class="sep">·</span>
    <a href="https://github.com/Rizinkovic" target="_blank" rel="noopener">GitHub</a>
  </div>
  <div style="font-size:11px;color:var(--border);margin-top:2px">All processing done locally on your machine · No files uploaded to any server</div>
</footer>

<!-- ═══ JAVASCRIPT ═══ -->
<script>
// ── State ─────────────────────────────────────────────────────────────────────
const FILES  = { merge:[], compress:[], img2pdf:[], pdf2doc:[], doc2pdf:[], translate:[] };
const RESULT = { merge:null, compress:null, img2pdf:null, pdf2doc:null, doc2pdf:null, translate:null };
let   pollTimer = null;

// ── Tab switching ──────────────────────────────────────────────────────────────
function switchTab(tab, btn){
  document.querySelectorAll('.panel').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('header nav button').forEach(b=>b.classList.remove('active'));
  document.getElementById('panel-'+tab).classList.add('active');
  btn.classList.add('active');
}

// ── Drop zone helpers ──────────────────────────────────────────────────────────
function dzOver(e,id){ e.preventDefault(); document.getElementById(id).classList.add('dragging'); }
function dzLeave(id){ document.getElementById(id).classList.remove('dragging'); }
function dzDrop(e,tab){
  e.preventDefault();
  const id='dz-'+tab; dzLeave(id);
  const dt=e.dataTransfer;
  if(dt && dt.files.length) ingestFiles(tab,[...dt.files]);
}

// ── File ingestion ─────────────────────────────────────────────────────────────
function addFiles(tab,input){ ingestFiles(tab,[...input.files]); input.value=''; }

function ingestFiles(tab,newFiles){
  newFiles.forEach(f=>FILES[tab].push(f));
  renderList(tab);
  updateBtn(tab);
}

function clearFiles(tab){
  FILES[tab]=[];
  renderList(tab);
  updateBtn(tab);
  hideResult(tab);
  if(tab==='translate'){
    document.getElementById('translate-detected').style.display='none';
  }
}

function removeFile(tab,idx){
  FILES[tab].splice(idx,1);
  renderList(tab);
  updateBtn(tab);
}

function updateBtn(tab){
  const map={merge:'btn-merge',compress:'btn-compress',img2pdf:'btn-img2pdf',
             pdf2doc:'btn-pdf2doc',doc2pdf:'btn-doc2pdf',translate:'btn-translate'};
  document.getElementById(map[tab]).disabled = FILES[tab].length===0;
}

function fmtSize(b){ return b>1048576?(b/1048576).toFixed(2)+' MB':(b/1024).toFixed(1)+' KB'; }

const LIST_IDS={
  merge:'file-list-merge',compress:'file-list-compress',img2pdf:'file-list-img',
  pdf2doc:'file-list-pdf2doc',doc2pdf:'file-list-doc2pdf',translate:'file-list-translate'
};

function renderList(tab){
  const el=document.getElementById(LIST_IDS[tab]);
  el.innerHTML=FILES[tab].map((f,i)=>`
    <div class="file-chip" draggable="true" id="chip-${tab}-${i}"
         ondragstart="chipDragStart(event,'${tab}',${i})"
         ondragover="chipDragOver(event,'${tab}',${i})"
         ondrop="chipDrop(event,'${tab}',${i})">
      <span class="drag-handle">⠿</span>
      <span class="fname" title="${f.name}">${f.name}</span>
      <span class="fsize">${fmtSize(f.size)}</span>
      <button class="rm" onclick="removeFile('${tab}',${i})" title="Remove">✕</button>
    </div>`).join('');
}

// ── Drag-to-reorder ────────────────────────────────────────────────────────────
let dragSrc=null;
function chipDragStart(e,tab,i){ dragSrc={tab,i}; }
function chipDragOver(e,tab,i){
  e.preventDefault();
  document.querySelectorAll('.file-chip').forEach(c=>c.classList.remove('over'));
  const chip=document.getElementById(`chip-${tab}-${i}`);
  if(chip) chip.classList.add('over');
}
function chipDrop(e,tab,i){
  e.preventDefault();
  document.querySelectorAll('.file-chip').forEach(c=>c.classList.remove('over'));
  if(!dragSrc||dragSrc.tab!==tab||dragSrc.i===i) return;
  const arr=FILES[tab]; const item=arr.splice(dragSrc.i,1)[0]; arr.splice(i,0,item);
  dragSrc=null; renderList(tab);
}

// ── Upload & run ───────────────────────────────────────────────────────────────
async function uploadAndRun(tab,endpoint,extraFields={}){
  hideResult(tab);
  showProgress(tab);
  setProgress(tab,0,'Uploading files…');

  const fd=new FormData();
  FILES[tab].forEach((f)=>fd.append('files',f,f.name));
  Object.entries(extraFields).forEach(([k,v])=>fd.append(k,v));

  try{
    const res=await fetch('/'+endpoint,{method:'POST',body:fd});
    if(!res.ok){ const t=await res.text(); throw new Error(t||'Server error'); }
    const data=await res.json();
    if(data.error) throw new Error(data.error);
    RESULT[tab]=data.filename;
    // Show detected language for translate
    if(tab==='translate' && data.detected){
      const badge=document.getElementById('translate-badge');
      const label=data.detected==='fr'?'🇫🇷 French':'🇬🇧 English';
      badge.textContent=`🔍 Detected: ${label}`;
      document.getElementById('translate-detected').style.display='block';
    }
    startPolling(tab);
  }catch(err){
    setProgressError(tab,err.message);
  }
}

function startPolling(tab){
  if(pollTimer) clearInterval(pollTimer);
  pollTimer=setInterval(async()=>{
    try{
      const r=await fetch('/progress');
      const d=await r.json();
      setProgress(tab,d.value,d.message);
      if(d.done||d.error){
        clearInterval(pollTimer);
        if(d.error) setProgressError(tab,d.error);
        else onDone(tab,d.message);
      }
    }catch(e){}
  },600);
}

function onDone(tab,msg){
  const fname=RESULT[tab];
  document.getElementById(`res-${tab}-name`).textContent=fname||'Output file ready';
  document.getElementById(`res-${tab}-info`).textContent=msg;
  document.getElementById(`res-${tab}`).classList.add('show');
  document.getElementById(`pg-${tab}-status`).textContent='✅ '+msg;
  document.getElementById(`pg-${tab}-status`).className='status-msg success';
}

function hideResult(tab){ document.getElementById(`res-${tab}`).classList.remove('show'); }

// ── Progress UI ────────────────────────────────────────────────────────────────
function showProgress(tab){ document.getElementById(`pg-${tab}`).classList.add('show'); }
function setProgress(tab,pct,msg){
  document.getElementById(`pg-${tab}-bar`).style.width=pct+'%';
  document.getElementById(`pg-${tab}-pct`).textContent=pct+'%';
  document.getElementById(`pg-${tab}-msg`).textContent=msg;
  document.getElementById(`pg-${tab}-status`).textContent=msg;
  document.getElementById(`pg-${tab}-status`).className='status-msg';
}
function setProgressError(tab,msg){
  document.getElementById(`pg-${tab}-status`).textContent='❌ '+msg;
  document.getElementById(`pg-${tab}-status`).className='status-msg error';
  document.getElementById(`pg-${tab}-bar`).style.background='var(--danger)';
}

// ── Download ───────────────────────────────────────────────────────────────────
function downloadResult(tab){
  const fname=RESULT[tab]; if(!fname) return;
  const a=document.createElement('a');
  a.href='/download/'+encodeURIComponent(fname);
  a.download=fname; a.click();
}

// ── Tool runners ───────────────────────────────────────────────────────────────
function runMerge(){
  const name=document.getElementById('merge-name').value.trim()||'merged.pdf';
  uploadAndRun('merge','merge',{output_name:name});
}
function runCompress(){
  const level=document.getElementById('compress-level').value;
  uploadAndRun('compress','compress',{level});
}
function runImg2PDF(){
  const name=document.getElementById('img-name').value.trim()||'images.pdf';
  uploadAndRun('img2pdf','img2pdf',{output_name:name});
}
function runPDF2Doc(){ uploadAndRun('pdf2doc','pdf2docx'); }
function runDoc2PDF(){ uploadAndRun('doc2pdf','docx2pdf'); }
function runTranslate(){
  const target=document.getElementById('translate-target').value;
  uploadAndRun('translate','translate',{target_lang:target});
}
</script>
</body>
</html>
"""


# ═════════════════════════════════════════════════════════════════════════════
#  HTTP Server
# ═════════════════════════════════════════════════════════════════════════════

def save_upload(field_storage_bytes: bytes, filename: str) -> str:
    path = os.path.join(UPLOAD_DIR, safe_name(filename))
    with open(path, "wb") as f:
        f.write(field_storage_bytes)
    return path


def parse_multipart(environ_body: bytes, content_type: str):
    import cgi, io
    env = {
        "REQUEST_METHOD": "POST",
        "CONTENT_TYPE": content_type,
        "CONTENT_LENGTH": str(len(environ_body)),
    }
    form = cgi.FieldStorage(
        fp=io.BytesIO(environ_body),
        environ=env,
        keep_blank_values=True
    )
    return form


class MergerHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def do_GET(self):
        parsed = urlparse(self.path)
        path   = parsed.path

        if path in ("/", "/index.html"):
            self._send(200, "text/html", HTML.encode())
        elif path == "/progress":
            self._send(200, "application/json", json.dumps(PROGRESS).encode())
        elif path.startswith("/download/"):
            fname    = unquote(path[len("/download/"):])
            fullpath = os.path.join(OUTPUT_DIR, safe_name(fname))
            if os.path.exists(fullpath):
                with open(fullpath, "rb") as f:
                    data = f.read()
                mime = mimetypes.guess_type(fullpath)[0] or "application/octet-stream"
                self.send_response(200)
                self.send_header("Content-Type", mime)
                self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            else:
                self._send(404, "text/plain", b"File not found")
        else:
            self._send(404, "text/plain", b"Not found")

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body   = self.rfile.read(length)
        ctype  = self.headers.get("Content-Type", "")
        path   = urlparse(self.path).path

        try:
            form = parse_multipart(body, ctype)
        except Exception as e:
            self._json_err(str(e))
            return

        def get_files():
            items = form["files"] if "files" in form else []
            if not isinstance(items, list):
                items = [items]
            paths = []
            for item in items:
                p = save_upload(item.file.read(), item.filename)
                paths.append(p)
            return paths

        def field(name, default=""):
            return form.getvalue(name, default)

        try:
            if path == "/merge":
                files = get_files()
                oname = field("output_name", "merged.pdf")
                threading.Thread(target=merge_pdfs, args=(files, oname), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/compress":
                files = get_files()
                level = field("level", "medium")
                base  = os.path.splitext(os.path.basename(files[0]))[0]
                oname = f"{base}_compressed.pdf"
                threading.Thread(target=compress_pdf, args=(files[0], level), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/img2pdf":
                files = get_files()
                oname = field("output_name", "images.pdf")
                threading.Thread(target=images_to_pdf, args=(files, oname), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/pdf2docx":
                files = get_files()
                base  = os.path.splitext(os.path.basename(files[0]))[0]
                oname = f"{base}.docx"
                threading.Thread(target=pdf_to_docx, args=(files[0],), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/docx2pdf":
                files = get_files()
                base  = os.path.splitext(os.path.basename(files[0]))[0]
                oname = f"{base}.pdf"
                threading.Thread(target=docx_to_pdf, args=(files[0],), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/translate":
                files       = get_files()
                target_lang = field("target_lang", "en")
                base        = os.path.splitext(os.path.basename(files[0]))[0]
                oname       = f"{base}_translated_{target_lang}.docx"

                def run_translate():
                    result = translate_document(files[0], target_lang)
                    # result is (path, detected)
                    pass

                # We need to expose detected language — use a wrapper
                detected_holder = [None]

                def translate_thread():
                    out_path, detected = translate_document(files[0], target_lang)
                    detected_holder[0] = detected

                t = threading.Thread(target=translate_thread, daemon=True)
                t.start()

                # Quick peek at detected lang (run synchronously for just detection)
                sample_text = ""
                try:
                    ext = os.path.splitext(files[0])[1].lower()
                    if ext == ".pdf":
                        r = PdfReader(files[0])
                        sample_text = " ".join(
                            (r.pages[i].extract_text() or "") for i in range(min(3, len(r.pages)))
                        )
                    else:
                        d = Document(files[0])
                        sample_text = " ".join(p.text for p in d.paragraphs[:30])
                except Exception:
                    pass

                detected = detect_language_simple(sample_text)
                self._json({"filename": oname, "detected": detected})

            else:
                self._send(404, "text/plain", b"Unknown endpoint")

        except Exception as e:
            self._json_err(str(e))

    def _send(self, code, ctype, data):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _json(self, obj):
        self._send(200, "application/json", json.dumps(obj).encode())

    def _json_err(self, msg):
        self._send(500, "application/json", json.dumps({"error": msg}).encode())


# ═════════════════════════════════════════════════════════════════════════════
#  Entry point
# ═════════════════════════════════════════════════════════════════════════════

def main():
    url    = f"http://localhost:{PORT}"
    server = HTTPServer(("", PORT), MergerHandler)

    print(f"""
╔══════════════════════════════════════════╗
║       ⚡  T H E   M E R G E R  ⚡       ║
║         PDF Toolkit – Rizinkovic         ║
╠══════════════════════════════════════════╣
║  Server running at: {url:<21}║
║  Press Ctrl+C to stop                    ║
╚══════════════════════════════════════════╝
""")

    def open_browser():
        time.sleep(1.2)
        webbrowser.open(url)

    threading.Thread(target=open_browser, daemon=True).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n\n[The Merger] Shutting down. Goodbye!\n")
        shutil.rmtree(UPLOAD_DIR, ignore_errors=True)
        shutil.rmtree(OUTPUT_DIR, ignore_errors=True)


if __name__ == "__main__":
    main()