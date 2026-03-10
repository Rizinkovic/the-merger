import os, sys, io, json, time, threading, webbrowser, tempfile
import mimetypes, shutil, re, zipfile
import urllib.request, urllib.parse, urllib.error
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, unquote
from pathlib import Path

# ── Dependency check ──────────────────────────────────────────────────────────
try:
    from pypdf import PdfWriter, PdfReader
    from pypdf.generic import (
        NameObject, NumberObject, DecodedStreamObject,
        ArrayObject, DictionaryObject
    )
    from PIL import Image
    import img2pdf
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from reportlab.lib.pagesizes import A4, letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch, cm
    from reportlab.lib.enums import TA_LEFT
except ImportError as e:
    print(f"\n[ERROR] Missing library: {e}")
    print("pip install pypdf pillow python-docx img2pdf reportlab\n")
    sys.exit(1)

# ── Global state ──────────────────────────────────────────────────────────────
UPLOAD_DIR = tempfile.mkdtemp(prefix="merger_up_")
OUTPUT_DIR = tempfile.mkdtemp(prefix="merger_out_")
STATE_FILE = os.path.join(tempfile.gettempdir(), "merger_state.json")
PORT       = 7474
_lock      = threading.Lock()


def _write_state(state: dict):
    with _lock:
        with open(STATE_FILE, "w") as f:
            json.dump(state, f)


def _read_state() -> dict:
    try:
        with open(STATE_FILE) as f:
            return json.load(f)
    except Exception:
        return {"value": 0, "message": "Ready", "done": False, "error": ""}


def reset_progress():
    _write_state({"value": 0, "message": "Starting…", "done": False, "error": ""})


def set_progress(value: int, message: str, done: bool = False, error: str = ""):
    _write_state({"value": value, "message": message, "done": done, "error": error})


def safe_name(name: str) -> str:
    return re.sub(r'[^\w\-. ]', '_', os.path.basename(name))


def bytes_to_mb(b: int) -> str:
    return f"{b / 1_048_576:.2f} MB"


# ═════════════════════════════════════════════════════════════════════════════
#  IMAGE RECOMPRESSION HELPER
# ═════════════════════════════════════════════════════════════════════════════

def _compress_image_bytes(raw_bytes: bytes, quality: int, max_dim: int = 2400):
    """Re-encode image bytes as optimized JPEG. Returns None if it fails or offers no benefit."""
    try:
        buf_in = io.BytesIO(raw_bytes)
        img = Image.open(buf_in)
        img.load()

        w, h = img.size
        if max(w, h) > max_dim:
            ratio = max_dim / max(w, h)
            img = img.resize((int(w * ratio), int(h * ratio)), Image.LANCZOS)

        # Flatten to RGB for JPEG
        if img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", img.size, (255, 255, 255))
            alpha = None
            if img.mode == "P":
                img = img.convert("RGBA")
            if img.mode in ("RGBA", "LA"):
                alpha = img.split()[-1]
            bg.paste(img.convert("RGB"), mask=alpha)
            img = bg
        elif img.mode == "CMYK":
            img = img.convert("RGB")
        elif img.mode not in ("RGB", "L"):
            img = img.convert("RGB")

        buf_out = io.BytesIO()
        img.save(buf_out, "JPEG", quality=quality, optimize=True, progressive=True)
        return buf_out.getvalue()
    except Exception:
        return None


# ═════════════════════════════════════════════════════════════════════════════
#  COMPRESS
# ═════════════════════════════════════════════════════════════════════════════

def compress_pdf(file_path: str, level: str = "medium") -> str:
    reset_progress()
    quality_map = {"low": 82, "medium": 55, "high": 28}
    max_dim_map = {"low": 2400, "medium": 1800, "high": 1200}
    quality  = quality_map.get(level, 55)
    max_dim  = max_dim_map.get(level, 1800)

    set_progress(3, "Opening PDF…")
    try:
        reader = PdfReader(file_path)
    except Exception as e:
        set_progress(0, "", done=True, error=f"Cannot read PDF: {e}")
        return ""

    n_pages = len(reader.pages)
    writer  = PdfWriter()
    set_progress(6, f"Processing {n_pages} page(s)…")

    for page_idx, page in enumerate(reader.pages):
        base_pct = 6 + int(85 * page_idx / max(n_pages, 1))
        set_progress(base_pct, f"Compressing page {page_idx + 1}/{n_pages}…")

        # Re-encode images in this page
        try:
            res = page.get("/Resources")
            if res:
                res_obj = res.get_object() if hasattr(res, "get_object") else res
                xobj_ref = res_obj.get("/XObject")
                if xobj_ref:
                    xobj = xobj_ref.get_object() if hasattr(xobj_ref, "get_object") else xobj_ref
                    for key in list(xobj.keys()):
                        try:
                            img_ref = xobj[key]
                            img_obj = img_ref.get_object() if hasattr(img_ref, "get_object") else img_ref
                            if img_obj.get("/Subtype") != "/Image":
                                continue
                            w = int(img_obj.get("/Width", 0))
                            h = int(img_obj.get("/Height", 0))
                            if w * h < 4000:
                                continue
                            raw = img_obj.get_data()
                            if len(raw) < 2048:
                                continue
                            new_bytes = _compress_image_bytes(raw, quality, max_dim)
                            if not new_bytes or len(new_bytes) >= len(raw):
                                continue
                            # Get real dimensions after re-encode
                            try:
                                tmp_img = Image.open(io.BytesIO(new_bytes))
                                new_w, new_h = tmp_img.size
                            except Exception:
                                new_w, new_h = w, h

                            new_obj = DecodedStreamObject()
                            new_obj._data = new_bytes
                            new_obj.update({
                                NameObject("/Type"):             NameObject("/XObject"),
                                NameObject("/Subtype"):          NameObject("/Image"),
                                NameObject("/Width"):            NumberObject(new_w),
                                NameObject("/Height"):           NumberObject(new_h),
                                NameObject("/ColorSpace"):       NameObject("/DeviceRGB"),
                                NameObject("/BitsPerComponent"): NumberObject(8),
                                NameObject("/Filter"):           NameObject("/DCTDecode"),
                            })
                            xobj[key] = new_obj
                        except Exception:
                            continue
        except Exception:
            pass

        try:
            page.compress_content_streams()
        except Exception:
            pass

        writer.add_page(page)

    try:
        if reader.metadata:
            writer.add_metadata(dict(reader.metadata))
    except Exception:
        pass

    base     = os.path.splitext(os.path.basename(file_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{base}_compressed.pdf")
    set_progress(93, "Writing compressed PDF…")
    try:
        with open(out_path, "wb") as f:
            writer.write(f)
    except Exception as e:
        set_progress(0, "", done=True, error=f"Write failed: {e}")
        return ""

    orig  = os.path.getsize(file_path)
    compr = os.path.getsize(out_path)
    saved = max(0, 100 - int(compr * 100 / orig))
    set_progress(100, f"Done! Saved ~{saved}% ({bytes_to_mb(orig)} → {bytes_to_mb(compr)})", done=True)
    return out_path


def compress_zip_based(file_path: str, level: str, out_ext: str) -> str:
    """Compress DOCX or EPUB (both are ZIP archives)."""
    reset_progress()
    quality_map = {"low": 82, "medium": 55, "high": 28}
    quality    = quality_map.get(level, 55)
    img_exts   = {'.jpg', '.jpeg', '.png', '.bmp', '.tiff', '.gif', '.webp'}

    set_progress(5, f"Opening {out_ext.upper()} …")
    base     = os.path.splitext(os.path.basename(file_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{base}_compressed{out_ext}")

    try:
        with zipfile.ZipFile(file_path, "r") as zin:
            names      = zin.namelist()
            img_names  = [n for n in names if Path(n).suffix.lower() in img_exts]
            total      = len(names)

            with zipfile.ZipFile(out_path, "w") as zout:
                for i, name in enumerate(names):
                    pct = 8 + int(83 * i / max(total, 1))
                    if name in img_names:
                        set_progress(pct, f"Compressing image ({img_names.index(name)+1}/{len(img_names)})…")
                    elif i % 20 == 0:
                        set_progress(pct, f"Packing {i+1}/{total} files…")

                    data    = zin.read(name)
                    suffix  = Path(name).suffix.lower()
                    is_img  = suffix in img_exts

                    if is_img:
                        new_data = _compress_image_bytes(data, quality)
                        if new_data and len(new_data) < len(data):
                            new_name = re.sub(r'\.[^.]+$', '.jpg', name, flags=re.I)
                            zout.writestr(new_name, new_data, compress_type=zipfile.ZIP_STORED)
                            continue

                    if name == "mimetype":
                        zout.writestr(name, data, compress_type=zipfile.ZIP_STORED)
                    elif is_img:
                        zout.writestr(name, data, compress_type=zipfile.ZIP_STORED)
                    else:
                        zout.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)

    except Exception as e:
        set_progress(0, "", done=True, error=f"Compression failed: {e}")
        return ""

    orig  = os.path.getsize(file_path)
    compr = os.path.getsize(out_path)
    saved = max(0, 100 - int(compr * 100 / orig))
    set_progress(100, f"Done! Saved ~{saved}% ({bytes_to_mb(orig)} → {bytes_to_mb(compr)})", done=True)
    return out_path


def compress_file(file_path: str, level: str = "medium") -> str:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        return compress_pdf(file_path, level)
    elif ext in (".docx", ".epub"):
        return compress_zip_based(file_path, level, ext)
    else:
        set_progress(0, "", done=True, error=f"Unsupported format: {ext}")
        return ""


# ═════════════════════════════════════════════════════════════════════════════
#  TRANSLATION — MyMemory free API
# ═════════════════════════════════════════════════════════════════════════════

_TR_CACHE: dict = {}


def _mymemory_translate(text: str, src: str, tgt: str, retries: int = 4) -> str:
    """Translate text via MyMemory free API with retry/backoff. Chunks large text."""
    text = text.strip()
    if not text:
        return text
    key = f"{src}|{tgt}|{text}"
    if key in _TR_CACHE:
        return _TR_CACHE[key]

    def chunks(t, max_len=480):
        if len(t) <= max_len:
            return [t]
        parts = []
        while t:
            if len(t) <= max_len:
                parts.append(t); break
            cut = max_len
            for sep in ('. ', '! ', '? ', '; ', ', ', ' '):
                idx = t.rfind(sep, 0, max_len)
                if idx > max_len // 2:
                    cut = idx + len(sep); break
            parts.append(t[:cut].strip()); t = t[cut:].strip()
        return parts

    parts = []
    for chunk in chunks(text):
        result = chunk
        for attempt in range(retries):
            try:
                params = urllib.parse.urlencode({
                    "q": chunk, "langpair": f"{src}|{tgt}",
                    "de": "merger@local.app"
                })
                req = urllib.request.Request(
                    f"https://api.mymemory.translated.net/get?{params}",
                    headers={"User-Agent": "TheMerger/3.0"}
                )
                with urllib.request.urlopen(req, timeout=15) as resp:
                    data = json.loads(resp.read().decode())
                status = data.get("responseStatus", 0)
                if status == 200:
                    result = data["responseData"]["translatedText"]
                    break
                elif status == 429:
                    time.sleep(3 * (attempt + 1))
                else:
                    time.sleep(1)
            except urllib.error.URLError:
                time.sleep(2 ** attempt)
            except Exception:
                time.sleep(1)
        parts.append(result)

    final = " ".join(parts)
    _TR_CACHE[key] = final
    return final


def _detect_language(text: str) -> str:
    """Detect language using heuristic (no API call needed for detection)."""
    if not text.strip():
        return "en"
    words = set(re.findall(r"\b[a-zA-ZÀ-ÿ']+\b", text.lower())[:200])
    fr_words = {
        "le","la","les","de","du","des","un","une","et","est","en","au","aux",
        "que","qui","dans","pour","par","sur","avec","ce","se","ne","pas","plus",
        "très","comme","mais","ou","donc","il","elle","nous","vous","ils","elles",
        "être","avoir","faire","tout","cette","même","aussi","bien","non","car","si",
        "son","ses","leur","leurs","mon","ma","mes","votre","notre","ils","ont",
        "sont","était","avait","peut","doit","fait","dit","aussi","toujours","jamais"
    }
    en_words = {
        "the","a","an","and","or","but","in","on","at","to","for","of","with",
        "is","are","was","were","be","have","has","do","will","it","he","she",
        "they","we","you","i","my","your","his","her","this","that","from","by",
        "not","all","can","which","when","there","what","about","been","had",
        "their","would","could","should","may","might","also","just","more","than",
        "them","then","these","so","its","if","up","out","no","as","how","each"
    }
    fr_score = sum(1 for w in words if w in fr_words)
    en_score = sum(1 for w in words if w in en_words)
    return "fr" if fr_score > en_score else "en"


def translate_pdf(file_path: str, src: str, tgt: str) -> str:
    set_progress(5, "Reading PDF…")
    try:
        reader = PdfReader(file_path)
    except Exception as e:
        set_progress(0, "", done=True, error=f"Cannot read PDF: {e}"); return ""

    n_pages = len(reader.pages)
    paragraphs = []  # (page_idx, text)

    for i, page in enumerate(reader.pages):
        set_progress(5 + int(18 * i / max(n_pages, 1)), f"Extracting page {i+1}/{n_pages}…")
        raw = page.extract_text() or ""
        for line in raw.split("\n"):
            line = line.strip()
            if line:
                paragraphs.append((i, line))

    total_p = max(len(paragraphs), 1)
    translated = []

    for idx, (pg, text) in enumerate(paragraphs):
        pct = 23 + int(62 * idx / total_p)
        if idx % 4 == 0:
            set_progress(pct, f"Translating {idx+1}/{total_p}…")
        tr = _mymemory_translate(text, src, tgt)
        translated.append((pg, tr))

    set_progress(87, "Building PDF…")
    base     = os.path.splitext(os.path.basename(file_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{base}_translated_{tgt}.pdf")

    try:
        styles = getSampleStyleSheet()
        body_style = ParagraphStyle(
            "body", parent=styles["Normal"],
            fontName="Helvetica", fontSize=12, leading=15,
            spaceAfter=4, spaceBefore=2, alignment=TA_LEFT
        )
        story = []
        current_page = -1
        for pg, text in translated:
            if pg != current_page and current_page != -1:
                story.append(PageBreak())
            current_page = pg
            safe = (text.replace("&","&amp;")
                        .replace("<","&lt;")
                        .replace(">","&gt;"))
            story.append(Paragraph(safe, body_style))

        doc = SimpleDocTemplate(out_path, pagesize=A4,
                                 leftMargin=2*cm, rightMargin=2*cm,
                                 topMargin=2*cm, bottomMargin=2*cm)
        doc.build(story)
    except Exception as e:
        set_progress(0, "", done=True, error=f"PDF build failed: {e}"); return ""

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def translate_docx(file_path: str, src: str, tgt: str) -> str:
    set_progress(5, "Reading DOCX…")
    try:
        doc_in = Document(file_path)
    except Exception as e:
        set_progress(0, "", done=True, error=f"Cannot read DOCX: {e}"); return ""

    # Collect all paragraphs including table cells
    all_paras = list(doc_in.paragraphs)
    for tbl in doc_in.tables:
        for row in tbl.rows:
            for cell in row.cells:
                all_paras.extend(cell.paragraphs)

    translatable = [p for p in all_paras if p.text.strip()]
    total = max(len(translatable), 1)
    done  = [0]

    def tr_para(para):
        full = para.text.strip()
        if not full:
            return
        done[0] += 1
        if done[0] % 5 == 0:
            pct = 10 + int(83 * done[0] / total)
            set_progress(pct, f"Translating paragraph {done[0]}/{total}…")
        translated = _mymemory_translate(full, src, tgt)
        # Preserve formatting: put translated text into first run, clear others
        if para.runs:
            para.runs[0].text = translated
            for run in para.runs[1:]:
                run.text = ""
        else:
            para.text = translated

    for para in doc_in.paragraphs:
        tr_para(para)
    for tbl in doc_in.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    tr_para(para)

    set_progress(95, "Saving translated DOCX…")
    base     = os.path.splitext(os.path.basename(file_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{base}_translated_{tgt}.docx")
    try:
        doc_in.save(out_path)
    except Exception as e:
        set_progress(0, "", done=True, error=f"Save failed: {e}"); return ""

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def translate_epub(file_path: str, src: str, tgt: str) -> str:
    set_progress(5, "Opening EPUB…")
    base     = os.path.splitext(os.path.basename(file_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{base}_translated_{tgt}.epub")
    html_exts = {'.html', '.htm', '.xhtml'}

    def tr_html(content: bytes) -> bytes:
        text = content.decode("utf-8", errors="replace")
        block_tags = r'p|h[1-6]|li|td|th|dt|dd|blockquote|figcaption|caption|title'
        def replacer(m):
            inner = m.group(2).strip()
            if not inner or re.match(r'^\s*<', inner):
                return m.group(0)
            tr = _mymemory_translate(inner, src, tgt)
            return m.group(1) + tr + m.group(3)
        text = re.sub(
            rf'(<(?:{block_tags})[^>]*>)(.*?)(</(?:{block_tags})>)',
            replacer, text, flags=re.IGNORECASE | re.DOTALL
        )
        return text.encode("utf-8")

    try:
        with zipfile.ZipFile(file_path, "r") as zin:
            names     = zin.namelist()
            html_files= [n for n in names if Path(n).suffix.lower() in html_exts]
            total_h   = max(len(html_files), 1)

            with zipfile.ZipFile(out_path, "w") as zout:
                for i, name in enumerate(names):
                    data = zin.read(name)
                    if name in html_files:
                        pct = 10 + int(80 * html_files.index(name) / total_h)
                        set_progress(pct, f"Translating section {html_files.index(name)+1}/{total_h}…")
                        data = tr_html(data)
                        zout.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)
                    elif name == "mimetype":
                        zout.writestr(name, data, compress_type=zipfile.ZIP_STORED)
                    else:
                        zout.writestr(name, data)
    except Exception as e:
        set_progress(0, "", done=True, error=f"EPUB translation failed: {e}"); return ""

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def translate_document(file_path: str, tgt_lang: str) -> tuple:
    reset_progress()
    set_progress(2, "Detecting language…")

    ext = os.path.splitext(file_path)[1].lower()
    sample = ""
    try:
        if ext == ".pdf":
            r = PdfReader(file_path)
            for pg in r.pages[:3]: sample += (pg.extract_text() or "") + " "
        elif ext == ".docx":
            d = Document(file_path)
            sample = " ".join(p.text for p in d.paragraphs[:40])
        elif ext == ".epub":
            with zipfile.ZipFile(file_path) as z:
                hf = [n for n in z.namelist() if Path(n).suffix.lower() in {'.html','.htm','.xhtml'}]
                for f in hf[:2]:
                    raw = z.read(f).decode("utf-8", errors="replace")
                    sample += re.sub(r'<[^>]+>', ' ', raw)[:500] + " "
    except Exception:
        pass

    src_lang = _detect_language(sample[:600])

    if ext == ".pdf":
        out = translate_pdf(file_path, src_lang, tgt_lang)
    elif ext == ".docx":
        out = translate_docx(file_path, src_lang, tgt_lang)
    elif ext == ".epub":
        out = translate_epub(file_path, src_lang, tgt_lang)
    else:
        set_progress(0, "", done=True, error=f"Translation not supported for {ext}")
        return "", src_lang, tgt_lang

    return out, src_lang, tgt_lang


# ═════════════════════════════════════════════════════════════════════════════
#  MERGE / IMAGES→PDF / PDF↔DOCX
# ═════════════════════════════════════════════════════════════════════════════

def merge_pdfs(file_paths: list, output_name: str = "merged.pdf") -> str:
    reset_progress()
    writer = PdfWriter()
    total  = len(file_paths)
    set_progress(5, f"Merging {total} PDF file(s)…")
    for i, path in enumerate(file_paths):
        set_progress(10 + int(80 * i / total), f"Adding {i+1}/{total}: {os.path.basename(path)}")
        try:
            reader = PdfReader(path)
            for page in reader.pages:
                writer.add_page(page)
        except Exception as e:
            set_progress(0, "", done=True, error=f"Failed to read {os.path.basename(path)}: {e}"); return ""
    out_path = os.path.join(OUTPUT_DIR, safe_name(output_name))
    set_progress(93, "Writing merged PDF…")
    with open(out_path, "wb") as f:
        writer.write(f)
    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def images_to_pdf(file_paths: list, output_name: str = "images.pdf") -> str:
    reset_progress()
    total = len(file_paths)
    set_progress(5, f"Loading {total} image(s)…")
    processed = []
    for i, path in enumerate(file_paths):
        set_progress(5 + int(70 * i / total), f"Processing image {i+1}/{total}…")
        try:
            img = Image.open(path)
            if img.mode not in ("RGB", "L"):
                img = img.convert("RGB")
            tmp = os.path.join(UPLOAD_DIR, f"_img_{i}.jpg")
            img.save(tmp, "JPEG", quality=95, optimize=True)
            processed.append(tmp)
        except Exception as e:
            set_progress(0, "", done=True, error=f"Image {i+1} failed: {e}"); return ""
    out_path = os.path.join(OUTPUT_DIR, safe_name(output_name))
    set_progress(80, "Building PDF…")
    with open(out_path, "wb") as f:
        f.write(img2pdf.convert(processed))
    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def pdf_to_docx(file_path: str) -> str:
    reset_progress()
    set_progress(5, "Reading PDF…")
    try:
        reader = PdfReader(file_path)
    except Exception as e:
        set_progress(0, "", done=True, error=str(e)); return ""
    n_pages = len(reader.pages)
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    base = os.path.splitext(os.path.basename(file_path))[0]
    doc.add_heading(base, 0).alignment = WD_ALIGN_PARAGRAPH.CENTER
    for i, page in enumerate(reader.pages):
        set_progress(10 + int(82 * i / n_pages), f"Converting page {i+1}/{n_pages}…")
        text = page.extract_text() or ""
        if text.strip():
            doc.add_heading(f"Page {i+1}", level=2)
            for line in text.split("\n"):
                if line.strip():
                    p = doc.add_paragraph(line.strip())
                    p.paragraph_format.space_after = Pt(4)
    out_path = os.path.join(OUTPUT_DIR, f"{base}.docx")
    set_progress(96, "Saving DOCX…")
    doc.save(out_path)
    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def docx_to_pdf_func(file_path: str) -> str:
    reset_progress()
    set_progress(5, "Reading DOCX…")
    try:
        doc_in = Document(file_path)
    except Exception as e:
        set_progress(0, "", done=True, error=str(e)); return ""
    paras    = [p.text for p in doc_in.paragraphs]
    total    = len(paras)
    base     = os.path.splitext(os.path.basename(file_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{base}.pdf")
    styles   = getSampleStyleSheet()
    body_sty = ParagraphStyle("body", parent=styles["Normal"],
                               fontName="Helvetica", fontSize=11, leading=16, spaceAfter=6)
    head_sty = ParagraphStyle("head", parent=styles["Heading1"],
                               fontName="Helvetica-Bold", fontSize=14, spaceBefore=12, spaceAfter=6)
    story = []
    for i, text in enumerate(paras):
        set_progress(10 + int(80 * i / max(total, 1)), f"Converting paragraph {i+1}/{total}…")
        if not text.strip():
            story.append(Spacer(1, 6)); continue
        sty = head_sty if i == 0 else body_sty
        safe = text.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
        story.append(Paragraph(safe, sty))
    set_progress(93, "Rendering PDF…")
    SimpleDocTemplate(out_path, pagesize=letter,
                      leftMargin=inch, rightMargin=inch,
                      topMargin=inch, bottomMargin=inch).build(story)
    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! {os.path.basename(out_path)} ({size})", done=True)
    return out_path


# ═════════════════════════════════════════════════════════════════════════════
#  HTML FRONTEND
# ═════════════════════════════════════════════════════════════════════════════

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>The Merger – PDF Toolkit</title>
<link rel="preconnect" href="https://fonts.googleapis.com"/>
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=IBM+Plex+Mono:wght@400;600&display=swap" rel="stylesheet"/>
<style>
*{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#080a10;--surface:#0e1018;--card:#13161f;--card2:#181c28;
  --accent:#3d7eff;--accent2:#8b5cf6;--glow:rgba(61,126,255,.15);
  --success:#10b981;--danger:#f43f5e;--warn:#f59e0b;
  --text:#dde3f0;--muted:#5a647a;--dim:#252b3a;
  --border:#1c2030;--radius:12px;
  --font:'Syne',sans-serif;--mono:'IBM Plex Mono',monospace;
}
html{scroll-behavior:smooth}
body{background:var(--bg);color:var(--text);font-family:var(--font);
     font-size:14px;min-height:100vh;display:flex;flex-direction:column;
     -webkit-font-smoothing:antialiased}
body::before{content:'';position:fixed;inset:0;z-index:0;pointer-events:none;
  background-image:linear-gradient(rgba(61,126,255,.025) 1px,transparent 1px),
                   linear-gradient(90deg,rgba(61,126,255,.025) 1px,transparent 1px);
  background-size:44px 44px}

/* Header */
header{position:sticky;top:0;z-index:100;
       background:rgba(8,10,16,.9);backdrop-filter:blur(16px);
       border-bottom:1px solid var(--border);padding:13px 26px;
       display:flex;align-items:center;gap:16px}
.logo{display:flex;align-items:center;gap:10px;text-decoration:none}
.logo-icon{font-size:22px;filter:drop-shadow(0 0 8px rgba(61,126,255,.6))}
.logo-text{font-size:17px;font-weight:800;letter-spacing:-.5px;
  background:linear-gradient(90deg,#3d7eff,#8b5cf6);
  -webkit-background-clip:text;-webkit-text-fill-color:transparent}
.logo-sub{font-size:10px;color:var(--muted);font-family:var(--mono);
  -webkit-text-fill-color:var(--muted)}
header nav{margin-left:auto;display:flex;gap:5px;flex-wrap:wrap}
.nav-btn{background:transparent;border:1px solid var(--border);color:var(--muted);
  padding:7px 12px;border-radius:7px;cursor:pointer;font-family:var(--font);
  font-size:11px;font-weight:700;transition:.2s;white-space:nowrap}
.nav-btn:hover{color:var(--accent);border-color:rgba(61,126,255,.4);background:rgba(61,126,255,.06)}
.nav-btn.active{color:var(--text);border-color:rgba(61,126,255,.45);
  background:linear-gradient(135deg,rgba(61,126,255,.1),rgba(139,92,246,.07))}

/* Main */
main{flex:1;padding:30px 26px;max-width:860px;margin:0 auto;width:100%;position:relative;z-index:1}
.panel{display:none}.panel.active{display:block;animation:fadeUp .28s ease}
@keyframes fadeUp{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
h2{font-size:22px;font-weight:800;margin-bottom:5px;letter-spacing:-.5px}
.subtitle{color:var(--muted);font-size:12px;margin-bottom:24px;line-height:1.6;font-family:var(--mono)}

/* Drop zone */
.drop-zone{border:1.5px dashed var(--dim);border-radius:var(--radius);
  padding:38px 20px;text-align:center;cursor:pointer;transition:.3s;
  background:var(--card);position:relative;overflow:hidden}
.drop-zone::after{content:'';position:absolute;inset:0;border-radius:var(--radius);
  background:radial-gradient(ellipse at 50% 50%,rgba(61,126,255,.07),transparent 70%);
  opacity:0;transition:.3s;pointer-events:none}
.drop-zone:hover::after,.drop-zone.dragging::after{opacity:1}
.drop-zone:hover,.drop-zone.dragging{border-color:rgba(61,126,255,.5);
  box-shadow:0 0 0 3px var(--glow)}
.drop-zone input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;
  width:100%;height:100%;z-index:2}
.drop-icon{font-size:34px;margin-bottom:11px;display:block;
  filter:drop-shadow(0 0 10px rgba(61,126,255,.4))}
.drop-zone strong{font-size:14px;font-weight:700;display:block;margin-bottom:5px}
.drop-zone p{color:var(--muted);font-size:11px;font-family:var(--mono)}

/* File chips */
.file-list-wrap{margin-top:11px;display:flex;flex-direction:column;gap:5px}
.file-chip{background:var(--surface);border:1px solid var(--border);
  border-radius:8px;padding:8px 12px;display:flex;align-items:center;
  gap:8px;font-size:12px;transition:.15s}
.file-chip:hover{border-color:var(--dim)}
.file-chip.over{border-color:var(--accent);background:rgba(61,126,255,.06)}
.drag-handle{color:var(--dim);cursor:grab;font-size:12px;user-select:none;flex-shrink:0}
.chip-name{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;
  color:var(--text);font-family:var(--mono);font-size:11px}
.chip-size{color:var(--muted);white-space:nowrap;font-family:var(--mono);font-size:11px}
.chip-rm{background:none;border:none;color:var(--dim);cursor:pointer;
  font-size:14px;padding:0 2px;transition:.15s;line-height:1}
.chip-rm:hover{color:var(--danger)}

/* Options */
.options{display:flex;gap:11px;flex-wrap:wrap;margin:16px 0}
.opt-group{display:flex;flex-direction:column;gap:4px}
.opt-label{font-size:10px;color:var(--muted);font-weight:700;
  letter-spacing:.8px;text-transform:uppercase;font-family:var(--mono)}
.opt-input,.opt-select{background:var(--card2);border:1px solid var(--border);
  color:var(--text);padding:8px 11px;border-radius:7px;font-size:12px;
  font-family:var(--mono);outline:none;transition:.2s}
.opt-input:focus,.opt-select:focus{border-color:rgba(61,126,255,.5);box-shadow:0 0 0 3px var(--glow)}
.opt-select option{background:var(--card2);color:var(--text)}

/* Buttons */
.btn{display:inline-flex;align-items:center;gap:6px;padding:9px 19px;
  border:none;border-radius:8px;font-size:12px;font-weight:700;
  cursor:pointer;font-family:var(--font);transition:.2s;letter-spacing:.3px}
.btn-primary{background:linear-gradient(135deg,var(--accent),var(--accent2));
  color:#fff;box-shadow:0 3px 14px rgba(61,126,255,.22)}
.btn-primary:hover:not(:disabled){transform:translateY(-1px);box-shadow:0 5px 18px rgba(61,126,255,.32)}
.btn-ghost{background:var(--card);border:1px solid var(--border);color:var(--muted)}
.btn-ghost:hover{border-color:var(--dim);color:var(--text)}
.btn-success{background:var(--success);color:#fff;box-shadow:0 3px 12px rgba(16,185,129,.22)}
.btn-success:hover{transform:translateY(-1px)}
.btn:disabled{opacity:.3;cursor:not-allowed;transform:none!important}

/* Progress */
.progress-wrap{margin-top:22px;display:none;
  background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:15px 17px}
.progress-wrap.show{display:block;animation:fadeUp .2s ease}
.progress-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:9px}
.progress-msg{font-size:11px;color:var(--muted);font-family:var(--mono);
  max-width:82%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.progress-pct{font-size:12px;color:var(--accent);font-weight:700;font-family:var(--mono);flex-shrink:0}
.progress-track{background:var(--bg);border-radius:99px;height:4px;overflow:hidden}
.progress-fill{height:100%;border-radius:99px;
  background:linear-gradient(90deg,var(--accent),var(--accent2));
  transition:width .65s cubic-bezier(.4,0,.2,1);width:0%}
.progress-fill.err{background:var(--danger);transition:none}
.status-msg{margin-top:9px;font-size:11px;color:var(--muted);font-family:var(--mono);
  min-height:15px;line-height:1.4}
.status-msg.ok{color:var(--success)}
.status-msg.err{color:var(--danger)}

/* Detect badge */
.detect-badge{display:inline-flex;align-items:center;gap:6px;
  background:rgba(61,126,255,.08);border:1px solid rgba(61,126,255,.2);
  border-radius:6px;padding:5px 11px;font-size:11px;
  color:var(--accent);font-family:var(--mono);font-weight:600;margin-top:11px}

/* Result card */
.result-card{margin-top:14px;background:rgba(16,185,129,.05);
  border:1px solid rgba(16,185,129,.2);border-radius:var(--radius);
  padding:14px 18px;display:none;align-items:center;gap:13px;flex-wrap:wrap}
.result-card.show{display:flex;animation:fadeUp .22s ease}
.res-icon{font-size:24px;flex-shrink:0}
.res-info{flex:1;min-width:0}
.res-name{font-size:12px;font-weight:700;font-family:var(--mono);
  overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.res-detail{color:var(--muted);font-size:11px;margin-top:3px;font-family:var(--mono)}

/* Warn box */
.warn-box{background:rgba(245,158,11,.05);border:1px solid rgba(245,158,11,.18);
  border-radius:8px;padding:10px 13px;margin-bottom:16px;font-size:11px;
  color:var(--warn);font-family:var(--mono);line-height:1.6}

/* Network indicator */
#net-status{position:fixed;bottom:12px;right:12px;z-index:200;
  background:var(--card);border:1px solid var(--border);border-radius:7px;
  padding:5px 11px;font-size:10px;font-family:var(--mono);color:var(--muted);
  display:flex;align-items:center;gap:5px;opacity:0;transition:opacity .3s;
  box-shadow:0 4px 16px rgba(0,0,0,.3)}
#net-status.show{opacity:1}
.net-dot{width:5px;height:5px;border-radius:50%;background:var(--success)}
.net-dot.slow{background:var(--warn)}
.net-dot.bad{background:var(--danger)}

/* Footer */
footer{position:relative;z-index:1;border-top:1px solid var(--border);
  padding:18px 26px;display:flex;flex-direction:column;align-items:center;gap:7px}
.footer-top{display:flex;align-items:center;gap:12px;flex-wrap:wrap;justify-content:center}
.footer-brand{font-size:14px;font-weight:800;letter-spacing:-.3px}
.footer-sep{color:var(--dim)}
footer a{color:var(--accent);text-decoration:none;font-weight:600;
  font-size:11px;transition:.15s;display:flex;align-items:center;gap:4px}
footer a:hover{color:#fff}
.footer-note{font-size:10px;color:var(--muted);font-family:var(--mono);text-align:center}

@media(max-width:640px){
  header{padding:11px 13px;flex-wrap:wrap}
  header nav{width:100%;justify-content:center}
  main{padding:16px 13px}
  .options{flex-direction:column}
}
</style>
</head>
<body>

<header>
  <a class="logo" href="#">
    <span class="logo-icon">⚡</span>
    <div>
      <div class="logo-text">The Merger</div>
      <div class="logo-sub">PDF Toolkit · Rizinkovic</div>
    </div>
  </a>
  <nav>
    <button class="nav-btn active" onclick="tab('merge',this)">🔗 Merge</button>
    <button class="nav-btn" onclick="tab('compress',this)">🗜️ Compress</button>
    <button class="nav-btn" onclick="tab('img2pdf',this)">🖼️ Img→PDF</button>
    <button class="nav-btn" onclick="tab('pdf2doc',this)">📄 PDF→DOCX</button>
    <button class="nav-btn" onclick="tab('doc2pdf',this)">📝 DOCX→PDF</button>
    <button class="nav-btn" onclick="tab('translate',this)">🌐 Translate</button>
  </nav>
</header>

<main>

<!-- MERGE -->
<div id="panel-merge" class="panel active">
  <h2>Merge PDF Files</h2>
  <p class="subtitle">// combine PDFs · drag chips to reorder · lossless</p>
  <div class="drop-zone" id="dz-merge" ondragover="dzOver(event,'dz-merge')"
       ondragleave="dzLeave('dz-merge')" ondrop="dzDrop(event,'merge')">
    <input type="file" id="in-merge" accept=".pdf" multiple onchange="addFiles('merge',this)"/>
    <span class="drop-icon">📂</span>
    <strong>Drop PDF files here</strong>
    <p>or click to browse · multiple files OK</p>
  </div>
  <div id="fl-merge" class="file-list-wrap"></div>
  <div class="options">
    <div class="opt-group">
      <span class="opt-label">Output filename</span>
      <input class="opt-input" id="merge-name" value="merged.pdf" style="width:200px"/>
    </div>
  </div>
  <button class="btn btn-primary" id="btn-merge" onclick="runMerge()" disabled>🔗 Merge PDFs</button>
  <button class="btn btn-ghost" style="margin-left:7px" onclick="clearFiles('merge')">✕ Clear</button>
  <div class="progress-wrap" id="pg-merge">
    <div class="progress-header"><span class="progress-msg" id="pg-merge-msg">Processing…</span><span class="progress-pct" id="pg-merge-pct">0%</span></div>
    <div class="progress-track"><div class="progress-fill" id="pg-merge-bar"></div></div>
    <div class="status-msg" id="pg-merge-status"></div>
  </div>
  <div class="result-card" id="res-merge">
    <span class="res-icon">✅</span>
    <div class="res-info"><div class="res-name" id="res-merge-name"></div><div class="res-detail" id="res-merge-info"></div></div>
    <button class="btn btn-success" onclick="dl('merge')">⬇ Download</button>
  </div>
</div>

<!-- COMPRESS -->
<div id="panel-compress" class="panel">
  <h2>Compress File</h2>
  <p class="subtitle">// PDF, DOCX, EPUB · re-encodes embedded images · never stalls</p>
  <div class="drop-zone" id="dz-compress" ondragover="dzOver(event,'dz-compress')"
       ondragleave="dzLeave('dz-compress')" ondrop="dzDrop(event,'compress')">
    <input type="file" id="in-compress" accept=".pdf,.docx,.epub" onchange="addFiles('compress',this)"/>
    <span class="drop-icon">🗜️</span>
    <strong>Drop a PDF, DOCX or EPUB here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="fl-compress" class="file-list-wrap"></div>
  <div class="options">
    <div class="opt-group">
      <span class="opt-label">Compression level</span>
      <select class="opt-select" id="compress-level">
        <option value="low">Low — safest, minimal quality loss</option>
        <option value="medium" selected>Medium — recommended balance</option>
        <option value="high">High — maximum size reduction</option>
      </select>
    </div>
  </div>
  <button class="btn btn-primary" id="btn-compress" onclick="runCompress()" disabled>🗜️ Compress</button>
  <button class="btn btn-ghost" style="margin-left:7px" onclick="clearFiles('compress')">✕ Clear</button>
  <div class="progress-wrap" id="pg-compress">
    <div class="progress-header"><span class="progress-msg" id="pg-compress-msg">Processing…</span><span class="progress-pct" id="pg-compress-pct">0%</span></div>
    <div class="progress-track"><div class="progress-fill" id="pg-compress-bar"></div></div>
    <div class="status-msg" id="pg-compress-status"></div>
  </div>
  <div class="result-card" id="res-compress">
    <span class="res-icon">✅</span>
    <div class="res-info"><div class="res-name" id="res-compress-name"></div><div class="res-detail" id="res-compress-info"></div></div>
    <button class="btn btn-success" onclick="dl('compress')">⬇ Download</button>
  </div>
</div>

<!-- IMAGES→PDF -->
<div id="panel-img2pdf" class="panel">
  <h2>Images → PDF</h2>
  <p class="subtitle">// JPG, PNG, WEBP, BMP → high-quality PDF</p>
  <div class="drop-zone" id="dz-img2pdf" ondragover="dzOver(event,'dz-img2pdf')"
       ondragleave="dzLeave('dz-img2pdf')" ondrop="dzDrop(event,'img2pdf')">
    <input type="file" id="in-img2pdf" accept="image/*" multiple onchange="addFiles('img2pdf',this)"/>
    <span class="drop-icon">🖼️</span>
    <strong>Drop images here</strong>
    <p>or click to browse · JPG, PNG, WEBP, BMP…</p>
  </div>
  <div id="fl-img2pdf" class="file-list-wrap"></div>
  <div class="options">
    <div class="opt-group">
      <span class="opt-label">Output filename</span>
      <input class="opt-input" id="img-name" value="images.pdf" style="width:200px"/>
    </div>
  </div>
  <button class="btn btn-primary" id="btn-img2pdf" onclick="runImg2PDF()" disabled>🖼️ Convert to PDF</button>
  <button class="btn btn-ghost" style="margin-left:7px" onclick="clearFiles('img2pdf')">✕ Clear</button>
  <div class="progress-wrap" id="pg-img2pdf">
    <div class="progress-header"><span class="progress-msg" id="pg-img2pdf-msg">Processing…</span><span class="progress-pct" id="pg-img2pdf-pct">0%</span></div>
    <div class="progress-track"><div class="progress-fill" id="pg-img2pdf-bar"></div></div>
    <div class="status-msg" id="pg-img2pdf-status"></div>
  </div>
  <div class="result-card" id="res-img2pdf">
    <span class="res-icon">✅</span>
    <div class="res-info"><div class="res-name" id="res-img2pdf-name"></div><div class="res-detail" id="res-img2pdf-info"></div></div>
    <button class="btn btn-success" onclick="dl('img2pdf')">⬇ Download</button>
  </div>
</div>

<!-- PDF→DOCX -->
<div id="panel-pdf2doc" class="panel">
  <h2>PDF → DOCX</h2>
  <p class="subtitle">// extract text · save as editable Word document</p>
  <div class="drop-zone" id="dz-pdf2doc" ondragover="dzOver(event,'dz-pdf2doc')"
       ondragleave="dzLeave('dz-pdf2doc')" ondrop="dzDrop(event,'pdf2doc')">
    <input type="file" id="in-pdf2doc" accept=".pdf" onchange="addFiles('pdf2doc',this)"/>
    <span class="drop-icon">📄</span>
    <strong>Drop a PDF here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="fl-pdf2doc" class="file-list-wrap"></div>
  <button class="btn btn-primary" id="btn-pdf2doc" onclick="runPDF2Doc()" disabled style="margin-top:16px">📄 Convert to DOCX</button>
  <button class="btn btn-ghost" style="margin-left:7px" onclick="clearFiles('pdf2doc')">✕ Clear</button>
  <div class="progress-wrap" id="pg-pdf2doc">
    <div class="progress-header"><span class="progress-msg" id="pg-pdf2doc-msg">Processing…</span><span class="progress-pct" id="pg-pdf2doc-pct">0%</span></div>
    <div class="progress-track"><div class="progress-fill" id="pg-pdf2doc-bar"></div></div>
    <div class="status-msg" id="pg-pdf2doc-status"></div>
  </div>
  <div class="result-card" id="res-pdf2doc">
    <span class="res-icon">✅</span>
    <div class="res-info"><div class="res-name" id="res-pdf2doc-name"></div><div class="res-detail" id="res-pdf2doc-info"></div></div>
    <button class="btn btn-success" onclick="dl('pdf2doc')">⬇ Download</button>
  </div>
</div>

<!-- DOCX→PDF -->
<div id="panel-doc2pdf" class="panel">
  <h2>DOCX → PDF</h2>
  <p class="subtitle">// Word document to clean PDF</p>
  <div class="drop-zone" id="dz-doc2pdf" ondragover="dzOver(event,'dz-doc2pdf')"
       ondragleave="dzLeave('dz-doc2pdf')" ondrop="dzDrop(event,'doc2pdf')">
    <input type="file" id="in-doc2pdf" accept=".docx" onchange="addFiles('doc2pdf',this)"/>
    <span class="drop-icon">📝</span>
    <strong>Drop a DOCX here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="fl-doc2pdf" class="file-list-wrap"></div>
  <button class="btn btn-primary" id="btn-doc2pdf" onclick="runDoc2PDF()" disabled style="margin-top:16px">📝 Convert to PDF</button>
  <button class="btn btn-ghost" style="margin-left:7px" onclick="clearFiles('doc2pdf')">✕ Clear</button>
  <div class="progress-wrap" id="pg-doc2pdf">
    <div class="progress-header"><span class="progress-msg" id="pg-doc2pdf-msg">Processing…</span><span class="progress-pct" id="pg-doc2pdf-pct">0%</span></div>
    <div class="progress-track"><div class="progress-fill" id="pg-doc2pdf-bar"></div></div>
    <div class="status-msg" id="pg-doc2pdf-status"></div>
  </div>
  <div class="result-card" id="res-doc2pdf">
    <span class="res-icon">✅</span>
    <div class="res-info"><div class="res-name" id="res-doc2pdf-name"></div><div class="res-detail" id="res-doc2pdf-info"></div></div>
    <button class="btn btn-success" onclick="dl('doc2pdf')">⬇ Download</button>
  </div>
</div>

<!-- TRANSLATE -->
<div id="panel-translate" class="panel">
  <h2>🌐 Translate Document</h2>
  <p class="subtitle">// auto-detects language · MyMemory API · returns same format · EN ↔ FR</p>
  <div class="warn-box">
    ⚠ Requires internet · Uses MyMemory free API (no key needed) ·
    PDF &amp; EPUB output preserves structure · DOCX output preserves all formatting ·
    Large documents may take several minutes
  </div>
  <div class="drop-zone" id="dz-translate" ondragover="dzOver(event,'dz-translate')"
       ondragleave="dzLeave('dz-translate')" ondrop="dzDrop(event,'translate')">
    <input type="file" id="in-translate" accept=".pdf,.docx,.epub" onchange="addFiles('translate',this)"/>
    <span class="drop-icon">🌐</span>
    <strong>Drop a PDF, DOCX or EPUB here</strong>
    <p>or click to browse · auto-detects source language</p>
  </div>
  <div id="fl-translate" class="file-list-wrap"></div>
  <div id="tr-badge-wrap" style="display:none">
    <span class="detect-badge" id="tr-badge">🔍 Detecting…</span>
  </div>
  <div class="options">
    <div class="opt-group">
      <span class="opt-label">Translate to</span>
      <select class="opt-select" id="tr-target">
        <option value="en">🇬🇧 English</option>
        <option value="fr">🇫🇷 French</option>
      </select>
    </div>
  </div>
  <button class="btn btn-primary" id="btn-translate" onclick="runTranslate()" disabled>🌐 Translate</button>
  <button class="btn btn-ghost" style="margin-left:7px" onclick="clearFiles('translate')">✕ Clear</button>
  <div class="progress-wrap" id="pg-translate">
    <div class="progress-header"><span class="progress-msg" id="pg-translate-msg">Processing…</span><span class="progress-pct" id="pg-translate-pct">0%</span></div>
    <div class="progress-track"><div class="progress-fill" id="pg-translate-bar"></div></div>
    <div class="status-msg" id="pg-translate-status"></div>
  </div>
  <div class="result-card" id="res-translate">
    <span class="res-icon">✅</span>
    <div class="res-info"><div class="res-name" id="res-translate-name"></div><div class="res-detail" id="res-translate-info"></div></div>
    <button class="btn btn-success" onclick="dl('translate')">⬇ Download</button>
  </div>
</div>

</main>

<footer>
  <div class="footer-top">
    <span class="footer-brand">⚡ The Merger</span>
    <span class="footer-sep">·</span>
    <span style="font-size:12px;color:var(--muted)">Made by</span>
    <a href="https://github.com/Rizinkovic" target="_blank" rel="noopener">
      <svg width="13" height="13" viewBox="0 0 24 24" fill="currentColor"><path d="M12 2C6.477 2 2 6.484 2 12.017c0 4.425 2.865 8.18 6.839 9.504.5.092.682-.217.682-.483 0-.237-.008-.868-.013-1.703-2.782.605-3.369-1.343-3.369-1.343-.454-1.158-1.11-1.466-1.11-1.466-.908-.62.069-.608.069-.608 1.003.07 1.531 1.032 1.531 1.032.892 1.53 2.341 1.088 2.91.832.092-.647.35-1.088.636-1.338-2.22-.253-4.555-1.113-4.555-4.951 0-1.093.39-1.988 1.029-2.688-.103-.253-.446-1.272.098-2.65 0 0 .84-.27 2.75 1.026A9.564 9.564 0 0112 6.844c.85.004 1.705.115 2.504.337 1.909-1.296 2.747-1.027 2.747-1.027.546 1.379.202 2.398.1 2.651.64.7 1.028 1.595 1.028 2.688 0 3.848-2.339 4.695-4.566 4.943.359.309.678.92.678 1.855 0 1.338-.012 2.419-.012 2.747 0 .268.18.58.688.482A10.019 10.019 0 0022 12.017C22 6.484 17.522 2 12 2z"/></svg>
      GitHub
    </a>
    <span class="footer-sep">·</span>
    <a href="https://x.com/Rizinkovic" target="_blank" rel="noopener">
      <svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor"><path d="M18.244 2.25h3.308l-7.227 8.26 8.502 11.24H16.17l-4.714-6.231-5.401 6.231H2.748l7.73-8.835L2.25 2.25H8.08l4.253 5.622L18.244 2.25zm-1.161 17.52h1.833L7.084 4.126H5.117L17.083 19.77z"/></svg>
      @Rizinkovic
    </span>
  </div>
  <div class="footer-note">Processing runs locally · Translation uses MyMemory API (internet required)</div>
</footer>

<div id="net-status">
  <span class="net-dot" id="net-dot"></span>
  <span id="net-label">online</span>
</div>

<script>
const FILES  = {merge:[],compress:[],img2pdf:[],pdf2doc:[],doc2pdf:[],translate:[]};
const RESULT = {merge:null,compress:null,img2pdf:null,pdf2doc:null,doc2pdf:null,translate:null};
const LIST_IDS = {merge:'fl-merge',compress:'fl-compress',img2pdf:'fl-img2pdf',
                  pdf2doc:'fl-pdf2doc',doc2pdf:'fl-doc2pdf',translate:'fl-translate'};
const BTN_IDS  = {merge:'btn-merge',compress:'btn-compress',img2pdf:'btn-img2pdf',
                  pdf2doc:'btn-pdf2doc',doc2pdf:'btn-doc2pdf',translate:'btn-translate'};
let pollTimer=null, dragSrc=null, _netBad=false, _pollFails=0;

// Network monitor
let _netHideTimer=null;
function showNetEl(){
  clearTimeout(_netHideTimer);
  document.getElementById('net-status').classList.add('show');
  _netHideTimer=setTimeout(()=>document.getElementById('net-status').classList.remove('show'),4000);
}
function checkNet(){
  const t=Date.now();
  fetch('/progress?_nc='+t,{cache:'no-store'})
    .then(()=>{
      const rtt=Date.now()-t;
      const dot=document.getElementById('net-dot');
      const lbl=document.getElementById('net-label');
      if(rtt>2500){dot.className='net-dot slow';lbl.textContent='slow '+rtt+'ms';_netBad=true;}
      else{dot.className='net-dot';lbl.textContent='online';_netBad=false;}
      showNetEl();
    })
    .catch(()=>{
      document.getElementById('net-dot').className='net-dot bad';
      document.getElementById('net-label').textContent='offline';
      _netBad=true;showNetEl();
    });
}
setInterval(checkNet,15000);

// Tabs
function tab(n,btn){
  document.querySelectorAll('.panel').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.nav-btn').forEach(b=>b.classList.remove('active'));
  document.getElementById('panel-'+n).classList.add('active');
  btn.classList.add('active');
}

// Drop zones
function dzOver(e,id){e.preventDefault();document.getElementById(id).classList.add('dragging')}
function dzLeave(id){document.getElementById(id).classList.remove('dragging')}
function dzDrop(e,t){
  e.preventDefault();dzLeave('dz-'+t);
  if(e.dataTransfer?.files?.length) ingestFiles(t,[...e.dataTransfer.files]);
}

// Files
function addFiles(t,inp){ingestFiles(t,[...inp.files]);inp.value=''}
function ingestFiles(t,fs){fs.forEach(f=>FILES[t].push(f));renderList(t);updBtn(t)}
function clearFiles(t){
  FILES[t]=[];renderList(t);updBtn(t);hideRes(t);
  if(t==='translate'){document.getElementById('tr-badge-wrap').style.display='none'}
}
function removeFile(t,i){FILES[t].splice(i,1);renderList(t);updBtn(t)}
function updBtn(t){document.getElementById(BTN_IDS[t]).disabled=FILES[t].length===0}
function fmtSz(b){return b>1048576?(b/1048576).toFixed(2)+' MB':(b/1024).toFixed(1)+' KB'}

function renderList(t){
  document.getElementById(LIST_IDS[t]).innerHTML=FILES[t].map((f,i)=>`
    <div class="file-chip" id="chip-${t}-${i}" draggable="true"
         ondragstart="cStart(event,'${t}',${i})"
         ondragover="cOver(event,'${t}',${i})"
         ondrop="cDrop(event,'${t}',${i})">
      <span class="drag-handle">⠿</span>
      <span class="chip-name" title="${f.name}">${f.name}</span>
      <span class="chip-size">${fmtSz(f.size)}</span>
      <button class="chip-rm" onclick="removeFile('${t}',${i})">✕</button>
    </div>`).join('');
}

function cStart(e,t,i){dragSrc={t,i}}
function cOver(e,t,i){
  e.preventDefault();
  document.querySelectorAll('.file-chip').forEach(c=>c.classList.remove('over'));
  document.getElementById(`chip-${t}-${i}`)?.classList.add('over');
}
function cDrop(e,t,i){
  e.preventDefault();
  document.querySelectorAll('.file-chip').forEach(c=>c.classList.remove('over'));
  if(!dragSrc||dragSrc.t!==t||dragSrc.i===i) return;
  const a=FILES[t],item=a.splice(dragSrc.i,1)[0];a.splice(i,0,item);
  dragSrc=null;renderList(t);
}

// Upload with exponential backoff retry (3G tolerant)
async function upload(endpoint, files, extra={}, maxTries=3){
  const fd=new FormData();
  files.forEach(f=>fd.append('files',f,f.name));
  Object.entries(extra).forEach(([k,v])=>fd.append(k,v));
  let err='';
  for(let try_=0;try_<maxTries;try_++){
    try{
      const ctrl=new AbortController();
      // Generous timeout: 5min for large files on 3G (~50KB/s)
      const tid=setTimeout(()=>ctrl.abort(), 300000);
      const r=await fetch('/'+endpoint,{method:'POST',body:fd,signal:ctrl.signal});
      clearTimeout(tid);
      if(!r.ok){const t=await r.text();throw new Error(t||'HTTP '+r.status)}
      return await r.json();
    }catch(e){
      err=e.message||String(e);
      if(try_<maxTries-1) await new Promise(r=>setTimeout(r,1500*(try_+1)));
    }
  }
  throw new Error(err);
}

async function run(t, endpoint, extra={}){
  hideRes(t); showPg(t); setPg(t,1,'Uploading…');
  try{
    const data=await upload(endpoint,FILES[t],extra);
    if(data.error) throw new Error(data.error);
    RESULT[t]=data.filename;
    if(t==='translate'&&data.detected){
      document.getElementById('tr-badge').textContent=
        '🔍 Detected: '+(data.detected==='fr'?'🇫🇷 French':'🇬🇧 English');
      document.getElementById('tr-badge-wrap').style.display='block';
    }
    startPoll(t);
  }catch(e){setPgErr(t,e.message)}
}

// Adaptive polling — slows on bad network to avoid hammering
function startPoll(t){
  if(pollTimer) clearInterval(pollTimer);
  _pollFails=0;
  const iv=_netBad?2000:750;
  pollTimer=setInterval(async()=>{
    try{
      const ctrl=new AbortController();
      const tid=setTimeout(()=>ctrl.abort(),10000);
      const r=await fetch('/progress?_t='+Date.now(),{cache:'no-store',signal:ctrl.signal});
      clearTimeout(tid);
      const d=await r.json();
      _pollFails=0;
      setPg(t,d.value,d.message);
      if(d.done||d.error){
        clearInterval(pollTimer);
        d.error?setPgErr(t,d.error):onDone(t,d.message);
      }
    }catch(e){
      if(++_pollFails>=5){clearInterval(pollTimer);setTimeout(()=>startPoll(t),3000)}
    }
  },iv);
}

function onDone(t,msg){
  document.getElementById(`res-${t}-name`).textContent=RESULT[t]||'Output ready';
  document.getElementById(`res-${t}-info`).textContent=msg;
  document.getElementById(`res-${t}`).classList.add('show');
  document.getElementById(`pg-${t}-status`).textContent='✅ '+msg;
  document.getElementById(`pg-${t}-status`).className='status-msg ok';
}
function hideRes(t){document.getElementById(`res-${t}`).classList.remove('show')}
function showPg(t){document.getElementById(`pg-${t}`).classList.add('show')}
function setPg(t,pct,msg){
  document.getElementById(`pg-${t}-bar`).style.width=pct+'%';
  document.getElementById(`pg-${t}-pct`).textContent=pct+'%';
  document.getElementById(`pg-${t}-msg`).textContent=msg;
  document.getElementById(`pg-${t}-status`).textContent=msg;
  document.getElementById(`pg-${t}-status`).className='status-msg';
}
function setPgErr(t,msg){
  document.getElementById(`pg-${t}-status`).textContent='❌ '+msg;
  document.getElementById(`pg-${t}-status`).className='status-msg err';
  document.getElementById(`pg-${t}-bar`).classList.add('err');
  document.getElementById(`pg-${t}-pct`).textContent='!';
}
function dl(t){
  const f=RESULT[t];if(!f)return;
  const a=document.createElement('a');
  a.href='/download/'+encodeURIComponent(f);
  a.download=f;document.body.appendChild(a);a.click();a.remove();
}

// Runners
function runMerge(){run('merge','merge',{output_name:document.getElementById('merge-name').value.trim()||'merged.pdf'})}
function runCompress(){run('compress','compress',{level:document.getElementById('compress-level').value})}
function runImg2PDF(){run('img2pdf','img2pdf',{output_name:document.getElementById('img-name').value.trim()||'images.pdf'})}
function runPDF2Doc(){run('pdf2doc','pdf2docx')}
function runDoc2PDF(){run('doc2pdf','docx2pdf')}
function runTranslate(){run('translate','translate',{target_lang:document.getElementById('tr-target').value})}
</script>
</body>
</html>
"""


# ═════════════════════════════════════════════════════════════════════════════
#  HTTP SERVER
# ═════════════════════════════════════════════════════════════════════════════

def save_upload(data: bytes, filename: str) -> str:
    path = os.path.join(UPLOAD_DIR, safe_name(filename))
    with open(path, "wb") as f:
        f.write(data)
    return path


def parse_multipart(body: bytes, content_type: str):
    import cgi
    env = {"REQUEST_METHOD":"POST","CONTENT_TYPE":content_type,"CONTENT_LENGTH":str(len(body))}
    return cgi.FieldStorage(fp=io.BytesIO(body), environ=env, keep_blank_values=True)


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *_): pass

    def do_GET(self):
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            self._send(200, "text/html; charset=utf-8", HTML.encode())
        elif path == "/progress":
            self._send(200, "application/json", json.dumps(_read_state()).encode())
        elif path.startswith("/download/"):
            fname = unquote(path[len("/download/"):])
            fp    = os.path.join(OUTPUT_DIR, safe_name(fname))
            if os.path.exists(fp):
                with open(fp, "rb") as f: data = f.read()
                mime = mimetypes.guess_type(fp)[0] or "application/octet-stream"
                self.send_response(200)
                self.send_header("Content-Type", mime)
                self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
                self.send_header("Content-Length", str(len(data)))
                self.send_header("Cache-Control", "no-cache")
                self.end_headers()
                # Chunked write for 3G resilience
                for off in range(0, len(data), 65536):
                    try:
                        self.wfile.write(data[off:off+65536])
                    except Exception:
                        break
            else:
                self._send(404, "text/plain", b"File not found")
        else:
            self._send(404, "text/plain", b"Not found")

    def do_POST(self):
        n     = int(self.headers.get("Content-Length", 0))
        body  = self.rfile.read(n)
        ctype = self.headers.get("Content-Type", "")
        path  = urlparse(self.path).path

        try:
            form = parse_multipart(body, ctype)
        except Exception as e:
            self._jerr(str(e)); return

        def get_files():
            items = form["files"] if "files" in form else []
            if not isinstance(items, list): items = [items]
            return [save_upload(it.file.read(), it.filename) for it in items]

        def field(k, d=""): return form.getvalue(k, d)

        try:
            if path == "/merge":
                fs=get_files(); oname=field("output_name","merged.pdf")
                threading.Thread(target=merge_pdfs, args=(fs,oname), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/compress":
                fs=get_files(); level=field("level","medium")
                base=os.path.splitext(os.path.basename(fs[0]))[0]
                ext=os.path.splitext(fs[0])[1].lower()
                oname=f"{base}_compressed{ext}"
                threading.Thread(target=compress_file, args=(fs[0],level), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/img2pdf":
                fs=get_files(); oname=field("output_name","images.pdf")
                threading.Thread(target=images_to_pdf, args=(fs,oname), daemon=True).start()
                self._json({"filename": oname})

            elif path == "/pdf2docx":
                fs=get_files(); base=os.path.splitext(os.path.basename(fs[0]))[0]
                threading.Thread(target=pdf_to_docx, args=(fs[0],), daemon=True).start()
                self._json({"filename": f"{base}.docx"})

            elif path == "/docx2pdf":
                fs=get_files(); base=os.path.splitext(os.path.basename(fs[0]))[0]
                threading.Thread(target=docx_to_pdf_func, args=(fs[0],), daemon=True).start()
                self._json({"filename": f"{base}.pdf"})

            elif path == "/translate":
                fs=get_files(); tgt=field("target_lang","en")
                fp=fs[0]; base=os.path.splitext(os.path.basename(fp))[0]
                ext=os.path.splitext(fp)[1].lower()
                # Output format: DOCX→DOCX, EPUB→EPUB, PDF→PDF
                oname=f"{base}_translated_{tgt}{ext}"

                # Detect language synchronously (fast heuristic)
                sample=""
                try:
                    if ext==".pdf":
                        r=PdfReader(fp)
                        for pg in r.pages[:2]: sample+=(pg.extract_text() or "")+" "
                    elif ext==".docx":
                        d=Document(fp); sample=" ".join(p.text for p in d.paragraphs[:20])
                    elif ext==".epub":
                        with zipfile.ZipFile(fp) as z:
                            hf=[n for n in z.namelist() if Path(n).suffix.lower() in {'.html','.htm','.xhtml'}]
                            if hf:
                                raw=z.read(hf[0]).decode("utf-8",errors="replace")
                                sample=re.sub(r'<[^>]+>',' ',raw)[:400]
                except Exception: pass
                detected=_detect_language(sample)

                threading.Thread(target=translate_document, args=(fp,tgt), daemon=True).start()
                self._json({"filename": oname, "detected": detected})

            else:
                self._send(404,"text/plain",b"Unknown endpoint")

        except Exception as e:
            self._jerr(str(e))

    def _send(self, code, ct, data):
        self.send_response(code)
        self.send_header("Content-Type", ct)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _json(self, obj):
        self._send(200, "application/json", json.dumps(obj).encode())

    def _jerr(self, msg):
        self._send(500, "application/json", json.dumps({"error": msg}).encode())


# ═════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ═════════════════════════════════════════════════════════════════════════════

def main():
    url    = f"http://localhost:{PORT}"
    server = HTTPServer(("", PORT), Handler)
    print(f"""
╔══════════════════════════════════════════╗
║       ⚡  T H E   M E R G E R  ⚡       ║
║         PDF Toolkit – Rizinkovic         ║
╠══════════════════════════════════════════╣
║  {url:<42}║
║  Press Ctrl+C to stop                    ║
╚══════════════════════════════════════════╝
""")
    threading.Thread(
        target=lambda: (time.sleep(1.1), webbrowser.open(url)),
        daemon=True
    ).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[The Merger] Shutting down.\n")
        shutil.rmtree(UPLOAD_DIR, ignore_errors=True)
        shutil.rmtree(OUTPUT_DIR, ignore_errors=True)


if __name__ == "__main__":
    main()
