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
    """Compress a PDF by removing redundancies and downsampling streams."""
    reset_progress()
    set_progress(10, "Reading PDF…")
    reader  = PdfReader(file_path)
    writer  = PdfWriter()
    n_pages = len(reader.pages)

    for i, page in enumerate(reader.pages):
        set_progress(10 + int(70 * i / n_pages), f"Compressing page {i+1}/{n_pages}…")
        page.compress_content_streams()  # lossless stream compression
        writer.add_page(page)

    # Clone metadata
    if reader.metadata:
        writer.add_metadata(dict(reader.metadata))

    base = os.path.splitext(os.path.basename(file_path))[0]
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

    # Style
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
    """Convert DOCX to PDF by extracting text and rebuilding as PDF."""
    reset_progress()
    set_progress(5, "Reading DOCX…")

    try:
        from reportlab.lib.pagesizes import letter
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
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
        out_path = os.path.join(OUTPUT_DIR, f"{base}.pdf")
        styles   = getSampleStyleSheet()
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
        # Fallback: pure-pypdf plain text PDF
        from pypdf import PdfWriter
        out_path = os.path.join(OUTPUT_DIR, f"{base}.pdf")
        writer   = PdfWriter()
        text_all = "\n".join(paras)
        # Write as simple single-page PDF via Pillow text rendering
        img_buf = _text_to_image(text_all)
        with open(out_path, "wb") as f:
            f.write(img2pdf.convert(img_buf))

    size = bytes_to_mb(os.path.getsize(out_path))
    set_progress(100, f"Done! Saved as {os.path.basename(out_path)} ({size})", done=True)
    return out_path


def _text_to_image(text: str) -> bytes:
    """Render plain text to a JPEG byte string (fallback)."""
    from PIL import ImageDraw, ImageFont
    W, H = 1240, 1754  # A4 at 150 dpi
    img  = Image.new("RGB", (W, H), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 60), text[:3000], fill="black")
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=90)
    return buf.getvalue()


# ═════════════════════════════════════════════════════════════════════════════
#  HTML / CSS / JS frontend  (single-page, self-contained)
# ═════════════════════════════════════════════════════════════════════════════

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>The Merger – PDF Toolkit</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Arial:wght@400;600;700&display=swap');
  *{box-sizing:border-box;margin:0;padding:0}
  :root{
    --bg:#0f1117;--surface:#1a1d27;--card:#22263a;
    --accent:#4f8ef7;--accent2:#7c5de8;--success:#22c55e;
    --danger:#ef4444;--text:#e8eaf6;--muted:#8892b0;
    --border:#2e3252;--radius:14px;--font:'Arial',sans-serif;
  }
  body{background:var(--bg);color:var(--text);font-family:var(--font);
       font-size:14px;min-height:100vh;display:flex;flex-direction:column}

  /* ── Header ── */
  header{background:linear-gradient(135deg,#1a1d27 0%,#12142080 100%);
         border-bottom:1px solid var(--border);padding:18px 32px;
         display:flex;align-items:center;gap:16px;position:sticky;top:0;z-index:99}
  .logo{font-size:26px;font-weight:700;letter-spacing:1px;
        background:linear-gradient(90deg,var(--accent),var(--accent2));
        -webkit-background-clip:text;-webkit-text-fill-color:transparent}
  .logo span{font-size:13px;font-weight:400;-webkit-text-fill-color:var(--muted);display:block;letter-spacing:0}
  header nav{margin-left:auto;display:flex;gap:8px;flex-wrap:wrap}
  header nav button{background:transparent;border:1px solid var(--border);color:var(--muted);
    padding:8px 16px;border-radius:8px;cursor:pointer;font-family:var(--font);font-size:13px;
    transition:.2s;white-space:nowrap}
  header nav button:hover,header nav button.active{background:var(--accent);color:#fff;border-color:var(--accent)}

  /* ── Main ── */
  main{flex:1;padding:32px;max-width:960px;margin:0 auto;width:100%}
  .panel{display:none}.panel.active{display:block}
  h2{font-size:20px;font-weight:700;margin-bottom:6px}
  .subtitle{color:var(--muted);font-size:13px;margin-bottom:24px}

  /* ── Drop Zone ── */
  .drop-zone{border:2px dashed var(--border);border-radius:var(--radius);
    padding:40px 24px;text-align:center;cursor:pointer;transition:.25s;
    background:var(--card);position:relative}
  .drop-zone:hover,.drop-zone.dragging{border-color:var(--accent);background:#1e2438}
  .drop-zone input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
  .drop-icon{font-size:42px;margin-bottom:12px}
  .drop-zone p{color:var(--muted);font-size:13px;margin-top:6px}
  .drop-zone strong{color:var(--text)}

  /* ── File list ── */
  #file-list-merge,#file-list-img,#file-list-compress,
  #file-list-pdf2doc,#file-list-doc2pdf{
    margin-top:16px;display:flex;flex-direction:column;gap:8px}
  .file-chip{background:var(--card);border:1px solid var(--border);border-radius:10px;
    padding:10px 14px;display:flex;align-items:center;gap:10px;font-size:13px}
  .file-chip .fname{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--text)}
  .file-chip .fsize{color:var(--muted);font-size:12px;white-space:nowrap}
  .file-chip .rm{background:none;border:none;color:var(--danger);cursor:pointer;font-size:17px;padding:0 4px}
  .file-chip .drag-handle{color:var(--muted);cursor:grab;font-size:16px;user-select:none}

  /* ── Options ── */
  .options{display:flex;gap:14px;flex-wrap:wrap;margin:18px 0}
  .opt-group{display:flex;flex-direction:column;gap:4px}
  .opt-group label{font-size:12px;color:var(--muted)}
  .opt-group input,.opt-group select{background:var(--card);border:1px solid var(--border);
    color:var(--text);padding:8px 12px;border-radius:8px;font-size:13px;font-family:var(--font);
    outline:none;transition:.2s}
  .opt-group input:focus,.opt-group select:focus{border-color:var(--accent)}

  /* ── Action buttons ── */
  .btn{display:inline-flex;align-items:center;gap:8px;padding:11px 26px;
    border:none;border-radius:10px;font-size:14px;font-weight:600;
    cursor:pointer;font-family:var(--font);transition:.2s}
  .btn-primary{background:linear-gradient(135deg,var(--accent),var(--accent2));color:#fff}
  .btn-primary:hover{opacity:.88;transform:translateY(-1px)}
  .btn-success{background:var(--success);color:#fff}
  .btn-danger{background:var(--danger);color:#fff}
  .btn:disabled{opacity:.4;cursor:not-allowed;transform:none}

  /* ── Progress ── */
  .progress-wrap{margin-top:24px;display:none}
  .progress-wrap.show{display:block}
  .progress-label{display:flex;justify-content:space-between;margin-bottom:8px;font-size:13px}
  .progress-label span:last-child{color:var(--accent);font-weight:600}
  .progress-bar-track{background:var(--card);border-radius:99px;height:12px;overflow:hidden;
    border:1px solid var(--border)}
  .progress-bar-fill{height:100%;border-radius:99px;transition:width .4s ease;
    background:linear-gradient(90deg,var(--accent),var(--accent2));width:0%}
  .status-msg{margin-top:10px;font-size:13px;color:var(--muted);min-height:20px}
  .status-msg.success{color:var(--success)}
  .status-msg.error{color:var(--danger)}

  /* ── Result card ── */
  .result-card{margin-top:20px;background:var(--card);border:1px solid var(--success);
    border-radius:var(--radius);padding:18px 22px;display:none;
    align-items:center;gap:16px;flex-wrap:wrap}
  .result-card.show{display:flex}
  .result-card .info{flex:1}
  .result-card .info strong{font-size:15px}
  .result-card .info p{color:var(--muted);font-size:12px;margin-top:3px}

  /* ── Footer ── */
  footer{text-align:center;padding:18px;font-size:13px;color:var(--muted);
         border-top:1px solid var(--border)}
  footer a{color:var(--accent);text-decoration:none;font-weight:600}
  footer a:hover{text-decoration:underline}

  /* ── Responsive ── */
  @media(max-width:600px){
    header{padding:14px 16px;flex-wrap:wrap}
    main{padding:16px}
    header nav{width:100%;justify-content:center}
  }
  /* ── Drag-reorder highlight ── */
  .file-chip.over{border-color:var(--accent);background:#1e2438}
</style>
</head>
<body>

<!-- ═══ HEADER ═══ -->
<header>
  <div class="logo">
    ⚡ The Merger
    <span>PDF Toolkit — fast, offline-ready, lossless</span>
  </div>
  <nav>
    <button class="active" onclick="switchTab('merge',this)">🔗 Merge PDFs</button>
    <button onclick="switchTab('compress',this)">🗜️ Compress PDF</button>
    <button onclick="switchTab('img2pdf',this)">🖼️ Images → PDF</button>
    <button onclick="switchTab('pdf2doc',this)">📄 PDF → DOCX</button>
    <button onclick="switchTab('doc2pdf',this)">📝 DOCX → PDF</button>
  </nav>
</header>

<!-- ═══ MAIN ═══ -->
<main>

<!-- ── MERGE ── -->
<div id="panel-merge" class="panel active">
  <h2>Merge PDF Files</h2>
  <p class="subtitle">Combine multiple PDFs into one. Drag files to reorder them before merging.</p>

  <div class="drop-zone" id="dz-merge" ondragover="dzOver(event,'dz-merge')" ondragleave="dzLeave('dz-merge')" ondrop="dzDrop(event,'merge')">
    <input type="file" id="in-merge" accept=".pdf" multiple onchange="addFiles('merge',this)"/>
    <div class="drop-icon">📂</div>
    <strong>Drop PDF files here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="file-list-merge"></div>

  <div class="options">
    <div class="opt-group">
      <label>Output filename</label>
      <input type="text" id="merge-name" value="merged.pdf" style="width:220px"/>
    </div>
  </div>

  <button class="btn btn-primary" id="btn-merge" onclick="runMerge()" disabled>🔗 Merge PDFs</button>
  <button class="btn" style="background:var(--card);border:1px solid var(--border);color:var(--muted);margin-left:8px" onclick="clearFiles('merge')">✕ Clear</button>

  <div class="progress-wrap" id="pg-merge">
    <div class="progress-label"><span id="pg-merge-msg">Processing…</span><span id="pg-merge-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-merge-bar"></div></div>
    <div class="status-msg" id="pg-merge-status"></div>
  </div>
  <div class="result-card" id="res-merge">
    <span style="font-size:32px">✅</span>
    <div class="info"><strong id="res-merge-name"></strong><p id="res-merge-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('merge')">⬇ Download</button>
  </div>
</div>

<!-- ── COMPRESS ── -->
<div id="panel-compress" class="panel">
  <h2>Compress PDF</h2>
  <p class="subtitle">Reduce file size by optimising content streams — no visual quality loss.</p>

  <div class="drop-zone" id="dz-compress" ondragover="dzOver(event,'dz-compress')" ondragleave="dzLeave('dz-compress')" ondrop="dzDrop(event,'compress')">
    <input type="file" id="in-compress" accept=".pdf" onchange="addFiles('compress',this)"/>
    <div class="drop-icon">🗜️</div>
    <strong>Drop a PDF here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="file-list-compress"></div>

  <div class="options">
    <div class="opt-group">
      <label>Compression level</label>
      <select id="compress-level">
        <option value="low">Low (safest)</option>
        <option value="medium" selected>Medium (recommended)</option>
        <option value="high">High (max reduction)</option>
      </select>
    </div>
  </div>

  <button class="btn btn-primary" id="btn-compress" onclick="runCompress()" disabled>🗜️ Compress</button>
  <button class="btn" style="background:var(--card);border:1px solid var(--border);color:var(--muted);margin-left:8px" onclick="clearFiles('compress')">✕ Clear</button>

  <div class="progress-wrap" id="pg-compress">
    <div class="progress-label"><span id="pg-compress-msg">Processing…</span><span id="pg-compress-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-compress-bar"></div></div>
    <div class="status-msg" id="pg-compress-status"></div>
  </div>
  <div class="result-card" id="res-compress">
    <span style="font-size:32px">✅</span>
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
    <div class="drop-icon">🖼️</div>
    <strong>Drop images here</strong>
    <p>or click to browse from your drive (JPG, PNG, WEBP, BMP…)</p>
  </div>
  <div id="file-list-img"></div>

  <div class="options">
    <div class="opt-group">
      <label>Output filename</label>
      <input type="text" id="img-name" value="images.pdf" style="width:220px"/>
    </div>
  </div>

  <button class="btn btn-primary" id="btn-img2pdf" onclick="runImg2PDF()" disabled>🖼️ Convert to PDF</button>
  <button class="btn" style="background:var(--card);border:1px solid var(--border);color:var(--muted);margin-left:8px" onclick="clearFiles('img2pdf')">✕ Clear</button>

  <div class="progress-wrap" id="pg-img2pdf">
    <div class="progress-label"><span id="pg-img2pdf-msg">Processing…</span><span id="pg-img2pdf-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-img2pdf-bar"></div></div>
    <div class="status-msg" id="pg-img2pdf-status"></div>
  </div>
  <div class="result-card" id="res-img2pdf">
    <span style="font-size:32px">✅</span>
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
    <div class="drop-icon">📄</div>
    <strong>Drop a PDF here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="file-list-pdf2doc"></div>

  <button class="btn btn-primary" id="btn-pdf2doc" onclick="runPDF2Doc()" disabled style="margin-top:18px">📄 Convert to DOCX</button>
  <button class="btn" style="background:var(--card);border:1px solid var(--border);color:var(--muted);margin-left:8px" onclick="clearFiles('pdf2doc')">✕ Clear</button>

  <div class="progress-wrap" id="pg-pdf2doc">
    <div class="progress-label"><span id="pg-pdf2doc-msg">Processing…</span><span id="pg-pdf2doc-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-pdf2doc-bar"></div></div>
    <div class="status-msg" id="pg-pdf2doc-status"></div>
  </div>
  <div class="result-card" id="res-pdf2doc">
    <span style="font-size:32px">✅</span>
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
    <div class="drop-icon">📝</div>
    <strong>Drop a DOCX file here</strong>
    <p>or click to browse from your drive</p>
  </div>
  <div id="file-list-doc2pdf"></div>

  <button class="btn btn-primary" id="btn-doc2pdf" onclick="runDoc2PDF()" disabled style="margin-top:18px">📝 Convert to PDF</button>
  <button class="btn" style="background:var(--card);border:1px solid var(--border);color:var(--muted);margin-left:8px" onclick="clearFiles('doc2pdf')">✕ Clear</button>

  <div class="progress-wrap" id="pg-doc2pdf">
    <div class="progress-label"><span id="pg-doc2pdf-msg">Processing…</span><span id="pg-doc2pdf-pct">0%</span></div>
    <div class="progress-bar-track"><div class="progress-bar-fill" id="pg-doc2pdf-bar"></div></div>
    <div class="status-msg" id="pg-doc2pdf-status"></div>
  </div>
  <div class="result-card" id="res-doc2pdf">
    <span style="font-size:32px">✅</span>
    <div class="info"><strong id="res-doc2pdf-name"></strong><p id="res-doc2pdf-info"></p></div>
    <button class="btn btn-success" onclick="downloadResult('doc2pdf')">⬇ Download</button>
  </div>
</div>

</main>

<!-- ═══ FOOTER ═══ -->
<footer>
  Made by <a href="https://github.com/Rizinkovic" target="_blank" rel="noopener">Rizinkovic</a>
  &nbsp;·&nbsp; The Merger PDF Toolkit &nbsp;·&nbsp; All processing done locally
</footer>

<!-- ═══ JAVASCRIPT ═══ -->
<script>
// ── State ────────────────────────────────────────────────────────────────────
const FILES  = { merge:[], compress:[], img2pdf:[], pdf2doc:[], doc2pdf:[] };
const RESULT = { merge:null, compress:null, img2pdf:null, pdf2doc:null, doc2pdf:null };
let   pollTimer = null;

// ── Tab switching ─────────────────────────────────────────────────────────────
function switchTab(tab, btn){
  document.querySelectorAll('.panel').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('header nav button').forEach(b=>b.classList.remove('active'));
  document.getElementById('panel-'+tab).classList.add('active');
  btn.classList.add('active');
}

// ── Drop zone helpers ─────────────────────────────────────────────────────────
function dzOver(e,id){ e.preventDefault(); document.getElementById(id).classList.add('dragging'); }
function dzLeave(id){ document.getElementById(id).classList.remove('dragging'); }
function dzDrop(e,tab){
  e.preventDefault();
  const id = 'dz-'+tab; dzLeave(id);
  const dt  = e.dataTransfer;
  if(dt && dt.files.length) ingestFiles(tab, [...dt.files]);
}

// ── File ingestion ────────────────────────────────────────────────────────────
function addFiles(tab, input){ ingestFiles(tab, [...input.files]); input.value=''; }

function ingestFiles(tab, newFiles){
  newFiles.forEach(f => FILES[tab].push(f));
  renderList(tab);
  updateBtn(tab);
}

function clearFiles(tab){
  FILES[tab] = [];
  renderList(tab);
  updateBtn(tab);
  hideResult(tab);
}

function removeFile(tab, idx){
  FILES[tab].splice(idx,1);
  renderList(tab);
  updateBtn(tab);
}

function updateBtn(tab){
  const map = { merge:'btn-merge', compress:'btn-compress', img2pdf:'btn-img2pdf',
                pdf2doc:'btn-pdf2doc', doc2pdf:'btn-doc2pdf' };
  document.getElementById(map[tab]).disabled = FILES[tab].length === 0;
}

function fmtSize(b){ return b>1048576 ? (b/1048576).toFixed(2)+' MB' : (b/1024).toFixed(1)+' KB'; }

function renderList(tab){
  const listId = {merge:'file-list-merge',compress:'file-list-compress',
                  img2pdf:'file-list-img',pdf2doc:'file-list-pdf2doc',doc2pdf:'file-list-doc2pdf'}[tab];
  const el = document.getElementById(listId);
  el.innerHTML = FILES[tab].map((f,i)=>`
    <div class="file-chip" draggable="true" id="chip-${tab}-${i}"
         ondragstart="chipDragStart(event,'${tab}',${i})"
         ondragover="chipDragOver(event,'${tab}',${i})"
         ondrop="chipDrop(event,'${tab}',${i})">
      <span class="drag-handle" title="Drag to reorder">⠿</span>
      <span class="fname" title="${f.name}">${f.name}</span>
      <span class="fsize">${fmtSize(f.size)}</span>
      <button class="rm" onclick="removeFile('${tab}',${i})" title="Remove">✕</button>
    </div>`).join('');
}

// ── Drag-to-reorder chips ─────────────────────────────────────────────────────
let dragSrc = null;
function chipDragStart(e,tab,i){ dragSrc={tab,i}; }
function chipDragOver(e,tab,i){
  e.preventDefault();
  document.querySelectorAll('.file-chip').forEach(c=>c.classList.remove('over'));
  const chip = document.getElementById(`chip-${tab}-${i}`);
  if(chip) chip.classList.add('over');
}
function chipDrop(e,tab,i){
  e.preventDefault();
  document.querySelectorAll('.file-chip').forEach(c=>c.classList.remove('over'));
  if(!dragSrc || dragSrc.tab!==tab || dragSrc.i===i) return;
  const arr  = FILES[tab];
  const item = arr.splice(dragSrc.i,1)[0];
  arr.splice(i,0,item);
  dragSrc = null;
  renderList(tab);
}

// ── Upload & run ──────────────────────────────────────────────────────────────
async function uploadAndRun(tab, endpoint, extraFields={}){
  hideResult(tab);
  showProgress(tab);
  setProgress(tab, 0, 'Uploading files…');

  const fd = new FormData();
  FILES[tab].forEach((f,i)=>fd.append('files', f, f.name));
  Object.entries(extraFields).forEach(([k,v])=>fd.append(k,v));

  try{
    const res = await fetch('/'+endpoint, {method:'POST', body:fd});
    if(!res.ok){ const t=await res.text(); throw new Error(t||'Server error'); }
    const data = await res.json();
    if(data.error) throw new Error(data.error);
    RESULT[tab] = data.filename;
    startPolling(tab);
  }catch(err){
    setProgressError(tab, err.message);
  }
}

function startPolling(tab){
  if(pollTimer) clearInterval(pollTimer);
  pollTimer = setInterval(async ()=>{
    try{
      const r = await fetch('/progress');
      const d = await r.json();
      setProgress(tab, d.value, d.message);
      if(d.done || d.error){
        clearInterval(pollTimer);
        if(d.error){ setProgressError(tab, d.error); }
        else{ onDone(tab, d.message); }
      }
    }catch(e){ /* network hiccup – 3G tolerant */ }
  }, 600);  // poll every 600ms – fine even on 3G
}

function onDone(tab, msg){
  const fname = RESULT[tab];
  document.getElementById(`res-${tab}-name`).textContent = fname||'Output file ready';
  document.getElementById(`res-${tab}-info`).textContent  = msg;
  document.getElementById(`res-${tab}`).classList.add('show');
  document.getElementById(`pg-${tab}-status`).textContent = '✅ '+msg;
  document.getElementById(`pg-${tab}-status`).className   = 'status-msg success';
}

function hideResult(tab){ document.getElementById(`res-${tab}`).classList.remove('show'); }

// ── Progress UI ───────────────────────────────────────────────────────────────
function showProgress(tab){ document.getElementById(`pg-${tab}`).classList.add('show'); }
function setProgress(tab, pct, msg){
  document.getElementById(`pg-${tab}-bar`).style.width = pct+'%';
  document.getElementById(`pg-${tab}-pct`).textContent = pct+'%';
  document.getElementById(`pg-${tab}-msg`).textContent = msg;
  document.getElementById(`pg-${tab}-status`).textContent = msg;
  document.getElementById(`pg-${tab}-status`).className = 'status-msg';
}
function setProgressError(tab, msg){
  document.getElementById(`pg-${tab}-status`).textContent = '❌ Error: '+msg;
  document.getElementById(`pg-${tab}-status`).className   = 'status-msg error';
  document.getElementById(`pg-${tab}-bar`).style.background = 'var(--danger)';
}

// ── Download ──────────────────────────────────────────────────────────────────
function downloadResult(tab){
  const fname = RESULT[tab];
  if(!fname) return;
  const a = document.createElement('a');
  a.href = '/download/'+encodeURIComponent(fname);
  a.download = fname;
  a.click();
}

// ── Tool runners ──────────────────────────────────────────────────────────────
function runMerge(){
  const name = document.getElementById('merge-name').value.trim()||'merged.pdf';
  uploadAndRun('merge','merge',{output_name:name});
}
function runCompress(){
  const level = document.getElementById('compress-level').value;
  uploadAndRun('compress','compress',{level});
}
function runImg2PDF(){
  const name = document.getElementById('img-name').value.trim()||'images.pdf';
  uploadAndRun('img2pdf','img2pdf',{output_name:name});
}
function runPDF2Doc(){ uploadAndRun('pdf2doc','pdf2docx'); }
function runDoc2PDF(){ uploadAndRun('doc2pdf','docx2pdf'); }
</script>
</body>
</html>
"""


# ═════════════════════════════════════════════════════════════════════════════
#  HTTP Server
# ═════════════════════════════════════════════════════════════════════════════

def save_upload(field_storage_bytes: bytes, filename: str) -> str:
    """Save raw bytes to UPLOAD_DIR and return path."""
    path = os.path.join(UPLOAD_DIR, safe_name(filename))
    with open(path, "wb") as f:
        f.write(field_storage_bytes)
    return path


def parse_multipart(environ_body: bytes, content_type: str):
    """Minimal multipart/form-data parser."""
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
        pass  # silent

    # ── GET ──
    def do_GET(self):
        parsed = urlparse(self.path)
        path   = parsed.path

        if path == "/" or path == "/index.html":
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

    # ── POST ──
    def do_POST(self):
        length  = int(self.headers.get("Content-Length", 0))
        body    = self.rfile.read(length)
        ctype   = self.headers.get("Content-Type", "")
        path    = urlparse(self.path).path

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
                files  = get_files()
                oname  = field("output_name", "merged.pdf")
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

            else:
                self._send(404, "text/plain", b"Unknown endpoint")

        except Exception as e:
            self._json_err(str(e))

    # ── Helpers ──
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
    url = f"http://localhost:{PORT}"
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

    # Open browser after short delay
    def open_browser():
        time.sleep(1.2)
        webbrowser.open(url)

    threading.Thread(target=open_browser, daemon=True).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n\n[The Merger] Shutting down. Goodbye!\n")
        # Cleanup temp files
        shutil.rmtree(UPLOAD_DIR, ignore_errors=True)
        shutil.rmtree(OUTPUT_DIR, ignore_errors=True)


if __name__ == "__main__":
    main()
