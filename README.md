# ⚡ The Merger — PDF Toolkit

**Made by [Rizinkovic](https://github.com/Rizinkovic)**

---

## Features

| Tool | Description |
|------|-------------|
| 🔗 **Merge PDFs** | Combine multiple PDFs into one (lossless, drag-to-reorder) |
| 🗜️ **Compress PDF** | Reduce file size via stream optimisation |
| 🖼️ **Images → PDF** | Convert JPG/PNG/WEBP/BMP images into a single PDF |
| 📄 **PDF → DOCX** | Extract text from PDF into an editable Word document |
| 📝 **DOCX → PDF** | Convert a Word document to a clean PDF |

---

## Requirements

Python 3.8+ and the following libraries:

```
pip install pypdf pillow python-docx img2pdf
```

For DOCX → PDF with full layout support (optional but recommended):

```
pip install reportlab
```

---

## Run

```bash
python3 the_merger.py
```

The app will automatically open your browser at **http://localhost:7474**

---

## Notes

- All processing is **100% local** — files never leave your machine
- Works offline and on **slow connections (3G)**; progress is polled every 600ms
- Drag & drop supported; files can be reordered before merging
- Dynamic progress bar shows real-time processing status
- Font: Arial, size 14px, dark theme UI

---

## License

MIT — free to use and modify.
