import os, re, sqlite3, hashlib
from datetime import datetime
from pathlib import Path
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, abort, jsonify
from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook
from pypdf import PdfReader
from docx import Document as DocxDocument
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
DB_PATH = Path(os.environ.get("DATABASE_PATH", ROOT / "documents.db"))
STORAGE_ROOT = Path(os.environ.get("STORAGE_ROOT", ROOT / "storage"))
ALLOWED_EXTENSIONS = {".pdf", ".docx", ".xlsx", ".xlsm", ".png", ".jpg", ".jpeg", ".tif", ".tiff"}
STORAGE_ROOT.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY") or "local-development-key-change-in-production"
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB upload limit

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with db() as conn:
        conn.execute("""
        CREATE TABLE IF NOT EXISTS documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            document_no TEXT NOT NULL,
            title TEXT,
            description TEXT,
            vendor TEXT,
            project TEXT,
            document_type TEXT,
            revision TEXT,
            received_date TEXT,
            approval_date TEXT,
            approval_status TEXT DEFAULT 'Pending Verification',
            closure_status TEXT DEFAULT 'Open',
            soft_copy_path TEXT NOT NULL,
            sha256 TEXT NOT NULL,
            original_filename TEXT,
            physical_location TEXT,
            extracted_text TEXT,
            created_at TEXT NOT NULL
        )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_doc_no ON documents(document_no)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_vendor ON documents(vendor)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_hash ON documents(sha256)")

def file_hash(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()

def _ocr_image(image):
    """Run OCR when the Tesseract application and Python packages are installed."""
    import pytesseract
    from PIL import Image
    # Common Windows install location; users can override with TESSERACT_CMD.
    configured = os.environ.get("TESSERACT_CMD")
    if configured:
        pytesseract.pytesseract.tesseract_cmd = configured
    elif os.name == "nt":
        common = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")
        if common.exists():
            pytesseract.pytesseract.tesseract_cmd = str(common)
    return pytesseract.image_to_string(image).strip()


def extract_document_text(path):
    """Read text from PDF/DOCX/Excel and use OCR for scanned PDFs and images."""
    ext = path.suffix.lower()
    try:
        if ext == ".pdf":
            reader = PdfReader(str(path))
            text = "\n".join((page.extract_text() or "") for page in reader.pages).strip()
            if text:
                return text
            # Scanned PDF: render each page and OCR it.
            try:
                import fitz  # PyMuPDF
                pages = []
                pdf = fitz.open(str(path))
                for page in pdf:
                    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                    from PIL import Image
                    import io
                    image = Image.open(io.BytesIO(pix.tobytes("png")))
                    pages.append(_ocr_image(image))
                return "\n".join(p for p in pages if p).strip()
            except Exception:
                return ""
        if ext == ".docx":
            doc = DocxDocument(str(path))
            parts = [p.text for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    parts.append(" | ".join(cell.text.strip() for cell in row.cells))
            return "\n".join(parts).strip()
        if ext in {".xlsx", ".xlsm"}:
            wb = load_workbook(path, read_only=True, data_only=True)
            parts = []
            for ws in wb.worksheets:
                parts.append(f"Sheet: {ws.title}")
                for row in ws.iter_rows(values_only=True):
                    vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
                    if vals:
                        parts.append(" | ".join(vals))
            return "\n".join(parts).strip()
        if ext in {".png", ".jpg", ".jpeg", ".tif", ".tiff"}:
            from PIL import Image
            return _ocr_image(Image.open(path))
    except Exception as exc:
        app.logger.exception("Document extraction failed for %s: %s", path.name, exc)
        return ""
    return ""

def infer_metadata(filename, text):
    """Rule-assisted document recognition; returns suggestions, never invents approvals."""
    clean = Path(filename).stem.replace("_", " ").replace("-", " ").strip()
    lines = [re.sub(r"\s+", " ", x).strip(" |\t") for x in text.splitlines() if x.strip()]
    haystack = "\n".join(lines[:250])
    def capture(pattern):
        m = re.search(pattern, haystack, re.I | re.M)
        return m.group(1).strip(" :|-\t") if m else ""
    doc_no = capture(r"(?:document\s*(?:no\.?|number|#)|doc\s*no\.?|drawing\s*no\.?|reference\s*no\.?)\s*[:#-]?\s*([A-Z0-9][A-Z0-9./_-]{2,})")
    revision = capture(r"(?:revision|rev\.?|version)\s*[:#-]?\s*((?:REV\s*)?[A-Z0-9][A-Z0-9._-]*)")
    vendor = capture(r"(?:vendor|supplier|company|contractor)\s*[:：-]\s*([^\n|]{2,80})")
    project = capture(r"project\s*(?:name)?\s*[:：-]\s*([^\n|]{2,100})")
    received = capture(r"(?:received\s*date|issue\s*date|document\s*date|date)\s*[:：-]\s*(\d{1,4}[/-]\d{1,2}[/-]\d{1,4})")
    title = capture(r"(?:document\s*title|title|subject)\s*[:：-]\s*([^\n|]{3,120})")
    if not title:
        title = clean
    lower = (clean + " " + haystack[:3000]).lower()
    if any(k in lower for k in ("drawing", " dwg", "layout")):
        dtype = "Drawing"
    elif any(k in lower for k in ("datasheet", "data sheet", "specification", "technical data")):
        dtype = "Datasheet"
    elif any(k in lower for k in ("invoice", "purchase order", "po number")):
        dtype = "Commercial"
    elif any(k in lower for k in ("report", "summary", "analysis")):
        dtype = "Report"
    elif Path(filename).suffix.lower() in {".xlsx", ".xls", ".xlsm"}:
        dtype = "Spreadsheet"
    else:
        dtype = "Document"
    return {"document_no": doc_no, "title": title[:120], "vendor": vendor[:80],
            "project": project[:100], "revision": revision, "document_type": dtype,
            "received_date": received, "description": " ".join(lines[:3])[:500]}

def safe_folder(value):
    value = secure_filename((value or "Unspecified").strip())
    return value or "Unspecified"

def make_storage_path(vendor, doc_no, revision, filename):
    folder = STORAGE_ROOT / safe_folder(vendor) / safe_folder(doc_no) / safe_folder(revision or "Revision-Unknown")
    folder.mkdir(parents=True, exist_ok=True)
    return folder / secure_filename(filename)

@app.route("/")
def dashboard():
    with db() as conn:
        total = conn.execute("SELECT COUNT(*) FROM documents").fetchone()[0]
        open_count = conn.execute("SELECT COUNT(*) FROM documents WHERE closure_status='Open'").fetchone()[0]
        closed = conn.execute("SELECT COUNT(*) FROM documents WHERE closure_status='Closed'").fetchone()[0]
        pending = conn.execute("SELECT COUNT(*) FROM documents WHERE approval_status='Pending Verification'").fetchone()[0]
        recent = conn.execute("SELECT * FROM documents ORDER BY id DESC LIMIT 8").fetchall()
    return render_template("dashboard.html", total=total, open_count=open_count, closed=closed, pending=pending, recent=recent)

@app.route("/analyze", methods=["POST"])
def analyze_upload():
    f = request.files.get("document")
    if not f or not f.filename:
        return jsonify({"error": "Choose a file first."}), 400
    ext = Path(f.filename).suffix.lower()
    if ext not in ALLOWED_EXTENSIONS:
        return jsonify({"error": "Unsupported file type."}), 400
    temp_dir = ROOT / "temp_analysis"
    temp_dir.mkdir(exist_ok=True)
    temp_path = temp_dir / (hashlib.sha256((f.filename + str(datetime.now().timestamp())).encode()).hexdigest() + ext)
    f.save(temp_path)
    try:
        text = extract_document_text(temp_path)
        data = infer_metadata(f.filename, text)
        with db() as conn:
            next_id = conn.execute("SELECT COALESCE(MAX(id),0)+1 FROM documents").fetchone()[0]
        data["document_no"] = data["document_no"] or f"DOC-{datetime.now():%Y}-{next_id:04d}"
        data["recognition_note"] = ("Text was extracted and fields were suggested. Please verify before saving." if text else
            "No readable text was found. Check that the PDF is not damaged. For scanned PDFs/images, install Tesseract OCR and the project requirements, then retry.")
        data["text_found"] = bool(text)
        return jsonify(data)
    finally:
        try: temp_path.unlink(missing_ok=True)
        except Exception: pass


@app.route("/upload", methods=["GET", "POST"])
def upload():
    if request.method == "POST":
        f = request.files.get("document")
        if not f or not f.filename:
            flash("Please select a document.")
            return redirect(url_for("upload"))
        ext = Path(f.filename).suffix.lower()
        if ext not in ALLOWED_EXTENSIONS:
            flash("Unsupported file type. Upload PDF, DOCX, XLSX/XLSM, or JPG/PNG/TIFF. Convert older .DOC files to .DOCX first.")
            return redirect(url_for("upload"))

        # Use recognized values when present; create a document number if recognition missed it.
        vendor = request.form.get("vendor", "").strip()
        revision = request.form.get("revision", "").strip() or "Unknown"
        with db() as conn:
            next_id = conn.execute("SELECT COALESCE(MAX(id),0)+1 FROM documents").fetchone()[0]
        doc_no = request.form.get("document_no", "").strip() or f"DOC-{datetime.now():%Y}-{next_id:04d}"
        title = request.form.get("title", "").strip() or Path(f.filename).stem
        target = make_storage_path(vendor, doc_no, revision, f.filename)
        if target.exists():
            target = target.with_name(f"{target.stem}_{datetime.now().strftime('%Y%m%d%H%M%S')}{target.suffix}")
        f.save(target)
        digest = file_hash(target)
        extracted = extract_document_text(target)
        with db() as conn:
            duplicate = conn.execute("SELECT id, document_no, revision, vendor FROM documents WHERE sha256=? LIMIT 1", (digest,)).fetchone()
            conn.execute("""INSERT INTO documents
                (document_no,title,description,vendor,project,document_type,revision,received_date,approval_date,
                 approval_status,closure_status,soft_copy_path,sha256,original_filename,physical_location,extracted_text,created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", (
                doc_no, title, request.form.get("description", "").strip(), vendor,
                request.form.get("project", "").strip(), request.form.get("document_type", "").strip(),
                revision, request.form.get("received_date", "").strip(), request.form.get("approval_date", "").strip(),
                request.form.get("approval_status", "Pending Verification"), request.form.get("closure_status", "Open"),
                str(target), digest, f.filename, request.form.get("physical_location", "").strip(), extracted,
                datetime.now().isoformat(timespec="seconds")))
        if duplicate:
            flash(f"Possible exact duplicate: same file content as record #{duplicate['id']} ({duplicate['document_no']}, {duplicate['revision']}).")
        else:
            flash("Document uploaded. Details were auto-recognized where possible; please verify suggestions and workflow status.")
        return redirect(url_for("documents"))
    return render_template("upload.html")

@app.route("/documents")
def documents():
    q = request.args.get("q", "").strip()
    status = request.args.get("status", "").strip()
    with db() as conn:
        sql = "SELECT * FROM documents WHERE 1=1"
        params = []
        if q:
            sql += " AND (document_no LIKE ? OR title LIKE ? OR vendor LIKE ? OR description LIKE ? OR revision LIKE ?)"
            params += [f"%{q}%"] * 5
        if status:
            sql += " AND closure_status=?"
            params.append(status)
        sql += " ORDER BY document_no, id DESC"
        rows = conn.execute(sql, params).fetchall()
    return render_template("documents.html", rows=rows, q=q, status=status)

@app.route("/document/<int:doc_id>")
def detail(doc_id):
    with db() as conn:
        row = conn.execute("SELECT * FROM documents WHERE id=?", (doc_id,)).fetchone()
        history = conn.execute("SELECT * FROM documents WHERE document_no=? ORDER BY created_at DESC", (row["document_no"],)).fetchall() if row else []
    if not row:
        abort(404)
    return render_template("detail.html", doc=row, history=history)

@app.route("/document/<int:doc_id>/update", methods=["POST"])
def update(doc_id):
    approval = request.form.get("approval_status", "Pending Verification")
    closure = request.form.get("closure_status", "Open")
    if approval not in {"Pending Verification", "Under Review", "Approved", "Rejected"}:
        abort(400)
    if closure not in {"Open", "Closed"}:
        abort(400)
    with db() as conn:
        conn.execute("""UPDATE documents SET approval_status=?, closure_status=?, approval_date=?, physical_location=? WHERE id=?""",
            (approval, closure, request.form.get("approval_date","").strip(),
             request.form.get("physical_location","").strip(), doc_id))
    flash("Document record updated. Status changes are user-confirmed.")
    return redirect(url_for("detail", doc_id=doc_id))

@app.route("/open/<int:doc_id>")
def open_file(doc_id):
    with db() as conn:
        row = conn.execute("SELECT soft_copy_path, original_filename FROM documents WHERE id=?", (doc_id,)).fetchone()
    if not row:
        abort(404)
    path = Path(row["soft_copy_path"]).resolve()
    if not path.is_file() or STORAGE_ROOT.resolve() not in path.parents:
        abort(404)
    return send_file(path, as_attachment=False, download_name=row["original_filename"])

@app.route("/export")
def export():
    with db() as conn:
        rows = conn.execute("SELECT document_no,vendor,title,description,document_type,revision,received_date,approval_date,approval_status,closure_status,soft_copy_path,physical_location,original_filename,extracted_text,created_at FROM documents ORDER BY document_no,revision").fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = "Document Tracker"
    headers = ["Document Number","Vendor","Title","Description","Document Type","Revision","Received Date","Approval Date","Approval Status","Closure Status","Soft Copy File","Hard Copy Location","Original File Name","Extraction Status","Missing Key Details","Uploaded At"]
    ws.append(headers)
    for row in rows:
        text = (row[13] or "").strip()
        missing = []
        for label, value in [("Vendor",row[1]),("Title",row[2]),("Document Type",row[4]),("Revision",row[5]),("Received Date",row[6])]:
            if not (value or "").strip(): missing.append(label)
        extraction_status = "Text extracted" if text else "No text detected - verify/OCR needed"
        ws.append([row[0],row[1],row[2],row[3],row[4],row[5],row[6],row[7],row[8],row[9],row[10],row[11],row[12],extraction_status,", ".join(missing) if missing else "No missing key details",row[14]])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 14), 55)
    output = ROOT / "document_tracker_export.xlsx"
    wb.save(output)
    return send_file(output, as_attachment=True, download_name="document_tracker_export.xlsx")

# Create the local database whenever the application starts (including Flask CLI/import use).
init_db()

@app.errorhandler(413)
def file_too_large(_error):
    flash("File is too large. Maximum upload size is 25 MB.")
    return redirect(url_for("upload"))

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")), debug=False)
