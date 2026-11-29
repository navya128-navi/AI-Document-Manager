# AI Document Controller — Automatic Recognition Update

This local Flask application accepts soft-copy files and scans/photos of physical documents. It extracts text, suggests document metadata, stores the original file and extracted text locally, and exports a document tracker Excel workbook.

## Supported uploads
- PDF with selectable text
- Scanned PDF (OCR fallback)
- Word DOCX (legacy DOC must first be opened in Word and saved as DOCX)
- Excel XLSX/XLSM
- JPG/JPEG/PNG/TIF/TIFF scans or photos

## Important OCR setup on Windows
Python packages alone are not enough for OCR. Install the Tesseract OCR Windows application. After installation, if it is not found automatically, set `TESSERACT_CMD` to its executable path, for example: `C:\Program Files\Tesseract-OCR\tesseract.exe`.

## Run on Windows
Open Command Prompt inside `AI_Document_Controller_Phase1` and run:
```bat
.venv\Scripts\activate
py -m pip install -r requirements.txt
py app.py
```
Then open `http://127.0.0.1:5000`. If `.venv` does not exist, create it first with `py -m venv .venv`.

## Workflow
1. Upload a digital document or a clear scan/photo of a paper document.
2. The app extracts readable text and suggests fields.
3. Review the suggestions before saving; the current recognizer is rule-based and may not identify every document layout correctly.
4. Use the Document Register to inspect stored files and statuses.
5. Click **Export Excel Tracker** to download a workbook with document metadata, extraction status, missing key details, and upload time.
6. For a paper original, enter its physical shelf/cabinet/file reference in Hard Copy Location. The app cannot verify the physical paper itself; a person must confirm its location and whether it matches the uploaded scan.

## What the system can and cannot confirm
- It can confirm that a file was saved in the application's local storage and whether readable text was extracted.
- It can flag missing key metadata fields in the Excel report.
- It cannot prove that a paper document physically exists, that the scan is complete/accurate, or that an approval is genuine. A person must verify these.
- Approval and closure statuses are not inferred or auto-approved.

## Local storage and privacy
The database (`documents.db`) and uploaded files (`storage/`) are stored beside `app.py`. Back up both. This is a local prototype, not a production-secure system. Do not upload confidential company documents unless your organization approves this storage.


## Public deployment (Render)
This project includes `render.yaml` and `Procfile` for deployment on Render.
1. Push the contents of this project folder to a GitHub repository.
2. In Render, choose **New + → Blueprint**, connect the repository, and apply the `render.yaml` configuration.
3. Wait for the deploy to finish, then open the `onrender.com` URL shown by Render.

**Important storage note:** Render's free web service uses temporary local storage. Uploaded documents and the SQLite database may be lost when the service restarts or redeploys. Do not upload confidential documents. For persistent storage, attach a persistent disk (paid plan) and set `DATABASE_PATH` and `STORAGE_ROOT` to paths on that disk. This prototype does not include user login or access controls, so anyone with the public link may be able to view and manage uploaded records.
