from fastapi import FastAPI, UploadFile, Form
from fastapi.responses import FileResponse
from PyPDF2 import PdfReader
import docx
import os

app = FastAPI()

# ---------- Text extraction ----------

def extract_text_from_pdf(file_path):
    """Extract text from PDF pages (only works if PDF has real text)"""
    reader = PdfReader(file_path)
    text = ""
    for page in reader.pages:
        page_text = page.extract_text()
        if page_text:
            text += page_text + "\n"
    return text.strip()

def extract_text_from_docx(file_path):
    """Extract text from DOCX including paragraphs, headers, footers, and tables"""
    doc = docx.Document(file_path)
    full_text = []

    # Paragraphs
    for para in doc.paragraphs:
        if para.text.strip():
            full_text.append(para.text.strip())

    # Tables
    for table in doc.tables:
        for row in table.rows:
            row_text = " ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
            if row_text:
                full_text.append(row_text)

    # Headers and Footers
    for section in doc.sections:
        header = section.header
        footer = section.footer
        for para in header.paragraphs:
            if para.text.strip():
                full_text.append(para.text.strip())
        for para in footer.paragraphs:
            if para.text.strip():
                full_text.append(para.text.strip())

    return "\n".join(full_text).strip()

# ---------- Simple QA ----------
def simple_qa(text, question, max_sentences=3):
    """
    Returns top sentences that match keywords from the question.
    If no match, returns the full text as fallback.
    """
    text = text.strip()
    if not text:
        return "No text could be extracted from this document."

    sentences = [s.strip() for s in text.replace("\n", " ").split(".") if s.strip()]
    keywords = question.lower().split()
    scored = []

    for sentence in sentences:
        sentence_lower = sentence.lower()
        score = sum(1 for word in keywords if word in sentence_lower)
        if score > 0:
            scored.append((score, sentence))

    scored.sort(reverse=True, key=lambda x: x[0])
    top_sentences = [s for _, s in scored[:max_sentences]]

    return " ".join(top_sentences) if top_sentences else text

# ---------- DOCX creation ----------
def create_docx(question, answer, filename):
    doc = docx.Document()
    doc.add_heading("Document QA Result", level=1)
    doc.add_heading("Question:", level=2)
    doc.add_paragraph(question)
    doc.add_heading("Answer:", level=2)
    doc.add_paragraph(answer)
    doc.save(filename)
    return filename

# ---------- API endpoint ----------
@app.post("/ask")
async def ask_document(file: UploadFile, question: str = Form(...)):
    # Save uploaded file temporarily
    file_location = f"temp_{file.filename}"
    with open(file_location, "wb") as f:
        f.write(await file.read())

    # Extract text
    if file.filename.endswith(".pdf"):
        doc_text = extract_text_from_pdf(file_location)
    elif file.filename.endswith(".docx"):
        doc_text = extract_text_from_docx(file_location)
    else:
        return {"error": "Only PDF or DOCX files are supported"}

    # Generate answer
    answer = simple_qa(doc_text, question)

    # Create DOCX with question + answer
    output_file = f"answer_{file.filename.split('.')[0]}.docx"
    create_docx(question, answer, output_file)

    # Clean up uploaded temp file
    os.remove(file_location)

    # Return DOCX file
    return FileResponse(
        output_file,
        media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        filename=output_file
    )
