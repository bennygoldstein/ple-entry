import pypdf, docx, openpyxl, os, sys

def read_pdf(p):
    reader = pypdf.PdfReader(p)
    text = []
    for i, page in enumerate(reader.pages):
        t = page.extract_text() or ''
        text.append(f"--- [Page {i+1}] ---\n" + t)
    return "\n".join(text)

def read_docx(p):
    doc = docx.Document(p)
    text = []
    for para in doc.paragraphs:
        if para.text.strip():
            text.append(para.text)
    for table in doc.tables:
        text.append("--- TABLE ---")
        for row in table.rows:
            text.append(" | ".join([c.text.strip() for c in row.cells]))
    return "\n".join(text)

def read_xlsx(p):
    wb = openpyxl.load_workbook(p, data_only=True)
    text = []
    for name in wb.sheetnames:
        text.append(f"=== SHEET: {name} ===")
        ws = wb[name]
        for row in ws.iter_rows(values_only=True):
            if any(row):
                text.append(" | ".join([str(c) if c is not None else "" for c in row]))
    return "\n".join(text)

def read_eml(p):
    with open(p, 'r', encoding='utf-8', errors='ignore') as f:
        return f.read()

out_dir = '/tmp/project_texts'
os.makedirs(out_dir, exist_ok=True)

files = []
for root, dirs, filenames in os.walk('/filesystem'):
    for f in sorted(filenames):
        if f.endswith(('.py', '.pyc')): continue
        files.append(os.path.join(root, f))

for p in files:
    rel = os.path.relpath(p, '/filesystem').replace('/', '__')
    txt_path = os.path.join(out_dir, rel + '.txt')
    try:
        if p.endswith('.pdf'):
            txt = read_pdf(p)
        elif p.endswith('.docx'):
            txt = read_docx(p)
        elif p.endswith('.xlsx'):
            txt = read_xlsx(p)
        elif p.endswith('.eml'):
            txt = read_eml(p)
        else:
            continue
        with open(txt_path, 'w', encoding='utf-8') as out:
            out.write(txt)
        print(f"Extracted: {rel} ({len(txt)} chars)")
    except Exception as e:
        print(f"Error {p}: {e}")

