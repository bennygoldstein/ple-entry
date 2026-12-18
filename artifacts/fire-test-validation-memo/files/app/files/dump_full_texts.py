import os, sys, glob, pypdf, docx, openpyxl

os.makedirs('dumped_texts', exist_ok=True)

files = []
for root, dirs, filenames in os.walk('.'):
    if 'dumped_texts' in root: continue
    for f in filenames:
        files.append(os.path.normpath(os.path.join(root, f)))

for path in sorted(files):
    if path.startswith('dumped_texts') or path.startswith('./dumped_texts'): continue
    safe_name = path.replace('/', '__').replace('.', '_') + '.txt'
    out_path = os.path.join('dumped_texts', safe_name)
    
    text = ""
    try:
        if path.endswith('.pdf'):
            r = pypdf.PdfReader(path)
            pages = []
            for i, p in enumerate(r.pages):
                pages.append(f"--- PAGE {i+1} ---\n" + (p.extract_text() or ""))
            text = "\n".join(pages)
        elif path.endswith('.docx'):
            d = docx.Document(path)
            paras = [p.text for p in d.paragraphs if p.text.strip()]
            tables = []
            for t_idx, t in enumerate(d.tables):
                t_rows = []
                for row in t.rows:
                    t_rows.append(" | ".join([c.text.replace("\n", " ").strip() for c in row.cells]))
                tables.append(f"--- TABLE {t_idx+1} ---\n" + "\n".join(t_rows))
            text = "\n".join(paras) + "\n\n" + "\n".join(tables)
        elif path.endswith('.xlsx'):
            wb = openpyxl.load_workbook(path, data_only=True)
            sheets = []
            for sname in wb.sheetnames:
                ws = wb[sname]
                s_rows = []
                for r in ws.iter_rows(values_only=True):
                    if any(r):
                        s_rows.append(" | ".join([str(c) if c is not None else "" for c in r]))
                sheets.append(f"--- SHEET {sname} ---\n" + "\n".join(s_rows))
            text = "\n".join(sheets)
        elif path.endswith('.png'):
            text = f"Image file: {path} (Section drawing of wall assembly OAS-WUI-01)"
        elif path.endswith('.FCStd'):
            import zipfile, xml.etree.ElementTree as ET
            with zipfile.ZipFile(path, 'r') as z:
                xml_data = z.read('Document.xml').decode('utf-8', errors='ignore')
                text = f"FreeCAD Document {path}:\n" + xml_data
        else:
            with open(path, 'r', errors='ignore') as f:
                text = f.read()
    except Exception as e:
        text = f"ERROR READING {path}: {e}"
        
    with open(out_path, 'w', encoding='utf-8') as out_f:
        out_f.write(text)

print(f"Dumped {len(files)} files to dumped_texts/")
