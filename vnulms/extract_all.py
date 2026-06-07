# -*- coding: utf-8 -*-
import os, sys, io

# Force UTF-8 output
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

BASE = os.path.dirname(os.path.abspath(__file__))

def read_docx(path):
    try:
        from docx import Document
        doc = Document(path)
        text = []
        for para in doc.paragraphs:
            if para.text.strip():
                text.append(para.text)
        for table in doc.tables:
            for row in table.rows:
                cells = [cell.text.strip() for cell in row.cells]
                text.append(" | ".join(cells))
        return "\n".join(text)
    except Exception as e:
        return f"[ERROR reading docx: {e}]"

def read_pdf(path):
    try:
        from PyPDF2 import PdfReader
        reader = PdfReader(path)
        text = []
        for page in reader.pages:
            t = page.extract_text()
            if t:
                text.append(t)
        return "\n".join(text)
    except Exception as e:
        return f"[ERROR reading pdf: {e}]"

# Output file
out_path = os.path.join(BASE, "extracted_content.txt")
with open(out_path, "w", encoding="utf-8") as out:
    folders = ["baitaptuan2", "baitaptuan3", "baitaptuan4", "baitaptuan5", "baitaptuan6", "baitaptuan7"]
    
    for folder in folders:
        folder_path = os.path.join(BASE, folder)
        if not os.path.exists(folder_path):
            out.write(f"\n{'='*60}\nFOLDER: {folder} -- NOT FOUND\n")
            continue
        
        for fname in os.listdir(folder_path):
            fpath = os.path.join(folder_path, fname)
            out.write(f"\n{'='*60}\n")
            out.write(f"FOLDER: {folder} | FILE: {fname}\n")
            out.write(f"{'='*60}\n\n")
            
            if fname.lower().endswith('.docx'):
                content = read_docx(fpath)
            elif fname.lower().endswith('.pdf'):
                content = read_pdf(fpath)
            else:
                content = "[Skipped]"
            
            out.write(content + "\n")

print(f"Done! Output saved to: {out_path}")
