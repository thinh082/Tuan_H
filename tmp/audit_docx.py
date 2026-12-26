import re
import zipfile
from pathlib import Path
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
path = str(ROOT / "output" / "1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan.docx")
doc = Document(path)

all_texts = []
for i, p in enumerate(doc.paragraphs):
    if p.text.strip():
        all_texts.append(("P", i, p.text))
for ti, t in enumerate(doc.tables):
    for ri, row in enumerate(t.rows):
        for ci, cell in enumerate(row.cells):
            txt = cell.text.strip()
            if txt:
                all_texts.append((f"T{ti}R{ri}C{ci}", 0, txt))

full_text = "\n".join(t[2] for t in all_texts)
words = full_text.split()
body_xml = doc.element.body.xml
pb_count = body_xml.count('w:type="page"')
sect_count = len(doc.sections)

print(f"Total non-empty text blocks: {len(all_texts)}")
print(f"Total paragraphs: {len(doc.paragraphs)}, Tables: {len(doc.tables)}, Inline shapes (images): {len(doc.inline_shapes)}")
print(f"Total words: {len(words)}, Total chars: {len(full_text)}")
print(f"Explicit page breaks: {pb_count}, Sections: {sect_count}")

# Estimate pages:
# Front matter has ~7 explicit pages (Cover, Sub-cover, Lời cảm ơn, Lời cam đoan, Mục lục, Danh mục bảng/hình, Danh mục viết tắt)
# Main body words / ~350 words per A4 page (13pt TNR, 1.35 spacing) + space for tables & images + chapter breaks
main_words = 0
in_main = False
for p in doc.paragraphs:
    if p.text.strip().startswith("CHƯƠNG 1:"):
        in_main = True
    if in_main:
        main_words += len(p.text.split())
for t in doc.tables[1:]:  # skip cover border table if any
    for row in t.rows:
        for cell in row.cells:
            main_words += len(cell.text.split())

est_main_pages = (main_words / 340.0) + (len(doc.inline_shapes) - 2) * 0.45 + 3.5
print(f"Main body + tables words: ~{main_words}")
print(f"Estimated total pages (incl. ~7 front matter pages): ~{7 + est_main_pages:.1f} pages (hard limit: 45)")

forbidden_exact = [
    "=>", "->", "-->", "$$", "$", "**", "###", "—",
    "python-docx", "arXiv", "arxiv", "dss_cli", "du_lieu.json",
    "WSM", "CLI", "JSON", "Python", "SBOM", "MFA", "API", "script", "code"
]
print("\n--- FORBIDDEN TOKEN CHECK ---")
found_any = False
for tok in forbidden_exact:
    if tok.isalpha():
        pat = re.compile(r"\b" + re.escape(tok) + r"\b", re.IGNORECASE)
    else:
        pat = re.compile(re.escape(tok))
    hits = []
    for loc, idx, txt in all_texts:
        if pat.search(txt):
            hits.append((loc, idx, txt[:110]))
    if hits:
        found_any = True
        print(f"FOUND [{tok}] ({len(hits)} hits):")
        for h in hits[:5]:
            print("  ", h)
if not found_any:
    print("PASS: 0 forbidden tokens found!")

cliches = [
    "chuyển đổi số mạnh mẽ", "đóng vai trò then chốt", "không chỉ", "mà còn",
    "trong bối cảnh", "mang tính đột phá", "vượt trội hoàn toàn", "tối ưu hóa toàn diện"
]
print("\n--- AI CLICHE CHECK ---")
cliche_found = False
for c in cliches:
    hits = [(loc, idx, txt[:110]) for loc, idx, txt in all_texts if c.lower() in txt.lower()]
    if hits:
        cliche_found = True
        print(f"CLICHE [{c}] ({len(hits)} hits):")
        for h in hits[:3]:
            print("  ", h)
if not cliche_found:
    print("PASS: 0 AI cliches found!")

print("\n--- HEADINGS ---")
for p in doc.paragraphs:
    if p.style and p.style.name.startswith("Heading"):
        print(f"  [{p.style.name}] {p.text}")

print("\n--- REFERENCES CHECK ---")
in_ref = False
for p in doc.paragraphs:
    if "TÀI LIỆU THAM KHẢO" in p.text:
        in_ref = True
    if in_ref and p.text.strip():
        print("  ", p.text)

print("\n--- METADATA CHECK ---")
with zipfile.ZipFile(path, "r") as z:
    for name in ["docProps/core.xml", "docProps/app.xml"]:
        if name in z.namelist():
            print(f"=== {name} ===")
            print(z.read(name).decode("utf-8"))
