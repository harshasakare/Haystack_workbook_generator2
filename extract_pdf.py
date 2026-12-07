import pypdf

src = r"C:\Users\U300489\Downloads\BD-Waterside Mapping Guidelines-231026-181310.pdf"
dst = r"C:\Users\U300489\Downloads\waterside_guidelines_extracted.txt"

reader = pypdf.PdfReader(src)
text_parts = []
for i, page in enumerate(reader.pages):
    text_parts.append(f"--- Page {i+1} ---\n")
    text_parts.append(page.extract_text() or "")
    text_parts.append("\n")

full_text = "\n".join(text_parts)
with open(dst, "w", encoding="utf-8") as f:
    f.write(full_text)

print("Extraction complete. Pages:", len(reader.pages))
