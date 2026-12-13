import io
import pymupdf
from pypdf import PdfReader
from PIL import Image, ImageDraw

doc = pymupdf.open()
page = doc.new_page()
page.insert_text((50, 72), "Day 07 Invoice #104\nTotal: Rs. 1500")
pdf_bytes = io.BytesIO(doc.tobytes())
doc.close()

fitz_doc = pymupdf.open(stream=pdf_bytes.getvalue(), filetype="pdf")
print("pymupdf pages:", len(fitz_doc), "text:", fitz_doc[0].get_text().strip())
fitz_doc.close()

reader = PdfReader(pdf_bytes)
print("pypdf pages:", len(reader.pages), "first line:", reader.pages[0].extract_text().splitlines()[0])

img = Image.new("RGB", (400, 200), color="white")
draw = ImageDraw.Draw(img)
draw.rectangle([20, 20, 120, 120], fill="blue")
resized = img.resize((200, 100))
gray = resized.convert("L")
print("img:", img.size, "-> resized:", resized.size, "mode:", gray.mode)
