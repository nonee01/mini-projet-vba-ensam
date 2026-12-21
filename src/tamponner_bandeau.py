import sys
from io import BytesIO
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
src, logo, out = sys.argv[1:]
wr = PdfWriter(clone_from=src); page = wr.pages[0]
W, H = float(page.mediabox.width), float(page.mediabox.height)
img = ImageReader(logo); iw, ih = img.getSize()
w = W - 2 * 0.6 * 72; h = w * ih / iw          # margins and header offset from the sheet's pageSetup
assert 0.35 * 72 + h < 1.15 * 72, "banner would overlap the table"
buf = BytesIO(); c = canvas.Canvas(buf, pagesize=(W, H))
c.drawImage(img, 0.6 * 72, H - 0.35 * 72 - h, w, h, mask="auto"); c.save()
page.merge_page(PdfReader(buf).pages[0])
wr.write(out)
