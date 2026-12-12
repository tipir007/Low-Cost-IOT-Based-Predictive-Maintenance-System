from docx import Document
from docx.oxml.ns import qn

d = Document("Proposal_Christopher_M0501252075.docx")
for i, p in enumerate(d.paragraphs[:35]):
    drawings = p._p.findall(".//" + qn("w:drawing"))
    t = p.text.strip()[:70]
    if t or drawings:
        print(i, "DRAW" if drawings else "TEXT", repr(t))
