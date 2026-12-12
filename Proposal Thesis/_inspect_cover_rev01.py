from docx import Document
from docx.oxml.ns import qn

d = Document("Proposal_Christopher_M0501252075_Rev01.docx")
print("first paras:")
for i, p in enumerate(d.paragraphs[:12]):
    drawings = p._p.findall(".//" + qn("w:drawing"))
    t = p.text.strip()[:70]
    if t or drawings:
        print(i, "DRAW" if drawings else "TEXT", repr(t))

# find oMath paragraphs near 3.5
xml_hit = 0
for i, p in enumerate(d.paragraphs):
    if p._p.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"):
        xml_hit += 1
        print("oMath para", i, "near:", d.paragraphs[max(0, i - 1)].text[:60])
print("oMath paras", xml_hit)
