# -*- coding: utf-8 -*-
"""Remove the extra space before each citation and italicize table et al."""
import zipfile
from lxml import etree

DOCX = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\Proposal_Christopher_M0501252075.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def load():
    zf = zipfile.ZipFile(DOCX)
    files = {name: zf.read(name) for name in zf.namelist()}
    zf.close()
    root = etree.fromstring(files["word/document.xml"])
    return files, root


def save(files, root):
    files["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = DOCX + ".tmp"
    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)
    import os
    os.replace(tmp, DOCX)


def main():
    files, root = load()
    removed = 0
    italicized = 0
    for para in root.iter(W + "p"):
        runs = list(para.findall(W + "r"))
        for index, run in enumerate(runs):
            begin = run.find(W + "fldChar")
            if begin is None or begin.get(W + "fldCharType") != "begin":
                continue
            code = ""
            result_text = ""
            seen_separate = False
            for later in runs[index + 1 :]:
                instr = later.find(W + "instrText")
                if instr is not None and instr.text:
                    code += instr.text
                kind = later.find(W + "fldChar")
                if kind is not None and kind.get(W + "fldCharType") == "separate":
                    seen_separate = True
                    continue
                if kind is not None and kind.get(W + "fldCharType") == "end":
                    break
                if seen_separate:
                    text = later.find(W + "t")
                    if text is not None and text.text:
                        result_text += text.text
            if "CITATION" not in code or not result_text.startswith(" "):
                continue
            previous = None
            for earlier in reversed(runs[:index]):
                text = earlier.find(W + "t")
                if text is not None and text.text:
                    previous = text
                    break
            if previous is not None and previous.text.endswith(" "):
                previous.text = previous.text[:-1]
                if previous.text == "":
                    previous.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                removed += 1
        for run in list(para.findall(W + "r")):
            text = run.find(W + "t")
            rpr = run.find(W + "rPr")
            if text is None or not text.text or " et al." not in text.text:
                continue
            if rpr is not None and rpr.find(W + "i") is not None:
                continue
            raw = text.text
            before, _, after = raw.partition(" et al.")
            # before includes the author; keep one space in the italic run's preceding text
            text.text = before + " "
            italic = etree.Element(W + "r")
            new_rpr = etree.SubElement(italic, W + "rPr")
            if rpr is not None:
                for child in rpr:
                    if child.tag != W + "i":
                        new_rpr.append(etree.fromstring(etree.tostring(child)))
            etree.SubElement(new_rpr, W + "i")
            etree.SubElement(italic, W + "t").text = "et al."
            tail = etree.Element(W + "r")
            if rpr is not None:
                tail_rpr = etree.SubElement(tail, W + "rPr")
                for child in rpr:
                    if child.tag != W + "i":
                        tail_rpr.append(etree.fromstring(etree.tostring(child)))
            tail_text = etree.SubElement(tail, W + "t")
            tail_text.text = after
            if after.startswith(" ") or after == "":
                tail_text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            run.addnext(tail)
            run.addnext(italic)
            italicized += 1
    save(files, root)
    print("spaces", removed, "italic", italicized)


if __name__ == "__main__":
    main()
