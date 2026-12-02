# -*- coding: utf-8 -*-
"""Parse the proposal bibliography and check that the IPB formatter rebuilds each line."""
import re
import zipfile
from lxml import etree

DOCX = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\Proposal_Christopher_M0501252075.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def bibliography_lines():
    root = etree.fromstring(zipfile.ZipFile(DOCX).read("word/document.xml"))
    lines = []
    for para in root.iter(W + "p"):
        style = ""
        ppr = para.find(W + "pPr")
        if ppr is not None:
            ps = ppr.find(W + "pStyle")
            if ps is not None:
                style = ps.get(W + "val")
        if style != "DaftarPustaka":
            continue
        lines.append("".join(t.text or "" for t in para.iter(W + "t")))
    return lines


def split_authors(text):
    people = []
    for part in text.split(", "):
        last, first = part.rsplit(" ", 1)
        people.append((last, first))
    return people


def is_volume(text):
    return re.match(r"^\d+(\([^)]+\))?:", text) is not None


def parse(line):
    body = line[:-1] if line.endswith(".") else line
    match = re.match(r"^(?P<a>.+?)\. (?P<y>\d{4})\. (?P<r>.+)$", body)
    if not match:
        raise ValueError(line)
    segs = match.group("r").split(". ")
    src = {
        "authors": split_authors(match.group("a")),
        "year": match.group("y"),
        "title": segs[0],
        "kind": "",
        "journal": "",
        "volume": "",
        "issue": "",
        "pages": "",
        "doi": "",
        "conference": "",
        "comments": "",
        "city": "",
        "publisher": "",
        "edition": "",
    }
    rest = segs[1:]
    if rest and rest[0].startswith("Di dalam:"):
        src["kind"] = "ConferenceProceedings"
        src["conference"] = rest[0][len("Di dalam: ") :]
        for piece in rest[1:]:
            if piece.startswith("hlm "):
                src["pages"] = piece[4:]
            elif piece.startswith("doi:"):
                src["doi"] = piece[4:]
            elif ": " in piece and not is_volume(piece):
                src["city"], src["publisher"] = piece.split(": ", 1)
            else:
                src["comments"] = piece
    elif any(is_volume(piece) for piece in rest):
        src["kind"] = "JournalArticle"
        src["journal"] = rest[0]
        for piece in rest[1:]:
            if piece.startswith("doi:"):
                src["doi"] = piece[4:]
            elif is_volume(piece):
                found = re.match(r"^(?P<v>\d+)(?:\((?P<i>[^)]+)\))?:(?P<p>.+)$", piece)
                src["volume"] = found.group("v")
                src["issue"] = found.group("i") or ""
                src["pages"] = found.group("p")
    else:
        src["kind"] = "Book"
        for piece in rest:
            if piece.startswith("Ed "):
                src["edition"] = piece[3:]
            elif piece.startswith("doi:"):
                src["doi"] = piece[4:]
            elif ": " in piece:
                src["city"], src["publisher"] = piece.split(": ", 1)
    return src


def rebuild(src):
    authors = ", ".join("%s %s" % person for person in src["authors"])
    bits = ["%s. %s. %s." % (authors, src["year"], src["title"])]
    if src["kind"] == "ConferenceProceedings":
        bits.append("Di dalam: %s." % src["conference"])
        if src["comments"]:
            bits.append(src["comments"] + ".")
        if src["city"]:
            bits.append("%s: %s." % (src["city"], src["publisher"]))
        if src["pages"]:
            bits.append("hlm %s." % src["pages"])
    elif src["kind"] == "Book":
        if src["edition"]:
            bits.append("Ed %s." % src["edition"])
        if src["city"]:
            bits.append("%s: %s." % (src["city"], src["publisher"]))
    else:
        volume = src["volume"]
        if src["issue"]:
            volume += "(%s)" % src["issue"]
        bits.append("%s. %s:%s." % (src["journal"], volume, src["pages"]))
    if src["doi"]:
        bits.append("doi:%s." % src["doi"])
    return " ".join(bits)


def main():
    lines = bibliography_lines()
    bad = 0
    for line in lines:
        src = parse(line)
        built = rebuild(src)
        if built != line:
            bad += 1
            print("MISMATCH", src["kind"], src["authors"][0][0])
            print(line)
            print(built)
            print("---")
    print("entries", len(lines), "mismatch", bad)


if __name__ == "__main__":
    main()
