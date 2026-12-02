# -*- coding: utf-8 -*-
"""Check the IPB bibliography stylesheet against the current daftar pustaka."""
import re
from lxml import etree

from importlib.machinery import SourceFileLoader

uji = SourceFileLoader(
    "uji_sumber",
    r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\_uji_sumber.py",
).load_module()

NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
XSL = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\IPB-NamaTahun.xsl"


def person(parent, last, first):
    node = etree.SubElement(parent, "{%s}Person" % NS)
    etree.SubElement(node, "{%s}Last" % NS).text = last
    etree.SubElement(node, "{%s}First" % NS).text = first


def source_xml(src, parent):
    node = etree.SubElement(parent, "{%s}Source" % NS)
    etree.SubElement(node, "{%s}SourceType" % NS).text = src["kind"]
    author = etree.SubElement(node, "{%s}Author" % NS)
    inner = etree.SubElement(author, "{%s}Author" % NS)
    names = etree.SubElement(inner, "{%s}NameList" % NS)
    for last, first in src["authors"]:
        person(names, last, first)
    etree.SubElement(node, "{%s}Title" % NS).text = src["title"]
    etree.SubElement(node, "{%s}Year" % NS).text = src["year"]
    if src["kind"] == "JournalArticle":
        etree.SubElement(node, "{%s}JournalName" % NS).text = src["journal"]
        etree.SubElement(node, "{%s}Volume" % NS).text = src["volume"]
        if src["issue"]:
            etree.SubElement(node, "{%s}Issue" % NS).text = src["issue"]
        etree.SubElement(node, "{%s}Pages" % NS).text = src["pages"]
    elif src["kind"] == "ConferenceProceedings":
        etree.SubElement(node, "{%s}ConferenceName" % NS).text = src["conference"]
        if src["comments"]:
            etree.SubElement(node, "{%s}Comments" % NS).text = src["comments"]
        if src["city"]:
            etree.SubElement(node, "{%s}City" % NS).text = src["city"]
            etree.SubElement(node, "{%s}Publisher" % NS).text = src["publisher"]
        if src["pages"]:
            etree.SubElement(node, "{%s}Pages" % NS).text = src["pages"]
    else:
        if src["edition"]:
            etree.SubElement(node, "{%s}Edition" % NS).text = src["edition"]
        if src["city"]:
            etree.SubElement(node, "{%s}City" % NS).text = src["city"]
            etree.SubElement(node, "{%s}Publisher" % NS).text = src["publisher"]
    if src["doi"]:
        etree.SubElement(node, "{%s}StandardNumber" % NS).text = src["doi"]
    return node


def text_of(html_tree):
    return [re.sub(r"\s+", " ", "".join(p.itertext())).strip() for p in html_tree.xpath("//p")]


def main():
    lines = uji.bibliography_lines()
    sources = [uji.parse(line) for line in lines]
    bib = etree.Element("{%s}Bibliography" % NS)
    for src in sources:
        source_xml(src, bib)
    transform = etree.XSLT(etree.parse(XSL))
    result = transform(bib)
    got = text_of(result.getroot())
    print("bibliography", len(got))
    for expected, actual in zip(sorted(lines), got):
        if expected != actual:
            print("MISMATCH")
            print(expected)
            print(actual)
            print("---")
    if got == sorted(lines):
        print("bibliography match")

    # one parenthetical, one et al., one suppressed, one pair
    lei = next(s for s in sources if s["authors"][0][0] == "Lei")
    chen = next(s for s in sources if s["authors"][0][0] == "Chen")
    barnwal = next(s for s in sources if s["authors"][0][0] == "Barnwal")
    nakajima = next(s for s in sources if s["authors"][0][0] == "Nakajima")

    def cite_doc(items, suppress=False):
        root = etree.Element("{%s}Citation" % NS)
        for src in items:
            node = etree.SubElement(root, "{%s}Citation" % NS)
            source_xml(src, node)
            if suppress:
                etree.SubElement(node, "{%s}NoAuthor" % NS)
        return root

    samples = [
        (cite_doc([lei]), "(Lei et al. 2018)"),
        (cite_doc([chen]), "(Chen dan Guestrin 2016)"),
        (cite_doc([nakajima], suppress=True), "(1988)"),
        (cite_doc([chen, barnwal]), "(Chen dan Guestrin 2016; Barnwal et al. 2022)"),
    ]
    for doc, expected in samples:
        html = transform(doc)
        actual = re.sub(r"\s+", " ", "".join(html.getroot().itertext())).strip()
        print("OK" if actual == expected else "BAD", actual, "||", expected)


if __name__ == "__main__":
    main()
