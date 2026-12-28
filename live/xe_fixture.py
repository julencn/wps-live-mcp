"""Build or verify an index-marked Writer regression fixture. Requires python-docx."""
import sys
from zipfile import ZipFile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree as ET

def field(p, code, result=None):
    def marker(kind):
        node = OxmlElement("w:fldChar")
        node.set(qn("w:fldCharType"), kind)
        p.add_run()._r.append(node)
    marker("begin")
    node = OxmlElement("w:instrText")
    node.set(qn("xml:space"), "preserve")
    node.text = " " + code + " "
    p.add_run()._r.append(node)
    if result is not None:
        marker("separate")
        p.add_run(result)
    marker("end")

def build(path):
    doc = Document()
    p = doc.add_paragraph("索引前文")
    field(p, 'XE "细胞分割"')
    p.add_run("索引后文")
    doc.add_paragraph("普通段落，用于测试格式。")
    doc.add_paragraph("这里添加批注。")
    doc.add_paragraph("这里添加脚注。")
    doc.add_paragraph("计算式为[公式]。")
    doc.add_paragraph("参见[引用]。")
    p = doc.add_paragraph("文献前文")
    field(p, 'ADDIN ZOTERO_ITEM CSL_CITATION {}', "[38]")
    p.add_run("文献后文")
    p = doc.add_paragraph("链接前文")
    field(p, 'HYPERLINK "https://example.org/"', "链接正文")
    p.add_run("链接后文")
    doc.add_paragraph("图 1 结构示意")
    doc.save(path)

def verify(path):
    with ZipFile(path) as z:
        assert z.testzip() is None
        root = ET.fromstring(z.read("word/document.xml"))
        ns = {"w": root.nsmap["w"]}
        codes = " ".join(root.xpath("//w:instrText/text()", namespaces=ns))
        for needle in ["XE ", "细胞分割", "ZOTERO_ITEM", "HYPERLINK", "example.org", "REF ", "SEQ "]:
            assert needle in codes, (needle, codes)
        visible = "".join(root.xpath("//w:t[not(ancestor::w:del)]/text()", namespaces=ns))
        for value in ["[38]", "链接正文", "左侧文字", "右侧文字", "正常段落", "文献右侧", "链接右侧"]:
            assert value in visible, value
        assert len(root.xpath("//w:fldChar[@w:fldCharType='begin']", namespaces=ns)) == len(root.xpath("//w:fldChar[@w:fldCharType='end']", namespaces=ns))
        print("DOCX checked: index, citation, hyperlink, caption and reference preserved")

if __name__ == "__main__":
    {"build": build, "verify": verify}[sys.argv[1]](sys.argv[2])
