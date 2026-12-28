"""Local test input and saved OOXML checks. Requires python-docx."""
import sys
from io import BytesIO
from zipfile import ZipFile
from lxml import etree as ET
from docx import Document
from docx.enum.section import WD_SECTION
from docx.shared import Cm
from base64 import b64decode
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def image(paragraph):
    pixel = b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")
    paragraph.add_run("开头图片")
    paragraph.add_run().add_picture(BytesIO(pixel), width=Cm(1))
    paragraph.add_run("图片结束")

def make(path):
    doc = Document()
    doc.add_paragraph("开头甲乙丙丁结束")
    image(doc.add_paragraph())
    doc.add_paragraph("开头批注测试结束")
    doc.add_paragraph("正文 A/B")
    doc.add_paragraph("资料版本编号12345678")
    doc.add_paragraph("样式检查")
    image(doc.add_table(rows=1,cols=1).cell(0,0).paragraphs[0])
    doc.sections[0].header.paragraphs[0].text = "原始页眉"
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_paragraph("第二节")
    doc.save(path)

def reviews(path):
    doc = Document()
    for i in range(205):
        p = doc.add_paragraph()
        ins = OxmlElement("w:ins")
        for k, v in {"id":str(i+1), "author":"Fixture", "date":"2024-01-01T00:00:00Z"}.items():
            ins.set(qn("w:"+k), v)
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = "修改记录"+str(i+1)
        r.append(t)
        ins.append(r)
        p._p.append(ins)
    doc.save(path)

def verify(path):
    with ZipFile(path) as z:
        assert z.testzip() is None
        root = ET.fromstring(z.read("word/document.xml"))
        ns = root.nsmap
        for name, count in [("drawing",2),("footnoteReference",1),("commentReference",1),("del",0),("ins",0)]:
            assert len(root.xpath("//w:"+name,namespaces=ns)) == count, name
        assert "保留脚注" in z.read("word/footnotes.xml").decode()
        assert "保留批注" in z.read("word/comments.xml").decode()
        for tag in ["footnote","comment"]:
            rid = root.xpath("//w:"+tag+"Reference/@w:id",namespaces=ns)[0]
            part = ET.fromstring(z.read("word/"+tag+"s.xml"))
            assert part.xpath("//w:"+tag+"[@w:id='"+rid+"']",namespaces=ns)
        eqs = root.xpath("//m:oMath",namespaces=ns)
        assert len(eqs)==4
        for eq in eqs[:2]:
            assert eq.xpath(".//m:num//m:t/text()",namespaces=ns)==["1"]
            assert eq.xpath(".//m:den//m:t/text()",namespaces=ns)==["2"]
        for eq in eqs[2:]:
            assert eq.xpath(".//m:sup//m:t/text()",namespaces=ns)==["2"]
        print("DOCX: 2 drawings, linked note and comment, correct fractions and exponents")
    doc = Document(path)
    assert [s.header.paragraphs[0].text for s in doc.sections]==["第一节新页眉","原始页眉"]
    assert len(doc.inline_shapes)==2
    for shape in doc.inline_shapes:
        assert doc.part.related_parts[shape._inline.graphic.graphicData.pic.blipFill.blip.embed].blob
    assert doc.paragraphs[3].text=="正文 A除以B"
    assert doc.paragraphs[4].text.endswith("追加内容")

def deck(path):
    with ZipFile(path) as z:
        root = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        cells = root.xpath('//*[local-name()="tc"]')
        assert len(cells)==4
        assert cells[0].xpath('.//*[local-name()="srgbClr"]/@val').count("FF0033")>0
        for c in cells[1:]:
            assert "FF0033" not in c.xpath('.//*[local-name()="srgbClr"]/@val')
        print("PPTX: only requested cell coloured")

{"make":make,"verify":verify,"reviews":reviews,"deck":deck}[sys.argv[1]](sys.argv[2])
