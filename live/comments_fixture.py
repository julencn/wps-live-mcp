"""Create synthetic Writer input and audit the saved comments independently of WPS."""
import sys
from zipfile import ZipFile
from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET
from xe_fixture import field


def build(path):
    doc = Document()
    for text in ["甲关键词乙", "整段旧文字", "跨右边界后文", "跨左边界后文", "注释待删文字",
                 "前段双侧跨越后段", "无修订局部改写", "无修订整段词", "独立保留段"]:
        doc.add_paragraph(text)
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "单元格原词末尾"
    p = doc.add_paragraph("文献")
    field(p, "ADDIN ZOTERO_ITEM CSL_CITATION {}", "[38]")
    p.add_run("待删")
    for text in ["批量重重", "无修订右边界之外", "单字甲乙", "两次原文改写", "保留第一处和第二处结尾",
                 "图标示例😀继续", "完整旧段落", "结尾不变"]:
        doc.add_paragraph(text)
    doc.save(path)


def verify(path, action, count):
    with ZipFile(path) as z:
        assert z.testzip() is None
        doc = ET.fromstring(z.read("word/document.xml"))
        comments = ET.fromstring(z.read("word/comments.xml"))
        ids = lambda root, key: sorted(n.get(qn("w:id")) for n in root.iter(qn("w:"+key)))
        refs = ids(doc, "commentReference")
        starts = ids(doc, "commentRangeStart")
        assert len(set(refs)) == len(refs) == count
        assert refs == ids(comments, "comment")
        assert starts == ids(doc, "commentRangeEnd")
        assert len(starts) == len(set(starts)) and set(starts) <= set(refs)
        def note_map(root):
            return {n.get(qn("w:id")): ("".join(x.text or "" for x in n.iter(qn("w:t"))),
                      n.get(qn("w:author")), n.get(qn("w:initials")), n.get(qn("w:date")))
                    for n in root.iter(qn("w:comment"))}
        bodies = note_map(comments)
        with ZipFile(path.removesuffix(action+".docx")+"original.docx") as base:
            originals = note_map(ET.fromstring(base.read("word/comments.xml")))
        assert sorted(bodies.values()) == sorted(originals.values())
        points = {bodies[k][0] for k in set(refs)-set(starts)}
        assert points == ({"审阅-5","审阅-10"} if action == "accept" else set()), points
        # Check the visible text physically enclosed by each ID after save.
        opened, marked = set(), {v[0]: "" for v in bodies.values()}
        for n in doc.iter():
            if n.tag == qn("w:commentRangeStart"):
                opened.add(n.get(qn("w:id")))
            elif n.tag == qn("w:commentRangeEnd"):
                opened.remove(n.get(qn("w:id")))
            elif n.tag == qn("w:t") and not any(a.tag==qn("w:del") for a in n.iterancestors()):
                for k in opened:
                    marked[bodies[k][0]] += n.text or ""
        assert not opened
        new = action in ("tracked","accept")
        for i, old, replacement in [(13,"甲","新"),(15,"第一处","新段"),(16,"第二处","文字")]:
            assert marked["审阅-"+str(i)] == (replacement if new else old), marked
        codes = lambda key: "".join(n.text or "" for n in doc.iter(qn("w:"+key)))
        assert ("ZOTERO_ITEM" in codes("instrText")) == (action in ("original", "reject"))
        assert ("ZOTERO_ITEM" in codes("delInstrText")) == (action == "tracked")
        for key in ["ins", "del"]:
            assert bool(list(doc.iter(qn("w:"+key)))) == (action == "tracked")
        print(action, len(refs), "comments and references,", len(starts), "paired ranges")


if __name__ == "__main__":
    op, file = sys.argv[1:3]
    if op == "build":
        build(file)
    else:
        verify(file, op, int(sys.argv[3]))
