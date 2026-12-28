"""Independent files + serialized OOXML checks for the 1.3.4 regressions."""
from pathlib import Path
import sys, zipfile, xml.etree.ElementTree as E
op, filename=sys.argv[1:]
path=Path(filename)
assert '测试' in path.name
if op=='writer':
    from docx import Document
    d=Document()
    for value in ['甲方意见','乙方意见','本月付100元。','请在周五下午交稿。','看图2结果','甲单字乙','图12 方法说明','此处占位词后接说明。','结尾段。','参见[引用]。']:
        d.add_paragraph(value)
    d.save(path)
elif op=='slides':
    from pptx import Presentation
    from pptx.util import Cm
    deck=Presentation()
    for i in range(3):
        s=deck.slides.add_slide(deck.slide_layouts[6])
        s.shapes.add_textbox(Cm(1),Cm(1),Cm(16),Cm(2)).text=['VisibleAlpha','HiddenSecret','VisibleBeta'][i]
        if i: continue
        t=s.shapes.add_table(3,3,Cm(1),Cm(4),Cm(20),Cm(6)).table
        t.cell(0,0).merge(t.cell(0,1))
        t.cell(0,0).text='合并内容'
        t.cell(1,2).merge(t.cell(2,2))
        t.cell(1,2).text='竖向合并'
        t.cell(1,0).text=t.cell(2,0).text='相同'
    deck.save(path)
elif op=='verify':
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None
        if path.suffix=='.docx':
            d=E.fromstring(z.read('word/document.xml'))
            assert len(d.findall('.//{*}tr'))==2
            for key in ['commentReference','commentRangeStart','commentRangeEnd']:
                assert len(d.findall('.//{*}'+key))==7,key
            assert len(d.findall('.//{*}oMath'))==1
            paras=[''.join(t.text or '' for t in p.findall('.//{*}t')) for p in d.findall('.//{*}body/{*}p')]
            assert paras[9]=='参见图1。',paras
            assert any(' REF ' in f.text for f in d.findall('.//{*}instrText'))
            assert not d.findall('.//{*}del') and not d.findall('.//{*}ins')
        elif path.suffix=='.pptx':
            d=E.fromstring(z.read('ppt/slides/slide1.xml'))
            texts=[''.join(c.itertext())for c in d.findall('.//{*}tc')]
            assert texts==['新合并内容','','','独立重写','','上下合并','独立重写','',''],texts
            assert b'BADA55' in z.read('ppt/slides/slide1.xml').upper()
            assert E.fromstring(z.read('ppt/slides/slide2.xml')).get('show')=='0'
        else:
            d=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
            cells={c.get('r'):c for c in d.findall('.//{*}c')}
            assert cells['A1'].get('t','n')=='n' and cells['B1'].get('t')=='b'
            assert cells['E1'].get('t','n')=='n' and cells['D1'].find('{*}f') is not None
