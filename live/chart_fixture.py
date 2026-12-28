"""Build a PPTX with a real embedded workbook without calling WPS chart APIs.
Run with python-pptx (test dependency only)."""
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Cm
import sys

if sys.argv[1] == "--check":
    from io import BytesIO
    from zipfile import ZipFile
    from lxml import etree as ET
    with ZipFile(sys.argv[2]) as archive:
        assert archive.testzip() is None
        names = [n for n in archive.namelist() if n.startswith("ppt/embeddings/") and n.endswith(".xlsx")]
        assert len(names) == 1
        with ZipFile(BytesIO(archive.read(names[0]))) as book:
            assert book.testzip() is None
            root = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
            cells = {c.get("r"):c.findtext("{*}v") for c in root.findall(".//{*}c")}
            assert (cells["B2"],cells["B3"]) == ("12","15")
        print("Verified embedded workbook values, B2=12 B3=15")
    sys.exit(0)

p = Presentation()
s = p.slides.add_slide(p.slide_layouts[6])
data = CategoryChartData()
data.categories = ["A", "B"]
data.add_series("count", (12, 15))
s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(1), Cm(3), Cm(11), Cm(8), data)
s.shapes.add_textbox(Cm(1), Cm(1), Cm(15), Cm(1)).text = "可编辑的普通文本"
p.save(sys.argv[1])
