"""Write the document that live.mjs rewrites. usage: python3 fixture.py out.docx"""
import sys

import docx

d = docx.Document()
d.add_paragraph("空间组学方法研究测试稿", style="Title")
for h, n in (("1 引言", 2), ("2 方法", 3), ("3 结果", 3), ("4 讨论", 2)):
    d.add_heading(h, 1)
    for i in range(n):
        d.add_paragraph(f"{h[2:]}第{i + 1}段。" + "空间转录组技术使细胞状态研究进入原位分辨率，Spatial transcriptomics 数据的整合分析有助于理解肿瘤微环境。" * 3)
    d.add_heading(h[0] + ".1 小节", 2)
    d.add_paragraph(f"{h[2:]}小节正文，用于目录与样式测试。")
d.save(sys.argv[1])
