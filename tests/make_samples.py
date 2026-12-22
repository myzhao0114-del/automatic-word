"""生成两份格式故意弄乱的样例：公文、本科论文。python tests/make_samples.py <输出目录>"""
import os
import random
import re
import sys

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

random.seed(1)
FONTS = ["宋体", "微软雅黑", "Calibri", "等线", "楷体"]


def messy(doc, text, size=None, bold=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    f = random.choice(FONTS)
    r.font.name = f
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), f)
    r.font.size = Pt(size or random.choice([10.5, 12, 14]))
    if bold is not None:
        r.font.bold = bold
    return p


GONGWEN = [
    ("××市人民政府办公室文件", 20, True),
    ("×政办发〔2026〕12号", 12, None),
    ("", None, None),
    ("关于进一步加强城市更新工作的通知", 18, True),
    ("各区人民政府，市政府各部门：", None, None),
    ("为贯彻落实国家和省关于实施城市更新行动的部署，推动城市高质量发展，经市政府同意，现就有关事项通知如下。", None, None),
    ("一、总体要求", 14, True),
    ("（一）指导思想", None, True),
    ("坚持以人民为中心的发展思想，统筹发展和安全，稳步推进城市更新，着力补齐短板、提升品质。", None, None),
    ("（二）基本原则", None, None),
    ("1.规划引领。坚持先规划后实施，严格落实国土空间规划，防止大拆大建。", None, None),
    ("2.民生优先。聚焦群众急难愁盼，优先实施老旧小区改造和公共服务设施补短板。", None, None),
    ("二、重点任务", None, False),
    ("（一）推进老旧小区改造", None, None),
    ("2026年计划改造老旧小区120个，惠及居民3.2万户。各区要建立项目清单，明确完成时限。", None, None),
    ("表1 2026年老旧小区改造计划", None, True),
    {"style": "Table Grid", "rows": [["区", "小区数（个）", "户数（户）", "完成时限"],
                                     ["东城区", "45", "12000", "2026年10月"],
                                     ["西城区", "38", "9800", "2026年11月"],
                                     ["合计", "83", "21800", ""]]},
    ("（二）完善基础设施", None, None),
    ("1.加快燃气、供水、排水等老旧管网更新改造。", None, None),
    ("2.补齐社区养老、托育、停车等设施短板", None, None),
    ("三、保障措施", None, None),
    ("各区、各部门要加强组织领导，细化工作方案，确保各项任务落到实处。", None, None),
    ("附件：1.城市更新重点项目清单", None, None),
    ("2.任务分工表", None, None),
    ("", None, None),
    ("××市人民政府办公室", None, None),
    ("2026年12月9日", None, None),
]

THESIS = [
    {"rows": [["学    院", "地理科学学院"], ["专    业", "地理信息科学"], ["姓    名", "张三"]]},
    ("基于遥感的城市热岛效应时空变化研究", 16, True),
    ("摘  要", 12, True),
    ("城市热岛效应是城市化进程中最显著的气候效应之一。本文以某市为研究区，利用2000—2025年Landsat影像反演地表温度，分析热岛强度的时空变化及其驱动因素。", None, None),
    ("关键词：城市热岛；地表温度；Landsat；时空变化", None, None),
    ("第1章 绪论", 14, True),
    ("1.1 研究背景", 12, True),
    ("随着城市化快速推进，城市下垫面性质发生显著改变，城市热环境问题日益突出。", None, None),
    ("1.2 国内外研究现状", 12, False),
    ("1.2.1 热岛效应的遥感监测", None, True),
    ("自20世纪70年代以来，热红外遥感被广泛用于城市热岛研究，形成了较为成熟的地表温度反演方法。", None, None),
    ("第2章 研究区与数据", None, True),
    ("2.1 研究区概况", None, None),
    ("研究区位于华北平原北部，属温带大陆性季风气候，年均气温12.5℃。", None, None),
    ("表2-1 数据来源", None, None),
    {"style": "Table Grid",
     "rows": [["数据名称", "时空范围", "", "来源"],
              ["", "时间", "分辨率", ""],
              ["Landsat 5/8 地表温度", "2000—2025", "30 m", "USGS"],
              ["MODIS 土地覆盖", "2001—2024", "500 m", "NASA"],
              ["气象站点数据", "2000—2025", "逐日", "国家气象科学数据中心"]],
     "merge": [((0, 0), (1, 0)), ((0, 1), (0, 2)), ((0, 3), (1, 3))]},
    ("根据表2-1，各数据统一重采样到 30 m。", None, None),
    {"style": "Table Grid", "rows": [["年份", "热岛面积（km²）"], ["2000", "35.2"], ["2025", "128.6"]]},
    ("表2-2 热岛面积变化", None, None),
    ("图2-1 研究区位置示意图", None, None),
    ("第3章 结论", None, None),
    ("本文分析了研究区热岛效应的时空变化，主要结论如下。", None, None),
    ("参考文献", None, True),
    ("[1] 张三, 李四. 城市热岛效应遥感研究进展[J]. 地理学报, 2020, 75(3): 1-12.", None, None),
    ("[2] Weng Q. Thermal infrared remote sensing for urban climate and environmental studies[J]. ISPRS Journal of Photogrammetry and Remote Sensing, 2009, 64(4): 335-344.", None, None),
    ("致  谢", None, None),
    ("感谢导师在论文写作过程中的悉心指导。", None, None),
]


def messy_table(doc, spec):
    rows = spec["rows"]
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    if spec.get("style"):
        t.style = spec["style"]
    for r, row in enumerate(rows):
        for c, txt in enumerate(row):
            cell = t.cell(r, c)
            cell.text = ""
            run = cell.paragraphs[0].add_run(txt)
            f = random.choice(FONTS)
            run.font.name = f
            run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), f)
            run.font.size = Pt(random.choice([9, 10.5, 12, 14]))
    for (r1, c1), (r2, c2) in spec.get("merge", []):
        a, b = t.cell(r1, c1), t.cell(r2, c2)
        keep = a.text
        m = a.merge(b)
        # 合并后 python-docx 会把两格文字拼起来，只留第一格
        for para in m.paragraphs[1:]:
            para._element.getparent().remove(para._element)
        if m.paragraphs[0].text != keep:
            for run in m.paragraphs[0].runs[1:]:
                run._element.getparent().remove(run._element)
    return t


def build(rows, path):
    doc = Document()
    for item in rows:
        if isinstance(item, dict):
            messy_table(doc, item)
        else:
            messy(doc, *item)
    doc.save(path)


# 英文样例：^{}上标 _{}下标 *斜体*；$公式$ 行内公式；内容为虚构示例
SCI = [
    ("Spatiotemporal changes of surface urban heat islands in a sample city", 14, None),
    ("San Zhang^{1,2}, Si Li^{1,*}", None, None),
    ("^{1} School of Geography, Example University, Example City 100000, China", None, None),
    ("^{2} Key Laboratory of Sample Science, Example Institute, China", None, None),
    ("* Corresponding author: sample@example.com", None, None),
    ("Abstract", 12, True),
    ("Urban heat islands affect energy use and health. Here we map land surface temperature from 2000-2025 and analyse its drivers.", None, None),
    ("Keywords: urban heat island; land surface temperature; Landsat", None, None),
    ("1. Introduction", 14, True),
    ("Surface urban heat islands have been widely studied [1,2]. Street trees such as *Platanus orientalis* cool the surface， but the effect varies.", None, None),
    ("2. Materials and methods", 12, None),
    ("2.1. Study area", None, True),
    ("The study area covers 120km of the river plain (Fig. 1). “Warm” pixels were defined with a threshold of $T>30$ and CO_{2} was not considered.", None, None),
    ("Figure 1. Location of the study area. (a) Regional setting and elevation; (b) land cover in 2025. The dashed line marks the administrative boundary of the sample city.", None, None),
    ("2.2. Heat island intensity", None, None),
    ("Heat island intensity was calculated as follows:", None, None),
    {"eq": "I=T_u-T_r", "no": "(1)"},
    ("where *T*_{u} and *T*_{r} are the urban and rural temperatures. Table 1 lists the data used in this study.", None, None),
    {"style": "Table Grid", "rows": [["Dataset", "Period", "Resolution"], ["Landsat 5/8", "2000–2025", "30 m"], ["MODIS land cover", "2001–2024", "500 m"]]},
    ("Table 1. Data used in this study.", None, None),
    ("3. Results", 12, True),
    ("Figure 2 shows that the heat island area increased from 35.2 to 128.6 km^{2}  over the study period [4].", None, None),
    ("Figure 2. Changes in heat island area", None, True),
    ("4. Discussion and conclusions", None, True),
    ("Our results agree with earlier work [3] and Figure 5 supports this view.", None, None),
    ("CRediT authorship contribution statement", None, True),
    ("San Zhang: Conceptualization, Writing. Si Li: Supervision.", None, None),
    ("Declaration of competing interest", None, True),
    ("The authors declare no competing interests.", None, None),
    ("Data availability", None, None),
    ("Data will be made available on request.", None, None),
    ("References", 14, True),
    ("[1] Author A, Author B. A sample article about urban heat. *Sample Journal*, 2020, 1: 1-12.", None, None),
    ("[2] Author C. Another sample article. *Sample Journal*, 2021, 2: 13-24.", None, None),
    ("[3] Author D. A third sample article with a deliberately long title so that the entry wraps to a second line. *Sample Journal*, 2022, 3: 25-36.", None, None),
]


def omath(tex, display=False):
    from docx.oxml import parse_xml
    ns = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
    parts = []
    for base, sub, plain in re.findall(r"(\w)_(\w)|([^_]+?)(?=\w_\w|$)", tex):
        if base:
            parts.append(f"<m:sSub><m:e><m:r><m:t>{base}</m:t></m:r></m:e><m:sub><m:r><m:t>{sub}</m:t></m:r></m:sub></m:sSub>")
        elif plain:
            parts.append(f"<m:r><m:t>{plain.replace('>', '&gt;')}</m:t></m:r>")
    x = f"<m:oMath {ns}>" + "".join(parts) + "</m:oMath>"
    return parse_xml(f"<m:oMathPara {ns}>{x.replace(' ' + ns, '')}</m:oMathPara>" if display else x)


def rich(doc, text, size=None, bold=None):
    p = doc.add_paragraph()
    f, sz = random.choice(["Calibri", "Arial", "Times New Roman", "Cambria"]), Pt(size or random.choice([10.5, 11, 12]))
    for m in re.finditer(r"\^\{(.+?)\}|_\{(.+?)\}|\*(\S[^*]*?)\*|\$(.+?)\$|([^$^_*]+|.)", text):
        sup, sub, it, eq, plain = m.groups()
        if eq:
            p._p.append(omath(eq))
            continue
        r = p.add_run(sup or sub or it or plain)
        r.font.name, r.font.size = f, sz
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        if re.search("[“”–]", text):  # 模拟中文输入法打的弯引号：按宋体显示
            r._element.rPr.rFonts.set(qn("w:hint"), "eastAsia")
        if sup:
            r.font.superscript = True
        if sub:
            r.font.subscript = True
        r.font.italic = True if it else None
        if bold is not None:
            r.font.bold = bold
    return p


def build_sci(path):
    doc = Document()
    for item in SCI:
        if isinstance(item, dict) and "eq" in item:
            p = doc.add_paragraph()
            p.add_run("\t")
            p._p.append(omath(item["eq"]))
            p.add_run("\t" + item["no"])
        elif isinstance(item, dict):
            messy_table(doc, item)
        else:
            rich(doc, *item)
    doc.save(path)


if __name__ == "__main__":
    out = sys.argv[1]
    os.makedirs(out, exist_ok=True)
    build(GONGWEN, os.path.join(out, "样例_公文_格式凌乱.docx"))
    build(THESIS, os.path.join(out, "样例_论文_格式凌乱.docx"))
    build_sci(os.path.join(out, "样例_SCI_格式凌乱.docx"))
    print("ok", out)
