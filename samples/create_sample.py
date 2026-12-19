"""Create an isolated, synthetic navigation fixture without automating Word."""
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


def node(tag, **attrs):
    item = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        item.set(qn("w:" + key), str(value))
    return item


def outline(doc):
    root = doc.part.numbering_part.element
    definition = node("abstractNum", abstractNumId=42)
    definition.append(node("multiLevelType", val="multilevel"))
    for i in range(3):
        level = node("lvl", ilvl=i)
        level.append(node("start", val=1))
        level.append(node("numFmt", val="decimal"))
        level.append(node("pStyle", val=doc.styles[f"Heading {i+1}"].style_id))
        level.append(node("suff", val="space"))
        level.append(node("lvlText", val=".".join("%" + str(j+1) for j in range(i+1))))
        level.append(node("lvlJc", val="left"))
        definition.append(level)
    root.insert(root.index(root.find(qn("w:num"))), definition)
    instance = node("num", numId=42)
    instance.append(node("abstractNumId", val=42))
    root.append(instance)


def build():
    doc = Document()
    doc.core_properties.title = "Word 导航临时验证文档"
    doc.core_properties.author = "导航测试"
    doc.core_properties.comments = ""
    for i, size in enumerate([12, 16, 14, 12]):
        style = doc.styles[f"Heading {i}" if i else "Normal"]
        style.font.name = "Times New Roman"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(0, 0, 0)
        fonts = style.element.get_or_add_rPr().rFonts
        for a in list(fonts.attrib):
            if "theme" in a.lower():
                del fonts.attrib[a]
        fonts.set(qn("w:eastAsia"), "微软雅黑" if i else "宋体")
        style.paragraph_format.space_before = Pt(6 if i else 0)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.line_spacing = 1.1
    outline(doc)

    def write(p, *parts):
        for part in parts:
            if isinstance(part, str):
                p.add_run(part)
            else:
                text, colour = part
                p.add_run(text)._r.get_or_add_rPr().append(node("highlight", val=colour))

    def heading(level, *parts):
        p = doc.add_paragraph(style=f"Heading {level}")
        num = p._p.get_or_add_pPr().get_or_add_numPr()
        num.get_or_add_ilvl().val = level - 1
        num.get_or_add_numId().val = 42
        write(p, *parts)

    heading(1, "监测设备联调记录")
    doc.add_paragraph("Word 导航临时验证文档。文中站点、设备和记录均为虚构示例。")
    heading(2, "装备成果")
    heading(3, ("洪涝", "yellow"), "监测装备")
    doc.add_paragraph("河岸站同步记录桥下水位和路面积水深度。")
    heading(3, ("分布式", "yellow"), "光纤声波", ("传感器", "green"))
    doc.add_paragraph("两组传感器分别采集道路两侧的振动信号。")
    heading(3, "城市内涝", ("预警", "cyan"))
    doc.add_paragraph("值班人员根据模拟水位变化核对告警时间。")
    heading(3, "雨量站校核")
    write(doc.add_paragraph(), "保留", ("原始记录", "yellow"), "，供下一次对照。")
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "试验点甲"
    write(table.cell(0, 1).paragraphs[0], ("等待复查", "magenta"))
    stations = ["北岸", "东堤", "西桥", "南湖", "云溪", "林港", "丰泽"]
    checks = ["供电检查", "通信链路", "水位复核", "流量采集", "雨量站校核", "数据归档", "作业交接"]
    for k, region in enumerate(stations):
        heading(2, region + "试验区")
        for j, name in enumerate(checks):
            if (k, j) == (2, 4):
                heading(3, ("雨量站校核", "yellow"))
            elif (k, j) == (4, 1):
                heading(3, "云溪试验区多站点通信链路与强降雨期间异步采集记录的", ("一致性复查", "red"))
            elif (k, j) == (6, 6):
                heading(3, ("作业", "cyan"), "交接")
            else:
                heading(3, name)
            doc.add_paragraph(f"{region}站第{j+1}组记录已交由值班人员核对。")
    return doc


if __name__ == "__main__":
    target = Path(__file__).with_name("NavTrial.docx")
    if target.exists():
        raise SystemExit("NavTrial.docx 已存在。请先将原样本移至其他位置。")
    build().save(target)
    check = Document(target)
    headings = [p for p in check.paragraphs if p.style.name.startswith("Heading ")]
    marked = [p for p in headings if p._p.xpath(".//w:highlight")]
    assert len(headings) == 62 and len(marked) == 6
    assert all(p._p.pPr.numPr.numId.val == 42 for p in headings)
    for p in marked:
        print(headings.index(p) + 1, p.text, p._p.xpath(".//w:highlight/@w:val"))
