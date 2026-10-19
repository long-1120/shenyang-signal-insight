# -*- coding: utf-8 -*-
"""
build_report.py —— 生成《波尔图出租车轨迹数据质量分析报告》Word
结构参照《沈阳移动信令数据质量分析报告》：封面/文档信息/修订/阅读说明/目录 + 10 章 + 附录 A–D。
数字取自 _cache/dq_facts.json（compute_dq.py 计算）。
"""
import json
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT as TAL, WD_ALIGN_VERTICAL as VA
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import taxi_common as tc

# ------------------------------------------------------------ 常量
HEI, SONG, EN = "黑体", "宋体", "Times New Roman"
BLACK = RGBColor(0, 0, 0)
GRAY_TXT = RGBColor(0x40, 0x40, 0x40)
IMG = tc.IMAGE_DIR
F = json.load(open(tc.THIS_DIR / "_cache" / "dq_facts.json", encoding="utf-8"))

doc = Document()

# 页面 A4 + 2.5cm
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Cm(2.5)

# ------------------------------------------------------------ 辅助
def set_run(run, cn=SONG, en=EN, size=12, bold=False, color=BLACK):
    run.font.name = en
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    rf.set(qn("w:eastAsia"), cn)
    rf.set(qn("w:ascii"), en)
    rf.set(qn("w:hAnsi"), en)

def para(text="", cn=SONG, size=12, bold=False, align=AL.JUSTIFY,
         indent_chars=0, line=1.5, before=0, after=0, color=BLACK):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(before); pf.space_after = Pt(after)
    if indent_chars:
        pf.first_line_indent = Pt(size * indent_chars)
    if text:
        set_run(p.add_run(text), cn=cn, size=size, bold=bold, color=color)
    return p

def h(text, level=1):
    sizes = {1: 16, 2: 14, 3: 12}
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.space_before = Pt(14 if level == 1 else 11)
    p.paragraph_format.space_after = Pt(6 if level == 1 else 5)
    p.paragraph_format.keep_with_next = True
    set_run(p.add_run(text), cn=HEI, size=sizes[level], bold=True, color=BLACK)
    return p

def caption(text):
    p = para(text, cn=SONG, size=10.5, align=AL.CENTER, line=1.0,
             before=3, after=8)
    return p

def fig(fname, cap, width=14.8):
    p = doc.add_paragraph(); p.alignment = AL.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(IMG / fname), width=Cm(width))
    caption(cap)

def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)

def cell_text(cell, text, bold=False, align="l", size=10.5, fill=None):
    # 注意 OOXML 顺序：shd 必须在 vAlign 之前，故先加底纹再设垂直对齐
    if fill:
        shade(cell, fill)
    cell.vertical_alignment = VA.CENTER
    p = cell.paragraphs[0]
    p.alignment = {"l": AL.LEFT, "c": AL.CENTER, "r": AL.RIGHT}[align]
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(2)
    set_run(p.add_run(str(text)), cn=SONG, size=size, bold=bold)

def table(headers, rows, aligns=None, cap=None, widths=None, size=10.5):
    if cap:
        para(cap, cn=SONG, size=10.5, bold=True, align=AL.CENTER,
             line=1.0, before=8, after=3)
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = TAL.CENTER
    t.autofit = False
    aligns = aligns or ["c"] + ["l"] * (len(headers) - 1)
    for i, htext in enumerate(headers):
        cell_text(t.rows[0].cells[i], htext, bold=True, align="c",
                  size=size, fill="D9D9D9")
    # 表头跨页重复
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        fill = "F2F2F2" if ri % 2 == 1 else None
        for i, v in enumerate(row):
            cell_text(cells[i], v, align=aligns[i], size=size, fill=fill)
        # 行不跨页
        rpr = t.rows[-1]._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); rpr.append(cs)
    if widths:
        for i, w in enumerate(widths):
            for r in t.rows:
                r.cells[i].width = Cm(w)
    return t

def add_toc():
    p = doc.add_paragraph()
    run = p.add_run()
    fb = OxmlElement("w:fldChar"); fb.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "complete")
    it.text = 'TOC \\o "1-2" \\h \\z \\u'
    fs = OxmlElement("w:fldChar"); fs.set(qn("w:fldCharType"), "separate")
    fe = OxmlElement("w:fldChar"); fe.set(qn("w:fldCharType"), "end")
    run._r.append(fb); run._r.append(it); run._r.append(fs)
    run2 = p.add_run("（请在 Word 中按 F9 或右键“更新域”生成目录）")
    set_run(run2, size=10.5, color=GRAY_TXT)
    p.add_run()._r.append(fe)

def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

# Heading 样式改黑体黑色
for lvl, sz in [(1, 16), (2, 14), (3, 12)]:
    st = doc.styles[f"Heading {lvl}"]
    st.font.name = EN; st.font.size = Pt(sz); st.font.bold = True
    st.font.color.rgb = BLACK
    st.element.rPr.rFonts.set(qn("w:eastAsia"), HEI)
# Normal 样式
ns = doc.styles["Normal"]
ns.font.name = EN; ns.font.size = Pt(12)
ns.element.rPr.rFonts.set(qn("w:eastAsia"), SONG)

# ============================================================ 封面
para("文档编号：TAXI-DQ-2026-001", size=11, align=AL.RIGHT, line=1.0, after=2)
para("密　　级：内部", size=11, align=AL.RIGHT, line=1.0, after=30)
para("DATA QUALITY ASSESSMENT REPORT", cn=EN, size=14, bold=True,
     align=AL.CENTER, line=1.0, after=10)
para("波尔图出租车轨迹数据", size=26, bold=True, align=AL.CENTER, line=1.2, after=4)
para("数据质量分析报告", size=22, bold=True, align=AL.CENTER, line=1.2, after=12)
para("Data Quality Assessment of Porto Taxi Trajectory Sample "
     "(train_100k, ECML/PKDD 2015)", cn=EN, size=11,
     align=AL.CENTER, line=1.0, after=30)

cover_rows = [
    ["数据集名称", "波尔图出租车轨迹样本（train_100k，公开脱敏）"],
    ["数据时间", "2013-07-01 至 07-21（葡萄牙里斯本夏令时）"],
    ["评估对象", "train_100k.csv 原始文件及加工结果（DWD/DIM/ADS）"],
    ["报告版本", "V1.0"],
    ["编制单位", "数据分析组"],
    ["编制日期", "2026 年 10 月 19 日"],
]
t = doc.add_table(rows=0, cols=2); t.style = "Table Grid"; t.alignment = TAL.CENTER
for k, v in cover_rows:
    cells = t.add_row().cells
    cell_text(cells[0], k, bold=True, align="c", fill="F2F2F2")
    cell_text(cells[1], v, align="l")
    cells[0].width = Cm(4.2); cells[1].width = Cm(11.8)
para("", after=30)
para("数据分析组", size=12, align=AL.CENTER, line=1.0, after=2)
para("二〇二六年十月", size=12, align=AL.CENTER, line=1.0)
page_break()

# ============================================================ 文档信息
h("文 档 信 息", 1)
table(["项目", "内容"], [
    ["文档名称", "波尔图出租车轨迹数据质量分析报告"],
    ["文档编号", "TAXI-DQ-2026-001"],
    ["版 本 号", "V1.0"],
    ["密　　级", "内部"],
    ["评估数据", "train_100k.csv（ECML/PKDD 2015 出租车轨迹 100k 子集）"],
    ["编　　制", "数据分析组"],
    ["审　　核", ""], ["批　　准", ""],
    ["发布日期", "2026-10-19"],
], aligns=["c", "l"], widths=[4.2, 11.8], size=10.5)
para("", after=6)
h("修订记录", 2)
table(["版本", "日期", "修订说明", "修订人"], [
    ["V1.0", "2026-10-19",
     "首次发布。汇总 D1—D6 全部 16 项质量检查、清洗与流水线结果、样本代表性评估及图表复核结论。",
     "数据分析组"],
], aligns=["c", "c", "l", "c"], widths=[1.8, 2.4, 9.2, 2.6], size=10.5)
para("", after=6)
h("阅读说明", 2)
para("本报告中的数字均由脚本（compute_dq.py 及 D1—D6）从 train_100k.csv 计算得出，"
     "并通过代码把图表数值读回与中间结果核对；如正文与源图表存在出入，以正文和表格为准（图表复核见附录 C）。",
     indent_chars=2)
para("质量状态分为“通过”“警告”“不通过”三级，判定标准见 1.3 节；检查编号 DQ-01 至 DQ-16 与稽核表一一对应。",
     indent_chars=2)
para("时间均为葡萄牙里斯本本地时间（数据时段为 7 月，夏令时 UTC+1）。百分比一般取整数或保留一位小数，"
     "小于 1% 的比例保留到第一位有效数字，不写作“0.0%”。", indent_chars=2)
para("数据中的车辆、行程标识均为公开数据集的编号，不涉及个人隐私；本报告仅限项目组内部使用，未经许可不得外传。",
     indent_chars=2)
page_break()

# ============================================================ 目录
h("目　　录", 1)
add_toc()
page_break()

# ----- 正文进入新节，页码从 1 开始
new = doc.add_section(WD_SECTION.NEW_PAGE)
new.page_width, new.page_height = Cm(21.0), Cm(29.7)
new.top_margin = new.bottom_margin = new.left_margin = new.right_margin = Cm(2.5)
new.footer.is_linked_to_previous = False
fp = new.footer.paragraphs[0]; fp.alignment = AL.CENTER
run = fp.add_run()
fb = OxmlElement("w:fldChar"); fb.set(qn("w:fldCharType"), "begin")
it = OxmlElement("w:instrText"); it.text = "PAGE"
fe = OxmlElement("w:fldChar"); fe.set(qn("w:fldCharType"), "end")
run._r.append(fb); run._r.append(it); run._r.append(fe)
set_run(run, size=10.5)
# 页码重启为 1
ppr = new._sectPr
pnt = OxmlElement("w:pgNumType"); pnt.set(qn("w:start"), "1"); ppr.append(pnt)

# ============================================================ 1 报告概述
h("1　报告概述", 1)
h("1.1　编制目的", 2)
para("公开数据集 train_100k 记录了葡萄牙波尔图出租车 2013 年 7 月上中旬的 10 万趟载客轨迹。"
     "在开展轨迹挖掘、候客停留识别和运营规律分析之前，必须先回答三个问题：数据能不能用、能用在什么范围、"
     "使用之前要做哪些处理。", indent_chars=2)
para("项目组按照“先验收、后分析”的原则开展系统性质量评估，目的有三：一是从完整性、规范性、唯一性、"
     "一致性、准确性、时效性和代表性七个维度逐项识别问题，并给出可复核的量化证据；二是记录每个问题的处理决定"
     "和清洗结果，确保后续分析口径可追溯、结果可复现；三是明确数据的适用边界，为“能回答什么、不能回答什么”"
     "提供依据。", indent_chars=2)

h("1.2　评估范围", 2)
para("评估对象为原始文件 train_100k.csv，以及评估过程中加工产生的明细层（DWD）、维度层（DIM）和应用层（ADS）"
     "结果，详见表 1-1。原始数据的时间跨度为 2013 年 7 月 1 日至 7 月 21 日。", indent_chars=2)
table(["对象", "数据层", "规模", "内容说明", "评估重点"], [
    ["train_100k.csv", "ODS", "100,000 行 × 9 列",
     "行程记录：一趟载客行程的叫车类型、起点编号、时间与 GPS 轨迹", "七个维度全面评估"],
    ["dwd_trip", "DWD", "99,618 趟", "清洗后的行程明细（含起终点、网格、区域）", "清洗结果核对"],
    ["dim_stand", "DIM", "62 个", "候客站台维表（由发车首点反推坐标）", "定位准确性"],
    ["ads 聚合结果", "ADS", "—", "网格、区域、潮汐、停留等非个人粒度结果", "样本代表性"],
], aligns=["c", "c", "c", "l", "l"], widths=[2.8, 1.6, 2.8, 5.2, 3.6],
   cap="表 1-1　评估对象一览")

h("1.3　评估依据与方法", 2)
para("评估维度参考 GB/T 36344—2018《信息技术 数据质量评价指标》及 DAMA 数据管理知识体系中的通用质量维度，"
     "并结合出租车轨迹数据的特点评估“代表性”。各维度定义与本次检查内容见表 1-2。", indent_chars=2)
table(["维度", "定义", "本次检查内容（编号）", "项数"], [
    ["完整性", "应有的数据是否存在、是否为空",
     "结构性字段缺失（DQ-02）、空轨迹（DQ-03）、关键列缺失（DQ-04）", "3"],
    ["规范性", "格式、编码、单位是否符合约定",
     "枚举取值（DQ-05）、格式合法（DQ-06）、坐标范围（DQ-07）", "3"],
    ["唯一性", "记录与主键是否唯一",
     "完全重复（DQ-08）、行程主键（DQ-09）", "2"],
    ["一致性", "相关字段、相关表之间是否吻合",
     "站台关联（DQ-10）、GPS 采样与跳点（DQ-11）", "2"],
    ["准确性", "数据是否真实反映客观对象",
     "站台定位（DQ-12）、网格与区域归属（DQ-13）", "2"],
    ["时效性", "时间覆盖是否满足分析需要",
     "各日数据完整度（DQ-01）", "1"],
    ["代表性", "样本能否代表目标总体",
     "地理覆盖（DQ-14）、样本口径（DQ-15）、机场长尾（DQ-16）", "3"],
    ["合计", "—", "—", "16"],
], aligns=["c", "l", "l", "c"], widths=[1.8, 4.4, 7.6, 1.2],
   cap="表 1-2　质量维度定义与检查内容")
table(["状态", "判定标准", "处理要求"], [
    ["通过", "结果符合预期，或偏差对分析结论的影响可以忽略", "按既定规则处理，无需额外确认"],
    ["警告", "存在问题，但可通过清洗、限定口径或加注说明后继续使用", "执行处理决定，并在交付物中披露"],
    ["不通过", "数据不能按原样使用，需替换口径、弃用或待提供方确认", "停止按原样使用，采用替代方案并跟踪整改"],
], aligns=["c", "l", "l"], widths=[1.8, 7.2, 6.0],
   cap="表 1-3　质量状态判定标准")
para("每项检查遵循“提出假设、用数据验证、量化证据、登记决定”四个步骤，结果统一登记稽核表，"
     "图表从结果读取并经代码核对，避免手工抄录误差。", indent_chars=2, before=4)

h("1.4　数据处理流程", 2)
para("数据按“原始层—明细层 / 维度层—应用层”分层流转，原始层保持交付原样不改值，明细层存放清洗后的行程，"
     "维度层存放站台等被反复引用的描述信息，应用层存放非个人粒度的聚合结果（图 1-1）。", indent_chars=2)
fig("R_图1-1_分层流转.png", "图 1-1　数据分层流转与质量控制节点", width=15.5)

# ============================================================ 2 结论摘要
h("2　评估结论摘要", 1)
h("2.1　总体结论", 2)
para("本次共执行 16 项质量检查，其中通过 9 项、警告 6 项、不通过 1 项（图 2-1）。综合判断，"
     "该数据集“可以使用，但有前提条件”。", indent_chars=2)
fig("R_图2-1_质量维度汇总.png", "图 2-1　各质量维度检查结果汇总", width=15.5)
para("记录层面的问题比例很低：空轨迹 367 趟、首点越界 15 趟，无完全重复行，合计仅 382 趟（0.38%）。"
     "经清洗后 99.6% 的行程进入明细层，B 型行程与站台的关联率达 98.78%，相邻 GPS 点距离中位 92.3 米，"
     "足以支撑空间分析。风险集中在两点：一是两个起点字段按叫车类型存在高比例的结构性缺失，必须按类型分别使用；"
     "二是该样本仅覆盖运营出租车的载客轨迹、且为 100k 子集，不能代表全部城市出行。关键指标见表 2-1。",
     indent_chars=2)
table(["指标", "数值", "说明"], [
    ["原始行程记录", "100,000 趟", "train_100k，时间跨度 2013-07-01 至 07-21"],
    ["清洗后有效行程", "99,618 趟（99.6%）", "dwd_trip"],
    ["清洗剔除记录", "382 趟（0.38%）", "空轨迹 367、首点越界 15"],
    ["覆盖车辆数", "430 辆", "完整数据集为 442 辆，本子集出现 430 辆"],
    ["B 型站台关联率", "98.78%", "49,922 趟 B 型中 49,311 趟关联到站台"],
    ["质量检查项", "16 项", "通过 9、警告 6、不通过 1"],
], aligns=["c", "c", "l"], widths=[4.0, 4.6, 7.4],
   cap="表 2-1　关键质量指标")

h("2.2　主要发现", 2)
table(["序号", "发现", "关联检查", "处理决定"], [
    ["1", "ORIGIN_CALL、ORIGIN_STAND 分别缺失 79.0%、50.7%，但缺失完全由叫车类型决定，属结构性缺失而非采集错误",
     "DQ-02 警告", "按 CALL_TYPE 分别使用起点字段，不做整体填充"],
    ["2", "367 趟（0.37%）POLYLINE 为空，无任何 GPS 点，无法定位也无法计算时长",
     "DQ-03 不通过", "清洗剔除空轨迹"],
    ["3", "首点坐标原始范围极宽（经度 -12.15 至 -6.96、纬度 38.78 至 45.66），其中 15 趟首点超出都市区范围",
     "DQ-07 警告", "按都市区框剔除越界首点"],
    ["4", "TRIP_ID 唯一值 99,992 个，16 行（8 对）行程共用同一 ID，但轨迹内容不同",
     "DQ-09 警告", "以完整记录而非单一 ID 区分，异常 ID 登记"],
    ["5", "时间覆盖 21 天，但 7 月 21 日仅 3,502 趟（完整日中位 4,748 趟），末日为不完整日",
     "DQ-01 警告", "按日统计时剔除或标注末日"],
    ["6", "样本仅为 430 辆出租车的载客轨迹，车均 232.6 趟，候客与空驶时段不在 POLYLINE 内",
     "DQ-15 警告", "结论仅针对出租车载客出行，不代表全方式出行"],
    ["7", "机场 1000 米内仅 59 趟（0.059%），机场场景在本子集代表性极弱",
     "DQ-16 警告", "不据此对机场下结论，需在完整数据集上验证"],
], aligns=["c", "l", "c", "l"], widths=[1.1, 8.3, 2.2, 4.4],
   cap="表 2-2　主要发现与处理决定")

h("2.3　数据适用性结论", 2)
para("可以用于：分析波尔图出租车 2013 年 7 月上中旬的载客运营规律——上车点的空间分布、热点候客站台、"
     "各小时与各区域的发车节律、行程的时空范围，以及候客停留的识别。", indent_chars=2)
para("不能用于：全市全方式出行规模、非出租车人群、工作日与非 7 月季节对比、机场等长尾场景的精细分析，"
     "以及车辆空驶与候客时段（不在轨迹内）的还原。", indent_chars=2)
para("使用前提：沿用本报告确定的清洗规则与口径——剔除空轨迹与越界首点、按叫车类型使用起点字段、"
     "站台坐标由发车首点中位数反推。", indent_chars=2)

h("2.4　优先事项", 2)
para("1. 对 8 对重复 TRIP_ID 与 15 趟越界首点，向数据来源确认是采集异常还是导出问题；确认前按本报告口径剔除。",
     indent_chars=2)
para("2. 对机场等样本极少的场景，改用完整数据集（约 171 万趟）验证，避免以 100k 子集下结论。", indent_chars=2)
para("3. 将 16 项检查固化为流水线自动稽核，确保后续数据“坏数据进不来、每个数字可追溯”。", indent_chars=2)

# ============================================================ 3 数据概况
h("3　数据概况", 1)
h("3.1　字段画像", 2)
para("train_100k 共 9 个字段，表 3-1 给出类型、缺失、唯一值等画像。ORIGIN_CALL、ORIGIN_STAND 因含空值"
     "被读取为浮点型，在使用时需转回整数编号。", indent_chars=2)
meaning = {
    "TRIP_ID": "行程唯一标识", "CALL_TYPE": "叫车类型 A/B/C",
    "ORIGIN_CALL": "电话叫车起点编号", "ORIGIN_STAND": "候客站台编号",
    "TAXI_ID": "车辆标识", "TIMESTAMP": "行程开始时间（UTC 秒）",
    "DAY_TYPE": "日类型", "MISSING_DATA": "是否存在缺失点",
    "POLYLINE": "GPS 轨迹（15s/点）",
}
fp_rows = [[r["字段"], r["类型"], meaning.get(r["字段"], ""),
            r["缺失数"], f'{r["缺失率"]*100:.1f}%', r["唯一值数"]]
           for r in F["字段画像"]]
table(["字段", "类型", "含义", "缺失数", "缺失率", "唯一值"], fp_rows,
      aligns=["c", "c", "l", "c", "c", "c"],
      widths=[2.6, 1.8, 4.2, 1.8, 1.8, 1.8],
      cap="表 3-1　字段画像")

h("3.2　时间覆盖（DQ-01）", 2)
para("TIMESTAMP 为自 1970 年（UTC）起的秒数，转换为里斯本本地时间后，数据覆盖 2013 年 7 月 1 日至 21 日。"
     "各日发车趟次见图 3-1。", indent_chars=2)
fig("D1_01_各日趟次分布.png", "图 3-1　各日发车趟次分布（末日 7-21 不完整，已标灰）", width=15.0)
para("20 个完整日的发车趟次中位为 4,748 趟，日间波动平稳；7 月 21 日仅 3,502 趟、为不完整日，判定为“警告”，"
     "按日统计时标注或剔除。各日数据量差异来自抽样与采集，不直接代表客流变化。", indent_chars=2)
para("按小时统计（图 3-2）可见发车节律：凌晨为低谷、上午与傍晚各有高峰，符合作息，说明时间换算正确。",
     indent_chars=2)
fig("D1_02_小时趟次分布.png", "图 3-2　各小时发车趟次分布", width=15.0)

# ============================================================ 4 明细表质量
h("4　行程明细表质量评估", 1)
para("本章对核心数据 train_100k 逐维度评估，涉及 DQ-02 至 DQ-11 共 10 项检查。", indent_chars=2)
h("4.1　完整性（DQ-02、DQ-03、DQ-04）", 2)
para("两个起点字段缺失率很高，但这是由叫车类型决定的结构性缺失：电话叫车（A）填 ORIGIN_CALL、站台叫车（B）"
     "填 ORIGIN_STAND、随机拦车（C）两者皆空。它们不是采集错误，整体缺失率高达 79.0% 与 50.7% 但可按类型解释，"
     "判定为“警告”，不做整体填充。各字段缺失情况见图 4-1。", indent_chars=2)
fig("D2_01_字段缺失率.png", "图 4-1　各字段缺失率（起点字段为结构性缺失）", width=14.8)
para("367 趟（0.37%）POLYLINE 为空，没有任何定位点，无法计算时长与空间归属，判定为“不通过”，清洗剔除。"
     "TRIP_ID、TAXI_ID、TIMESTAMP、POLYLINE 四个关键列缺失均为 0，判定为“通过”。", indent_chars=2)

h("4.2　规范性（DQ-05、DQ-06、DQ-07）", 2)
para("枚举字段取值规范：CALL_TYPE 仅含 A（20,962）、B（49,922）、C（29,116）；DAY_TYPE 全为 A；"
     "MISSING_DATA 全为 False，判定为“通过”。全部 10 万条 POLYLINE 均可解析、TIMESTAMP 均为正整数秒，"
     "判定为“通过”。", indent_chars=2)
para("坐标范围存在异常：首点原始经度跨 -12.15 至 -6.96、纬度跨 38.78 至 45.66，远超波尔图都市区范围，"
     "其中 15 趟首点越界，判定为“警告”，按都市区框（经度 -9.0 至 -8.0、纬度 40.8 至 41.6）剔除。",
     indent_chars=2)

h("4.3　唯一性（DQ-08、DQ-09）", 2)
para("对全部原始字段去重，完全重复记录为 0 行，判定为“通过”。", indent_chars=2)
para("TRIP_ID 唯一值为 99,992 个，有 16 行（8 对）共用同一行程 ID。这些记录的轨迹与时间并不相同，并非简单重复，"
     "属于 ID 生成异常，判定为“警告”；分析时以完整记录区分，并将异常 ID 登记反馈。", indent_chars=2)

h("4.4　一致性（DQ-10、DQ-11）", 2)
para("B 型（站台叫车）行程 49,922 趟中 49,311 趟关联到具体站台，关联率 98.78%；C 型（随机拦车）按设计无站台。"
     "站台与叫车类型的关系一致，判定为“通过”。", indent_chars=2)
para("GPS 相邻点标称采样间隔为 15 秒，实测相邻点距离中位 92.3 米、P99 为 522.7 米，与城市行驶速度相符；"
     "距离大于 420 米的跳点占 3.33%，多为 GPS 漂移，可在轨迹计算中按阈值识别，判定为“通过”。", indent_chars=2)

# ============================================================ 5 清洗
h("5　数据清洗与处理结果", 1)
h("5.1　清洗规则与执行结果", 2)
para("清洗按固定顺序执行，每行只计入第一个命中步骤，剔除行数记入结果，确保可复核（表 5-1、图 5-1）。",
     indent_chars=2)
table(["步骤", "清洗规则", "依据", "剔除", "剩余"], [
    ["①", "剔除 POLYLINE 为空的行程", "DQ-03", "367", "99,633"],
    ["②", "剔除首点超出都市区框的行程", "DQ-07", "15", "99,618"],
    ["③", "完全重复记录去重", "DQ-08", "0", "99,618"],
    ["合计", "—", "—", "382", "99,618"],
], aligns=["c", "l", "c", "c", "c"], widths=[1.4, 7.0, 2.0, 2.0, 2.0],
   cap="表 5-1　清洗步骤与剔除明细")
fig("D2_02_清洗剔除瀑布.png", "图 5-1　清洗剔除瀑布（空轨迹 367、越界 15、重复 0）", width=14.5)
para("共保留 99,618 趟（99.6%），剔除 382 趟（0.38%）。真正的“脏数据”比例极低，行程记录本身质量较好。",
     indent_chars=2)
para("同一辆车相邻两趟行程的间隔（图 5-2）中位为 60.6 分钟、P90 为 188.9 分钟、P99 为 1,040.8 分钟，"
     "反映了车辆在两趟载客之间的候客与空驶时段。", indent_chars=2)
fig("D2_03_相邻趟次间隔.png", "图 5-2　同一辆车相邻趟次间隔的累计分布", width=14.5)

h("5.2　明细表设计与数据合规", 2)
para("清洗结果写入 dwd_trip，只保留分析需要的字段，起点编号统一转回整数，起终点、点数、网格与区域一并落表，"
     "按车辆与时间排序。", indent_chars=2)
table(["字段", "类型", "说明", "来源 / 加工"], [
    ["trip_id", "文本", "行程标识", "TRIP_ID"],
    ["taxi_id", "文本", "车辆标识", "TAXI_ID"],
    ["ts_local", "时间", "行程开始（里斯本本地）", "TIMESTAMP 转换"],
    ["call_type", "文本", "叫车类型", "CALL_TYPE"],
    ["origin_stand", "整数", "站台编号（可空）", "ORIGIN_STAND 转整数"],
    ["lng0/lat0", "浮点", "上车点坐标", "POLYLINE 首点"],
    ["gx/gy", "整数", "1km 网格编号", "坐标换算"],
    ["region", "文本", "核心/内环/外环/机场/远郊", "距市中心分段"],
], aligns=["c", "c", "l", "l"], widths=[2.6, 1.6, 5.4, 5.0],
   cap="表 5-2　dwd_trip 字段说明")

h("5.3　流水线化与可复现性", 2)
para("处理逻辑已封装为可重复运行的函数：读取、清洗、网格、站台、停留与整体 pipeline，中间结果以零依赖的 pickle 缓存，"
     "各阶段耗时记录在案（图 8-1）。流水线通过幂等断言：重复运行结果一致、行数稳定。", indent_chars=2)

# ============================================================ 6 空间维度
h("6　维度与空间参考数据质量评估", 1)
para("行程位置依赖 GPS 点，站台归属依赖由首点反推的站台维表。本章评估站台与空间参考的质量。", indent_chars=2)
h("6.1　站台工参与关联（DQ-10）", 2)
para("数据没有独立的站台工参表，62 个站台来自 ORIGIN_STAND 编号；B 型行程与站台的关联率为 98.78%，"
     "满足空间分析需要。各站台发车趟次见图 6-1。", indent_chars=2)
fig("D3_01_站台发车趟次.png", "图 6-1　各候客站台发车趟次（15 号为最热点）", width=14.8)
h("6.2　地理覆盖范围（DQ-14）", 2)
para("上车点按 1km 网格聚合，覆盖 293 个网格，最密网格（市中心）发车 21,558 趟、占全部 21.6%，"
     "上车点高度集中在波尔图市区（图 6-2）。", indent_chars=2)
fig("D3_02_上车点网格热力.png", "图 6-2　上车点 1km 网格热力（琥珀点为站台）", width=14.0)
h("6.3　站台定位与密度（DQ-12、DQ-13）", 2)
para("站台坐标取各站台发车首点的中位数。定位点对该中位坐标的离散度中位仅 6.5 米、P90 为 14.7 米，"
     "说明中位数定位稳健准确；个别低频站台因样本少、最大离散约 11 公里，使用时以中位数为准并标注低频站台。"
     "站台间距（图 6-3）中位很小，符合市中心站台密集、且坐标由首点反推的特征。", indent_chars=2)
fig("D3_03_站台间距.png", "图 6-3　相邻站台最近距离分布", width=14.5)
para("区域按距市中心分段：核心 43.4%、内环 43.6%、外环 12.2%、机场 0.1%、远郊 0.7%，"
     "近九成发车集中在核心与内环。", indent_chars=2)

# ============================================================ 7 代表性
h("7　样本代表性评估", 1)
para("出租车数据只能观察到“被记录的载客行程”。下结论前需回答：这批车在哪里活动、热点在哪、能代表谁。",
     indent_chars=2)
h("7.1　热点识别", 2)
para("15 号站台是发车最密集的候客热点（4,958 趟），位于市中心，其空间位置见图 7-1。", indent_chars=2)
fig("D4_01_热点空间.png", "图 7-1　热点空间分布（15 号站台为核心）", width=14.5)
h("7.2　距离阈值敏感性", 2)
para("计算每趟上车点离热点的距离并看累计分布（图 7-2），曲线在近距离快速上升后趋缓，"
     "说明“热点集中”的结论对距离阈值不敏感。", indent_chars=2)
fig("D4_02_离热点距离.png", "图 7-2　上车点离热点距离的累计分布", width=14.5)
h("7.3　时间规律：热点小时", 2)
para("热点各小时发车量（图 7-3）呈现明显节律，上午 10 点前后达到高峰（123 辆），可用于刻画候客需求的时间分布。",
     indent_chars=2)
fig("D4_03_热点各小时.png", "图 7-3　热点各小时发车趟次", width=14.5)
h("7.4　城市潮汐", 2)
para("区域 × 小时的占比矩阵（图 7-4）显示：凌晨 4 点核心区占比高达 71%、午间内环占比约 50%，"
     "呈现“深夜向心、白天外扩”的规律。", indent_chars=2)
fig("D4_04_城市潮汐矩阵.png", "图 7-4　区域 × 24 小时占比矩阵（城市潮汐）", width=14.8)
para("选取 4、10、17、23 时四个时刻的空间分布（图 7-5），可直观看到发车位置随时间的向心与外扩。",
     indent_chars=2)
fig("D4_05_各时刻分布.png", "图 7-5　四个关键时刻的上车点空间分布", width=15.0)
h("7.5　样本口径（DQ-15）", 2)
para("本子集出现 430 辆车（完整数据集为 442 辆），车均 232.6 趟、单车 1 至 503 趟。数据仅含载客轨迹，"
     "候客与空驶时段不在 POLYLINE 内，判定为“警告”：结论只代表出租车载客出行，不代表城市全方式出行。",
     indent_chars=2)
h("7.6　机场长尾（DQ-16）", 2)
para("机场 1000 米内全天仅 59 趟（0.059%），机场场景在 100k 子集代表性极弱，判定为“警告”，"
     "不据此对机场下结论。", indent_chars=2)

# ============================================================ 8 适用性
h("8　数据适用性评估", 1)
h("8.1　观测与处理性能", 2)
para("GPS 点按 15 秒采样、相邻点距离中位 92.3 米，行程内观测连续；但行程之间的候客与空驶时段不在轨迹内，"
     "同车相邻趟次间隔中位达 60.6 分钟。这一口径决定了数据适合描述“载客行程”，不适合还原车辆全天的完整状态。",
     indent_chars=2)
fig("D5_01_各阶段耗时.png", "图 8-1　数据流水线各阶段耗时", width=14.5)
para("候客停留采用锚点法（连续点 200m 内、时长 ≥10min），停留段 GPS 漂移中位 7 米、远小于正常点间距，"
     "说明停留识别可靠（图 8-2）；敏感性分析显示结果对半径不敏感、对最短时长敏感。", indent_chars=2)
fig("D6_02_GPS漂移.png", "图 8-2　停留段 GPS 漂移与正常点间距对比", width=14.5)
h("8.2　适用范围与限制", 2)
table(["分析主题", "可以回答", "不能回答", "原因"], [
    ["上车点分布", "出租车在哪片区域、哪个网格上客", "全市全方式出行的空间分布", "仅出租车载客轨迹"],
    ["热点与候客", "哪些站台是热点、各小时发车节律", "空驶与候客时段的完整位置", "该时段不在 POLYLINE 内"],
    ["时间规律", "7 月上中旬的发车小时与潮汐", "其他季节 / 工作日对比", "仅 7 月三周"],
    ["行程范围", "行程的起终点与空间范围", "机场等长尾场景的精细结论", "机场仅 59 趟"],
    ["停留识别", "基于轨迹的候客停留点与时长", "下车后的乘客行为", "数据不记录乘客"],
], aligns=["c", "l", "l", "l"], widths=[2.4, 5.2, 4.6, 3.8],
   cap="表 8-1　数据能回答与不能回答的问题")

# ============================================================ 9 问题清单
h("9　问题清单与整改建议", 1)
h("9.1　问题清单", 2)
table(["编号", "问题描述", "关联", "严重度", "处理 / 整改", "状态"], [
    ["P-01", "两个起点字段高比例缺失（结构性）", "DQ-02", "中", "按叫车类型分别使用，不整体填充", "已规避"],
    ["P-02", "367 趟空轨迹", "DQ-03", "高", "清洗剔除", "已关闭"],
    ["P-03", "15 趟首点越界、坐标范围异常", "DQ-07", "中", "按都市区框剔除", "已关闭"],
    ["P-04", "8 对行程共用 TRIP_ID", "DQ-09", "中", "以完整记录区分并登记反馈", "待反馈"],
    ["P-05", "末日 7-21 不完整", "DQ-01", "中", "按日统计标注或剔除", "已规避"],
    ["P-06", "仅载客轨迹、非全方式出行", "DQ-15", "中", "结论限定出租车载客出行", "已披露"],
    ["P-07", "机场样本极少", "DQ-16", "中", "改用完整数据集验证", "待反馈"],
    ["P-08", "个别低频站台定位离散偏大", "DQ-12", "低", "以中位数为准并标注", "已规避"],
], aligns=["c", "l", "c", "c", "l", "c"], widths=[1.4, 5.0, 1.6, 1.6, 4.6, 1.8],
   cap="表 9-1　数据质量问题清单")
h("9.2　需数据提供方确认的事项", 2)
for t in ["8 对重复 TRIP_ID 与 15 趟越界首点是采集还是导出问题；",
          "100k 子集的抽样规则，是否随机抽取、是否保持与完整数据一致的口径；",
          "ORIGIN_CALL、ORIGIN_STAND 编号的完整字典及站台正式工参；",
          "后续交付数据是否保持相同的字段定义与采样方式。"]:
    para(t, indent_chars=2)
h("9.3　持续质量监控建议", 2)
table(["规则", "检查对象", "建议阈值", "触发动作"], [
    ["记录量波动", "当日发车趟次", "与近 7 日均值偏差超 30%", "告警，人工确认"],
    ["空轨迹率", "POLYLINE 为空", "超过 0.5%", "告警，反馈提供方"],
    ["起点字段一致", "起点缺失与 CALL_TYPE", "缺失与类型不匹配", "阻断发布"],
    ["越界首点", "首点超出都市区框", "超过 0.1%", "告警"],
    ["重复行程", "TRIP_ID 与轨迹", "出现 ID 重复", "登记并核查"],
    ["站台关联率", "B 型关联站台", "低于 98%", "告警"],
], aligns=["c", "l", "l", "l"], widths=[2.6, 4.2, 4.8, 4.4],
   cap="表 9-2　日常稽核规则建议")

# ============================================================ 10 结论
h("10　结论", 1)
para("本次评估覆盖 train_100k 及其加工结果，共执行 16 项质量检查：通过 9 项、警告 6 项、不通过 1 项。",
     indent_chars=2)
para("从记录质量看，数据整体良好。空轨迹与越界首点合计仅 0.38%，无完全重复行，清洗后 99.6% 的行程进入明细层，"
     "B 型站台关联率 98.78%，GPS 点间距与采样稳定；清洗流程已封装为可重复运行、结果幂等的流水线。", indent_chars=2)
para("从完整性与口径看，两个起点字段按叫车类型存在结构性缺失，必须按类型分别使用；样本仅为 430 辆出租车的载客轨迹、"
     "机场等长尾场景代表性弱。这些问题已通过清洗与口径限定规避。", indent_chars=2)
para("该数据适合分析波尔图出租车在 2013 年 7 月上中旬的载客上客分布、热点候客、发车潮汐与候客停留，"
     "不适合用于全市全方式出行、季节对比和机场等长尾场景。建议在数据提供方确认抽样口径前，所有交付物均注明结论的"
     "适用范围，并将 16 项检查固化为每日自动稽核规则。", indent_chars=2)

# ============================================================ 附录 A
page_break()
h("附录 A　数据质量检查明细表", 1)
table(["编号", "维度", "检查项", "结果", "状态", "处理决定"], [
    ["DQ-01", "时效性", "各日数据完整度", "21 天，末日 3502 趟不完整", "警告", "按日统计标注或剔除末日"],
    ["DQ-02", "完整性", "结构性字段缺失", "CALL 缺 79.0%、STAND 缺 50.7%", "警告", "按叫车类型分别使用"],
    ["DQ-03", "完整性", "空轨迹", "367 趟（0.37%）", "不通过", "剔除"],
    ["DQ-04", "完整性", "关键列缺失", "四列均 0", "通过", "无需处理"],
    ["DQ-05", "规范性", "枚举取值", "A/B/C；DAY 全 A；MISSING 全 False", "通过", "无需处理"],
    ["DQ-06", "规范性", "格式合法", "全可解析、时间全为正整数", "通过", "无需处理"],
    ["DQ-07", "规范性", "坐标范围", "越界 15 趟，范围异常宽", "警告", "按都市区框剔除"],
    ["DQ-08", "唯一性", "完全重复", "0 行", "通过", "无需处理"],
    ["DQ-09", "唯一性", "行程主键", "唯一 99992，16 行（8 对）重复", "警告", "以完整记录区分并登记"],
    ["DQ-10", "一致性", "站台关联", "B 型 98.78%；62 站台", "通过", "关联不上的不参与空间分析"],
    ["DQ-11", "一致性", "GPS 采样/跳点", "点距中位 92.3m，跳点 3.33%", "通过", "按阈值识别跳点"],
    ["DQ-12", "准确性", "站台定位", "离散中位 6.5m、P90 14.7m", "通过", "以中位数为准，标注低频站台"],
    ["DQ-13", "准确性", "网格/区域归属", "293 网格，区域占比合理", "通过", "无需处理"],
    ["DQ-14", "代表性", "地理覆盖", "最密网格占 21.6%，框内 99618", "通过", "无需处理"],
    ["DQ-15", "代表性", "样本口径", "430 辆、车均 232.6 趟，仅载客", "警告", "结论限定出租车载客出行"],
    ["DQ-16", "代表性", "机场长尾", "机场内 59 趟（0.059%）", "警告", "改用完整数据集验证"],
], aligns=["c", "c", "l", "l", "c", "l"], widths=[1.6, 1.6, 2.8, 4.4, 1.4, 4.2], size=9.5)

# 附录 B
page_break()
h("附录 B　字段可信度字典", 1)
table(["字段", "含义", "可信度", "依据与使用建议"], [
    ["TRIP_ID", "行程标识", "已验证", "99,992 唯一，8 对重复需登记（4.3）"],
    ["CALL_TYPE", "叫车类型", "已验证", "取值规范，作为起点字段使用依据"],
    ["ORIGIN_CALL", "电话叫车起点", "已验证", "仅 A 型有值，按类型使用"],
    ["ORIGIN_STAND", "站台编号", "已验证", "仅 B 型 98.78% 有值，按类型使用"],
    ["TAXI_ID", "车辆标识", "已验证", "430 辆，用于按车归并"],
    ["TIMESTAMP", "行程开始 UTC 秒", "已验证", "小时分布符合作息，转本地时间"],
    ["DAY_TYPE", "日类型", "已验证", "全为 A，不参与区分"],
    ["MISSING_DATA", "是否缺失点", "已验证", "全为 False"],
    ["POLYLINE", "GPS 轨迹（15s）", "已验证", "367 趟为空需剔除，跳点 3.33% 可识别"],
], aligns=["c", "l", "c", "l"], widths=[2.6, 3.4, 1.8, 8.2])

# 附录 C
page_break()
h("附录 C　图表索引与复核说明", 1)
table(["图号", "图名", "源文件", "关联检查"], [
    ["图 1-1", "数据分层流转", "R_图1-1（新绘）", "—"],
    ["图 2-1", "质量维度汇总", "R_图2-1（新绘）", "DQ-01—16"],
    ["图 3-1", "各日趟次", "D1_01", "DQ-01"],
    ["图 3-2", "小时趟次", "D1_02", "DQ-01"],
    ["图 4-1", "字段缺失率", "D2_01", "DQ-02/03/04"],
    ["图 5-1", "清洗瀑布", "D2_02", "DQ-03/07/08"],
    ["图 5-2", "相邻趟次间隔", "D2_03", "—"],
    ["图 6-1", "站台发车", "D3_01", "DQ-10"],
    ["图 6-2", "网格热力", "D3_02", "DQ-14"],
    ["图 6-3", "站台间距", "D3_03", "DQ-12"],
    ["图 7-1", "热点空间", "D4_01", "DQ-15"],
    ["图 7-2", "离热点距离", "D4_02", "DQ-15"],
    ["图 7-3", "热点小时", "D4_03", "DQ-15"],
    ["图 7-4", "潮汐矩阵", "D4_04", "DQ-15"],
    ["图 7-5", "各时刻分布", "D4_05", "DQ-15"],
    ["图 8-1", "流水线耗时", "D5_01", "—"],
    ["图 8-2", "GPS 漂移", "D6_02", "—"],
], aligns=["c", "l", "c", "c"], widths=[1.8, 5.0, 4.6, 4.6], size=9.5)
para("复核说明：本报告全部图均为本项目按 docs/图表规范.md 重绘（200dpi、开源字体、结论式标题、地图长宽比校正），"
     "数字经代码读回与结果表核对，未沿用早期测试稿。", indent_chars=2, before=4)

# 附录 D
page_break()
h("附录 D　术语与缩写", 1)
table(["术语", "说明"], [
    ["行程 TRIP", "一趟完整的载客出行，由 TRIP_ID 标识"],
    ["TAXI_ID", "车辆（司机）标识"],
    ["POLYLINE", "GPS 轨迹，相邻点标称间隔 15 秒"],
    ["候客站台 STAND", "出租车固定候客点，共 62 个"],
    ["CALL_TYPE", "叫车类型：A 电话、B 站台、C 随机拦车"],
    ["ODS/DWD/DIM/ADS", "数据分层：原始 / 明细 / 维度 / 应用"],
    ["网格", "都市区 1km 方格，用于空间聚合"],
    ["ECDF", "经验累计分布函数"],
    ["跳点", "相邻 GPS 点距离异常大（>420m），多为漂移"],
    ["锚点法", "以连续点在固定半径内、持续达最短时长来识别停留"],
    ["幂等", "同一操作重复执行，结果与执行一次相同"],
], aligns=["c", "l"], widths=[4.0, 12.0])

# ------------------------------------------------------------ 保存
out = tc.THIS_DIR / "波尔图出租车轨迹数据质量分析报告.docx"
doc.save(out)
print("已生成：", out)
