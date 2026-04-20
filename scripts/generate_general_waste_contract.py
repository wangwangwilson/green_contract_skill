#!/usr/bin/env python3
"""
一般工业固废处置协议生成器 v2 — 严格参照「头桥山岑固废合同.docx」格式
- 页边距：左右 0.9cm，上下 0.7cm
- 字号：正文 7.5pt (sz=15)，标题 居中加粗（无字号指定，使用样式默认）
- 表格：有实线边框（single, sz=4, #000000），8列，3条固定废物行
- 签章表：无边框，2列，6行
- 只有甲方信息、合同期限、乙方信息可变；废物列表固定3种

用法:
    python3 generate_general_waste_contract.py --config config.json --output output.docx

配置格式(JSON):
{
  "party_a": {
    "name": "上海XXX有限公司",
    "contact_person": "张三",
    "phone": "138xxxxxxxx",
    "address": "上海市XX区XX路XX号",
    "credit_code": ""
  },
  "party_b": {
    "keyword": "竹蒙"
  },
  "contract_info": {
    "start_date": "2026年03月28日",
    "end_date": "2027年03月27日"
  }
}
"""

import argparse
import json
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from lxml import etree
except ImportError:
    print("请先安装依赖: pip install python-docx lxml")
    sys.exit(1)


# ─── 乙方数据库 ───────────────────────────────────────────────────────────────
PARTY_B_DATABASE = {
    "星济": {
        "name": "上海星济工业废物处理有限公司",
        "address": "上海市奉贤区莲塘路299号",
        "contact_person": "陈辉",
        "phone": "13816025001",
        "credit_code": "91310120MAKADG0Y9A",
    },
    "竹蒙": {
        "name": "上海竹蒙绿能科技有限公司",
        "address": "上海市奉贤区星火开发区莲塘路251号8幢",
        "contact_person": "程强",
        "phone": "15618575238",
        "credit_code": "91310120MAKAHKCA8N",
    },
    "应飒": {
        "name": "上海应飒环保科技有限公司",
        "address": "上海市奉贤区南桥镇宏伟路24号5幢7149室",
        "contact_person": "汪兴军",
        "phone": "15601853358",
        "credit_code": "91310120MA1HPDEPX6",
    },
    "东贤": {
        "name": "上海东贤环创科技有限公司",
        "address": "上海市奉贤区柘林镇胡桥村孙桥1602号6幢",
        "contact_person": "汪兴军",
        "phone": "15601853358",
        "credit_code": "91310120MAEF8NNH8L",
    },
}

# ─── 固定废物列表（3种） ───────────────────────────────────────────────────────
FIXED_WASTE_ITEMS = [
    {
        "name": "废包装材料",
        "shape": "固态",
        "packing": "散",
        "vehicle": "货车",
        "quantity": "按实际处置量",
        "unit_price": "按照市场价格",
        "remark": "利用处置",
    },
    {
        "name": "废金属边角料",
        "shape": "固态",
        "packing": "散",
        "vehicle": "货车",
        "quantity": "按实际处置量",
        "unit_price": "按照市场价格",
        "remark": "利用处置",
    },
    {
        "name": "废木料",
        "shape": "固态",
        "packing": "散",
        "vehicle": "货车",
        "quantity": "按实际处置量",
        "unit_price": "按照市场价格",
        "remark": "利用处置",
    },
]


# ─── 辅助函数 ─────────────────────────────────────────────────────────────────

def _set_run_font(run, size_pt=None, bold=False, font_name="仿宋"):
    """统一设置 run 字体：中文仿宋，可选字号和加粗"""
    run.font.name = font_name
    try:
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:ascii"), font_name)
        rFonts.set(qn("w:hAnsi"), font_name)
        rFonts.set(qn("w:eastAsia"), font_name)
    except Exception:
        pass
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    run.bold = bold


def _set_para_spacing(para, line=200):
    """设置段落精确行距（line单位：twip * 100 = line/100 行）"""
    pPr = para._p.get_or_add_pPr()
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:line"), str(line))
    spacing.set(qn("w:lineRule"), "exact")


def add_body_para(doc, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, indent_first=False):
    """添加正文段落：7.5pt 仿宋，行距200"""
    para = doc.add_paragraph()
    para.alignment = align
    _set_para_spacing(para, 200)
    run = para.add_run(text)
    _set_run_font(run, size_pt=7.5, bold=bold)
    if indent_first:
        # 首行缩进 2字符 ≈ 2*7.5pt*2 = 30pt（half-point = 15 * 2 = 30 → ≈ Pt(15)）
        pPr = para._p.get_or_add_pPr()
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            pPr.append(ind)
        ind.set(qn("w:firstLine"), "300")  # 300 twips ≈ 2 chars at 7.5pt
    return para


def add_body_para_uvar(doc, parts, align=WD_ALIGN_PARAGRAPH.LEFT):
    """添加正文段落，支持变量下划线混排。
    parts: list of (text, underline) tuples，如 [("委托单位（甲方）：", False), ("上海XX公司", True)]
    """
    para = doc.add_paragraph()
    para.alignment = align
    _set_para_spacing(para, 200)
    for text, ul in parts:
        run = para.add_run(text)
        _set_run_font(run, size_pt=7.5)
        if ul:
            run.underline = True
    return para


def add_section_heading(doc, text):
    """添加章节标题：加粗，7.5pt，行距240"""
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_para_spacing(para, 240)
    run = para.add_run(text)
    _set_run_font(run, size_pt=7.5, bold=True)
    return para


def add_title(doc, text):
    """添加合同大标题：居中加粗，使用文档默认样式（无显式字号）"""
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_para_spacing(para, 240)
    run = para.add_run(text)
    # 大标题不指定字号，使用样式默认（与参考一致）
    run.font.name = "仿宋"
    run.bold = True
    try:
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:ascii"), "仿宋")
        rFonts.set(qn("w:hAnsi"), "仿宋")
        rFonts.set(qn("w:eastAsia"), "仿宋")
    except Exception:
        pass
    return para


def add_contract_no_para(doc):
    """添加合同编号行（右对齐，7.5pt）"""
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_para_spacing(para, 200)
    run = para.add_run("合同编号：GF")
    _set_run_font(run, size_pt=7.5)
    return para


def _set_table_borders(table):
    """给 table 整体设置实线边框（single, sz=4, #000000）"""
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    # 移除旧边框设定
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    tblBorders = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        tblBorders.append(el)
    tblPr.append(tblBorders)

    # 设置 tblW auto
    old_w = tblPr.find(qn("w:tblW"))
    if old_w is not None:
        tblPr.remove(old_w)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "0")
    tblW.set(qn("w:type"), "auto")
    tblPr.append(tblW)

    # 居中
    old_jc = tblPr.find(qn("w:jc"))
    if old_jc is not None:
        tblPr.remove(old_jc)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblPr.append(jc)


def _set_cell_width(cell, width_dxa):
    """设置单元格宽度（dxa）"""
    tc = cell._tc
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    old = tcPr.find(qn("w:tcW"))
    if old is not None:
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(width_dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.insert(0, tcW)


def _set_cell_valign(cell, val="center"):
    tc = cell._tc
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    old = tcPr.find(qn("w:vAlign"))
    if old is not None:
        tcPr.remove(old)
    vAlign = OxmlElement("w:vAlign")
    vAlign.set(qn("w:val"), val)
    tcPr.append(vAlign)


def _fill_cell(cell, text, bold=False, size_pt=7.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    """填充单元格内容，统一字体"""
    cell.text = ""
    para = cell.paragraphs[0]
    para.alignment = align
    _set_para_spacing(para, 200)
    run = para.add_run(text)
    _set_run_font(run, size_pt=size_pt, bold=bold)
    _set_cell_valign(cell, "center")


def build_waste_table(doc, waste_items):
    """构建废物明细表：8列，有实线边框，参照山岑固废合同"""
    # 8列宽度（单位 dxa），总宽对应 A4 极小边距下全宽
    col_widths = [580, 1200, 760, 900, 1000, 1500, 1300, 1360]

    table = doc.add_table(rows=1 + len(waste_items) + 1, cols=8)
    table.style = "Normal Table"
    _set_table_borders(table)

    headers = ["序号", "名称", "形态", "包装方式", "车辆", "处置数量\n（吨）", "处置单价\n(元/吨含税)", "备注"]
    for ci, (hdr, w) in enumerate(zip(headers, col_widths)):
        cell = table.rows[0].cells[ci]
        _fill_cell(cell, hdr, bold=False, size_pt=7.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        _set_cell_width(cell, w)

    for ri, item in enumerate(waste_items, start=1):
        row = table.rows[ri]
        vals = [
            str(ri),
            item.get("name", ""),
            item.get("shape", "固态"),
            item.get("packing", "散"),
            item.get("vehicle", "货车"),
            item.get("quantity", "按实际处置量"),
            item.get("unit_price", ""),
            item.get("remark", ""),
        ]
        for ci, (v, w) in enumerate(zip(vals, col_widths)):
            cell = row.cells[ci]
            _fill_cell(cell, v, size_pt=7.5, align=WD_ALIGN_PARAGRAPH.CENTER)
            _set_cell_width(cell, w)

    # 空白行（留给备注/补充）
    blank_row = table.rows[1 + len(waste_items)]
    for ci, w in enumerate(col_widths):
        _fill_cell(blank_row.cells[ci], "")
        _set_cell_width(blank_row.cells[ci], w)

    return table


def _remove_table_borders(table):
    """给签章表移除全部边框（无边框）"""
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    tblBorders = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        tblBorders.append(el)
    tblPr.append(tblBorders)


def _fill_cell_uvar(cell, parts, size_pt=7.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    """填充单元格，支持变量下划线混排。parts: list of (text, underline)"""
    cell.text = ""
    para = cell.paragraphs[0]
    para.alignment = align
    _set_para_spacing(para, 200)
    for text, ul in parts:
        run = para.add_run(text)
        _set_run_font(run, size_pt=size_pt)
        if ul:
            run.underline = True
    _set_cell_valign(cell, "center")


def build_signature_table(doc, party_a, party_b, sign_date):
    """构建签章表：2列，6行，无边框，变量加下划线"""
    table = doc.add_table(rows=6, cols=2)
    table.style = "Normal Table"
    _remove_table_borders(table)

    def uvar(label, val):
        return [(label, False), (val, True)] if val else [(label, False), ("", False)]

    rows_data = [
        (uvar("甲方（章）：", party_a['name']),          uvar("乙方（章）：", party_b['name'])),
        (uvar("地址：",       party_a.get('address','')), uvar("地址：",       party_b.get('address',''))),
        (uvar("社会信用代码：", party_a.get('credit_code','')), uvar("社会信用代码：", party_b.get('credit_code',''))),
        (uvar("公司代表：",   party_a.get('contact_person','')), uvar("公司代表：", party_b.get('contact_person',''))),
        (uvar("联系电话：",   party_a.get('phone','')),   uvar("联系电话：",   party_b.get('phone',''))),
        (uvar("日期：  ",     sign_date),                 uvar("日期：  ",     sign_date)),
    ]

    for ri, (left_parts, right_parts) in enumerate(rows_data):
        _fill_cell_uvar(table.rows[ri].cells[0], left_parts, size_pt=7.5)
        _fill_cell_uvar(table.rows[ri].cells[1], right_parts, size_pt=7.5)

    return table


# ─── 主生成函数 ───────────────────────────────────────────────────────────────

def generate_contract(config):
    party_a_cfg = config.get("party_a", {})
    party_b_cfg = config.get("party_b", {})
    contract_info = config.get("contract_info", {})

    # 解析乙方
    keyword = party_b_cfg.get("keyword", "竹蒙")
    if keyword not in PARTY_B_DATABASE:
        raise ValueError(f"不支持的乙方关键词: {keyword}。支持的乙方: {list(PARTY_B_DATABASE.keys())}")
    party_b = dict(PARTY_B_DATABASE[keyword])
    # 允许 config 中额外字段覆盖
    for k, v in party_b_cfg.items():
        if k != "keyword" and v:
            party_b[k] = v

    # 甲方
    party_a = dict(party_a_cfg)

    # 废物列表：config 中若有 waste_items 则用，否则用默认3种
    waste_items_cfg = config.get("waste_items", None)
    if waste_items_cfg:
        # 支持按名称筛选（如只传 ["废木料"]）
        if isinstance(waste_items_cfg, list) and all(isinstance(x, str) for x in waste_items_cfg):
            # 字符串列表：按名称从 FIXED_WASTE_ITEMS 中筛选
            name_set = set(waste_items_cfg)
            waste_items = [w for w in FIXED_WASTE_ITEMS if w["name"] in name_set]
        else:
            # 对象列表：直接使用
            waste_items = waste_items_cfg
    else:
        waste_items = FIXED_WASTE_ITEMS

    # 日期
    start_date = contract_info.get("start_date", "")
    end_date = contract_info.get("end_date", "")
    sign_date = contract_info.get("sign_date", start_date)

    # ── 创建文档 ──
    doc = Document()

    # 页边距（与参考合同完全一致）
    section = doc.sections[0]
    section.left_margin = Cm(0.9)
    section.right_margin = Cm(0.9)
    section.top_margin = Cm(0.7)
    section.bottom_margin = Cm(0.7)

    # ── 合同编号行 ──
    add_contract_no_para(doc)

    # ── 标题 ──
    add_title(doc, "一般工业固废处置协议")

    # ── 甲乙方信息 ──
    add_body_para_uvar(doc, [("委托单位（甲方）：", False), (party_a['name'], True)])
    add_body_para_uvar(doc, [("受托单位（乙方）：", False), (party_b['name'], True)])

    # ── 前言 ──
    add_body_para(doc,
        "甲乙双方按照《中华人民共和国固体废物污染环境防治法》等相关法律及部门规章，甲方在生产过程中产生的一般工业固废不可随意排放，"
        "必须按相关规定、要求处理达标。本着保护环境、消除污染的原则，经过友好协商，甲方委托乙方处置其所产生的一般工业固废相关事宜达成如下合同："
    )

    # ── 一、鉴于 ──
    add_section_heading(doc, "一、鉴于：")
    add_body_para(doc,
        "1、甲方作为委托企业，应严格按照固废法要求，源头做好一般工业固废的分类收集、分类打包、分类贮存。"
        "源头的贮存场所满足防渗漏、防雨淋、防扬尘。委托利用（处置）的固体废物严禁混入危险废物。"
    )
    add_body_para(doc,
        "2、乙方作为甲方的运输方，在运输固体废物的过程中必须采取防止污染环境的措施，符合环境保护的要求。"
        "运输时应当采取密闭、遮盖、捆扎等措施防扬散、防雨淋、防泄露；运输的设施和设备应当加强管理和维护，"
        "保证其正常运行和使用。必须遵守道路运输的有关安全要求，防止安全事故的发生。"
        "运输时，若发生突发性事故必须立即采取措施消除或减轻对环境的污染危害，及时告知甲方。"
    )

    # ── 二、委托处置内容、费用及结算方式 ──
    add_section_heading(doc, "二、委托处置内容、费用及结算方式：")
    add_body_para(doc, "甲方委托乙方处置的一般工业固废内容如下：")

    # 废物表格
    build_waste_table(doc, waste_items)

    # 固定行：按吨计费描述
    add_body_para(doc, "甲方预计合同期内需要乙方收集转运的一般工业固体废物价格  /  元/吨。超一吨按   /  元/吨处理。")

    # 总服务费（可选）——追加在上方行之后，金额使用下划线强调
    service_fee = contract_info.get("service_fee", "")
    if service_fee:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _set_para_spacing(p, 200)
        run1 = p.add_run("甲方预计合同期内委托乙方处置一般工业固废总服务费用为")
        _set_run_font(run1, size_pt=7.5)
        run_fee = p.add_run(f" {service_fee} 元")
        _set_run_font(run_fee, size_pt=7.5)
        run_fee.underline = True
        run2 = p.add_run("。")
        _set_run_font(run2, size_pt=7.5)
    add_body_para(doc,
        "3、计量方式：以乙方地磅称量为准，收费的最小计量单位为吨，收集转运数量不足1吨的，按一吨计费；"
        "甲方每次通知清运时，另外按照 /元/车次计算该车次的装运费用。"
    )
    add_body_para(doc,
        "4、结算依据：以合同、磅单或对账单为结算凭证，每次清运后，甲方应在3日内确认磅单或对账单，"
        "超过时间未确认的，视为对磅单及对账单无异议。"
    )
    add_body_para(doc,
        "5、合同确认后，乙方开具相应的1%增值税发票给甲方，甲方应在收到乙方发票后的5日内，向乙方全额支付款项。"
    )

    # ── 三、甲方的权利义务 ──
    add_section_heading(doc, "三、甲方的权利义务：")
    add_body_para(doc, "1、甲方应向乙方提供其《工商营业执照》复印件并保证该份材料为正规有效材料，同时交由乙方存档。")
    add_body_para(doc,
        "2、甲方应向乙方提供需要处置的一般工业固废清单。甲方所产生的一般工业固废需要清运时，"
        "需提前 5 个工作日通知乙方，双方确认清运时间和数量。如遇特殊情况，双方沟通确认清运时间。"
    )
    add_body_para(doc,
        "3、甲方必须按照一般工业固废的不同性质进行分类存放、标示清楚，不在本合同约定范围内的废弃物及不明废物不属于本合同范围。"
        "如甲方将超出本合同约定范围外的或不明废物混装，乙方可拒绝装车，产生的费用由甲方承担。"
    )
    add_body_para(doc,
        "4、甲方负责一般工业固废分类管理，严格把关严禁混入危险废物（如油漆桶、喷灌等沾染化学品包装物）。"
        "一经发现乙方有权拒绝，产生的费用和责任由甲方承担。"
    )
    add_body_para(doc, "5、甲方负责一般工业固废的装车作业。")
    add_body_para(doc,
        "6、甲方有责任将其内部有关交通、安全及环境管理的规定告知乙方。本合同项下一般工业固废，在乙方接收前，"
        "甲方应依照法律法规及地方政策等规定，妥善收集、保管、存储，期间发生的人身伤亡、财产损害事故均由甲方承担责任。"
    )

    # ── 四、乙方的权利义务 ──
    add_section_heading(doc, "四、乙方的权利义务：")
    add_body_para(doc, "1、乙方应向甲方提供其《工商营业执照》复印件，并保证相关证件合法有效，同时交由甲方存档。")
    add_body_para(doc, "2、乙方在接到甲方一般工业固废转移需求后，确认一般工业固废转移的时间并及时安排专人、专车前往甲方收运有关废物。")
    add_body_para(doc, "3、乙方保证遵守甲方内部有关交通、安全及环境管理的规定。按双方商议的计划到甲方收取一般工业固废，保证不影响甲方正常生产、经营活动。")
    add_body_para(doc,
        "4、乙方及其委托单位的收运车辆及司机与押运员，应当在甲方厂区内文明作业，并遵守甲方的相关环境及安全管理规定，"
        "若在收运过程中因乙方原因造成任何人员或财物的损伤亡失，概由乙方负责。"
    )
    add_body_para(doc, "5、乙方处置甲方委托处置的一般工业固废时，必须严格执行《中华人民共和国固体废物污染环境防治法》等相关环保法律、法规、文件。")
    add_body_para(doc,
        "6、乙方有义务接受甲方对处置其所委托的废物的过程监督，如乙方对废物的处置不符合国家及环保部门的相关规定，甲方有权向环境主管部门举报。"
    )
    add_body_para(doc, "7、乙方运输、利用固体废物，应当采取措施，防止或者减少固体废物对环境的污染，对所造成的环境污染依法承担责任。")
    add_body_para(doc, "8、乙方运输、利用固体废物，应当加强对相关设施、设备和场所的管理和维护，保证其正常运行和使用。")
    add_body_para(doc,
        "9、乙方运输、利用固体废物，应当采取防扬散、防流失、防渗漏或者其他防止污染环境的措施，"
        "不得擅自倾倒、堆放、丢弃、遗撒固体废物。"
    )
    add_body_para(doc, "10、乙方运输、利用固体废物，应当依法及时公开固体废物污染环境防治信息，主动接受社会监督。")
    add_body_para(doc, "11、乙方运输、利用工业固体废物，应当将运输、利用情况告知产生工业固体废物的单位。")

    # ── 五、责任承担 ──
    add_section_heading(doc, "五、责任承担：")
    add_body_para(doc, "1、因甲方未如实注明或告知一般工业固废的不同性质所引起的环境安全事故、人身安全事故责任及因此造成的一切损失均由甲方承担。")
    add_body_para(doc, "2、因甲方未如实注明或告知乙方存在不明物从而引起的环境安全事故、人身安全事故责任及因此造成的一切损失均由甲方承担。")
    add_body_para(doc, "3、一般工业固废在甲方厂区内收集、临时贮存过程中发生的全部责任及因此造成的一切损失均由甲方承担。")
    add_body_para(doc, "4、一般工业固废转运至乙方后，在贮存及处置过程中发生违法行为所导致的责任由乙方承担。")
    add_body_para(doc, "5、如任一方违反本合同项下作出的承诺或保证的，因此造成的全部责任及一切损失均由违约方承担。")
    add_body_para(doc, "6、在本合同有效期后，乙方在同等条件下享有续签合同的优先权。")

    # ── 六、适用法律和争议解决 ──
    add_section_heading(doc, "六、适用法律和争议解决：")
    add_body_para(doc,
        "本合同适用中华人民共和国法律并按其解释。因本合同所发生的争议，由甲乙双方协商解决；"
        "协商不成的，双方当事人选择向乙方所在地人民法院提起诉讼，争议期间，各方仍应继续履行未涉争议的条款。"
    )

    # ── 七、其它事项 ──
    add_section_heading(doc, "七、其它事项：")
    add_body_para_uvar(doc, [("1、本合同经双方盖章后生效，合同有效期自 ", False), (start_date, True), ("至 ", False), (end_date, True), ("止。", False)])
    add_body_para(doc, "2、本合同一式贰份，甲方一份，乙方一份，具有同等法律效力。")
    add_body_para(doc, "3、合同期内物价指数和税收政策有较大变动（如燃料油、水、电等其他商品价格上涨），经双方协商后适当调整处理费用。")
    add_body_para(doc, "4、未尽事宜，经甲乙双方协商一致后，另行制定补充条款。补充条款经甲乙双方签章后纳入本合同范畴，为本合同不可分割的一部分。")

    doc.add_paragraph()

    # ── 签章表 ──
    build_signature_table(doc, party_a, party_b, sign_date)

    return doc


# ─── CLI 入口 ─────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="一般工业固废处置协议生成器 v2")
    parser.add_argument("--config", "-c", required=True, help="配置文件路径（JSON）")
    parser.add_argument("--output", "-o", required=True, help="输出文件路径（.docx）")
    args = parser.parse_args()

    with open(args.config, "r", encoding="utf-8") as f:
        config = json.load(f)

    doc = generate_contract(config)

    output_path = Path(args.output)
    if not output_path.suffix:
        output_path = output_path.with_suffix(".docx")
    doc.save(str(output_path))
    print(f"✅ 固废合同已生成: {output_path}")


if __name__ == "__main__":
    main()
