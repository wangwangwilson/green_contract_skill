#!/usr/bin/env python3
"""
环保技术与咨询服务合同生成器
严格按参考合同格式（环保服务上海乔麦包装机械2025.4.doc）生成
仅替换：甲乙方信息、合同期限、危废项目表、第四条金额和收款账号

用法:
    python3 generate_service_contract.py --config config.json --output output.docx

配置格式(JSON):
{
  "party_a": {
    "name": "上海XXX有限公司",
    "address": "上海市奉贤区xxx",
    "contact": "张三",
    "phone": "138xxxxxxxx"
  },
  "party_b": {
    "keyword": "竹蒙"
  },
  "contract_info": {
    "start_date": "2026/03/28",
    "end_date": "2027/03/27",
    "sign_date": "2026年3月28日"
  },
  "service_items": {
    "hazardous_waste": {
      "amount": "4500.0",
      "service_fee": "5500元",
      "disposal_fee": "5000",
      "transport_fee": "1500",
      "waste_items": [
        {
          "code": "900-041-49",
          "names": ["废桶"],
          "quantity": "0.01"
        }
      ]
    },
    "three_wastes_detection": {
      "amount": "3000.0"
    }
  }
}

说明:
- hazardous_waste.service_fee/disposal_fee/transport_fee: 所有危废项目共享，在表格中垂直合并
- hazardous_waste.waste_items: 每项只需 code, names, quantity（不需要每项重复费用）
- three_wastes_detection.amount: 三废检测费，如有则在表格备注列显示"三废检测费用为XXXX元"
- 第四条不再包含乙方付款账户和银行信息
"""

import argparse
import json
import os
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.enum.table import WD_TABLE_ALIGNMENT
except ImportError:
    print("请先安装 python-docx: pip install python-docx")
    sys.exit(1)


# ─── 废物代码知识库 ──────────────────────────────────────────────────────────
WASTE_CODE_DB = {
    "271-001-02": "化学合成原料药生产过程中产生的蒸馏及反应残余物",
    "271-002-02": "化学合成原料药生产过程中产生的废母液及反应基废物",
    "900-002-03": "销售及使用过程中产生的失效、变质、不合格、淘汰、伪劣的化学药品和生物制品",
    "900-401-06": "卤化溶剂及混合溶剂",
    "900-402-06": "有机溶剂及混合溶剂",
    "251-001-08": "清洗矿物油设施产生的油/水和烃/水混合物",
    "900-199-08": "集中拆解过程产生的废矿物油及油泥",
    "900-201-08": "清洗金属零部件产生的废溶剂油（煤油/柴油/汽油等）",
    "900-210-08": "含油废水处理产生的浮油、浮渣和污泥",
    "900-005-09": "水压机维护产生的油/水、烃/水混合物或乳化液",
    "900-006-09": "机械加工产生的油/水、烃/水混合物或乳化液（切削油/切削液）",
    "900-007-09": "其他工艺产生的油/水、烃/水混合物或乳化液",
    "264-010-12": "油墨生产/配制产生的废蚀刻液",
    "900-250-12": "光漆涂布、喷漆工艺产生的废物",
    "900-252-12": "喷漆、上漆产生的废物",
    "900-299-12": "失效/变质/不合格油墨、染料、颜料、油漆（不包括水性漆）",
    "265-101-13": "树脂/合成乳胶/增塑剂/胶水合成产生的不合格产品",
    "900-014-13": "废弃的粘合剂和密封剂（不包括水基型和热熔型）",
    "900-039-49": "废活性炭（烟气/VOCs治理等）",
    "900-041-49": "废弃包装物、容器、过滤吸附介质",
    "900-047-49": "实验室废液及相关一次性用品等",
    "900-999-49": "危险化学品目录内危险化学品（需要销毁）",
}

# ─── 乙方数据库 ──────────────────────────────────────────────────────────────
PARTY_B_DATABASE = {
    "长盈": {
        "name": "上海长盈环保服务有限公司",
        "address": "上海市奉贤区联合北路303号",
        "contact": "鲍伟",
        "phone": "13564541108",
        "email": "zhumeng_ept@163.com",
        "bank_account": "10572000000155224",
        "bank_name": "华夏银行上海奉贤支行",
        "credit_code": "913101207702110580"
    },
    "星济": {
        "name": "上海星济工业废物处理有限公司",
        "address": "上海市奉贤区莲塘路299号",
        "contact": "陈辉",
        "phone": "13816025001",
        "email": "chenhui5@163.com",
        "bank_account": "31001972000050002386",
        "bank_name": "中国建设银行上海市星火支行",
        "credit_code": "91310120MAKADG0Y9A"
    },
    "竹蒙": {
        "name": "上海竹蒙绿能科技有限公司",
        "address": "上海市奉贤区星火开发区莲塘路251号8幢",
        "contact": "程强",
        "phone": "15618575238",
        "email": "",
        "bank_account": "621483870150133928",
        "bank_name": "中国农业银行上海奉贤支行",
        "credit_code": "91310120MAKAHKCA8N"
    },
    "应飒": {
        "name": "上海应飒环保科技有限公司",
        "address": "上海市奉贤区南桥镇宏伟路24号5幢7149室",
        "contact": "汪兴军",
        "phone": "15601853358",
        "email": "472885162@qq.com",
        "bank_account": "121947502910301",
        "bank_name": "招商银行股份有限公司上海奉贤支行",
        "credit_code": "91310120MA1HPDEPX6"
    },
    "东贤": {
        "name": "上海东贤环创科技有限公司",
        "address": "上海市奉贤区柘林镇胡桥村孙桥1602号6幢",
        "contact": "汪兴军",
        "phone": "15601853358",
        "email": "",
        "bank_account": "621483870150133929",
        "bank_name": "中国农业银行上海奉贤支行",
        "credit_code": "91310120MAEF8NNH8L"
    }
}


def get_waste_name_by_code(code):
    """给定代码时从知识库查标准名称"""
    return WASTE_CODE_DB.get(code, None)


def set_font(run, size_pt=10.5, bold=False, underline=False):
    """设置 run 字体"""
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(size_pt)
    run.bold = bold
    if underline:
        run.underline = True


def add_para(doc, text='', size=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent_chars=0, space_before=0, space_after=0):
    """添加普通段落"""
    para = doc.add_paragraph()
    para.alignment = align
    pf = para.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if indent_chars:
        pf.first_line_indent = Pt(size * indent_chars)
    if text:
        run = para.add_run(text)
        set_font(run, size, bold)
    return para


def add_mixed_para(doc, segments, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent_chars=0, size=10.5, space_before=0, space_after=0):
    """添加混合格式段落，segments = [{'text': ..., 'bold': ..., 'underline': ..., 'size': ...}]"""
    para = doc.add_paragraph()
    para.alignment = align
    pf = para.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if indent_chars:
        pf.first_line_indent = Pt(size * indent_chars)
    for seg in segments:
        run = para.add_run(seg.get('text', ''))
        set_font(run, seg.get('size', size), seg.get('bold', False), seg.get('underline', False))
    return para


def set_cell_text(cell, text, size=9, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    """设置表格单元格文字"""
    cell.text = ''
    para = cell.paragraphs[0]
    para.alignment = align
    run = para.add_run(text)
    set_font(run, size, bold)


def set_table_borders(table):
    """给表格添加实线边框"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tblBorders.append(border)
    tblPr.append(tblBorders)


def merge_cells_vertical(table, col_idx, start_row, end_row):
    """垂直合并指定列的单元格（start_row 到 end_row，含两端）"""
    if start_row >= end_row:
        return
    cell_start = table.cell(start_row, col_idx)
    cell_end = table.cell(end_row, col_idx)
    cell_start.merge(cell_end)


def set_cell_vertical_align(cell, align='center'):
    """设置单元格垂直对齐方式: center / top / bottom"""
    tc = cell._element
    tcPr = tc.get_or_add_tcPr()
    vAlign = OxmlElement('w:vAlign')
    vAlign.set(qn('w:val'), align)
    tcPr.append(vAlign)


def build_waste_table(doc, waste_items, service_fee_amount, disposal_fee, transport_fee, three_wastes_amount=None, merge_same_code=True):
    """
    构建危废服务明细表格（参考合同格式）
    列：危废名称代码 | 危废名称代码(含HW) | 年产生量(吨) | 危废管理服务费(一年) | 处置费(元/吨)含税 | 运输费(元/车) | 备注

    关键规则：
    - 所有危废项目共享：危废管理服务费、处置费、运输费、备注（垂直合并单元格）
    - 危废管理服务费固定文字："（包含危废管理系统，环保部门备案，危废合同资料等）"
    - 三废检测费如有，在备注列显示："三废检测费用为XXXX元"
    - 每个危废项目只需要：名称、代码、年产生量
    - 所有合并的共享列均上下居中
    - merge_same_code=False时，相同code的废物分开显示（不合并行）
    """
    # 处理废物数据：根据merge_same_code决定是否合并相同code
    # 优先使用用户传入的names，保持与危废合同一致
    if merge_same_code and waste_items:
        # 合并相同code的废物
        merged_items = {}
        for item in waste_items:
            code = item.get('code', '')
            if code not in merged_items:
                merged_items[code] = {
                    'code': code,
                    'names': list(item.get('names', [])),
                    'quantity': float(item.get('quantity', 0) or 0)
                }
            else:
                # 合并名称
                merged_items[code]['names'].extend(item.get('names', []))
                # 合并数量
                merged_items[code]['quantity'] += float(item.get('quantity', 0) or 0)
        # 转换回列表
        processed_items = []
        for code, data in merged_items.items():
            # 优先使用用户传入的names，保持与危废合同一致
            names_text = '、'.join(data['names']) if data['names'] else get_waste_name_by_code(code) or code
            processed_items.append({
                'code': code,
                'names_text': names_text,
                'quantity': str(data['quantity'])
            })
    else:
        # 不合并，每项单独显示
        processed_items = []
        for item in waste_items:
            code = item.get('code', '')
            # 优先使用用户传入的names，保持与危废合同一致
            user_names = item.get('names', [])
            names_text = '、'.join(user_names) if user_names else get_waste_name_by_code(code) or code
            processed_items.append({
                'code': code,
                'names_text': names_text,
                'quantity': str(item.get('quantity', ''))
            })
    
    num_items = len(processed_items)
    if num_items == 0:
        num_items = 1

    # 7列表格：1表头行 + N数据行
    table = doc.add_table(rows=1 + num_items, cols=7)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    headers = ['危废名称代码', '危废名称代码', '年产生量\n（吨）', '危废管理服务费\n（一年管理服务）', '处置费\n（元/吨）含税', '运输费\n（元/车）', '备注']
    hrow = table.rows[0]
    for i, h in enumerate(headers):
        set_cell_text(hrow.cells[i], h, size=9, bold=True)

    # 填充每个危废项目行
    for row_idx, item in enumerate(processed_items):
        row = table.rows[1 + row_idx]
        cells = row.cells
        # 列0：危废名称（左对齐）
        set_cell_text(cells[0], item['names_text'], size=9, align=WD_ALIGN_PARAGRAPH.LEFT)
        # 列1：危废代码
        set_cell_text(cells[1], item['code'], size=9)
        # 列2：年产生量
        set_cell_text(cells[2], item['quantity'], size=9)
        # 列3-6：留空（后续合并填充）

    # 如果没有危废项目，填充空行
    if not processed_items:
        for ci in range(7):
            set_cell_text(table.rows[1].cells[ci], '', size=9)

    # 垂直合并共享列（列3: 服务费, 列4: 处置费, 列5: 运输费, 列6: 备注）
    if num_items > 1:
        merge_cells_vertical(table, 3, 1, num_items)
        merge_cells_vertical(table, 4, 1, num_items)
        merge_cells_vertical(table, 5, 1, num_items)
        merge_cells_vertical(table, 6, 1, num_items)

    # 填充合并后的共享单元格（服务费）
    service_cell = table.cell(1, 3)
    service_cell.text = ''
    p = service_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run1 = p.add_run(str(service_fee_amount))
    set_font(run1, 9)
    run2 = p.add_run('\n（包含危废管理系统，环保部门备案，危废合同资料等）')
    set_font(run2, 8)
    set_cell_vertical_align(service_cell, 'center')

    # 处置费
    set_cell_text(table.cell(1, 4), str(disposal_fee), size=9)
    set_cell_vertical_align(table.cell(1, 4), 'center')

    # 运输费
    set_cell_text(table.cell(1, 5), str(transport_fee), size=9)
    set_cell_vertical_align(table.cell(1, 5), 'center')

    # 备注：三废检测费用（合并后填充）- 无三废检测时清空备注
    remark_cell = table.cell(1, 6)
    remark_cell.text = ''
    p = remark_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if three_wastes_amount and float(three_wastes_amount) > 0:
        run = p.add_run(f'三废检测费用为{float(three_wastes_amount):.0f}元')
        set_font(run, 8)
    # 如果没有三废检测，备注列保持空白（不显示任何内容）
    set_cell_vertical_align(remark_cell, 'center')

    return table


def generate_contract(config):
    """
    严格按参考合同格式生成服务合同
    参考：环保服务上海乔麦包装机械2025.4.doc
    """
    party_a = config.get('party_a', {})
    party_b_cfg = config.get('party_b', {})
    contract_info = config.get('contract_info', {})
    service_items = config.get('service_items', {})

    # ========== 信息缺失检测 ==========
    missing_fields = []
    warnings = []
    
    if not party_a.get('name'):
        missing_fields.append('甲方公司名称 (party_a.name)')
    if not party_a.get('contact'):
        missing_fields.append('甲方联系人 (party_a.contact)')
        warnings.append('⚠️ 甲方联系人未填写！')
    if not party_a.get('phone'):
        missing_fields.append('甲方电话 (party_a.phone)')
        warnings.append('⚠️ 甲方电话未填写！')
    if not party_a.get('address'):
        missing_fields.append('甲方地址 (party_a.address)')
        warnings.append('⚠️ 甲方地址未填写！')
    
    hazardous_waste = service_items.get('hazardous_waste', {})
    three_wastes = service_items.get('three_wastes_detection', {})
    waste_items = hazardous_waste.get('waste_items', [])
    
    if not waste_items:
        missing_fields.append('危废物品列表 (service_items.hazardous_waste.waste_items)')
        warnings.append('⚠️ 危废物品列表为空！')
    else:
        for i, item in enumerate(waste_items):
            if not item.get('code'):
                missing_fields.append(f'危废物品[{i}]代码 (waste_items[{i}].code)')
            if not item.get('names'):
                missing_fields.append(f'危废物品[{i}]名称 (waste_items[{i}].names)')
            if not item.get('quantity'):
                missing_fields.append(f'危废物品[{i}]数量 (waste_items[{i}].quantity)')
    
    if not contract_info.get('start_date'):
        missing_fields.append('合同开始日期 (contract_info.start_date)')
    if not contract_info.get('end_date'):
        missing_fields.append('合同结束日期 (contract_info.end_date)')
    if not contract_info.get('sign_date'):
        missing_fields.append('合同签署日期 (contract_info.sign_date)')
    
    if missing_fields:
        print('='*50)
        print('🔴 【技术服务合同生成告警】信息缺失！')
        print('='*50)
        print('缺失字段：')
        for field in missing_fields:
            print(f'  ❌ {field}')
        if warnings:
            print()
            for warn in warnings:
                print(warn)
        print('='*50)
        print()

    # 获取乙方信息（默认竹蒙）
    keyword = party_b_cfg.get('keyword', '竹蒙')
    if keyword in PARTY_B_DATABASE:
        party_b = dict(PARTY_B_DATABASE[keyword])
        # 允许覆盖
        for k, v in party_b_cfg.items():
            if v and k != 'keyword':
                party_b[k] = v
    else:
        raise ValueError(f"不支持的乙方: {keyword}，支持: {list(PARTY_B_DATABASE.keys())}")

    hw_amount = float(hazardous_waste.get('amount', 0)) if hazardous_waste else 0.0
    tw_amount = float(three_wastes.get('amount', 0)) if three_wastes else 0.0
    total_amount = hw_amount + tw_amount

    start_date = contract_info.get('start_date', '')
    end_date = contract_info.get('end_date', '')
    sign_date = contract_info.get('sign_date', '')

    doc = Document()

    # 页面设置（A4，上下2.54cm，左右3.17cm 接近参考合同）
    section = doc.sections[0]
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)

    # ─── 标题 ────────────────────────────────────────────────────────────────
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.space_before = Pt(0)
    title_para.paragraph_format.space_after = Pt(6)
    title_run = title_para.add_run('环保技术与咨询服务合同')
    set_font(title_run, 16, bold=True)

    # ─── 甲方信息 ─────────────────────────────────────────────────────────────
    add_mixed_para(doc, [
        {'text': '委托方（以下简称甲方）：'},
        {'text': party_a.get('name', ''), 'bold': True, 'underline': True},
    ], size=10.5)
    add_mixed_para(doc, [
        {'text': '地址  '},
        {'text': party_a.get('address', ''), 'underline': True},
    ], size=10.5)
    add_mixed_para(doc, [
        {'text': '联系人：'},
        {'text': f"   {party_a.get('contact', '')}      ", 'underline': True},
        {'text': '电话：'},
        {'text': party_a.get('phone', ''), 'underline': True},
    ], size=10.5)
    doc.add_paragraph()

    # ─── 乙方信息 ─────────────────────────────────────────────────────────────
    add_mixed_para(doc, [
        {'text': '服务方（以下简称乙方）：'},
        {'text': party_b.get('name', ''), 'bold': True, 'underline': True},
    ], size=10.5)
    add_mixed_para(doc, [
        {'text': '地址  '},
        {'text': party_b.get('address', ''), 'underline': True},
    ], size=10.5)
    add_mixed_para(doc, [
        {'text': '联系人：'},
        {'text': f" {party_b.get('contact', '')}", 'underline': True},
        {'text': '\t电话：'},
        {'text': party_b.get('phone', ''), 'underline': True},
    ], size=10.5)
    doc.add_paragraph()

    # ─── 前言 ─────────────────────────────────────────────────────────────────
    add_para(doc,
        f'         鉴于甲方具有提升自己环保规范化管理水平，安全，合理地管理其生产过程中产生的危险废弃物等方面的需求，结合乙方作为环保及危废管理方面专业具有丰富的相关经验，甲乙双方友好协商，就相关事项签订如下协议：',
        size=10.5)

    # ─── 一、服务内容 ──────────────────────────────────────────────────────────
    add_para(doc, '一、乙方提供的服务内容：', size=10.5, bold=True)
    add_para(doc, '1、危废管理方案落实：至甲方现场查验确认，人工整理指导，分类包装，企业规范危废仓库指导，危废贮存标识，企业环保台账，危废处置合同等核心工作。', size=10.5)
    add_para(doc, '2、危废环保流程指导：帮助甲方完成危废网上系统的业务开通操作的指导；甲方危废管理计划与应急预案，备案表及注册资料编制及办理的指导和协助。', size=10.5)
    add_para(doc, '3、危废转移申请：帮助甲方整理并向相关部门提供危废处置备案所需的基本书面材料的指导，完成甲方危废处置备案的指导工作。帮助甲方完成危废转移申请。', size=10.5)
    add_para(doc, '4、环保体系维护保障支持：甲方危废管理合规性实施情况的后续指导相关法律的技术咨询服务和指导工作。', size=10.5)

    # ─── 二、甲方职责 ─────────────────────────────────────────────────────────
    add_para(doc, '二、甲方职责：', size=10.5, bold=True)
    add_para(doc, '1、积极配合乙方，提供相应所需资料，并保证向乙方提供的各项文件、资料的真实性和可靠性承担法律责任。', size=10.5)
    add_para(doc, '2、在本协议签订前将甲方产出的危废名称及数量如实告知乙方。', size=10.5)
    add_para(doc, '3、甲方负责将废弃物进行分类，确保装车后包装完整，并及时按照处置单位所开发票金额支付处置费。', size=10.5)
    add_para(doc, '4、及时向乙方支付协议项下所约定的服务费用。', size=10.5)

    # ─── 三、危废项目表 ───────────────────────────────────────────────────────
    add_para(doc, '三、甲方所产生的危废名称及对应的服务价格：', size=10.5, bold=True)

    # 从配置中读取共享的费用信息
    hw_service_fee = hazardous_waste.get('service_fee', '')
    hw_disposal_fee = hazardous_waste.get('disposal_fee', '')
    hw_transport_fee = hazardous_waste.get('transport_fee', '')
    tw_amount_raw = three_wastes.get('amount', '0') if three_wastes else '0'
    
    # 是否合并相同code的废物（默认True，可通过配置覆盖）
    merge_same_code = service_items.get('merge_same_code', True)

    if waste_items:
        build_waste_table(doc, waste_items, hw_service_fee, hw_disposal_fee, hw_transport_fee, tw_amount_raw, merge_same_code)
    else:
        # 空表
        build_waste_table(doc, [], hw_service_fee, hw_disposal_fee, hw_transport_fee, tw_amount_raw, merge_same_code)

    doc.add_paragraph()

    # ─── 四、合同期限 ──────────────────────────────────────────────────────────
    add_para(doc, '四、合同期限：', size=10.5, bold=True)
    add_mixed_para(doc, [
        {'text': '本合同自双方签订盖章即日生效到  '},
        {'text': end_date, 'underline': True},
        {'text': '止。'},
    ], size=10.5)

    # ─── 五、协议金额及付款 ────────────────────────────────────────────────────
    add_para(doc, '五、协议金额及付款：', size=10.5, bold=True)

    # 构建金额文字（无三废检测时不显示三废检测费用）
    amount_parts = []
    if hw_amount > 0:
        amount_parts.append(f'乙方危废服务管理费为人民币{hw_amount:.0f}元')
    # 只有三废检测金额大于0时才显示
    if tw_amount > 0:
        amount_parts.append(f'三废检测费用为{tw_amount:.0f}元')

    if amount_parts:
        amount_text = '，'.join(amount_parts)
        total_text = f'{total_amount:.0f}'
    else:
        amount_text = '乙方危废服务管理费为人民币0元'
        total_text = '0'

    add_mixed_para(doc, [
        {'text': '经甲、乙双方协商一致，'},
        {'text': amount_text, 'underline': True},
        {'text': '，共计'},
        {'text': f'{total_text}元', 'underline': True},
        {'text': '由甲方在本协议签订后 60 日内一次性支付至乙方账户。'},
    ], size=10.5)

    # ─── 六、违约责任 ─────────────────────────────────────────────────────────
    add_para(doc, '六、违约责任：', size=10.5, bold=True)
    add_para(doc, '甲方应当按照协议约定及时向乙方支付服务费，若甲方逾期支付服务费的，逾期超过30日的，乙方有权单方解除本协议，停止对甲方的服务工作。', size=10.5)

    # ─── 七、其它约定 ─────────────────────────────────────────────────────────
    add_para(doc, '七、其它约定：', size=10.5, bold=True)
    add_para(doc, '1、乙方按照甲方的通知及时取样，并联系处置单位，协调双方的处置事宜，确保甲方危废根据处置合同及时运走并合法处理。', size=10.5)
    add_para(doc, '2、在服务过程中，若出现疑问或发生异议时，甲、乙双方应积极协商解决；协商不成的，均可向乙方所在地人民法院起诉。', size=10.5)
    add_para(doc, '本协议一式贰份，甲乙双方各执一份，经双方签字，盖章后生效。', size=10.5)
    doc.add_paragraph()

    # ─── 签字栏 ───────────────────────────────────────────────────────────────
    sig_table = doc.add_table(rows=4, cols=2)
    sig_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 移除表格边框
    tbl = sig_table._tbl
    tblPr = tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        border.set(qn('w:sz'), '0')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), 'FFFFFF')
        tblBorders.append(border)
    tblPr.append(tblBorders)

    def sig_cell(cell_obj, text, size=10.5):
        cell_obj.text = ''
        p = cell_obj.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(text)
        set_font(run, size)

    sig_cell(sig_table.rows[0].cells[0], f'甲方：{party_a.get("name", "")}')
    sig_cell(sig_table.rows[0].cells[1], f'乙方：{party_b.get("name", "")}')
    sig_cell(sig_table.rows[1].cells[0], f'代表：')
    sig_cell(sig_table.rows[1].cells[1], f'代表：{party_b.get("contact", "")}')
    sig_cell(sig_table.rows[2].cells[0], f'联系电话：')
    sig_cell(sig_table.rows[2].cells[1], f'联系电话：{party_b.get("phone", "")}')

    # 日期行
    sign_display = sign_date if sign_date else start_date.replace('/', '年', 1).replace('/', '月') + '日'
    sig_cell(sig_table.rows[3].cells[0], f'日期： {sign_display}')
    sig_cell(sig_table.rows[3].cells[1], f'日期： {sign_display}')

    return doc


def main():
    parser = argparse.ArgumentParser(description='环保技术与咨询服务合同生成器')
    parser.add_argument('--config', '-c', required=True, help='配置文件路径(JSON格式)')
    parser.add_argument('--output', '-o', required=True, help='输出文件路径(.docx)')
    args = parser.parse_args()

    with open(args.config, 'r', encoding='utf-8') as f:
        config = json.load(f)

    doc = generate_contract(config)

    output_path = Path(args.output)
    if not output_path.suffix:
        output_path = output_path.with_suffix('.docx')

    doc.save(str(output_path))
    print(f"✅ 服务合同已生成: {output_path}")


if __name__ == '__main__':
    main()
