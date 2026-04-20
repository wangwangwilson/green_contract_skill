#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
长盈危废处置合同生成器
基于官方模板"处理合同20250912长盈环保-常量合同模板.docx"填充生成
确保格式、字体、表格与原模板完全一致
"""

import sys
import json
import os
import shutil
import copy
import re
from datetime import datetime
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import lxml.etree as etree

# 模板路径（常量）
TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), '..', 'templates', 'chanying_hazwaste_template.docx')

# 列宽（DXA），与模板一致
COL_WIDTHS = [1433, 1674, 929, 1557, 923, 1206, 1103, 1210]

# 表格总宽度
TABLE_WIDTH = 10035


def make_run_props():
    """创建与模板一致的run属性XML"""
    rPr = OxmlElement('w:rPr')
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:hint'), 'eastAsia')
    rFonts.set(qn('w:asciiTheme'), 'minorEastAsia')
    rFonts.set(qn('w:hAnsiTheme'), 'minorEastAsia')
    rFonts.set(qn('w:eastAsiaTheme'), 'minorEastAsia')
    rFonts.set(qn('w:cstheme'), 'minorEastAsia')
    rPr.append(rFonts)
    szCs = OxmlElement('w:szCs')
    szCs.set(qn('w:val'), '21')
    rPr.append(szCs)
    return rPr


def make_cell_para(text, center=True):
    """创建单元格内段落XML"""
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:line'), '300')
    spacing.set(qn('w:lineRule'), 'auto')
    pPr.append(spacing)
    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), '71')
    ind.set(qn('w:leftChars'), '34')
    pPr.append(ind)
    if center:
        jc = OxmlElement('w:jc')
        jc.set(qn('w:val'), 'center')
        pPr.append(jc)
    pPr.append(make_run_props())
    p.append(pPr)

    if text:
        r = OxmlElement('w:r')
        r.append(make_run_props())
        t = OxmlElement('w:t')
        if text.startswith(' ') or text.endswith(' '):
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = text
        r.append(t)
        p.append(r)
    return p


def make_table_cell(text, width, center=True):
    """创建表格单元格"""
    tc = OxmlElement('w:tc')
    tcPr = OxmlElement('w:tcPr')
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(width))
    tcW.set(qn('w:type'), 'dxa')
    tcPr.append(tcW)
    vAlign = OxmlElement('w:vAlign')
    vAlign.set(qn('w:val'), 'center')
    tcPr.append(vAlign)
    tc.append(tcPr)
    tc.append(make_cell_para(text, center=center))
    return tc


def make_table_row(cells_data, row_height=240):
    """创建表格行
    cells_data: list of (text, width, center) 或 (text, width)
    """
    tr = OxmlElement('w:tr')
    # 行属性
    trPr = OxmlElement('w:trPr')
    trHeight = OxmlElement('w:trHeight')
    trHeight.set(qn('w:val'), str(row_height))
    trHeight.set(qn('w:hRule'), 'atLeast')
    trPr.append(trHeight)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'center')
    trPr.append(jc)
    tr.append(trPr)

    for item in cells_data:
        if len(item) == 3:
            text, width, center = item
        else:
            text, width = item
            center = True
        tr.append(make_table_cell(text, width, center=center))
    return tr


def make_table_borders():
    """创建表格边框XML"""
    borders = OxmlElement('w:tblBorders')
    for side in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        b = OxmlElement(f'w:{side}')
        b.set(qn('w:val'), 'single')
        b.set(qn('w:color'), 'auto')
        b.set(qn('w:sz'), '4')
        b.set(qn('w:space'), '0')
        borders.append(b)
    return borders


def make_cell_margin():
    """创建表格单元格边距"""
    cellMar = OxmlElement('w:tblCellMar')
    for side, val in [('top', '0'), ('left', '108'), ('bottom', '0'), ('right', '108')]:
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), val)
        m.set(qn('w:type'), 'dxa')
        cellMar.append(m)
    return cellMar


def build_waste_table(doc, waste_items):
    """构建废物信息表格，与原模板完全一致"""
    from docx.oxml import OxmlElement

    # 创建表格
    tbl = OxmlElement('w:tbl')

    # 表格属性
    tblPr = OxmlElement('w:tblPr')
    tblStyle = OxmlElement('w:tblStyle')
    tblStyle.set(qn('w:val'), '6')
    tblPr.append(tblStyle)
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), str(TABLE_WIDTH))
    tblW.set(qn('w:type'), 'dxa')
    tblPr.append(tblW)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'center')
    tblPr.append(jc)
    tblPr.append(make_table_borders())
    tblLayout = OxmlElement('w:tblLayout')
    tblLayout.set(qn('w:type'), 'fixed')
    tblPr.append(tblLayout)
    tblPr.append(make_cell_margin())
    tbl.append(tblPr)

    # 列宽定义
    tblGrid = OxmlElement('w:tblGrid')
    for w in COL_WIDTHS:
        gridCol = OxmlElement('w:gridCol')
        gridCol.set(qn('w:w'), str(w))
        tblGrid.append(gridCol)
    tbl.append(tblGrid)

    # 表头行
    header_texts = [
        '危废名称', '危废代码', '包装',
        '危废成份\n与比例', '处置\n计划',
        '处理费\n（元/吨）', '处置量（吨/年）', '备注'
    ]
    header_row = make_table_row(
        [(h, COL_WIDTHS[i]) for i, h in enumerate(header_texts)],
        row_height=240
    )
    tbl.append(header_row)

    # 废物数据行
    for item in waste_items:
        name = item.get('name', '')
        code = item.get('code', '')
        packaging = item.get('packaging', '袋装')
        composition = item.get('composition', '')
        disposal = item.get('disposal', '焚烧')
        unit_price = item.get('unit_price', '')
        quantity = item.get('quantity', '')
        remark = '按实际处置量，收取处置费。'

        row_data = [
            (name, COL_WIDTHS[0]),
            (code, COL_WIDTHS[1]),
            (packaging, COL_WIDTHS[2]),
            (composition, COL_WIDTHS[3]),
            (disposal, COL_WIDTHS[4]),
            (unit_price, COL_WIDTHS[5]),
            (quantity, COL_WIDTHS[6]),
            (remark, COL_WIDTHS[7], False),
        ]
        data_row = make_table_row(row_data, row_height=240)
        tbl.append(data_row)

    # 备注行（横跨8列）
    remark_text = (
        '备注：1、甲方必须按照周期提供危险废弃物给乙方处置，处置方式为焚烧，处置价格为含增值税6%价格。\n'
        '甲方通过邮件、微信或网页端的方式书面通知乙方，联系物流公司装运，包括装运危险废物的种类以及数量。'
        '乙方接到甲方装运危险废弃物通知之日起，在许可证有效期内设备正常运行的情况下15个工作日内装运。\n'
        '如装运量超过合同量时，应及时办理联单等相关手续并按实际装运量和实际装运车次结算。\n'
        '由甲方填写描述危废状况                                                       。'
    )
    remark_row = OxmlElement('w:tr')
    remark_trPr = OxmlElement('w:trPr')
    remark_trHeight = OxmlElement('w:trHeight')
    remark_trHeight.set(qn('w:val'), '152')
    remark_trHeight.set(qn('w:hRule'), 'atLeast')
    remark_trPr.append(remark_trHeight)
    jc2 = OxmlElement('w:jc')
    jc2.set(qn('w:val'), 'center')
    remark_trPr.append(jc2)
    remark_row.append(remark_trPr)

    # 合并行的单元格
    remark_tc = OxmlElement('w:tc')
    remark_tcPr = OxmlElement('w:tcPr')
    remark_tcW = OxmlElement('w:tcW')
    remark_tcW.set(qn('w:w'), str(TABLE_WIDTH))
    remark_tcW.set(qn('w:type'), 'dxa')
    remark_tcPr.append(remark_tcW)
    gridSpan = OxmlElement('w:gridSpan')
    gridSpan.set(qn('w:val'), '8')
    remark_tcPr.append(gridSpan)
    vAlign = OxmlElement('w:vAlign')
    vAlign.set(qn('w:val'), 'center')
    remark_tcPr.append(vAlign)
    remark_tc.append(remark_tcPr)

    # 备注内容 - 多段
    lines = remark_text.split('\n')
    for line_text in lines:
        p = OxmlElement('w:p')
        pPr = OxmlElement('w:pPr')
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:line'), '300')
        spacing.set(qn('w:lineRule'), 'auto')
        pPr.append(spacing)
        jcl = OxmlElement('w:jc')
        jcl.set(qn('w:val'), 'left')
        pPr.append(jcl)
        pPr.append(make_run_props())
        p.append(pPr)
        if line_text:
            r = OxmlElement('w:r')
            r.append(make_run_props())
            t = OxmlElement('w:t')
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t.text = line_text
            r.append(t)
            p.append(r)
        remark_tc.append(p)
    remark_row.append(remark_tc)
    tbl.append(remark_row)

    return tbl


def set_para_text(para, new_text):
    """替换段落文字，保留格式"""
    # 清除所有现有run的文本
    for run in para.runs:
        run.text = ''
    # 如果有runs，在第一个run设置文字
    if para.runs:
        para.runs[0].text = new_text
    else:
        # 创建新run
        r = OxmlElement('w:r')
        r.append(make_run_props())
        t = OxmlElement('w:t')
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = new_text
        r.append(t)
        para._p.append(r)


def find_and_replace_in_para(para, old, new):
    """在段落中查找并替换文本"""
    if old in para.text:
        # 处理多个runs合并的情况
        full_text = para.text
        new_full = full_text.replace(old, new)
        # 清空所有runs
        for run in para.runs:
            run.text = ''
        # 在第一个run写入新文本
        if para.runs:
            para.runs[0].text = new_full
        else:
            r = OxmlElement('w:r')
            r.append(make_run_props())
            t = OxmlElement('w:t')
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t.text = new_full
            r.append(t)
            para._p.append(r)
        return True
    return False


def generate_contract(config, output_path):
    """
    主函数：基于模板生成长盈危废处置合同

    config: dict with keys:
      - party_a: {name, contact, phone, address(optional), email(optional)}
      - waste_items: list of {code, names, packaging, quantity, unit_price, disposal}
      - transport_fee: str (运输费，默认1700)
      - start_date: str (YYYY/MM/DD or YYYY年MM月DD日)
      - end_date: str
      - contract_no: str (可选合同编号)
      - merge_same_code: bool (是否合并相同code的废物，默认True)
    """
    # ========== 信息缺失检测 ==========
    missing_fields = []
    warnings = []
    
    party_a = config.get('party_a', {})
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
    
    waste_items = config.get('waste_items', [])
    if not waste_items:
        missing_fields.append('危废物品列表 (waste_items)')
        warnings.append('⚠️ 危废物品列表为空！')
    else:
        for i, item in enumerate(waste_items):
            if not item.get('code'):
                missing_fields.append(f'危废物品[{i}]代码 (waste_items[{i}].code)')
            if not item.get('names'):
                missing_fields.append(f'危废物品[{i}]名称 (waste_items[{i}].names)')
            if not item.get('quantity'):
                missing_fields.append(f'危废物品[{i}]数量 (waste_items[{i}].quantity)')
    
    if not config.get('start_date'):
        missing_fields.append('合同开始日期 (start_date)')
    if not config.get('end_date'):
        missing_fields.append('合同结束日期 (end_date)')
    
    if missing_fields:
        print('='*50)
        print('🔴 【危废合同生成告警】信息缺失！')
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
    
    template_path = TEMPLATE_PATH
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"模板文件不存在: {template_path}")

    # 复制模板
    shutil.copy2(template_path, output_path)
    doc = Document(output_path)

    a_name = party_a.get('name', '')
    a_address = party_a.get('address', '')
    a_contact = party_a.get('contact', '')
    a_phone = party_a.get('phone', '')
    a_email = party_a.get('email', 'zhumeng_ept@163.com')  # 默认邮箱

    # 运输费根据危废处置公司判断：长盈1700元/车，星济1500元/车
    default_transport_fee = '1700'
    transport_fee = config.get('transport_fee', default_transport_fee)
    contract_no = config.get('contract_no', '')

    # 日期解析
    raw_start = config.get('start_date', '')
    raw_end = config.get('end_date', '')
    # 标准化为 YYYY年MM月DD日
    def fmt_date_cn(d):
        d = d.replace('/', '-')
        try:
            dt = datetime.strptime(d, '%Y-%m-%d')
            return f"{dt.year}年{dt.month:02d}月{dt.day:02d}日"
        except:
            return d
    start_cn = fmt_date_cn(raw_start) if raw_start else '2026年01月01日'
    end_cn = fmt_date_cn(raw_end) if raw_end else '2026年12月31日'

    # 从YYYY年MM月DD日提取各部分，用于有效期段落格式
    def parse_date_parts(cn_date):
        m = re.match(r'(\d+)年(\d+)月(\d+)日', cn_date)
        if m:
            return m.group(1), m.group(2).lstrip('0') or '0', m.group(3).lstrip('0') or '0'
        return '', '', ''

    s_y, s_m, s_d = parse_date_parts(start_cn)
    e_y, e_m, e_d = parse_date_parts(end_cn)

    # 处理废物数据
    waste_items = config.get('waste_items', [])
    merge_same_code = config.get('merge_same_code', True)
    
    if merge_same_code:
        # 合并同code废物
        merged = {}
        for item in waste_items:
            code = item.get('code', '')
            if code not in merged:
                merged[code] = {
                    'code': code,
                    'name': '、'.join(item.get('names', [item.get('name', '')])),
                    'names': list(item.get('names', [item.get('name', '')])),
                    'packaging': item.get('packaging', '袋装'),
                    'composition': item.get('composition', ''),
                    'disposal': item.get('disposal', '焚烧'),
                    'unit_price': str(item.get('unit_price', '5000')),
                    'quantity': str(item.get('quantity', '')),
                }
            else:
                # 合并名称
                new_names = item.get('names', [item.get('name', '')])
                merged[code]['names'].extend(new_names)
                merged[code]['name'] = '、'.join(merged[code]['names'])
                # 合并数量（如果有）
                try:
                    old_qty = float(merged[code]['quantity'] or 0)
                    new_qty = float(item.get('quantity', 0) or 0)
                    merged[code]['quantity'] = str(round(old_qty + new_qty, 3))
                except:
                    pass
        waste_list = list(merged.values())
    else:
        # 不合并，每项单独列出（但相同code的names会合并显示）
        waste_list = []
        for item in waste_items:
            waste_list.append({
                'code': item.get('code', ''),
                'name': '、'.join(item.get('names', [item.get('name', '')])),
                'packaging': item.get('packaging', '袋装'),
                'composition': item.get('composition', ''),
                'disposal': item.get('disposal', '焚烧'),
                'unit_price': str(item.get('unit_price', '5000')),
                'quantity': str(item.get('quantity', '')),
            })

    # ===== 填充文档 =====

    # 1. 合同编号（段落0）
    para0 = doc.paragraphs[0]
    if contract_no:
        find_and_replace_in_para(para0, '常量合同编号：', f'合同编号：{contract_no}')
    # 如无编号，保持原样（常量合同编号：不变）

    # 2. 甲方信息（段落2）- "甲方：  经营地址为："
    para2 = doc.paragraphs[2]
    # 替换甲方名称和地址
    new_text2 = f'甲方：{a_name}          经营地址为：{a_address}'
    # 保留原格式，只替换文本
    for run in para2.runs:
        run.text = ''
    if para2.runs:
        para2.runs[0].text = new_text2
    else:
        from docx.oxml import OxmlElement
        r = OxmlElement('w:r')
        r.append(make_run_props())
        t = OxmlElement('w:t')
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = new_text2
        r.append(t)
        para2._p.append(r)

    # 3. 运输费（段落24）
    para24 = doc.paragraphs[24]
    # 替换运输费数字
    if find_and_replace_in_para(para24, '1700', str(transport_fee)):
        pass
    else:
        set_para_text(para24, f'运输费用： {transport_fee} （元/车）（含税6%）')

    # 4. 有效期（段落32）- 填写的内容添加下划线
    from docx.oxml import OxmlElement
    para32 = doc.paragraphs[32]
    # 清空段落
    para32._p.clear()
    # 重新构建段落，固定文字无下划线，变量有下划线
    pPr = OxmlElement('w:pPr')
    pPr.append(make_run_props())
    para32._p.append(pPr)
    
    def add_run_with_underline(para, text, underline=False):
        r = OxmlElement('w:r')
        rPr = make_run_props()
        if underline:
            u = OxmlElement('w:u')
            u.set(qn('w:val'), 'single')
            rPr.append(u)
        r.append(rPr)
        t = OxmlElement('w:t')
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = text
        r.append(t)
        para._p.append(r)
    
    add_run_with_underline(para32, '本合同有效期  ', False)
    add_run_with_underline(para32, s_y, True)
    add_run_with_underline(para32, '  年  ', False)
    add_run_with_underline(para32, s_m, True)
    add_run_with_underline(para32, '  月  ', False)
    add_run_with_underline(para32, s_d, True)
    add_run_with_underline(para32, '  日起至  ', False)
    add_run_with_underline(para32, e_y, True)
    add_run_with_underline(para32, '  年  ', False)
    add_run_with_underline(para32, e_m, True)
    add_run_with_underline(para32, '  月  ', False)
    add_run_with_underline(para32, e_d, True)
    add_run_with_underline(para32, '  日止。', False)

    # 5. 废物信息表格（表格0）- 替换整个表格
    # 找到表格0在文档body中的位置
    body = doc.element.body
    old_tbl = doc.tables[0]._element
    new_tbl = build_waste_table(doc, waste_list)
    body.replace(old_tbl, new_tbl)

    # 5.5 邮箱段落（段落22）- 甲方接收危废处置情况告客户通知书专用邮箱
    para22 = doc.paragraphs[22]
    # 清空段落，重新构建：固定文字无下划线，邮箱有下划线
    para22._p.clear()
    pPr22 = OxmlElement('w:pPr')
    pPr22.append(make_run_props())
    para22._p.append(pPr22)
    
    add_run_with_underline(para22, '甲方接收危废处置情况告客户通知书专用邮箱：', False)
    add_run_with_underline(para22, a_email, True)

    # 6. 甲方账户信息表格（表格2，现在是表格1，原表格0被替换后重新索引）
    # 重新获取表格引用
    doc2 = doc  # 继续使用同一个doc对象（表格索引会更新）
    # 表格2（原index=1）：账户信息
    acct_table = doc2.tables[1]
    # 行1 col3: 甲方单位名称
    acct_table.rows[1].cells[3].text = a_name
    # 行2 col3: 甲方开户银行（留空）
    acct_table.rows[2].cells[3].text = ''
    # 行3 col3: 甲方银行账号（留空）
    acct_table.rows[3].cells[3].text = ''
    # 行4 col3: 甲方税号（留空）
    acct_table.rows[5].cells[3].text = ''
    
    # 设置账户表格的段落属性，防止分页
    from docx.oxml import OxmlElement as OE
    for row in acct_table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                pPr = para._p.get_or_add_pPr()
                # 添加 keepNext 防止段落与下一段分页
                keepNext = OE('w:keepNext')
                pPr.append(keepNext)
                # 添加 keepLines 防止段落内部分页
                keepLines = OE('w:keepLines')
                pPr.append(keepLines)
    
    # 设置表格属性，防止表格跨页
    tbl = acct_table._tbl
    tblPr = tbl.tblPr
    # 添加表格行属性，防止跨页断开
    for row in acct_table.rows:
        tr = row._tr
        trPr = tr.get_or_add_trPr()
        # 设置不允许跨页断开
        cantSplit = OE('w:cantSplit')
        trPr.append(cantSplit)

    # 7. 联系人信息表格（表格3，原index=2）
    contact_table = doc2.tables[2]
    # 辅助函数：设置带下划线的单元格文本
    def set_cell_with_underline(cell, text):
        """设置单元格文本，并添加下划线格式"""
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = 0  # 左对齐
        # 添加下划线run
        run = p.add_run(text)
        run.font.underline = True
        run.font.name = '宋体'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    
    # 行1: 甲方（发票）联系人信息
    set_cell_with_underline(contact_table.rows[1].cells[1], a_contact)
    set_cell_with_underline(contact_table.rows[1].cells[2], a_phone)
    set_cell_with_underline(contact_table.rows[1].cells[3], a_address)
    set_cell_with_underline(contact_table.rows[1].cells[4], a_email)
    # 行2: 甲方（装运）联系人信息
    set_cell_with_underline(contact_table.rows[2].cells[1], a_contact)
    set_cell_with_underline(contact_table.rows[2].cells[2], a_phone)
    set_cell_with_underline(contact_table.rows[2].cells[3], a_address)
    set_cell_with_underline(contact_table.rows[2].cells[4], a_email)

    # 8. 签署表格（表格4，原index=3）
    sign_table = doc2.tables[3]
    # 行0 col0: 甲方签章行（保持格式，只替换甲方名称）
    sign_cell = sign_table.rows[0].cells[0]
    sign_text = f'甲方：{a_name}    （盖章）\n负责人签字：\n日期:       年      月     日'
    for para in sign_cell.paragraphs:
        for run in para.runs:
            run.text = ''
    if sign_cell.paragraphs:
        sign_cell.paragraphs[0].runs[0].text = sign_text if sign_cell.paragraphs[0].runs else ''
        if not sign_cell.paragraphs[0].runs:
            r = OxmlElement('w:r')
            r.append(make_run_props())
            t = OxmlElement('w:t')
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t.text = sign_text
            r.append(t)
            sign_cell.paragraphs[0]._p.append(r)

    doc2.save(output_path)
    print(f"[OK] 合同已生成: {output_path}")
    return True


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("用法: python3 generate_chanying_hazwaste_contract.py '<JSON_CONFIG>' '<OUTPUT_PATH>'")
        sys.exit(1)

    config_str = sys.argv[1]
    output_path = sys.argv[2]

    try:
        config = json.loads(config_str)
    except json.JSONDecodeError as e:
        print(f"[ERROR] JSON解析失败: {e}")
        sys.exit(1)

    try:
        generate_contract(config, output_path)
    except Exception as e:
        import traceback
        print(f"[ERROR] 合同生成失败: {e}")
        traceback.print_exc()
        sys.exit(1)
