#!/usr/bin/env node
/**
 * 星济危废合同生成脚本
 * 用法: node generate_hazwaste_contract.js '<JSON配置>'
 *
 * JSON配置格式:
 * {
 *   "party_a": {
 *     "name": "上海XXX有限公司",
 *     "contact": "张三",
 *     "phone": "138xxxxxxxx",
 *     "address": "上海市XX区XX路XX号"
 *   },
 *   "waste_items": [
 *     {
 *       "code": "900-041-49",
 *       "category": "HW49 其他废物",
 *       "names": ["废手套", "废抹布"],
 *       "packaging": "袋装",
 *       "quantity": "0.05",
 *       "disposal": "焚烧",
 *       "unit_price": "5000"
 *     }
 *   ],
 *   "start_date": "2026/03/25",
 *   "end_date": "2027/03/24",
 *   "output_path": "/path/to/output/乙方公司名_危废.docx"
 * }
 */

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign,
  UnderlineType
} = require('docx');
const fs = require('fs');

// ─── 星济公司经营范围(用于智能匹配和验证) ─────────────────────────
const XINGJI_WASTE_CAPABILITIES = {
  "HW02": {
    "items": [
      {"code": "271-001-02", "description": "化学合成原料药生产过程中产生的蒸馏及反应残余物"},
      {"code": "271-002-02", "description": "化学合成原料药生产过程中产生的废母液及反应基废物"},
      {"code": "271-003-02", "description": "化学合成原料药生产过程中产生的废脱色过滤介质"},
      {"code": "271-004-02", "description": "化学合成原料药生产过程中产生的废吸附剂"},
      {"code": "271-005-02", "description": "化学合成原料药生产过程中的废弃产品及中间体"},
      {"code": "272-001-02", "description": "化学药品制剂生产过程中原料药提纯精制、再加工产生的蒸馏及反应残余物"},
      {"code": "272-003-02", "description": "化学药品制剂生产过程中产生的废脱色过滤介质及吸附剂"},
      {"code": "272-005-02", "description": "化学药品制剂生产过程中产生的废弃产品及原料药"},
      {"code": "276-001-02", "description": "生物技术生产过程中产生的蒸馏及反应残余物"},
      {"code": "276-002-02", "description": "生物技术生产过程中产生的废母液、反应基和培养基废物"},
      {"code": "276-003-02", "description": "生物技术生产过程中产生的废脱色过滤介质"},
      {"code": "276-004-02", "description": "生物技术生产过程中产生的废吸附剂"},
      {"code": "276-005-02", "description": "生物技术生产过程中产生的废弃产品、原料药和中间体"}
    ]
  },
  "HW03": {
    "items": [
      {"code": "900-002-03", "description": "销售及使用过程中产生的失效、变质、不合格、淘汰、伪劣的化学药品和生物制品"}
    ]
  },
  "HW04": {"all": true, "items": []},
  "HW06": {
    "items": [
      {"code": "900-401-06", "description": "卤化溶剂及混合溶剂"},
      {"code": "900-402-06", "description": "有机溶剂及混合溶剂"},
      {"code": "900-405-06", "description": "再生处理过程产生的废活性炭及其他过滤吸附介质"},
      {"code": "900-407-06", "description": "分馏再生过程产生的高沸物和釜底残渣"},
      {"code": "900-409-06", "description": "再生处理过程产生的废水处理浮渣和污泥（不包括废水生化污泥）"}
    ]
  },
  "HW08": {
    "items": [
      {"code": "251-001-08", "description": "清洗矿物油设施产生的油/水和烃/水混合物"},
      {"code": "900-199-08", "description": "集中拆解过程产生的废矿物油及油泥"},
      {"code": "900-201-08", "description": "清洗金属零部件产生的废溶剂油（煤油/柴油/汽油等）"},
      {"code": "900-210-08", "description": "含油废水处理产生的浮油、浮渣和污泥（不包括生化污泥）"}
    ]
  },
  "HW09": {
    "items": [
      {"code": "900-005-09", "description": "水压机维护产生的油/水、烃/水混合物或乳化液"},
      {"code": "900-006-09", "description": "机械加工产生的油/水、烃/水混合物或乳化液（切削油/切削液）"},
      {"code": "900-007-09", "description": "其他工艺产生的油/水、烃/水混合物或乳化液"}
    ]
  },
  "HW11": {"all": true, "items": []},
  "HW12": {
    "items": [
      {"code": "264-010-12", "description": "油墨生产/配制产生的废蚀刻液"},
      {"code": "264-011-12", "description": "染料/颜料生产产生的废母液、残渣、废吸附剂和中间体废物"},
      {"code": "264-012-12", "description": "油墨/染料/颜料/油漆生产产生的废水处理污泥"},
      {"code": "264-013-12", "description": "油漆/油墨生产、配制和使用产生的含颜料、油墨的废有机溶剂"},
      {"code": "900-250-12", "description": "光漆涂布、喷漆工艺产生的废物"},
      {"code": "900-251-12", "description": "阻挡层涂敷产生的废物"},
      {"code": "900-252-12", "description": "喷漆、上漆产生的废物"},
      {"code": "900-253-12", "description": "丝网印刷产生的废物"},
      {"code": "900-254-12", "description": "遮盖油涂敷产生的废物"},
      {"code": "900-255-12", "description": "着色过程产生的废颜料"},
      {"code": "900-299-12", "description": "失效/变质/不合格油墨、染料、颜料、油漆（不包括水性漆）"}
    ]
  },
  "HW13": {
    "items": [
      {"code": "265-101-13", "description": "树脂/合成乳胶/增塑剂/胶水合成产生的不合格产品"},
      {"code": "265-102-13", "description": "树脂/合成乳胶/增塑剂/胶水生产产生的废母液"},
      {"code": "265-103-13", "description": "精馏/分离/精制产生的釜底残液、废过滤介质和残渣"},
      {"code": "265-104-13", "description": "合成过程产生的废水处理污泥（不包括生化污泥）"},
      {"code": "900-014-13", "description": "废弃的粘合剂和密封剂（不包括水基型和热熔型）"},
      {"code": "900-015-13", "description": "离子交换树脂"},
      {"code": "900-016-13", "description": "清洗容器设备剥离下的树脂状、粘稠杂物"}
    ]
  },
  "HW40": {
    "items": [
      {"code": "261-072-40", "description": "醚类化合物生产产生的残液、反应残余物、废水处理污泥（不包括生化污泥）"}
    ]
  },
  "HW45": {"all": true, "items": []},
  "HW49": {
    "items": [
      {"code": "900-039-49", "description": "废活性炭（烟气/VOCs治理等）"},
      {"code": "900-041-49", "description": "废弃包装物、容器、过滤吸附介质"},
      {"code": "900-047-49", "description": "实验室废液及相关一次性用品等"},
      {"code": "900-999-49", "description": "危险化学品目录内危险化学品（需要销毁）"}
    ]
  }
};

// ─── 智能匹配函数 ─────────────────────────────────────────────
function findBestMatchWasteCode(wasteName, currentCode = null) {
  wasteName = wasteName.trim().toLowerCase();

  // 如果提供了当前代码,先验证是否在经营范围内
  if (currentCode) {
    for (const [category, data] of Object.entries(XINGJI_WASTE_CAPABILITIES)) {
      if (data.all) return { code: currentCode, description: '通用废物' };
      for (const item of data.items || []) {
        if (item.code === currentCode) {
          return { code: currentCode, description: item.description };
        }
      }
    }
  }

  // 根据废物名称进行模糊匹配
  const wasteKeywords = {
    "机油": ["900-201-08", "900-199-08", "900-210-08"],
    "废油": ["900-201-08", "900-199-08", "900-210-08"],
    "矿物油": ["900-201-08", "900-199-08"],
    "油泥": ["900-199-08", "900-210-08"],
    "活性炭": ["900-405-06", "900-039-49"],
    "手套": ["900-041-49"],
    "抹布": ["900-041-49"],
    "包装物": ["900-041-49"],
    "容器": ["900-041-49"],
    "实验室废液": ["900-047-49"],
    "化学药": ["900-002-03"],
    "溶剂": ["900-401-06", "900-402-06", "900-201-08"],
    "油漆": ["900-299-12", "900-252-12", "264-013-12"],
    "油墨": ["900-299-12"],
    "染料": ["900-299-12"],
    "颜料": ["900-255-12", "264-011-12"],
    "树脂": ["265-101-13", "900-015-13", "900-016-13"],
    "乳化液": ["900-005-09", "900-006-09", "900-007-09"],
    "切削液": ["900-006-09"],
    "胶水": ["900-014-13", "265-101-13"],
    "粘合剂": ["900-014-13"]
  };

  // 匹配关键词
  for (const [keyword, codes] of Object.entries(wasteKeywords)) {
    if (keyword in wasteName || wasteName.includes(keyword)) {
      const code = codes[0];
      // 获取描述
      for (const [category, data] of Object.entries(XINGJI_WASTE_CAPABILITIES)) {
        for (const item of data.items || []) {
          if (item.code === code) {
            return { code, description: item.description };
          }
        }
      }
    }
  }

  // 如果没有找到匹配,尝试在整个经营范围中查找
  for (const [category, data] of Object.entries(XINGJI_WASTE_CAPABILITIES)) {
    for (const item of data.items || []) {
      const descKeywords = item.description.split("、").slice(0, 3);
      if (descKeywords.some(kw => wasteName.includes(kw.trim()))) {
        return { code: item.code, description: item.description };
      }
    }
  }

  // 默认返回HW49的通用代码
  return { code: "900-041-49", description: "废弃包装物、容器、过滤吸附介质" };
}

function getDescriptionByCode(code) {
  // 根据代码从知识库精确查找标准名称
  for (const [category, data] of Object.entries(XINGJI_WASTE_CAPABILITIES)) {
    if (data.all) continue;
    for (const item of data.items || []) {
      if (item.code === code) {
        return { found: true, description: item.description, category };
      }
    }
  }
  return { found: false, description: '', category: '' };
}

function validateWasteItems(wasteItems) {
  const optimizedItems = [];
  const warnings = [];

  for (const item of wasteItems) {
    const currentCode = item.code;
    const optimizedItem = { ...item };

    if (currentCode) {
      // ★ 给定代码时：以代码为主，从知识库查标准名称，忽略输入的名称
      const { found, description, category } = getDescriptionByCode(currentCode);
      if (found) {
        optimizedItem.code = currentCode;
        optimizedItem.fullDescription = description;
        // 用知识库的标准名称替换用户输入的名称
        optimizedItem.names = [description];
        if (!optimizedItem.category) optimizedItem.category = category;
        console.log(`✓ 代码 ${currentCode} → 标准名称: ${description}`);
      } else {
        // 代码不在知识库中，保留用户输入的名称和category，仅发出警告
        warnings.push(`⚠️  代码 '${currentCode}' 不在星济经营范围内，请确认`);
        optimizedItem.fullDescription = optimizedItem.names?.[0] || item.name || '';
        // 保留 config 里传入的 category（不清空）
        if (!optimizedItem.category && item.category) optimizedItem.category = item.category;
      }
    } else {
      // 未给定代码：根据名称智能匹配
      const wasteName = item.name || item.names?.[0] || '';
      const { code: matchedCode, description: matchedDesc } = findBestMatchWasteCode(wasteName, null);
      optimizedItem.code = matchedCode;
      optimizedItem.fullDescription = matchedDesc;
      console.log(`✓ 名称匹配: ${wasteName} → ${matchedCode} (${matchedDesc})`);
    }

    optimizedItems.push(optimizedItem);
  }

  return { optimizedItems, warnings };
}

function mergeWasteByCode(wasteItems) {
  const codeMap = {};

  for (const item of wasteItems) {
    const code = item.code;
    if (!codeMap[code]) {
      codeMap[code] = {
        code,
        names: [],
        category: item.category || '',  // 优先使用 item 中已有的 category
        packaging: '',
        quantity: '0',
        disposal: '',
        unit_price: '',
        fullDescription: item.fullDescription
      };
    }

    const names = item.names || [item.name];
    codeMap[code].names.push(...names);

    // 累加数量
    const qty = item.quantity || '0';
    try {
      codeMap[code].quantity = String(parseFloat(codeMap[code].quantity) + parseFloat(qty));
    } catch {
      codeMap[code].quantity = qty;
    }

    // 取第一个的费用信息
    if (!codeMap[code].packaging) codeMap[code].packaging = item.packaging || '';
    if (!codeMap[code].disposal) codeMap[code].disposal = item.disposal || '';
    if (!codeMap[code].unit_price) codeMap[code].unit_price = item.unit_price || '';

    // 提取废物类别（优先精确代码匹配，找不到再用 all:true 的兜底）
    let foundCategory = '';
    // 第一轮：精确匹配
    for (const [category, data] of Object.entries(XINGJI_WASTE_CAPABILITIES)) {
      for (const wasteItem of data.items || []) {
        if (wasteItem.code === code) {
          foundCategory = category;
          break;
        }
      }
      if (foundCategory) break;
    }
    // 第二轮：兜底（all:true 的类别，只用于精确匹配失败时）
    if (!foundCategory) {
      for (const [category, data] of Object.entries(XINGJI_WASTE_CAPABILITIES)) {
        if (data.all) {
          foundCategory = category;
          break;
        }
      }
    }
    // 只在当前 category 为空时才覆盖
    if (foundCategory && !codeMap[code].category) codeMap[code].category = foundCategory;
  }

  return Object.values(codeMap);
}

// ─── 边框定义 ───────────────────────────────────────────
const solidBorder = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
const allBorders = { top: solidBorder, bottom: solidBorder, left: solidBorder, right: solidBorder };
const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

// ─── 工具函数 ─────────────────────────────────────────────

/** 普通文本段落 */
function para(text, opts = {}) {
  const { bold = false, align = AlignmentType.LEFT, indent = 0, fontSize = 21, underline = false } = opts;
  return new Paragraph({
    alignment: align,
    indent: indent ? { firstLine: indent } : undefined,
    spacing: { before: 80, after: 80 },
    children: [new TextRun({
      text,
      bold,
      size: fontSize,
      font: '宋体',
      underline: underline ? { type: UnderlineType.SINGLE } : undefined
    })]
  });
}

/** 混合文本段落：支持 [{text, bold, underline}] 数组 */
function mixedPara(runs, opts = {}) {
  const { align = AlignmentType.LEFT, indent = 0, spacing = {} } = opts;
  return new Paragraph({
    alignment: align,
    indent: indent ? { firstLine: indent } : undefined,
    spacing: { before: 80, after: 80, ...spacing },
    children: runs.map(r => new TextRun({
      text: r.text,
      bold: r.bold || false,
      size: r.size || 21,
      font: '宋体',
      underline: r.underline ? { type: UnderlineType.SINGLE } : undefined
    }))
  });
}

/** 带下划线的动态值文本段（用于内联） */
function uRun(text, size = 21) {
  return { text, underline: true, size };
}
function plainRun(text, bold = false, size = 21) {
  return { text, bold, size };
}

/** 章节标题 */
function heading(text) {
  return new Paragraph({
    spacing: { before: 160, after: 80 },
    children: [new TextRun({ text, bold: true, size: 21, font: '宋体' })]
  });
}

function emptyPara() {
  return new Paragraph({ children: [new TextRun({ text: '' })] });
}

/** 表格单元格（普通内容，无背景色） */
function cell(text, opts = {}) {
  const { bold = false, align = AlignmentType.CENTER, rowspan = 1, colspan = 1,
    fontSize = 19, useNoBorder = false } = opts;
  return new TableCell({
    borders: useNoBorder ? noBorders : allBorders,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    rowSpan: rowspan,
    columnSpan: colspan,
    children: [new Paragraph({
      alignment: align,
      children: [new TextRun({ text, bold, size: fontSize, font: '宋体' })]
    })]
  });
}

/** 表格表头单元格（无背景色，加粗） */
function headerCell(text, opts = {}) {
  const { fontSize = 19 } = opts;
  return new TableCell({
    borders: allBorders,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text, bold: true, size: fontSize, font: '宋体' })]
    })]
  });
}

// ─── 废物表格构建 ──────────────────────────────────────────
function buildWasteTable(wasteItems) {
  // 列宽（A4，左右边距合计3000 DXA）: 总内容宽约8906
  const colWidths = [1500, 2000, 1800, 900, 1000, 800, 906];

  const headerRow = new TableRow({
    children: [
      headerCell('废物代码', { fontSize: 18 }),
      headerCell('危险废物名称', { fontSize: 18 }),
      headerCell('废物类别', { fontSize: 17 }),
      headerCell('包装方式', { fontSize: 17 }),
      headerCell('数量\n（吨/年）', { fontSize: 17 }),
      headerCell('处置方式', { fontSize: 17 }),
      headerCell('处理费含税6%\n（元/吨）', { fontSize: 16 }),
    ]
  });

  const dataRows = [];
  for (const item of wasteItems) {
    const nameCount = item.names.length;
    if (nameCount === 0) continue;

    if (nameCount === 1) {
      // 单行
      dataRows.push(new TableRow({
        children: [
          cell(item.code, { fontSize: 17 }),
          cell(item.names[0], { align: AlignmentType.CENTER, fontSize: 17 }),
          cell(item.category, { align: AlignmentType.CENTER, fontSize: 15 }),
          cell(item.packaging, { fontSize: 17 }),
          cell(item.quantity, { fontSize: 17 }),
          cell(item.disposal, { fontSize: 17 }),
          cell(item.unit_price, { fontSize: 17 }),
        ]
      }));
    } else {
      // 多行：废物代码、类别、包装、数量、处置、价格 跨行合并
      for (let i = 0; i < nameCount; i++) {
        const isFirst = i === 0;
        const row = new TableRow({
          children: [
            ...(isFirst ? [new TableCell({
              borders: allBorders, verticalAlign: VerticalAlign.CENTER,
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              rowSpan: nameCount,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.code, size: 17, font: '宋体' })] })]
            })] : []),
            cell(item.names[i], { align: AlignmentType.CENTER, fontSize: 17 }),
            ...(isFirst ? [new TableCell({
              borders: allBorders, verticalAlign: VerticalAlign.CENTER,
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              rowSpan: nameCount,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.category, size: 15, font: '宋体' })] })]
            })] : []),
            ...(isFirst ? [new TableCell({
              borders: allBorders, verticalAlign: VerticalAlign.CENTER,
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              rowSpan: nameCount,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.packaging, size: 17, font: '宋体' })] })]
            })] : []),
            ...(isFirst ? [new TableCell({
              borders: allBorders, verticalAlign: VerticalAlign.CENTER,
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              rowSpan: nameCount,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.quantity, size: 17, font: '宋体' })] })]
            })] : []),
            ...(isFirst ? [new TableCell({
              borders: allBorders, verticalAlign: VerticalAlign.CENTER,
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              rowSpan: nameCount,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.disposal, size: 17, font: '宋体' })] })]
            })] : []),
            ...(isFirst ? [new TableCell({
              borders: allBorders, verticalAlign: VerticalAlign.CENTER,
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              rowSpan: nameCount,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.unit_price, size: 17, font: '宋体' })] })]
            })] : []),
          ]
        });
        dataRows.push(row);
      }
    }
  }

  return new Table({
    width: { size: 8906, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [headerRow, ...dataRows]
  });
}

// ─── 合同正文构建 ──────────────────────────────────────────
function buildContract(config) {
  const { party_a, waste_items, start_date, end_date } = config;

  // 验证并优化危废项目
  const { optimizedItems, warnings } = validateWasteItems(waste_items);

  // 按代码合并
  const mergedItems = mergeWasteByCode(optimizedItems);

  // 打印警告信息
  for (const warning of warnings) {
    console.log(warning);
  }

  const sections_children = [
    // 标题
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 240 },
      children: [new TextRun({ text: '危险废物处置合同', bold: true, size: 36, font: '宋体' })]
    }),

    // 甲方信息（动态变量加下划线）
    mixedPara([plainRun('甲方（产废单位）：'), uRun(party_a.name)]),
    ...(party_a.address ? [mixedPara([plainRun('产废地址：'), uRun(party_a.address)])] : []),
    mixedPara([plainRun('联系人：'), uRun(party_a.contact), plainRun('    联系电话：'), uRun(party_a.phone)]),
    emptyPara(),

    // 乙方信息
    para('乙方（处置单位）：上海星济工业废物处理有限公司'),
    para('经营地址：上海市奉贤区莲塘路299号'),
    emptyPara(),

    // 前言
    para('根据《中华人民共和国民法典》有关条款及《中华人民共和国固体废物污染环境防治法》的相关规定，甲方委托乙方处置危险废物，经双方协商达成并在上海市奉贤区签署如下协议：', { indent: 420 }),
    emptyPara(),

    // 一、废弃物种类
    heading('一、甲方废弃物种类、处置方式：'),
    para('甲方委托乙方处置的废弃物种类形态、处置数量及费用、储存容器等如下表所列：', { indent: 420 }),
    emptyPara(),

    // 废物表格（表头无颜色）
    buildWasteTable(mergedItems),
    emptyPara(),

    // 二、储存及运输
    heading('二、甲方废弃物的储存及运输：'),
    para('1. 计量：按实计算。', { indent: 420 }),
    para('2. 运输车辆及费用：（10~15吨箱式1500元/车）运输车辆由乙方委托运输，甲方负责装车，乙方应当委托具有危险废物运输资质的运输单位和车辆运输废弃物，并确保运输单位遵守国家有关危险货物运输管理的规定，具体数量经过磅确认。', { indent: 420 }),
    emptyPara(),

    // 三、甲方职责
    heading('三、甲方职责'),
    para('（一）甲方向乙方提供危险废物的有关资料（危废信息表、物质安全信息表MSDS等）。甲方所交付的所有危废信息须符合危废信息表的描述，且在任何情况下都不能超出本合同约定的废物内容，以及其他任何与乙方经营许可证不符的物质。所有涉及卤族元素及重金属类的废物必须在本合同的废物成分中明示。', { indent: 420 }),
    para('（二）应严格执行《上海市危险废物转移联单管理办法》的有关规定以及其它国家及上海市政府颁发的有关法律和法规及乙方在危废处理方面的各项规定。在危险废物运输之前，甲方应按照GB18597-2023《危险废物贮存污染控制标准》规定对所需处置的废物提供安全的包装材料和包装形式，并在各包装物贴上相应标签。', { indent: 420 }),
    para('（三）运输装卸时，甲方应给予适当配合（铲车，装运和开联单效率等）。如果由于甲方配合不当造成乙方代理委托的运输公司车辆空放，无论该批次危险废物是否装运，甲方应向乙方支付该次运费。', { indent: 420 }),
    para('（四）若甲方危废包装及标贴不符合环保部门法律、法规要求，或没有联单，乙方可依据政府部门的相关规定不予装运和接收。并且，若由不符合规定行为造成的事故责任，由甲方承担。', { indent: 420 }),
    para('（五）甲方有责任向乙方提供产生危废的真实信息，并为提供虚假信息造成的后果承担法律责任。', { indent: 420 }),
    para('（六）甲方的生产工艺发生变化导致危废性质变化时，甲方须告知乙方，并更新相关危废信息。', { indent: 420 }),
    emptyPara(),

    // 四、乙方职责
    heading('四、乙方职责：'),
    para('乙方持有并提供本合同服务内容的《企业法人营业执照》和《危险废物经营许可证》或政府环保部门认可的其他合法有效的文件。', { indent: 420 }),
    para('乙方应确保所签订的处置合同能在"上海市危险废物转移管理信息系统"进行备案。', { indent: 420 }),
    para('乙方须遵守国家及上海市政府颁发的有关法律和法规及甲方在安全、环境管理方面的各项规定。', { indent: 420 }),
    para('乙方代理委托具有危险废物专业化运输资质的第三方（运输方）负责危险废物的运输（甲方亦可自行委托有危险废物专业化运输资质的第三方运输，但需告知乙方并征得乙方同意）。', { indent: 420 }),
    para('乙方及乙方委托的运输方在甲方厂区内必须遵守甲方的相关规定。', { indent: 420 }),
    para('乙方装运前有权对甲方产生的危险废物进行采样分析，确定不符合合同约定或乙方安全处置要求的可暂停装运。', { indent: 420 }),
    emptyPara(),

    // 五、发票出具
    heading('五、发票出具'),
    para('称重作为出具发票的依据，称重重量应扣除托盘重量15KG/只。如果甲方有称重条件，则按甲方称重为联单重量，乙方称重作为复核。当每车误差超过50公斤，乙方有权要求甲方补开转移联单并支付超过重量的处置费用；甲方不具备称重条件，以乙方称重为开票重量。发票按月出具，开具增值税专用发票。', { indent: 420 }),
    para('甲方应在收到发票后，以银行电子转账形式进行付款（乙方账号31001972000050002386，开户行中国建设银行上海市星火支行）。', { indent: 420 }),
    para('若甲方对发票内容有异议，可在收到发票后的7个工作日内向乙方提出。甲方逾期未提出异议的，视为甲方接受发票内容。', { indent: 420 }),
    para('甲方应在收到乙方发票的60个工作日内支付处置费用，逾期未支付的，如乙方书面通知后，甲方7天内仍未支付，乙方有权每天收取0.5‰的违约金，违约金按日计算。', { indent: 420 }),
    para('若甲方未能按照协议支付处置费用的，乙方有权拒绝继续履行本合同约定的装运及处置义务，甲方仍需支付乙方装运危险废物的相关费用。', { indent: 420 }),
    emptyPara(),

    // 六、其他
    heading('六、其他'),
    para('（一）如涉及实验室废物，甲方须在运输前对特殊实验室废物予以明示提醒，如果出现实验废物信息不一致的情况，乙方有权拒收。', { indent: 420 }),
    para('（二）甲方产生危险废物需处理时，应提前3个工作日书面通知乙方，如有紧急情况，甲方可只提前1个工作日通知，乙方应积极配合。', { indent: 420 }),
    para('（三）所有危险废物容器，由甲方提供。乙方可有偿提供符合甲方要求的容器，费用由双方另议。', { indent: 420 }),
    para('（四）争议解决方法：双方友好协商解决，协商不成的可到合同签订地上海市奉贤区法院起诉。', { indent: 420 }),
    para('（五）联系人信息（如果发票需要邮寄给专人的，请列明）：', { indent: 420 }),
    emptyPara(),

    // 联系人信息表格
    new Table({
      width: { size: 8906, type: WidthType.DXA },
      columnWidths: [1100, 1806, 1700, 2200, 2100],
      rows: [
        new TableRow({ children: [
          headerCell('', { fontSize: 18 }),
          headerCell('公司联系人', { fontSize: 18 }),
          headerCell('电话', { fontSize: 18 }),
          headerCell('地址', { fontSize: 18 }),
          headerCell('邮箱', { fontSize: 18 }),
        ]}),
        new TableRow({ children: [
          cell('甲方', { bold: true, fontSize: 18 }),
          cell(party_a.contact, { fontSize: 18 }),
          cell(party_a.phone, { fontSize: 18 }),
          cell(party_a.address || '', { fontSize: 17, align: AlignmentType.LEFT }),
          cell('', { fontSize: 18 }),
        ]}),
        new TableRow({ children: [
          cell('乙方', { bold: true, fontSize: 18 }),
          cell('陈辉', { fontSize: 18 }),
          cell('13816025001', { fontSize: 18 }),
          cell('奉贤区莲塘路299号', { fontSize: 17 }),
          cell('chenhui5@163.com', { fontSize: 16 }),
        ]}),
      ]
    }),

    emptyPara(),
    heading('（六）保密义务'),
    para('合同双方应对合同对方的保密信息予以保密，除需要获得保密信息以使得一方能够履行其在本协议项下义务之必要而向其管理人员和员工透露以外（但该等管理人员和员工亦负有对该等保密信息保密的义务），其不得直接或间接地允许其他人使用、向其他人披露或使得其他人接触保密信息。', { indent: 420 }),
    emptyPara(),

    heading('（七）责任和保险'),
    para('对于在合同履行中由于过错方或其员工导致的人身损害或财产损失，各方依中国相关法律规定承担责任。', { indent: 420 }),
    para('乙方对甲方任何间接损失不负有责任，包括但不限于与此合同相关的收入损失和机会损失。', { indent: 420 }),
    para('甲方应当全程监督运输方装载废物的过程以确保装载符合法律及甲方内部之规定。', { indent: 420 }),
    emptyPara(),

    // 七、合同期（动态日期加下划线）
    mixedPara([
      plainRun('七、本合同有效期自'),
      uRun(start_date),
      plainRun('起至'),
      uRun(end_date),
      plainRun('日止。在本合同有效期内，一旦乙方危险废物经营许可证失效或被政府主管部门吊销，本合同立即终止。'),
    ], { indent: 420 }),
    emptyPara(),

    para('八、本合同若有未尽事宜，经双方同意另订立书面附加条款后方可执行。', { indent: 420 }),
    emptyPara(),
    para('九、本合同一式二份，双方各执一份。', { indent: 420 }),
    emptyPara(),
    emptyPara(),

    // 签字页（日期加下划线）
    new Table({
      width: { size: 8906, type: WidthType.DXA },
      columnWidths: [4453, 4453],
      rows: [
        new TableRow({ children: [
          new TableCell({ borders: noBorders, width: { size: 4453, type: WidthType.DXA }, children: [
            mixedPara([plainRun('甲方（盖章）：'), uRun('                    ')]),
            emptyPara(),
            para('代表人：'),
            emptyPara(),
            mixedPara([plainRun('签订日期：'), uRun(`    ${start_date.replace(/\//g, '.').slice(0, 10)}    `)]),
          ]}),
          new TableCell({ borders: noBorders, width: { size: 4453, type: WidthType.DXA }, children: [
            para('乙方（盖章）：'),
            emptyPara(),
            para('代表人：'),
            emptyPara(),
            mixedPara([plainRun('签订日期：'), uRun(`    ${start_date.replace(/\//g, '.').slice(0, 10)}    `)]),
          ]}),
        ]})
      ]
    }),
  ];

  return new Document({
    styles: {
      default: { document: { run: { font: '宋体', size: 21 } } }
    },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 }, // A4
          margin: { top: 1440, right: 1200, bottom: 1440, left: 1800 }
        }
      },
      children: sections_children
    }]
  });
}

// ─── 主入口 ─────────────────────────────────────────────
async function main() {
  const args = process.argv.slice(2);
  if (args.length === 0) {
    console.error('Usage: node generate_hazwaste_contract.js \'<JSON>\' [output_path]');
    process.exit(1);
  }

  let config;
  try {
    config = JSON.parse(args[0]);
  } catch (e) {
    console.error('Invalid JSON config:', e.message);
    process.exit(1);
  }

  // 默认输出路径
  const outputPath = args[1] || config.output_path ||
    `./${config.party_a.name}_危废.docx`;

  const doc = buildContract(config);
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outputPath, buffer);
  console.log(`✅ 合同已生成：${outputPath}`);
}

main().catch(err => { console.error(err); process.exit(1); });
