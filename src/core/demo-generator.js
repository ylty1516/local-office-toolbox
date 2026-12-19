import { PDFDocument } from 'pdf-lib';
import ExcelJS from 'exceljs';

const FONT_STACK = '"Microsoft YaHei", "PingFang SC", "Noto Sans SC", "SimHei", sans-serif';

/**
 * Render a crisp A4 Chinese document page onto canvas and return JPEG bytes.
 */
async function renderChineseDocPage(opts) {
  const {
    docTitle,
    badge,
    pageNum,
    totalPages,
    accent = '#2563EB',
    sections = [],
    table = null,
  } = opts;

  const w = 1190; // 2x A4
  const h = 1684;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');

  // Paper background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, w, h);

  // Top accent bar
  ctx.fillStyle = accent;
  ctx.fillRect(0, 0, w, 18);

  // Header band
  ctx.fillStyle = '#F8FAFC';
  ctx.fillRect(0, 18, w, 190);
  ctx.strokeStyle = '#E2E8F0';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(0, 208);
  ctx.lineTo(w, 208);
  ctx.stroke();

  // Badge pill
  ctx.fillStyle = accent;
  ctx.beginPath();
  ctx.roundRect(76, 54, 210, 38, 19);
  ctx.fill();
  ctx.fillStyle = '#FFFFFF';
  ctx.font = `700 20px ${FONT_STACK}`;
  ctx.textBaseline = 'middle';
  ctx.fillText(badge || '示例文档 · 本地生成', 96, 73);

  // Title
  ctx.fillStyle = '#0F172A';
  ctx.font = `700 42px ${FONT_STACK}`;
  ctx.fillText(docTitle, 76, 146);

  // Page index on right
  ctx.fillStyle = '#64748B';
  ctx.font = `600 22px ${FONT_STACK}`;
  ctx.textAlign = 'right';
  ctx.fillText(`第 ${pageNum} 页 / 共 ${totalPages} 页`, w - 76, 73);
  ctx.fillText('文件编号：QZ-2026-DEMO', w - 76, 148);
  ctx.textAlign = 'left';

  let y = 272;
  for (const sec of sections) {
    ctx.fillStyle = accent;
    ctx.fillRect(76, y - 12, 8, 30);
    ctx.fillStyle = '#0F172A';
    ctx.font = `700 28px ${FONT_STACK}`;
    ctx.fillText(sec.heading, 98, y + 3);
    y += 48;

    ctx.fillStyle = '#334155';
    ctx.font = `400 23px ${FONT_STACK}`;
    for (const line of sec.lines) {
      ctx.fillText(line, 76, y);
      y += 40;
    }
    y += 28;
  }

  if (table && table.headers && table.rows) {
    const startX = 76;
    const tableW = w - 152;
    const colW = tableW / table.headers.length;
    const rowH = 54;

    // Header row
    ctx.fillStyle = '#1E293B';
    ctx.fillRect(startX, y, tableW, rowH);
    ctx.fillStyle = '#FFFFFF';
    ctx.font = `700 22px ${FONT_STACK}`;
    table.headers.forEach((hText, i) => {
      ctx.fillText(hText, startX + i * colW + 18, y + rowH / 2);
    });
    y += rowH;

    table.rows.forEach((r, rIdx) => {
      ctx.fillStyle = rIdx % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
      ctx.fillRect(startX, y, tableW, rowH);
      ctx.strokeStyle = '#E2E8F0';
      ctx.lineWidth = 1.5;
      ctx.strokeRect(startX, y, tableW, rowH);
      ctx.fillStyle = '#0F172A';
      ctx.font = `400 21px ${FONT_STACK}`;
      r.forEach((cell, i) => {
        ctx.fillText(String(cell), startX + i * colW + 18, y + rowH / 2);
      });
      y += rowH;
    });
  }

  // Footer
  ctx.strokeStyle = '#E2E8F0';
  ctx.beginPath();
  ctx.moveTo(76, h - 104);
  ctx.lineTo(w - 76, h - 104);
  ctx.stroke();
  ctx.fillStyle = '#94A3B8';
  ctx.font = `400 20px ${FONT_STACK}`;
  ctx.fillText('极速离线办公箱 · 100% 本地浏览器生成的演示文档（无敏感信息）', 76, h - 62);
  ctx.textAlign = 'right';
  ctx.fillText(`Page ${pageNum} / ${totalPages}`, w - 76, h - 62);

  const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.88));
  return new Uint8Array(await blob.arrayBuffer());
}

async function buildSamplePdf(filename, pagesSpec, meta = {}) {
  const doc = await PDFDocument.create();
  if (meta.title) doc.setTitle(meta.title);
  if (meta.author) doc.setAuthor(meta.author);
  if (meta.subject) doc.setSubject(meta.subject);
  if (meta.keywords) doc.setKeywords(meta.keywords);
  if (meta.creator) doc.setCreator(meta.creator);
  if (meta.producer) doc.setProducer(meta.producer);

  const total = pagesSpec.length;
  for (let i = 0; i < total; i++) {
    const jpgBytes = await renderChineseDocPage({
      ...pagesSpec[i],
      pageNum: i + 1,
      totalPages: total,
    });
    const img = await doc.embedJpg(jpgBytes);
    const page = doc.addPage([595.28, 841.89]);
    page.drawImage(img, { x: 0, y: 0, width: 595.28, height: 841.89 });
  }
  const bytes = await doc.save({ useObjectStreams: true });
  return { name: filename, bytes };
}

export async function createDemoPdfsForMerge() {
  const f1 = await buildSamplePdf(
    '01_2026Q1财务报告_摘要.pdf',
    [
      {
        docTitle: '2026 年第一季度财务运营摘要',
        badge: '财务部 · 季度报告',
        accent: '#2563EB',
        sections: [
          {
            heading: '一、整体营收亮点',
            lines: [
              '本季度全国各业务线保持稳健增长，总营收达到 1,286.40 万元，同比增长 24.6%。',
              '其中企业服务板块回款率提升至 96.8%，平均账期缩短 5.2 个工作日。',
            ],
          },
          {
            heading: '二、费用控制与现金流',
            lines: [
              '办公软件采购成本通过本地工具替代方案下降 62%，综合毛利率提升至 68.3%。',
            ],
          },
        ],
        table: {
          headers: ['大区', '签约单数', '营收(万元)', '同比增速'],
          rows: [
            ['华东大区', '48', '492.50', '+28.4%'],
            ['华北大区', '35', '341.20', '+21.0%'],
            ['华南大区', '32', '289.70', '+25.1%'],
            ['西南大区', '19', '163.00', '+19.8%'],
          ],
        },
      },
      {
        docTitle: '2026 Q1 预算执行与风控说明',
        badge: '财务部 · 第2页',
        accent: '#2563EB',
        sections: [
          {
            heading: '三、应收账款核对结论',
            lines: [
              '经与银行回款流水交叉对账，98.5% 订单已自动完成核销，其余 3 笔已移交跟进。',
              '建议各部门于次月 5 日前完成发票归档及项目签字确认。',
            ],
          },
        ],
      },
    ],
    { title: '2026Q1财务报告', author: '张敏(财务总监)', creator: 'WPS Office 2025' }
  );

  const f2 = await buildSamplePdf(
    '02_华东大区重点客户清单.pdf',
    [
      {
        docTitle: '华东大区 Q1 重点客户交付清单',
        badge: '销售中心 · 华东区',
        accent: '#059669',
        sections: [
          {
            heading: '客户交付与回款进度',
            lines: [
              '以下客户均已通过阶段性验收测试，相关合同扫描件已归档至本地知识库。',
            ],
          },
        ],
        table: {
          headers: ['客户名称', '负责人', '合同额(元)', '验收状态'],
          rows: [
            ['星辰智能科技', '李明', '186,000', '已完成'],
            ['海川精密制造', '王芳', '245,000', '已完成'],
            ['云帆跨境物流', '陈浩', '128,500', '验收中'],
          ],
        },
      },
      {
        docTitle: '华东大区 Q2 拓展计划',
        badge: '销售中心 · 第2页',
        accent: '#059669',
        sections: [
          {
            heading: '下季度重点推进事项',
            lines: [
              '1. 深化长三角制造业客户续费，目标续约率达到 92% 以上。',
              '2. 组织 3 场线下财税与高效办公专题沙龙，拓展新客线索 150+。',
            ],
          },
        ],
      },
    ],
    { title: '华东重点客户清单', author: '李明(华东负责人)', creator: 'Microsoft Word' }
  );

  const f3 = await buildSamplePdf(
    '03_项目验收签字确认页.pdf',
    [
      {
        docTitle: '项目阶段验收签字确认书',
        badge: '法务与交付 · 签字页',
        accent: '#7C3AED',
        sections: [
          {
            heading: '验收声明',
            lines: [
              '本文件作为上述季度报告与交付清单之最终确认附件。',
              '甲方与乙方已核对全部数据明细，确认无误并同意进入结算流程。',
              ' ',
              '甲方代表签字：__________________      日期：2026 年 3 月 31 日',
              '乙方代表签字：__________________      日期：2026 年 3 月 31 日',
            ],
          },
        ],
      },
    ],
    { title: '验收签字页', author: '法务合规部', creator: 'Adobe Acrobat' }
  );

  return [f1, f2, f3];
}

export async function createDemoPdfForSplit() {
  const titles = [
    '封面：2026 年度企业运营白皮书',
    '第一章：行业趋势与市场格局分析',
    '第二章：核心产品增长数据拆解',
    '第三章：客户留存与服务满意度调研',
    '第四章：本地离线数据安全白皮书',
    '附录：季度关键绩效指标汇总表',
  ];
  const pages = titles.map((t, i) => ({
    docTitle: t,
    badge: `白皮书 · 第 ${i + 1} 章`,
    accent: i % 2 === 0 ? '#2563EB' : '#0EA5E9',
    sections: [
      {
        heading: `本页核心要点（第 ${i + 1} 页）`,
        lines: [
          `本页属于 6 页多章节演示文档的第 ${i + 1} 页，可用于测试「按页码范围提取」、`,
          '「每 2 页拆分为一个文件」以及「逐页提取为独立 PDF / 高清 PNG」功能。',
          '所有页面均包含清晰锐利的中文排版内容，拆分后无损保留原始画质。',
        ],
      },
    ],
  }));

  return buildSamplePdf('2026年度运营分析白皮书_6页.pdf', pages, {
    title: '2026年度运营分析白皮书',
    author: '战略研究部 · 林晓',
    subject: '企业内部运营数据与规划',
    keywords: ['运营分析', '内部机密', '2026'],
    creator: 'Microsoft Office Word 2024',
    producer: 'Acrobat Distiller 24.0',
  });
}

export async function createDemoPdfsForWatermark() {
  const [f1, f2] = await createDemoPdfsForMerge();
  return [
    { name: '技术合作框架协议_待加水印.pdf', bytes: f1.bytes },
    { name: '2026渠道报价单_对外发送前.pdf', bytes: f2.bytes },
  ];
}

export async function createDemoImagesForPdf() {
  const specs = [
    {
      name: '01_差旅报销单凭证.png',
      title: '电子行程单与差旅报销凭证',
      bg: '#EFF6FF',
      accent: '#2563EB',
      lines: ['出差人员：赵磊（产品研发部）', '行程路线：上海虹桥 → 北京南站（G12次）', '报销合计：¥ 1,286.00 元', '审批状态：部门主管已复核通过'],
    },
    {
      name: '02_项目里程碑看板.png',
      title: 'Q2 核心项目交付里程碑',
      bg: '#ECFDF5',
      accent: '#059669',
      lines: ['阶段一：离线 PDF 引擎重构（已完成 100%）', '阶段二：Excel 智能对账报表（已完成 100%）', '阶段三：Windows 桌面客户端打包（进行中）', '质量验收：自动化测试全部通过'],
    },
    {
      name: '03_客户需求评审纪要.png',
      title: '客户现场需求评审会议纪要',
      bg: '#FFFBEB',
      accent: '#D97706',
      lines: ['会议时间：2026 年 3 月 18 日 14:00', '参会部门：财务部、运营中心、IT 信息安全部', '核心诉求：严禁合同与财务表格上传至任何外部云端', '落地决议：全员切换使用「极速离线办公箱」本地处理'],
    },
  ];

  const files = [];
  for (const sp of specs) {
    const canvas = document.createElement('canvas');
    canvas.width = 1200;
    canvas.height = 840;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = sp.bg;
    ctx.fillRect(0, 0, 1200, 840);
    ctx.fillStyle = '#FFFFFF';
    ctx.beginPath();
    ctx.roundRect(56, 56, 1088, 728, 24);
    ctx.fill();
    ctx.fillStyle = sp.accent;
    ctx.fillRect(56, 56, 1088, 18);

    ctx.fillStyle = '#0F172A';
    ctx.font = `700 44px ${FONT_STACK}`;
    ctx.fillText(sp.title, 110, 165);

    ctx.strokeStyle = '#E2E8F0';
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(110, 210);
    ctx.lineTo(1090, 210);
    ctx.stroke();

    ctx.fillStyle = '#334155';
    ctx.font = `500 30px ${FONT_STACK}`;
    sp.lines.forEach((line, idx) => {
      ctx.fillStyle = sp.accent;
      ctx.beginPath();
      ctx.arc(124, 290 + idx * 96, 8, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = '#1E293B';
      ctx.fillText(line, 152, 300 + idx * 96);
    });

    ctx.fillStyle = '#94A3B8';
    ctx.font = `400 22px ${FONT_STACK}`;
    ctx.fillText('示例图片素材 · 极速离线办公箱本地合成', 110, 730);

    const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
    files.push({ name: sp.name, bytes: new Uint8Array(await blob.arrayBuffer()) });
  }
  return files;
}

export async function createDemoPdfForOptimize() {
  return createDemoPdfForSplit();
}

// ---- Excel Sample Generators ----

async function makeExcelBytes(sheets) {
  const wb = new ExcelJS.Workbook();
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name);
    ws.addRow(s.headers);
    for (const r of s.rows) ws.addRow(r);
  }
  const buf = await wb.xlsx.writeBuffer();
  return new Uint8Array(buf);
}

export async function createDemoExcelsForMerge() {
  const f1 = {
    name: '华东区_3月销售明细.xlsx',
    bytes: await makeExcelBytes([
      {
        name: '上海分部',
        headers: ['订单号', '成交日期', '销售员', '客户名称', '实付金额'],
        rows: [
          ['SO-20260301', '2026-03-02', '陈思远', '申城智造有限公司', 28600],
          ['SO-20260302', '2026-03-05', '周雨欣', '浦江医疗器械', 45200],
          ['SO-20260303', '2026-03-08', '陈思远', '长三角物流集团', 19800],
        ],
      },
      {
        name: '杭州分部',
        headers: ['订单号', '成交日期', '销售员', '客户名称', ' 实付金额 '],
        rows: [
          ['SO-20260304', '2026-03-11', '林俊杰', '西湖云算科技', 36400],
          ['SO-20260305', '2026-03-15', '许嘉禾', '钱塘新材料', 22100],
        ],
      },
    ]),
  };

  const f2 = {
    name: '华北区_3月销售明细.xlsx',
    bytes: await makeExcelBytes([
      {
        name: '北京分部',
        headers: ['订单号', '成交日期', '客户名称', '销售员', '实付金额', '备注'],
        rows: [
          ['SO-20260306', '2026-03-04', '中关村科创园', '王博', 58000, '已开专票'],
          ['SO-20260307', '2026-03-09', '燕京新能源', '赵雪', 31500, '首付80%'],
          ['SO-20260308', '2026-03-18', '渤海航运科技', '王博', 41900, '年框续签'],
        ],
      },
    ]),
  };

  const f3 = {
    name: '华南区_3月销售明细.xlsx',
    bytes: await makeExcelBytes([
      {
        name: '广深分部',
        headers: ['订单号', '成交日期', '销售员', '客户名称', '实付金额'],
        rows: [
          ['SO-20260309', '2026-03-06', '黄文轩', '大湾区跨境电商', 39200],
          ['SO-20260310', '2026-03-14', '梁诗涵', '鹏城精密电子', 64800],
          ['SO-20260311', '2026-03-21', '黄文轩', '珠江文创传媒', 17500],
        ],
      },
    ]),
  };

  return [f1, f2, f3];
}

export async function createDemoExcelForSplit() {
  const rows = [
    ['ORD-1001', '2026-03-01', '华东大区', '陈思远', '申城智造', '企业软件', 12, 28600],
    ['ORD-1002', '2026-03-02', '华东大区', '周雨欣', '浦江医疗', '数据分析', 8, 45200],
    ['ORD-1003', '2026-03-04', '华东大区', '林俊杰', '西湖云算', '安全套件', 15, 36400],
    ['ORD-1004', '2026-03-06', '华东大区', '许嘉禾', '钱塘材料', '企业软件', 6, 22100],
    ['ORD-1005', '2026-03-08', '华东大区', '陈思远', '苏州精工', '年度运维', 10, 31000],
    ['ORD-1006', '2026-03-03', '华北大区', '王博', '中关村科创', '安全套件', 20, 58000],
    ['ORD-1007', '2026-03-07', '华北大区', '赵雪', '燕京新能源', '数据分析', 9, 31500],
    ['ORD-1008', '2026-03-11', '华北大区', '王博', '渤海航运', '企业软件', 14, 41900],
    ['ORD-1009', '2026-03-15', '华北大区', '孙浩', '津门冷链', '年度运维', 5, 19500],
    ['ORD-1010', '2026-03-05', '华南大区', '黄文轩', '大湾区电商', '数据分析', 11, 39200],
    ['ORD-1011', '2026-03-09', '华南大区', '梁诗涵', '鹏城精密', '安全套件', 18, 64800],
    ['ORD-1012', '2026-03-16', '华南大区', '黄文轩', '珠江文创', '企业软件', 4, 17500],
    ['ORD-1013', '2026-03-20', '华南大区', '梁诗涵', '岭南医药', '年度运维', 7, 29400],
    ['ORD-1014', '2026-03-10', '西南大区', '刘阳', '天府软件园', '企业软件', 8, 26800],
    ['ORD-1015', '2026-03-14', '西南大区', '唐欣', '山城机电', '数据分析', 6, 21400],
    ['ORD-1016', '2026-03-22', '西南大区', '刘阳', '蓉城生物', '安全套件', 10, 35000],
  ];
  return {
    name: '2026年Q1全国销售总台账.xlsx',
    bytes: await makeExcelBytes([
      {
        name: '全国销售明细',
        headers: ['订单号', '成交日期', '所属区域', '销售员', '客户名称', '产品品类', '数量', '成交金额'],
        rows,
      },
    ]),
  };
}

export async function createDemoExcelsForReconcile() {
  const tableA = {
    name: '表A_ERP系统订单账单.xlsx',
    bytes: await makeExcelBytes([
      {
        name: 'ERP订单',
        headers: ['订单号', '客户名称', '所属部门', '应收金额', '开票状态'],
        rows: [
          ['DD-20260301', '申城智造有限公司', '华东大区', 28600, '已开票'],
          ['DD-20260302', '浦江医疗器械', '华东大区', 45200, '已开票'],
          ['DD-20260303', '中关村科创园', '华北大区', 58000, '已开票'], // 金额差异: B=57200
          ['DD-20260304', '西湖云算科技', '华东大区', 36400, '已开票'],
          ['DD-20260305', '燕京新能源', '华北大区', 31500, '已开票'],
          ['DD-20260306', '大湾区跨境电商', '华南大区', 39200, '已开票'], // 金额差异: B=39850
          ['DD-20260307', '鹏城精密电子', '华南大区', 64800, '已开票'],
          ['DD-20260308', '天府软件园', '西南大区', 26800, '待开票'], // 仅表A有
          ['DD-20260309', '山城机电制造', '西南大区', 21400, '已开票'], // 开票状态差异
          ['DD-20260310', '渤海航运科技', '华北大区', 41900, '已开票'],
          ['DD-20260311', '钱塘新材料', '华东大区', 22100, '待开票'], // 仅表A有
          ['DD-20260302', '浦江医疗器械', '华东大区', 45200, '已开票'], // 表A重复主键!
        ],
      },
    ]),
  };

  const tableB = {
    name: '表B_银行回款对账流水.xlsx',
    bytes: await makeExcelBytes([
      {
        name: '银行流水',
        headers: ['订单号', '客户名称', '所属部门', '应收金额', '开票状态'],
        rows: [
          ['DD-20260301', '申城智造有限公司', '华东大区', 28600, '已开票'],
          ['DD-20260302', '浦江医疗器械', '华东大区', 45200, '已开票'],
          ['DD-20260303', '中关村科创园', '华北大区', 57200, '已开票'], // 少收 800
          ['DD-20260304', '西湖云算科技', '华东大区', 36400, '已开票'],
          ['DD-20260305', '燕京新能源', '华北大区', 31500, '已开票'],
          ['DD-20260306', '大湾区跨境电商', '华南大区', 39850, '已开票'], // 多收 650
          ['DD-20260307', '鹏城精密电子', '华南大区', 64800, '已开票'],
          ['DD-20260309', '山城机电制造', '西南大区', 21400, '已冲红'], // 状态不同
          ['DD-20260310', '渤海航运科技', '华北大区', 41900, '已开票'],
          ['DD-20260312', '未知打款客户(待认领)', '未分配', 15000, '未开票'], // 仅表B有
          ['DD-20260313', '珠江文创传媒(预付款)', '华南大区', 17500, '未开票'], // 仅表B有
        ],
      },
    ]),
  };

  return { tableA, tableB };
}
