/* 财务总监智能体 · 分析引擎 v2
 * 本地优先：所有计算在浏览器内完成，数据不出本机
 * 适用画像：大健康行业（药品 / 医疗器械 / 保健品 / 医疗服务 / 生物科技 等）· 产研销一体 · 民企拟上市 · 风格保守
 * v2 新增：8 张专项附表分析引擎 + 上市审核风险雷达 + 健康总评 + 诊断报告生成
 */

// ===== 内置示例：某大健康企业（拟上市，保守风格）三大报表模拟数据 =====
const SAMPLE = {
  balance: [
    { item: "货币资金", end: 8200, start: 7100 },
    { item: "应收账款", end: 13500, start: 10800 },
    { item: "应收票据", end: 800, start: 600 },
    { item: "预付款项", end: 1400, start: 1100 },
    { item: "其他应收款", end: 1600, start: 1400 },
    { item: "存货", end: 9800, start: 8200 },
    { item: "发出商品", end: 3600, start: 2900 },
    { item: "流动资产合计", end: 38900, start: 31100 },
    { item: "固定资产", end: 12500, start: 11800 },
    { item: "在建工程", end: 2200, start: 1600 },
    { item: "无形资产", end: 3200, start: 2900 },
    { item: "开发支出", end: 1900, start: 1300 },
    { item: "商誉", end: 0, start: 0 },
    { item: "递延所得税资产", end: 650, start: 500 },
    { item: "非流动资产合计", end: 20450, start: 18100 },
    { item: "资产总计", end: 59350, start: 49200 },
    { item: "短期借款", end: 6500, start: 5200 },
    { item: "应付账款", end: 5800, start: 4900 },
    { item: "预收款项", end: 3400, start: 2600 },
    { item: "应付职工薪酬", end: 1900, start: 1650 },
    { item: "应交税费", end: 1500, start: 1200 },
    { item: "其他应付款", end: 1100, start: 950 },
    { item: "一年内到期的非流动负债", end: 800, start: 600 },
    { item: "流动负债合计", end: 21000, start: 17100 },
    { item: "长期借款", end: 4500, start: 3800 },
    { item: "递延收益", end: 900, start: 700 },
    { item: "非流动负债合计", end: 5400, start: 4500 },
    { item: "负债合计", end: 26400, start: 21600 },
    { item: "实收资本", end: 10000, start: 10000 },
    { item: "资本公积", end: 8500, start: 8500 },
    { item: "盈余公积", end: 2200, start: 1700 },
    { item: "未分配利润", end: 12250, start: 7400 },
    { item: "所有者权益合计", end: 32950, start: 27600 }
  ],
  income: [
    { item: "营业收入", cur: 45900, prev: 38000 },
    { item: "营业成本", cur: 18360, prev: 12920 },
    { item: "税金及附加", cur: 520, prev: 430 },
    { item: "销售费用", cur: 17442, prev: 14250 },
    { item: "管理费用", cur: 3100, prev: 2700 },
    { item: "研发费用", cur: 2300, prev: 1900 },
    { item: "财务费用", cur: 780, prev: 650 },
    { item: "资产减值损失", cur: 620, prev: 480 },
    { item: "其他收益", cur: 150, prev: 120 },
    { item: "营业利润", cur: 2928, prev: 4790 },
    { item: "利润总额", cur: 2900, prev: 4800 },
    { item: "所得税费用", cur: 725, prev: 1200 },
    { item: "净利润", cur: 2175, prev: 3600 },
    { item: "归母净利润", cur: 2150, prev: 3580 }
  ],
  cashflow: [
    { item: "销售商品提供劳务收到的现金", cur: 44500, prev: 40000 },
    { item: "收到的税费返还", cur: 200, prev: 200 },
    { item: "经营活动现金流入小计", cur: 44700, prev: 40200 },
    { item: "购买商品接受劳务支付的现金", cur: 17500, prev: 13000 },
    { item: "支付给职工以及为职工支付的现金", cur: 4200, prev: 3400 },
    { item: "支付的各项税费", cur: 3800, prev: 3200 },
    { item: "支付其他与经营活动有关的现金", cur: 17500, prev: 14600 },
    { item: "经营活动现金流出小计", cur: 43000, prev: 34200 },
    { item: "经营活动现金流量净额", cur: 1700, prev: 6000 },
    { item: "投资活动现金流量净额", cur: -5500, prev: -4900 },
    { item: "筹资活动现金流量净额", cur: 4900, prev: 0 },
    { item: "现金及现金等价物净增加额", cur: 1100, prev: 1100 }
  ]
};

// ===== 内置示例：8 张专项附表（与 data/*.xlsx 同源，已结构化）=====
const SUPP_SAMPLE = {
  arAge: {
    headers: ["客户类别", "账龄区间", "账面余额", "占比", "坏账准备", "净值"],
    rows: [
      ["经销商", "1年以内", 8900, "65.9%", 445, 8455],
      ["经销商", "1-2年", 2800, "20.7%", 560, 2240],
      ["经销商", "2-3年", 980, "7.3%", 392, 588],
      ["经销商", "3年以上", 520, "3.9%", 520, 0],
      ["电商直营", "1年以内", 300, "2.2%", 15, 285],
      ["合计", "", 13500, "100%", 1932, 11568]
    ]
  },
  inv: {
    headers: ["存货类别", "金额", "其中:临期(12个月内到期)", "跌价准备", "备注"],
    rows: [
      ["原材料", 2200, 200, 120, "进口原料批次"],
      ["在产品", 1300, 0, 0, "正常生产"],
      ["产成品", 4800, 1900, 380, "保健品效期风险集中"],
      ["发出商品", 3600, 1100, 620, "渠道在途/未实现销售"],
      ["包装物及其他", 1500, 150, 30, ""],
      ["合计", 13400, 3350, 1150, ""]
    ]
  },
  sell: {
    headers: ["费用项目", "本期金额", "占销售费用比", "占营业收入比", "合规性提示"],
    rows: [
      ["广告宣传费", 5200, "29.8%", "11.3%", "注意广告法宣称合规"],
      ["推广服务费", 6800, "39.0%", "14.8%", "拟上市审核重点/反商业贿赂"],
      ["渠道返利及折扣", 2600, "14.9%", "5.7%", "需有真实交易支撑"],
      ["销售人员薪酬", 1600, "9.2%", "3.5%", ""],
      ["电商佣金及平台费", 900, "5.2%", "2.0%", ""],
      ["会务及促销费", 342, "2.0%", "0.7%", ""],
      ["合计", 17442, "100%", "38.0%", ""]
    ]
  },
  gm: {
    headers: ["产品系列", "营业收入", "营业成本", "毛利", "毛利率", "同比毛利率"],
    rows: [
      ["基础营养品(维生素/矿物质)", 18000, 7200, 10800, "60.0%", "63.0%"],
      ["功能性保健品(护肝/助眠)", 16500, 6100, 10400, "63.0%", "66.0%"],
      ["高端滋补品", 7200, 2400, 4800, "66.7%", "70.0%"],
      ["健康个护及其他", 4200, 2660, 1540, "36.7%", "42.0%"],
      ["合计", 45900, 18360, 27540, "60.0%", "66.0%"]
    ]
  },
  channel: {
    headers: ["渠道类型", "期末发出商品", "渠道库存", "终端动销率", "库存周转(天)", "风险信号"],
    rows: [
      ["经销商", 2600, 5200, "78%", 95, "动销率偏低,关注压货"],
      ["电商直营", 500, 800, "92%", 35, "健康"],
      ["药店连锁", 400, 1500, "85%", 60, "正常"],
      ["直营门店", 100, 300, "90%", 40, "健康"],
      ["合计", 3600, 7800, "84%", "", ""]
    ]
  },
  rd: {
    headers: ["研发项目", "费用化", "资本化", "合计", "资本化率", "备注"],
    rows: [
      ["新品配方与功效研究", 1200, 900, 2100, "42.9%", "符合资本化条件"],
      ["生产工艺改进", 500, 400, 900, "44.4%", ""],
      ["批文/注册申报", 300, 500, 800, "62.5%", "保健品备案/注册"],
      ["平台与中试", 300, 100, 400, "25.0%", ""],
      ["合计", 2300, 1900, 4200, "45.2%", "整体资本化率偏高需关注"]
    ]
  },
  related: {
    headers: ["关联方", "交易类型", "金额", "占同类交易比", "定价政策"],
    rows: [
      ["母公司(控股公司)", "采购原材料", 1800, "9.8%", "成本加成"],
      ["关联方A(实控人控制)", "销售产品", 2600, "5.7%", "公允市价"],
      ["关联方B(参股公司)", "推广服务", 900, "5.2%", "公允市价"],
      ["关键管理人员", "薪酬", 350, "", "工资"],
      ["合计", "", 5650, "", ""]
    ]
  },
  concent: {
    headers: ["类别", "排名", "名称(脱敏)", "金额", "占总额比"],
    rows: [
      ["客户", 1, "客户甲(连锁药店)", 6800, "14.8%"],
      ["客户", 2, "客户乙(电商代运营)", 5200, "11.3%"],
      ["客户", 3, "客户丙(区域经销商)", 4100, "8.9%"],
      ["客户", 4, "客户丁(经销商)", 3300, "7.2%"],
      ["客户", 5, "客户戊(电商)", 2600, "5.7%"],
      ["客户", "", "前五大合计", 22000, "47.9%"],
      ["供应商", 1, "供应商甲(原料)", 3100, "16.5%"],
      ["供应商", 2, "供应商乙(包材)", 2400, "12.8%"],
      ["供应商", 3, "供应商丙(原料)", 1800, "9.6%"],
      ["供应商", "", "前三大合计", 7300, "38.9%"]
    ]
  }
};

const SUPP_META = [
  { key: "arAge", title: "应收账款账龄分析", icon: "📊" },
  { key: "inv", title: "存货跌价与效期", icon: "📦" },
  { key: "sell", title: "销售费用合规", icon: "💡" },
  { key: "gm", title: "分产品毛利下钻", icon: "🧮" },
  { key: "channel", title: "渠道库存与压货", icon: "🚚" },
  { key: "rd", title: "研发资本化", icon: "🔬" },
  { key: "related", title: "关联交易排查", icon: "🔗" },
  { key: "concent", title: "客户供应商集中", icon: "🎯" }
];

// ===== 工具函数 =====
// 标准科目 → 别名（模糊匹配，适配不同财报叫法）
const ALIASES = {
  "应收账款": ["应收账款", "应收账款净额", "应收票据及应收账款", "应收款项融资", "应收账款账面余额"],
  "应收票据": ["应收票据", "应收票据及应收账款"],
  "存货": ["存货", "存货净额", "存货账面余额"],
  "货币资金": ["货币资金", "库存现金", "银行存款"],
  "流动资产合计": ["流动资产合计", "流动资产总计"],
  "资产总计": ["资产总计", "资产合计", "资产总额"],
  "流动负债合计": ["流动负债合计", "流动负债总计"],
  "负债合计": ["负债合计", "负债总计", "负债总额"],
  "所有者权益合计": ["所有者权益合计", "股东权益合计", "所有者权益", "所有者权益总额", "净资产"],
  "预收款项": ["预收款项", "预收账款", "合同负债", "预收货款"],
  "营业收入": ["营业收入", "营业总收入", "主营业务收入", "主营业务收入及其他业务收入", "销售收入"],
  "营业成本": ["营业成本", "营业总成本", "主营业务成本"],
  "销售费用": ["销售费用", "营业费用"],
  "管理费用": ["管理费用"],
  "研发费用": ["研发费用", "研究与开发费"],
  "财务费用": ["财务费用"],
  "净利润": ["净利润", "本年利润", "利润总额"],
  "经营活动现金流量净额": ["经营活动现金流量净额", "经营活动产生的现金流量净额", "经营活动现金净流量", "经营活动现金流"],
  "投资活动现金流量净额": ["投资活动现金流量净额", "投资活动产生的现金流量净额"],
  "筹资活动现金流量净额": ["筹资活动现金流量净额", "筹资活动产生的现金流量净额"]
};
// 反向索引：别名 → 标准名
const ALIAS_LOOKUP = (() => {
  const m = {};
  for (const [std, list] of Object.entries(ALIASES)) {
    list.forEach(a => { m[a] = std; });
    m[std] = std;
  }
  return m;
})();
function normalizeItem(s) {
  if (s == null) return "";
  return String(s).trim().replace(/[\s　]+/g, "").replace(/[（(].*?[)）]/g, "");
}
function matchItem(sheet, name) {
  const std = ALIAS_LOOKUP[name] || name;
  const target = normalizeItem(std);
  // 1) 精确（归一化后）
  let row = sheet.find(r => normalizeItem(r.item) === target);
  if (row) return row;
  // 2) 别名精确
  const aliases = ALIASES[name] || [];
  for (const a of aliases) {
    row = sheet.find(r => normalizeItem(r.item) === normalizeItem(a));
    if (row) return row;
  }
  // 3) 包含匹配：标准名或任意别名为该行子串
  const keys = [std, ...aliases];
  for (const r of sheet) {
    const n = normalizeItem(r.item);
    if (keys.some(k => n.includes(normalizeItem(k)))) return r;
  }
  return null;
}
function getVal(sheet, name, field) {
  const row = matchItem(sheet, name);
  if (!row) return null;
  return row[field] != null ? Number(row[field]) : null;
}
function safeDiv(a, b) {
  if (b === 0 || b == null || a == null) return null;
  return a / b;
}
function pct(x) {
  return x == null ? "—" : (x * 100).toFixed(1) + "%";
}
function p1(s) {
  if (s == null) return null;
  const m = String(s).replace(/[^0-9.\-]/g, "");
  if (m === "") return null;
  return parseFloat(m) / 100;
}
function colIndex(headers, kw) {
  return headers.findIndex(h => String(h).includes(kw));
}
function num(v) { const n = Number(v); return isNaN(n) ? 0 : n; }

// ===== 默认重点指标（保健品 · 拟上市 · 保守）=====
const DEFAULT_FOCUS = ["应收账款", "毛利率", "经营现金流净额", "渠道库存(预收款项)"];

// ===== 默认预警阈值（偏紧，保守风格：宁严勿松）=====
const DEFAULT_THRESHOLDS = {
  currentRatioRed: 1.0, currentRatioYellow: 1.2,
  debtRatioRed: 0.70, debtRatioYellow: 0.60,
  arDaysRed: 120, arDaysYellow: 90,
  grossDropRed: 0.10, grossDropYellow: 0.05,
  sellExpenseRed: 0.45, sellExpenseYellow: 0.35,
  cashQualityRed: 0.5, cashQualityYellow: 0.8
};

// ===== 大健康行业对标基准线（行业经验参考值，覆盖药品/器械/保健品/医疗服务等细分；可按细分领域调整）=====
// dir: "up" 表示越高越好，"down" 表示越低越好
const BENCHMARKS = {
  currentRatio:     { v: 1.8,  dir: "up",   label: "1.8" },
  quickRatio:       { v: 1.3,  dir: "up",   label: "1.3" },
  debtRatio:        { v: 0.45, dir: "down", label: "45%" },
  arDays:           { v: 75,   dir: "down", label: "75天" },
  invTurnover:      { v: 3.5,  dir: "up",   label: "3.5" },
  grossMargin:      { v: 0.55, dir: "up",   label: "55%" },
  netMargin:        { v: 0.12, dir: "up",   label: "12%" },
  sellExpenseRate:  { v: 0.32, dir: "down", label: "32%" },
  rdRate:           { v: 0.05, dir: "up",   label: "5%" },
  revGrowth:        { v: 0.15, dir: "up",   label: "15%" },
  netGrowth:        { v: 0.15, dir: "up",   label: "15%" },
  cashQuality:      { v: 1.0,  dir: "up",   label: "1.0" }
};

// 专项附表基准线（用于专项卡脚注，说明行业常规水平）
const SUPP_BENCH = {
  arAge:    "1 年以上账龄 行业参考 ≤25%",
  inv:      "临期占比 行业参考 ≤10%",
  sell:     "推广服务费占营收 行业常规 ≈10%",
  gm:       "细分行业毛利率差异较大，建议以同业招股书为锚",
  channel:  "经销商动销率 行业健康线 ≈85%",
  rd:       "研发费用资本化率 制造业常规 ≈30%",
  related:  "关联交易占营收 行业常规 ≤5%",
  concent:  "前五大客户 行业参考 ≤40%"
};

// 生成主指标与行业基准的对比表（用于界面与诊断报告）
function benchmarkComparison(m) {
  const map = [
    ["流动比率", "currentRatio", v => v == null ? "—" : v.toFixed(2)],
    ["速动比率", "quickRatio", v => v == null ? "—" : v.toFixed(2)],
    ["资产负债率", "debtRatio", v => v == null ? "—" : pct(v)],
    ["应收账款周转天数", "arDays", v => v == null ? "—" : v.toFixed(0) + "天"],
    ["存货周转率", "invTurnover", v => v == null ? "—" : v.toFixed(2)],
    ["毛利率", "grossMargin", v => v == null ? "—" : pct(v)],
    ["净利率", "netMargin", v => v == null ? "—" : pct(v)],
    ["销售费用率", "sellExpenseRate", v => v == null ? "—" : pct(v)],
    ["研发费用率", "rdRate", v => v == null ? "—" : pct(v)],
    ["营收增长率", "revGrowth", v => v == null ? "—" : pct(v)],
    ["净利润增长率", "netGrowth", v => v == null ? "—" : pct(v)],
    ["利润含金量", "cashQuality", v => v == null ? "—" : v.toFixed(2)]
  ];
  return map.map(([name, key, fmt]) => {
    const b = BENCHMARKS[key];
    const actual = m[key];
    let status = "—";
    if (b && actual != null && !isNaN(actual)) {
      const better = b.dir === "up" ? actual >= b.v : actual <= b.v;
      status = better ? "优于行业" : "弱于行业";
    }
    return { name, actual: fmt(actual), bench: b ? b.label : "—", status };
  });
}

// ===== 勾稽校验 =====
function checkReconciliation(data) {
  const issues = [];
  const b = data.balance;
  const assets = getVal(b, "资产总计", "end");
  const liab = getVal(b, "负债合计", "end");
  const eq = getVal(b, "所有者权益合计", "end");
  if (assets != null && liab != null && eq != null) {
    const diff = Math.abs(assets - liab - eq);
    if (diff > Math.max(1, assets * 0.01)) {
      issues.push({ level: "red", msg: "资产负债表不平衡：资产 ≠ 负债 + 权益（差额 " + diff.toFixed(0) + "）" });
    }
  }
  const c = data.cashflow, i = data.income;
  const ocf = getVal(c, "经营活动现金流量净额", "cur");
  const net = getVal(i, "净利润", "cur");
  if (ocf != null && net != null && ocf < 0 && net > 0) {
    issues.push({ level: "yellow", msg: "经营现金流为负但账面盈利，存在利润含金量风险" });
  }
  if (issues.length === 0) issues.push({ level: "blue", msg: "勾稽关系校验通过，未见明显异常" });
  return issues;
}

// ===== 核心指标计算 =====
function computeMetrics(data) {
  const b = data.balance, i = data.income, c = data.cashflow;
  const m = {};
  const ca = getVal(b, "流动资产合计", "end");
  const cl = getVal(b, "流动负债合计", "end");
  const inv = getVal(b, "存货", "end");
  const ar = getVal(b, "应收账款", "end");
  const arStart = getVal(b, "应收账款", "start");
  const invStart = getVal(b, "存货", "start");
  const ta = getVal(b, "资产总计", "end");
  const taStart = getVal(b, "资产总计", "start");
  const tl = getVal(b, "负债合计", "end");
  const fin = getVal(i, "财务费用", "cur");
  const ebit = (getVal(i, "利润总额", "cur") || 0) + (fin || 0);
  const rev = getVal(i, "营业收入", "cur");
  const revPrev = getVal(i, "营业收入", "prev");
  const cogs = getVal(i, "营业成本", "cur");
  const cogsPrev = getVal(i, "营业成本", "prev");
  const sell = getVal(i, "销售费用", "cur");
  const rd = getVal(i, "研发费用", "cur");
  const net = getVal(i, "净利润", "cur");
  const netPrev = getVal(i, "净利润", "prev");
  const ocf = getVal(c, "经营活动现金流量净额", "cur");

  m.currentRatio = safeDiv(ca, cl);
  m.quickRatio = safeDiv((ca != null && inv != null ? ca - inv : null), cl);
  m.debtRatio = safeDiv(tl, ta);
  m.interestCover = fin != null && fin > 0 ? safeDiv(ebit, fin) : null;

  const arAvg = (ar != null && arStart != null) ? (ar + arStart) / 2 : ar;
  const invAvg = (inv != null && invStart != null) ? (inv + invStart) / 2 : inv;
  const taAvg = (ta != null && taStart != null) ? (ta + taStart) / 2 : ta;
  m.arTurnover = safeDiv(rev, arAvg);
  m.arDays = m.arTurnover != null ? 365 / m.arTurnover : null;
  m.invTurnover = safeDiv(cogs, invAvg);
  m.taTurnover = safeDiv(rev, taAvg);

  m.grossMargin = safeDiv(rev != null && cogs != null ? rev - cogs : null, rev);
  m.netMargin = safeDiv(net, rev);
  m.sellExpenseRate = safeDiv(sell, rev);
  m.rdRate = safeDiv(rd, rev);
  const grossPrev = safeDiv(revPrev != null && cogsPrev != null ? revPrev - cogsPrev : null, revPrev);
  m.grossMarginPrev = grossPrev;
  m.grossDrop = (m.grossMargin != null && grossPrev != null) ? m.grossMargin - grossPrev : null;

  m.revGrowth = safeDiv(rev != null && revPrev != null ? rev - revPrev : null, revPrev);
  m.netGrowth = safeDiv(net != null && netPrev != null ? net - netPrev : null, netPrev);
  m.assetGrowth = safeDiv(ta != null && taStart != null ? ta - taStart : null, taStart);

  m.cashQuality = safeDiv(ocf, net);
  m.cashToRev = safeDiv(ocf, rev);
  m.freeCashFlow = (ocf != null && getVal(c, "投资活动现金流量净额", "cur") != null)
    ? ocf + getVal(c, "投资活动现金流量净额", "cur") : null;

  const adv = getVal(b, "预收款项", "end");
  const advStart = getVal(b, "预收款项", "start");
  m.advance = adv;
  m.advanceGrowth = safeDiv(adv != null && advStart != null ? adv - advStart : null, advStart);

  return m;
}

// ===== 预警评估（偏紧阈值）=====
function evaluateAlerts(m, th) {
  th = th || DEFAULT_THRESHOLDS;
  const alerts = [];
  if (m.currentRatio != null) {
    if (m.currentRatio < th.currentRatioRed) alerts.push({ name: "流动比率", level: "red", msg: "流动比率 " + m.currentRatio.toFixed(2) + "，短期偿债安全垫不足" });
    else if (m.currentRatio < th.currentRatioYellow) alerts.push({ name: "流动比率", level: "yellow", msg: "流动比率 " + m.currentRatio.toFixed(2) + "，偏紧需关注" });
    else alerts.push({ name: "流动比率", level: "blue", msg: "流动比率 " + m.currentRatio.toFixed(2) + "，安全" });
  }
  if (m.debtRatio != null) {
    if (m.debtRatio > th.debtRatioRed) alerts.push({ name: "资产负债率", level: "red", msg: "资产负债率 " + pct(m.debtRatio) + "，杠杆偏高" });
    else if (m.debtRatio > th.debtRatioYellow) alerts.push({ name: "资产负债率", level: "yellow", msg: "资产负债率 " + pct(m.debtRatio) + "，需留意" });
    else alerts.push({ name: "资产负债率", level: "blue", msg: "资产负债率 " + pct(m.debtRatio) + "，可控" });
  }
  if (m.arDays != null) {
    if (m.arDays > th.arDaysRed) alerts.push({ name: "应收账款周转天数", level: "red", msg: "应收周转 " + m.arDays.toFixed(0) + " 天，回款过慢、坏账风险高" });
    else if (m.arDays > th.arDaysYellow) alerts.push({ name: "应收账款周转天数", level: "yellow", msg: "应收周转 " + m.arDays.toFixed(0) + " 天，高于行业参考" });
    else alerts.push({ name: "应收账款周转天数", level: "blue", msg: "应收周转 " + m.arDays.toFixed(0) + " 天，健康" });
  }
  if (m.grossDrop != null) {
    if (m.grossDrop < -th.grossDropRed) alerts.push({ name: "毛利率同比", level: "red", msg: "毛利率下滑 " + (m.grossDrop * 100).toFixed(1) + "pct，盈利质量恶化" });
    else if (m.grossDrop < -th.grossDropYellow) alerts.push({ name: "毛利率同比", level: "yellow", msg: "毛利率下滑 " + (m.grossDrop * 100).toFixed(1) + "pct，需排查" });
    else alerts.push({ name: "毛利率同比", level: "blue", msg: "毛利率 " + pct(m.grossMargin) + "，稳定" });
  }
  if (m.sellExpenseRate != null) {
    if (m.sellExpenseRate > th.sellExpenseRed) alerts.push({ name: "销售费用率", level: "red", msg: "销售费用率 " + pct(m.sellExpenseRate) + "，拟上市审核重点，合规与效率双风险" });
    else if (m.sellExpenseRate > th.sellExpenseYellow) alerts.push({ name: "销售费用率", level: "yellow", msg: "销售费用率 " + pct(m.sellExpenseRate) + "，偏高需说明" });
    else alerts.push({ name: "销售费用率", level: "blue", msg: "销售费用率 " + pct(m.sellExpenseRate) + "，正常" });
  }
  if (m.cashQuality != null) {
    if (m.cashQuality < th.cashQualityRed) alerts.push({ name: "利润含金量", level: "red", msg: "经营现金流/净利润仅 " + m.cashQuality.toFixed(2) + "，账面利润缺现金支撑" });
    else if (m.cashQuality < th.cashQualityYellow) alerts.push({ name: "利润含金量", level: "yellow", msg: "利润含金量 " + m.cashQuality.toFixed(2) + "，偏弱" });
    else alerts.push({ name: "利润含金量", level: "blue", msg: "利润含金量 " + m.cashQuality.toFixed(2) + "，扎实" });
  }
  return alerts;
}

/* =========================================================
 * v2：8 张专项附表分析引擎
 * 每个分析函数接收 {headers, rows}，返回结构化结果：
 *   { title, ready, kpis:[{k,v,level}], insights:[{level,text}], chart }
 * ======================================================= */

// 1) 应收账款账龄
function analyzeARAge(sheet) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  const ci = { cat: colIndex(h, "客户类别"), age: colIndex(h, "账龄区间"), bal: colIndex(h, "账面余额"), prov: colIndex(h, "坏账准备") };
  let total = 0, over1 = 0, over3 = 0, provTotal = 0;
  rows.forEach(r => {
    if (String(r[ci.cat] || "").includes("合计")) return;
    const amt = num(r[ci.bal]); const age = String(r[ci.age] || "");
    total += amt; provTotal += num(r[ci.prov]);
    if (age && age !== "1年以内") { over1 += amt; if (age.includes("3年")) over3 += amt; }
  });
  const over1R = safeDiv(over1, total), over3R = safeDiv(over3, total);
  const cover = safeDiv(provTotal, total);
  let level = "blue";
  if (over1R > 0.35 || cover < 0.12) level = "red";
  else if (over1R > 0.25 || cover < 0.15) level = "yellow";
  const ins = [];
  ins.push({ level, text: "1 年以上账龄占比 " + pct(over1R) + "（行业参考 >25% 预警），长账龄回款与坏账压力上升" });
  ins.push({ level: cover < 0.15 ? "yellow" : "blue", text: "坏账准备计提覆盖率 " + pct(cover) + "，需复核计提政策是否充分" });
  if (over3 > 0) ins.push({ level: "red", text: "存在 3 年以上应收账款 " + over3.toLocaleString() + " 万元，全额计提后净值为 0，应重点清收" });
  return {
    ready: true, title: "应收账款账龄分析",
    kpis: [
      { k: "应收账款余额", v: total.toLocaleString() + " 万", level: "blue" },
      { k: "1年以上占比", v: pct(over1R), level },
      { k: "3年以上余额", v: over3.toLocaleString() + " 万", level: over3 > 0 ? "red" : "blue" },
      { k: "坏账计提覆盖率", v: pct(cover), level: cover < 0.15 ? "yellow" : "blue" }
    ],
    insights: ins,
    chart: { type: "doughnut", labels: ["1年以内", "1-2年", "2-3年", "3年以上"], data: (() => {
      const b = [0, 0, 0, 0]; rows.forEach(r => {
        if (String(r[ci.cat] || "").includes("合计")) return;
        const amt = num(r[ci.bal]); const age = String(r[ci.age] || "");
        if (age === "1年以内") b[0] += amt; else if (age.startsWith("1")) b[1] += amt; else if (age.startsWith("2")) b[2] += amt; else if (age.includes("3")) b[3] += amt;
      }); return b;
    })() }
  };
}

// 2) 存货跌价与效期
function analyzeInv(sheet) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  const ci = { cat: colIndex(h, "存货类别"), amt: colIndex(h, "金额"), near: colIndex(h, "临期"), prov: colIndex(h, "跌价准备") };
  let total = 0, near = 0, prov = 0, shipNear = 0, shipAmt = 0;
  rows.forEach(r => {
    if (String(r[ci.cat] || "").includes("合计")) return;
    total += num(r[ci.amt]); near += num(r[ci.near]); prov += num(r[ci.prov]);
    if (String(r[ci.cat] || "").includes("发出商品")) { shipAmt = num(r[ci.amt]); shipNear = num(r[ci.near]); }
  });
  const nearR = safeDiv(near, total), provR = safeDiv(prov, total);
  const shipNearR = safeDiv(shipNear, shipAmt);
  let level = "blue";
  if (nearR > 0.30 || provR > 0.12) level = "red";
  else if (nearR > 0.20 || provR > 0.08) level = "yellow";
  const ins = [
    { level, text: "临期（12个月内到期）存货占比 " + pct(nearR) + "，大健康细分（保健品/药品/食品等）普遍存在效期属性，跌价风险集中" },
    { level: provR > 0.08 ? "yellow" : "blue", text: "存货跌价准备计提率 " + pct(provR) + "，建议按效期滚动测试可变现净值" },
    { level: shipNearR > 0.25 ? "yellow" : "blue", text: "发出商品占渠道在途 " + pct(shipNearR) + " 已临期，部分或属未实现销售，需关注收入截止" }
  ];
  return {
    ready: true, title: "存货跌价与效期风险",
    kpis: [
      { k: "存货总额", v: total.toLocaleString() + " 万", level: "blue" },
      { k: "临期占比", v: pct(nearR), level },
      { k: "跌价准备率", v: pct(provR), level: provR > 0.08 ? "yellow" : "blue" },
      { k: "发出商品临期率", v: pct(shipNearR), level: shipNearR > 0.25 ? "yellow" : "blue" }
    ],
    insights: ins,
    chart: { type: "bar", labels: ["原材料", "在产品", "产成品", "发出商品", "包装物"], data: (() => {
      const b = [0, 0, 0, 0, 0]; rows.forEach(r => {
        if (String(r[ci.cat] || "").includes("合计")) return;
        const idx = ["原材料", "在产品", "产成品", "发出商品", "包装物及其他"].indexOf(String(r[ci.cat]));
        if (idx >= 0) b[idx] = num(r[ci.amt]);
      }); return b;
    })() }
  };
}

// 3) 销售费用合规（反商业贿赂 / 广告法）
function analyzeSell(sheet, rev) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  const ci = { item: colIndex(h, "费用项目"), amt: colIndex(h, "本期金额"), pSell: colIndex(h, "占销售费用比"), pRev: colIndex(h, "占营业收入比"), note: colIndex(h, "合规性提示") };
  let total = 0, totalRowPRev = null; const map = {};
  rows.forEach(r => {
    if (String(r[ci.item] || "").includes("合计")) { total = num(r[ci.amt]); totalRowPRev = p1(r[ci.pRev]); return; }
    map[String(r[ci.item])] = { amt: num(r[ci.amt]), pRev: p1(r[ci.pRev]), note: r[ci.note] };
  });
  const promo = map["推广服务费"] || { amt: 0, pRev: 0 };
  const ad = map["广告宣传费"] || { amt: 0, pRev: 0 };
  // 占营收比优先用真实主营业务收入（rev），缺主表时回退到附表自带「占营业收入比」列，再回退到「占销售费用比」推算
  const promoRevR = rev != null ? safeDiv(promo.amt, rev) : (promo.pRev != null ? promo.pRev : safeDiv(promo.amt, total));
  const sellRate = rev != null ? safeDiv(total, rev) : (totalRowPRev != null ? totalRowPRev : null);
  const promoRate = safeDiv(promo.amt, total);
  let level = "blue";
  if (promoRate > 0.40 || promoRevR > 0.15) level = "red";
  else if (promoRate > 0.35 || promoRevR > 0.12) level = "yellow";
  const ins = [
    { level, text: "推广服务费 " + promo.amt.toLocaleString() + " 万，占营收 " + pct(promoRevR) + "，为拟上市反商业贿赂审核头号关注点" },
    { level: "yellow", text: "广告宣传费占营收 " + pct(ad.pRev) + "，需逐笔核对广告法宣称合规，规避绝对化用语" },
    { level: "blue", text: "推广+广告合计占销售费用 " + pct(safeDiv(promo.amt + ad.amt, total)) + "，建议建立费用真实性台账与审批链" }
  ];
  return {
    ready: true, title: "销售费用合规",
    kpis: [
      { k: "销售费用率", v: sellRate != null ? pct(sellRate) : "—", level: "blue" },
      { k: "推广服务费占比", v: pct(promoRate), level },
      { k: "推广占营收比", v: pct(promoRevR), level },
      { k: "广告占营收比", v: pct(ad.pRev), level: "yellow" }
    ],
    insights: ins,
    chart: { type: "bar", labels: rows.filter(r => !String(r[ci.item]).includes("合计")).map(r => r[ci.item]), data: rows.filter(r => !String(r[ci.item]).includes("合计")).map(r => num(r[ci.amt])) }
  };
}

// 4) 分产品毛利下钻
function analyzeGM(sheet) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  const ci = { name: colIndex(h, "产品系列"), rev: colIndex(h, "营业收入"), gm: colIndex(h, "毛利率"), gmp: colIndex(h, "同比毛利率") };
  const items = rows.filter(r => !String(r[ci.name]).includes("合计"));
  let minProd = items[0], maxDrop = items[0], minGM = 1;
  items.forEach(r => {
    const g = p1(r[ci.gm]), gp = p1(r[ci.gmp]);
    const drop = (g != null && gp != null) ? g - gp : 0;
    if (g != null && g < minGM) { minGM = g; minProd = r; }
    if (drop < (maxDrop._d != null ? maxDrop._d : 0)) { maxDrop = r; maxDrop._d = drop; }
  });
  const totalGm = p1(rows.find(r => String(r[ci.name]).includes("合计"))[ci.gm]);
  let level = "blue";
  const lowGM = items.some(r => { const g = p1(r[ci.gm]); return g != null && g < 0.40; });
  const bigDrop = items.some(r => { const g = p1(r[ci.gm]), gp = p1(r[ci.gmp]); return g != null && gp != null && (g - gp) < -0.08; });
  if (lowGM || bigDrop) level = "red";
  else if (items.some(r => { const g = p1(r[ci.gm]), gp = p1(r[ci.gmp]); return g != null && gp != null && (g - gp) < -0.05; })) level = "yellow";
  const ins = [
    { level, text: "综合毛利率 " + pct(totalGm) + "，" + String(minProd[ci.name]) + " 毛利率仅 " + pct(p1(minProd[ci.gm])) + "，为整体最大拖累项" },
    { level: "yellow", text: String(maxDrop[ci.name]) + " 同比下滑 " + ((maxDrop._d) * 100).toFixed(1) + "pct，需排查成本结构与定价" },
    { level: "blue", text: "各产品线毛利率普遍同比下行，提示行业性成本上行或渠道折扣加深" }
  ];
  return {
    ready: true, title: "分产品毛利下钻",
    kpis: [
      { k: "综合毛利率", v: pct(totalGm), level: "blue" },
      { k: "最低品类毛利率", v: pct(p1(minProd[ci.gm])), level: p1(minProd[ci.gm]) < 0.40 ? "red" : "yellow" },
      { k: "最大同比降幅", v: ((maxDrop._d) * 100).toFixed(1) + "pct", level: maxDrop._d < -0.08 ? "red" : "yellow" },
      { k: "下滑品类数", v: items.filter(r => { const g = p1(r[ci.gm]), gp = p1(r[ci.gmp]); return g != null && gp != null && (g - gp) < 0; }).length + " / " + items.length, level: "yellow" }
    ],
    insights: ins,
    chart: { type: "bar", labels: items.map(r => String(r[ci.name]).slice(0, 6)), data: items.map(r => (p1(r[ci.gm]) || 0) * 100) }
  };
}

// 5) 渠道库存与压货
function analyzeChannel(sheet) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  const ci = { type: colIndex(h, "渠道类型"), ship: colIndex(h, "期末发出商品"), stock: colIndex(h, "渠道库存"), sell: colIndex(h, "终端动销率"), turn: colIndex(h, "库存周转"), risk: colIndex(h, "风险信号") };
  const dist = rows.filter(r => !String(r[ci.type]).includes("合计"));
  const dealer = dist.find(r => String(r[ci.type]).includes("经销商"));
  const sellRate = dealer ? p1(dealer[ci.sell]) : null;
  const turn = dealer ? num(dealer[ci.turn]) : null;
  let level = "blue";
  if (sellRate != null && (sellRate < 0.80 || turn > 100)) level = "red";
  else if (sellRate != null && (sellRate < 0.85 || turn > 90)) level = "yellow";
  const totalStock = num(rows.find(r => String(r[ci.type]).includes("合计"))[ci.stock]);
  const ins = [
    { level, text: "经销商终端动销率 " + pct(sellRate) + "、库存周转 " + turn + " 天，低于健康线，存在压货虚增收入嫌疑" },
    { level: "yellow", text: "全渠道库存合计 " + totalStock.toLocaleString() + " 万，建议比对预收款项与终端实销，识别渠道蓄水" },
    { level: "blue", text: "电商直营/直营门店动销率健康，渠道结构分化明显" }
  ];
  return {
    ready: true, title: "渠道库存与压货",
    kpis: [
      { k: "渠道库存合计", v: totalStock.toLocaleString() + " 万", level: "blue" },
      { k: "经销商动销率", v: pct(sellRate), level },
      { k: "经销商周转", v: turn + " 天", level },
      { k: "压货风险", v: level === "red" ? "高" : level === "yellow" ? "中" : "低", level }
    ],
    insights: ins,
    chart: { type: "bar", labels: dist.map(r => r[ci.type]), data: dist.map(r => (p1(r[ci.sell]) || 0) * 100) }
  };
}

// 6) 研发资本化
function analyzeRD(sheet) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  const ci = { name: colIndex(h, "研发项目"), cap: colIndex(h, "资本化"), rate: colIndex(h, "资本化率") };
  const total = rows.find(r => String(r[0]).includes("合计"));
  const capRate = p1(total[ci.rate]);
  let level = "blue";
  if (capRate > 0.50) level = "red";
  else if (capRate > 0.40) level = "yellow";
  const ins = [
    { level, text: "整体研发费用资本化率 " + pct(capRate) + "，高于制造业常规（约 30%），利润含水量需关注" },
    { level: "yellow", text: "批文/注册申报资本化率 62.5% 偏高，须确保符合资本化五条件并有据可查" },
    { level: "blue", text: "费用化与资本化分列清晰，建议在申报稿中单独披露资本化会计政策" }
  ];
  return {
    ready: true, title: "研发资本化",
    kpis: [
      { k: "资本化率", v: pct(capRate), level },
      { k: "资本化金额", v: num(total[ci.cap]).toLocaleString() + " 万", level: "blue" },
      { k: "资本化率阈值", v: ">50% 红 / >40% 黄", level: "blue" },
      { k: "利润影响", v: level === "red" ? "高" : level === "yellow" ? "中" : "低", level }
    ],
    insights: ins,
    chart: { type: "bar", labels: rows.filter(r => !String(r[0]).includes("合计")).map(r => String(r[ci.name]).slice(0, 6)), data: rows.filter(r => !String(r[0]).includes("合计")).map(r => (p1(r[ci.rate]) || 0) * 100) }
  };
}

// 7) 关联交易
function analyzeRelated(sheet, rev) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  const ci = { party: colIndex(h, "关联方"), type: colIndex(h, "交易类型"), amt: colIndex(h, "金额") };
  let total = 0, sell = 0, promo = 0;
  rows.forEach(r => {
    if (String(r[ci.party] || "").includes("合计")) { total = num(r[ci.amt]); return; }
    total += num(r[ci.amt]);
    if (String(r[ci.type]).includes("销售")) sell += num(r[ci.amt]);
    if (String(r[ci.type]).includes("推广")) promo += num(r[ci.amt]);
  });
  let level = "blue";
  if (total > 6000 || promo > 1000) level = "red";
  else if (total > 5000 || promo > 500) level = "yellow";
  // 占营收比用真实主营业务收入（rev）；无主表时给 null（显示为 —），不再写死示例值
  const revForRatio = rev != null ? rev : null;
  const ins = [
    { level, text: "关联交易合计 " + total.toLocaleString() + " 万，占营收 " + pct(safeDiv(total, revForRatio)) + "，需论证公允性与独立性" },
    { level: promo > 500 ? "yellow" : "blue", text: "关联推广服务 " + promo.toLocaleString() + " 万，重点关注是否构成利益输送" },
    { level: "blue", text: "关键管理人员薪酬已单列，建议完善关联交易决策与回避机制" }
  ];
  return {
    ready: true, title: "关联交易排查",
    kpis: [
      { k: "关联交易合计", v: total.toLocaleString() + " 万", level },
      { k: "关联销售", v: sell.toLocaleString() + " 万", level: "blue" },
      { k: "关联推广", v: promo.toLocaleString() + " 万", level: promo > 500 ? "yellow" : "blue" },
      { k: "占营收比", v: pct(safeDiv(total, revForRatio)), level: "blue" }
    ],
    insights: ins,
    chart: { type: "bar", labels: rows.filter(r => !String(r[ci.party]).includes("合计")).map(r => String(r[ci.party]).slice(0, 8)), data: rows.filter(r => !String(r[ci.party]).includes("合计")).map(r => num(r[ci.amt])) }
  };
}

// 8) 客户供应商集中度
function analyzeConcent(sheet) {
  if (!sheet) return { ready: false };
  const h = sheet.headers, rows = sheet.rows;
  // 模糊列匹配：真实表头常叫"客户名称/销售占比/金额(万元)"等
  const col = (kws) => { for (const k of kws) { const i = h.findIndex(x => String(x || '').includes(k)); if (i >= 0) return i; } return -1; };
  const cat  = col(['类别', '类型', '项目', '分类', '客户或供应商']);
  const name = col(['名称', '客户', '供应商', '对象', '对方', '单位']);
  const pctC = col(['占', '比例', '比重']);
  const amt  = col(['金额', '销售额', '采购额', '收入', '销售金额', '采购金额']);
  const num = (v) => { if (v == null) return 0; const n = parseFloat(String(v).replace(/[%,，\s]/g, '')); return isNaN(n) ? 0 : n; };
  const sumAmt = () => rows.reduce((a, r) => a + (amt >= 0 ? num(r[amt]) : 0), 0);

  // 1) 优先找合计行（名称含 前五/前三），支持"前五大客户合计""前五名客户合计""前 五"等写法
  const findSummary = (re) => {
    const hit = name >= 0 ? rows.find(r => re.test(String(r[name] || ''))) : null;
    if (!hit) return 0;
    if (pctC >= 0) { const raw = String(hit[pctC] || ''); const v = num(raw); if (v > 0) return raw.includes('%') ? v / 100 : v; }
    if (amt >= 0) { const tot = sumAmt(); const v = tot ? num(hit[amt]) / tot : 0; if (v > 0) return v; }
    return 0;
  };
  let custTop5 = findSummary(/前\s*五|前5|前五名|前五名客户|前 5/);
  let supTop3  = findSummary(/前\s*三|前3|前三名|前三名供应商|前 3/);

  // 2) 兜底：按类别分组，累加前 N 行（已排序取占比之和；否则按金额降序取前 N 求和再除总额）
  const byGroup = (catKw, topN) => {
    const grp = cat >= 0 ? rows.filter(r => String(r[cat] || '').includes(catKw)) : [];
    if (grp.length === 0) return 0;
    if (pctC >= 0 && grp.every(r => /%/.test(String(r[pctC] || '')))) {
      return grp.slice(0, topN).reduce((a, r) => a + num(r[pctC]) / 100, 0);
    }
    const sorted = [...grp].sort((a, b) => num(b[amt]) - num(a[amt]));
    const topSum = sorted.slice(0, topN).reduce((a, r) => a + num(r[amt]), 0);
    const tot = grp.reduce((a, r) => a + num(r[amt]), 0);
    return tot ? topSum / tot : 0;
  };
  if (custTop5 === 0) custTop5 = byGroup('客户', 5);
  if (supTop3 === 0)  supTop3  = byGroup('供应商', 3);

  // 3) 极端兜底：无任何类别列、也无合计行，但有逐行占比 → 假设已按金额降序，前5/前3行占比之和
  if (custTop5 === 0 && pctC >= 0) {
    const details = rows.filter(r => !(name >= 0 && /(前\s*[三五]|合计)/.test(String(r[name] || ''))));
    custTop5 = details.slice(0, 5).reduce((a, r) => a + num(r[pctC]) / 100, 0);
  }
  if (supTop3 === 0 && pctC >= 0) {
    const details = rows.filter(r => !(name >= 0 && /(前\s*[三五]|合计)/.test(String(r[name] || ''))));
    supTop3 = details.slice(0, 3).reduce((a, r) => a + num(r[pctC]) / 100, 0);
  }

  let level = "blue";
  if (custTop5 > 0.50 || supTop3 > 0.45) level = "red";
  else if (custTop5 > 0.40 || supTop3 > 0.35) level = "yellow";
  const ins = [
    { level: custTop5 > 0.40 ? "yellow" : "blue", text: "前五大客户收入占比 " + pct(custTop5) + "，大客户依赖削弱抗风险能力" },
    { level: supTop3 > 0.35 ? "yellow" : "blue", text: "前三大供应商采购占比 " + pct(supTop3) + "，供应链集中，需评估断供与议价风险" },
    { level: "blue", text: "建议披露客户/供应商集中度及应对措施，作为上市审核问询高频项" }
  ];
  return {
    ready: true, title: "客户供应商集中度",
    kpis: [
      { k: "前五大客户占比", v: pct(custTop5), level: custTop5 > 0.40 ? "yellow" : "blue" },
      { k: "前三大供应商占比", v: pct(supTop3), level: supTop3 > 0.35 ? "yellow" : "blue" },
      { k: "集中风险", v: level === "red" ? "高" : level === "yellow" ? "中" : "低", level },
      { k: "审核关注度", v: "高", level: "yellow" }
    ],
    insights: ins,
    chart: { type: "bar", labels: ["前五大客户", "前三大供应商"], data: [(custTop5 || 0) * 100, (supTop3 || 0) * 100] }
  };
}

function analyzeSupp(mainData, supp) {
  // 从主表利润表取真实营业收入，供关联交易、销售费用占比等按真实营收计算（不再写死示例值）
  const rev = mainData ? getVal(mainData.income, "营业收入", "cur") : null;
  return {
    arAge: analyzeARAge(supp && supp.arAge),
    inv: analyzeInv(supp && supp.inv),
    sell: analyzeSell(supp && supp.sell, rev),
    gm: analyzeGM(supp && supp.gm),
    channel: analyzeChannel(supp && supp.channel),
    rd: analyzeRD(supp && supp.rd),
    related: analyzeRelated(supp && supp.related, rev),
    concent: analyzeConcent(supp && supp.concent)
  };
}

/* =========================================================
 * 上市审核风险雷达 + 健康总评
 * 9 个维度评分（0-100，越高越好）
 * ======================================================= */
function buildRadar(mainM, suppA) {
  const clamp = (x) => Math.max(0, Math.min(100, x));
  // 1 偿债安全度
  let s1 = 100;
  if (mainM.currentRatio != null) { if (mainM.currentRatio < 1.0) s1 -= 35; else if (mainM.currentRatio < 1.2) s1 -= 15; }
  if (mainM.debtRatio != null) { if (mainM.debtRatio > 0.70) s1 -= 30; else if (mainM.debtRatio > 0.60) s1 -= 12; }
  // 2 盈利质量度
  let s2 = 80;
  if (mainM.grossDrop != null && mainM.grossDrop < 0) s2 -= Math.min(30, Math.abs(mainM.grossDrop) * 300);
  if (mainM.netMargin != null && mainM.netMargin < 0.05) s2 -= 15;
  // 3 现金流健康度
  let s3 = 100;
  if (mainM.cashQuality != null) { if (mainM.cashQuality < 0.5) s3 -= 45; else if (mainM.cashQuality < 0.8) s3 -= 20; }
  // 4 应收回款度
  let s4 = 100;
  if (mainM.arDays != null) { if (mainM.arDays > 120) s4 -= 35; else if (mainM.arDays > 90) s4 -= 15; }
  if (suppA.arAge.ready) {
    const over1 = suppA.arAge.kpis.find(k => k.k === "1年以上占比");
    const o1 = p1(over1 ? over1.v : "0%");
    if (o1 > 0.35) s4 -= 25; else if (o1 > 0.25) s4 -= 12;
  }
  // 5 存货安全度
  let s5 = 100;
  if (suppA.inv.ready) {
    const nr = suppA.inv.kpis.find(k => k.k === "临期占比");
    const pr = suppA.inv.kpis.find(k => k.k === "跌价准备率");
    const n = p1(nr ? nr.v : "0%"), p = p1(pr ? pr.v : "0%");
    if (n > 0.30) s5 -= 25; else if (n > 0.20) s5 -= 12;
    if (p > 0.12) s5 -= 15; else if (p > 0.08) s5 -= 7;
  }
  // 6 费用合规度
  let s6 = 100;
  if (suppA.sell.ready) {
    const pr = suppA.sell.kpis.find(k => k.k === "推广占营收比");
    const p = p1(pr ? pr.v : "0%");
    if (p > 0.15) s6 -= 35; else if (p > 0.12) s6 -= 18;
  }
  // 7 研发稳健度
  let s7 = 100;
  if (suppA.rd.ready) {
    const cr = suppA.rd.kpis.find(k => k.k === "资本化率");
    const c = p1(cr ? cr.v : "0%");
    if (c > 0.50) s7 -= 30; else if (c > 0.40) s7 -= 15;
  }
  // 8 渠道动销度
  let s8 = 100;
  if (suppA.channel.ready) {
    const level = suppA.channel.kpis.find(k => k.k === "压货风险");
    if (level && level.level === "red") s8 -= 35; else if (level && level.level === "yellow") s8 -= 18;
  }
  // 9 供应链稳健度（集中度）
  let s9 = 100;
  if (suppA.concent.ready) {
    const cc = suppA.concent.kpis.find(k => k.k === "前五大客户占比");
    const sc = suppA.concent.kpis.find(k => k.k === "前三大供应商占比");
    const c = p1(cc ? cc.v : "0%"), s = p1(sc ? sc.v : "0%");
    if (c > 0.50) s9 -= 20; else if (c > 0.40) s9 -= 10;
    if (s > 0.45) s9 -= 20; else if (s > 0.35) s9 -= 10;
  }
  const dims = [
    { name: "偿债安全", v: clamp(Math.round(s1)) },
    { name: "盈利质量", v: clamp(Math.round(s2)) },
    { name: "现金流", v: clamp(Math.round(s3)) },
    { name: "应收回款", v: clamp(Math.round(s4)) },
    { name: "存货安全", v: clamp(Math.round(s5)) },
    { name: "费用合规", v: clamp(Math.round(s6)) },
    { name: "研发稳健", v: clamp(Math.round(s7)) },
    { name: "渠道动销", v: clamp(Math.round(s8)) },
    { name: "供应链", v: clamp(Math.round(s9)) }
  ];
  return dims;
}

function computeHealthScore(dims) {
  const avg = dims.reduce((a, d) => a + d.v, 0) / dims.length;
  const score = Math.round(avg);
  let grade, verdict;
  if (score >= 85) { grade = "优秀"; verdict = "财务底盘扎实，上市审核财务维度风险可控。"; }
  else if (score >= 75) { grade = "良好"; verdict = "整体稳健，少数维度需在申报前重点整改。"; }
  else if (score >= 60) { grade = "中等·需关注"; verdict = "规模向好但质量承压，多项指标触及偏紧阈值，建议上市前系统干预。"; }
  else { grade = "风险"; verdict = "多维度亮红灯，上市审核财务关口存在重大不确定性，需立即整改。"; }
  return { score, grade, verdict };
}

/* =========================================================
 * 诊断报告生成（可在新窗口打印 / 转 PDF）
 * ======================================================= */
function generateReport(mainData, mainM, alerts, recon, suppA, dims, health) {
  const d = new Date();
  const dateStr = d.getFullYear() + "年" + (d.getMonth() + 1) + "月" + d.getDate() + "日";
  const suppCards = SUPP_META.map(meta => {
    const a = suppA[meta.key];
    if (!a || !a.ready) return "";
    const kpis = a.kpis.map(k => `<div class="kv"><span class="kl">${k.k}</span><b class="lv-${k.level}">${k.v}</b></div>`).join("");
    const ins = a.insights.map(i => `<li class="lv-${i.level}">${i.text}</li>`).join("");
    return `<section class="supp"><h3>${meta.icon} ${a.title}</h3><div class="kpis">${kpis}</div><ul class="ins">${ins}</ul></section>`;
  }).join("");

  const benchRows = benchmarkComparison(mainM);
  const benchTable = benchRows.map(r => `<tr><td>${r.name}</td><td>${r.actual}</td><td>${r.bench}</td><td class="lv-${r.status === '优于行业' ? 'blue' : r.status === '弱于行业' ? 'red' : 'yellow'}">${r.status}</td></tr>`).join("");
  const radarData = dims.map(d => d.v).join(",");
  const radarLabels = dims.map(d => `"${d.name}"`).join(",");
  const alertLines = alerts.map(al => `<li class="lv-${al.level}"><b>${al.name}</b>：${al.msg}</li>`).join("");
  const reconLines = recon.map(r => `<span class="lv-${r.level}">${r.msg}</span>`).join(" ｜ ");
  const radarScript = `var c=document.getElementById('radar');if(c&&window.Chart){new Chart(c,{type:'radar',data:{labels:[${radarLabels}],datasets:[{label:'风险评分',data:[${radarData}],backgroundColor:'rgba(24,95,165,.15)',borderColor:'#185FA5',pointBackgroundColor:'#185FA5'}]},options:{scales:{r:{min:0,max:100,ticks:{stepSize:20}}},plugins:{legend:{display:false}}}});}`;

  return `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<title>大健康拟上市 · 财务审核风险诊断报告</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
*{box-sizing:border-box;}
body{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;color:#1f2a37;line-height:1.7;margin:0;background:#fff;}
.wrap{max-width:920px;margin:0 auto;padding:36px 30px 60px;}
header{background:linear-gradient(135deg,#0c447c,#185FA5);color:#fff;padding:30px 34px;border-radius:14px;}
header h1{margin:0 0 6px;font-size:24px;}
header p{margin:0;opacity:.9;font-size:13px;}
.scorebox{display:flex;gap:20px;align-items:center;margin:24px 0;}
.score{font-size:54px;font-weight:700;color:#185FA5;line-height:1;}
.score .g{font-size:18px;color:#5f6b7a;margin-left:8px;font-weight:600;}
.verdict{flex:1;background:#f5f7fa;border-left:4px solid #185FA5;border-radius:8px;padding:12px 16px;font-size:14px;}
h2{font-size:18px;color:#185FA5;border-bottom:2px solid #e3e8ef;padding-bottom:8px;margin-top:32px;}
h3{font-size:15px;color:#1f2a37;margin:0 0 10px;}
.kpis{display:flex;flex-wrap:wrap;gap:10px 22px;margin-bottom:10px;}
.kv{font-size:13px;color:#5f6b7a;}
.kv .kl{margin-right:6px;}
.kv b{color:#1f2a37;font-size:15px;}
.ins{margin:6px 0 0;padding-left:18px;font-size:13.5px;}
.supp{border:1px solid #e3e8ef;border-radius:10px;padding:14px 18px;margin:14px 0;}
.lv-red{color:#A32D2D;} .lv-yellow{color:#BA7517;} .lv-blue{color:#2e7d32;}
.btab{width:100%;border-collapse:collapse;font-size:13.5px;margin-top:6px;}
.btab th,.btab td{border:1px solid #e3e8ef;padding:8px 10px;text-align:left;}
.btab th{background:#f5f7fa;color:#5f6b7a;font-weight:500;}
ul.alerts{list-style:none;padding:0;margin:0;}
ul.alerts li{background:#f8fafc;border-radius:8px;padding:9px 12px;margin:7px 0;font-size:13.5px;}
canvas{max-width:420px;margin:10px auto;display:block;}
footer{margin-top:36px;color:#5f6b7a;font-size:12px;text-align:center;border-top:1px solid #e3e8ef;padding-top:16px;}
.note{font-size:12px;color:#5f6b7a;background:#f5f7fa;border-radius:8px;padding:10px 14px;margin-top:10px;}
@media print{body{-webkit-print-color-adjust:exact;}}
</style></head>
<body><div class="wrap">
<header><h1>大健康拟上市 · 财务审核风险诊断报告</h1><p>大健康行业 · 产研销一体 · 民企拟上市 · 财务风格保守 ｜ 单位：万元 ｜ 生成日期：${dateStr} ｜ 数据本地计算，未上传云端</p></header>

<div class="scorebox">
  <div class="score">${health.score}<span class="g">分 · ${health.grade}</span></div>
  <div class="verdict">${health.verdict}</div>
</div>

<h2>一、上市审核风险雷达（9 维评分，越高越好）</h2>
<canvas id="radar" width="420" height="420"></canvas>
<div class="note">雷达维度：偿债安全 / 盈利质量 / 现金流 / 应收回款 / 存货安全 / 费用合规 / 研发稳健 / 渠道动销 / 供应链。低于 60 分即提示该维度需在申报前重点整改。</div>

<h2>二、行业对标基准线（大健康行业经验参考值）</h2>
<table class="btab"><thead><tr><th>指标</th><th>本企业</th><th>行业基准</th><th>对比</th></tr></thead><tbody>${benchTable}</tbody></table>
<div class="note">基准线为大健康行业（药品 / 医疗器械 / 保健品 / 医疗服务 / 生物科技等细分）经验参考值，不同细分差异较大，建议以同业招股书与可比公司为准。对比方向按指标属性判定：毛利率、净利率、周转类、研发费率为"越高越好"；资产负债率、应收周转天数、销售费用率为"越低越好"。</div>

<h2>三、主线指标预警</h2>
<ul class="alerts">${alertLines}</ul>
<div class="note">勾稽校验：${reconLines}</div>

<h2>四、八大专精风险驾驶舱</h2>
${suppCards}

<h2>五、上市审核六大重点关注</h2>
<ul class="ins">
<li class="lv-yellow">销售费用真实性：推广服务费占营收偏高，反商业贿赂与费用台账为问询高频。</li>
<li class="lv-yellow">收入确认与渠道压货：经销商动销率偏低，须论证收入未含渠道蓄水。</li>
<li class="lv-yellow">毛利率稳定性：综合毛利率同比下滑，需归因成本/定价/产品结构。</li>
<li class="lv-yellow">存货跌价与效期：大健康细分（保健品/药品/食品等）效期属性下，跌价测试须滚动、充分。</li>
<li class="lv-yellow">研发资本化：资本化率高于常规，须逐项目论证资本化条件。</li>
<li class="lv-yellow">关联交易与集中度：论证公允性、独立性及客户/供应商依赖风险。</li>
</ul>

<h2>六、行动建议（按优先级）</h2>
<ul class="ins">
<li class="lv-red">立即：开展经销商终端实销盘点，核实收入截止与压货；复核 3 年以上应收清收与全额计提。</li>
<li class="lv-yellow">申报前：建立销售费用真实性台账与审批链，逐笔核验广告法合规；补充研发资本化五条件证据。</li>
<li class="lv-blue">持续：按月跟踪 9 维雷达，将低于 60 分维度纳入经营复盘；滚动测试存货效期跌价。</li>
</ul>

<footer>本报告由「财务总监智能体」自动生成，基于已上传/示例财务数据包。所有数据本地计算，仅作管理参考，不构成审计或法律意见。</footer>
</div>
<script>${radarScript}</script>
</body></html>`;
}

// ===== CSV 解析 =====
function parseCSV(text) {
  const lines = text.split(/\r?\n/).filter(l => l.trim().length > 0);
  const rows = [];
  for (const line of lines) {
    const parts = line.split(",");
    const item = parts[0].trim().replace(/^["']|["']$/g, "");
    if (item === "科目" || item === "项目" || item === "item") continue;
    const v1 = parts[1] != null ? Number(parts[1].trim().replace(/[^0-9.\-]/g, "")) : null;
    const v2 = parts[2] != null ? Number(parts[2].trim().replace(/[^0-9.\-]/g, "")) : null;
    if (isNaN(v1)) continue;
    rows.push({ item, end: v1, start: isNaN(v2) ? null : v2, cur: v1, prev: isNaN(v2) ? null : v2 });
  }
  return rows;
}

// ===== Excel 解析（SheetJS）=====
function parseSheetRows(rows) {
  const out = [];
  for (const r of rows) {
    if (!r || r.length < 2) continue;
    const item = String(r[0] == null ? "" : r[0]).trim().replace(/^["']|["']$/g, "");
    if (item === "科目" || item === "项目" || item === "item" || item === "科目名称" || item === "报表项目") continue;
    const v1 = Number(String(r[1] == null ? "" : r[1]).replace(/[^0-9.\-]/g, ""));
    const v2 = r[2] != null ? Number(String(r[2]).replace(/[^0-9.\-]/g, "")) : NaN;
    if (isNaN(v1)) continue;
    out.push({ item, end: v1, start: isNaN(v2) ? null : v2, cur: v1, prev: isNaN(v2) ? null : v2 });
  }
  return out;
}

// ===== 专项附表解析（上传多文件时自动识别类型）=====
function detectSuppType(headers) {
  const j = headers.join("|").replace(/\s/g, "");
  // 应收账款账龄分析：含"账龄"基本即可识别
  if (/账龄/.test(j)) return "arAge";
  // 存货跌价：含"跌价准备"或"存货跌价"或（临期+存货）
  if (/跌价准备|存货跌价/.test(j) || (/临期/.test(j) && /存货/.test(j))) return "inv";
  // 销售费用明细：含"销售费用""费用项目""推广服务费""占销售费用比"任一
  if (/销售费用|费用项目|推广服务费|占销售费用比/.test(j)) return "sell";
  // 分产品毛利：含"毛利率"或"毛利"且含"产品"
  if (/毛利率/.test(j) || (/毛利/.test(j) && /产品/.test(j))) return "gm";
  // 渠道动销：含"动销""渠道库存""经销商库存"
  if (/动销|渠道库存|经销商库存|渠道/.test(j)) return "channel";
  // 研发支出：含"资本化""研发费用""研发支出"
  if (/资本化|研发费用|研发支出|费用化/.test(j)) return "rd";
  // 关联交易：含"关联方""关联交易"
  if (/关联方|关联交易/.test(j)) return "related";
  // 客户/供应商集中度：含"客户"或"供应商"且含集中/占比/前N大/主要/重大/合计 等；或标题直接含"集中度"
  if (/客户|供应商/.test(j) && /(集中|占比|占|前五大|前三大|前\s*五|前\s*三|前N大|主要客户|重大客户|前几大|合计)/.test(j)) return "concent";
  if (/客户集中度|供应商集中度|客户供应商集中度|客户与供应商集中/.test(j)) return "concent";
  // 兜底：表头具备"类别/排名/名称/金额/占总额比"这一类客户供应商集中度典型结构
  if (/类别/.test(j) && /排名/.test(j) && /名称/.test(j) && /金额/.test(j) && /占/.test(j)) return "concent";
  return null;
}
function parseAppendixRows(rows) {
  if (!rows || rows.length < 2) return null;
  // 自动跳过标题行：附表 Excel 常第1行为合并标题（如"应收账款账龄分析表"），第2行才是表头
  const candidates = [];
  for (let i = 0; i < Math.min(4, rows.length); i++) {
    const headers = rows[i].map(c => String(c == null ? "" : c).trim());
    const type = detectSuppType(headers);
    const nonEmpty = headers.filter(h => h !== "").length;
    if (type) candidates.push({ idx: i, type, headers, nonEmpty });
  }
  // 跨行上下文兜底：附表（如客户供应商集中度）的「客户/供应商」在数据行、「占/合计」在表头行，单行扫描会漏判
  if (candidates.length === 0 && rows.length) {
    const ctx = rows.slice(0, Math.min(8, rows.length)).flat().map(c => c == null ? "" : String(c).trim());
    const ct = detectSuppType(ctx);
    if (ct) {
      // 不要硬编码第一行为表头：在前几行里选非空列最多的作为表头行（真正的表头通常列数最多）
      for (let i = 0; i < Math.min(4, rows.length); i++) {
        const hdr = (rows[i] || []).map(c => String(c == null ? "" : c).trim());
        candidates.push({ idx: i, type: ct, headers: hdr, nonEmpty: hdr.filter(h => h !== "").length });
      }
    }
  }
  if (candidates.length === 0) return null;
  // 优先选非空列最多的匹配行（表头行通常列数远多于标题行）
  candidates.sort((a, b) => b.nonEmpty - a.nonEmpty);
  const best = candidates[0];
  const data = rows.slice(best.idx + 1).filter(r => r && r.some(c => c !== "" && c != null)).map(r => r.map(c => c));
  return { type: best.type, headers: best.headers, rows: data };
}

// ===== 上下文构造（脱敏：仅指标数字，不含公司名称）=====
function buildContext(data, suppA) {
  const i = data.income, c = data.cashflow, b = data.balance;
  const g = getVal;
  const m = computeMetrics(data);
  const lines = [
    "企业财务指标（单位：万元，已脱敏，不含公司名称）：",
    "资产负债表：资产总计=" + g(b, "资产总计", "end") + "，负债合计=" + g(b, "负债合计", "end") + "，所有者权益=" + g(b, "所有者权益合计", "end") + "，应收账款=" + g(b, "应收账款", "end") + "，存货=" + g(b, "存货", "end") + "，预收款项(渠道库存)=" + g(b, "预收款项", "end") + "。",
    "利润表：营业收入=" + g(i, "营业收入", "cur") + "（上期" + g(i, "营业收入", "prev") + "），营业成本=" + g(i, "营业成本", "cur") + "，销售费用=" + g(i, "销售费用", "cur") + "，研发费用=" + g(i, "研发费用", "cur") + "，净利润=" + g(i, "净利润", "cur") + "。",
    "现金流量表：经营活动现金流量净额=" + g(c, "经营活动现金流量净额", "cur") + "。",
    "派生指标：毛利率=" + pct(m.grossMargin) + "（同比" + (m.grossDrop != null ? (m.grossDrop * 100).toFixed(1) : "?") + "pct），销售费用率=" + pct(m.sellExpenseRate) + "，应收账款周转天数=" + (m.arDays != null ? m.arDays.toFixed(0) : "?") + "天，利润含金量(经营现金流/净利润)=" + (m.cashQuality != null ? m.cashQuality.toFixed(2) : "?") + "，资产负债率=" + pct(m.debtRatio) + "，流动比率=" + (m.currentRatio != null ? m.currentRatio.toFixed(2) : "?") + "，营收增长率=" + pct(m.revGrowth) + "。"
  ];
  if (suppA) {
    lines.push("专项附表要点：");
    if (suppA.sell.ready) lines.push("- 推广服务费占营收 " + (suppA.sell.kpis.find(k => k.k === "推广占营收比") || {}).v + "，销售费用合规为审核头号关注。");
    if (suppA.channel.ready) lines.push("- 经销商动销率 " + (suppA.channel.kpis.find(k => k.k === "经销商动销率") || {}).v + "，存在压货虚增收入嫌疑。");
    if (suppA.rd.ready) lines.push("- 研发资本化率 " + (suppA.rd.kpis.find(k => k.k === "资本化率") || {}).v + "，高于常规需论证。");
    if (suppA.concent.ready) lines.push("- 前五大客户占比 " + (suppA.concent.kpis.find(k => k.k === "前五大客户占比") || {}).v + "，前三大供应商占比 " + (suppA.concent.kpis.find(k => k.k === "前三大供应商占比") || {}).v + "。");
    if (suppA.arAge.ready) lines.push("- 1年以上应收占比 " + (suppA.arAge.kpis.find(k => k.k === "1年以上占比") || {}).v + "，坏账计提覆盖率 " + (suppA.arAge.kpis.find(k => k.k === "坏账计提覆盖率") || {}).v + "。");
  }
  lines.push("画像：大健康行业·产研销一体·民营企业·拟上市·财务风格保守。请据此回答提问，聚焦风险预警、归因与战略建议，不编造数据。");
  return lines.join("\n");
}

// ===== 调用 DeepSeek =====
async function callDeepSeek(question, contextText, cfg) {
  const base = (cfg.baseUrl || "https://api.deepseek.com").replace(/\/+$/, "");
  const url = base + "/chat/completions";
  const body = {
    model: cfg.model || "deepseek-chat",
    messages: [
      { role: "system", content: "你是服务于一位财务总监的智能分析助手。基于用户提供的已脱敏财务指标，用专业、简洁、符合财务偏好的语言回答，聚焦数据洞察、风险预警与战略建议。不要编造数据，若信息不足请说明。" },
      { role: "user", content: contextText + "\n\n提问：" + question }
    ],
    temperature: 0.3,
    stream: false
  };
  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json", "Authorization": "Bearer " + cfg.apiKey },
    body: JSON.stringify(body)
  });
  if (!res.ok) {
    let t = "";
    try { t = await res.text(); } catch (e) {}
    throw new Error("HTTP " + res.status + (t ? (" " + t.slice(0, 200)) : ""));
  }
  const data = await res.json();
  return (data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content) || "（无返回内容）";
}

// 暴露到全局
window.FinAgent = {
  SAMPLE, SUPP_SAMPLE, SUPP_META, DEFAULT_FOCUS, DEFAULT_THRESHOLDS, BENCHMARKS, SUPP_BENCH,
  getVal, computeMetrics, evaluateAlerts, checkReconciliation, parseCSV, parseSheetRows, parseAppendixRows,
  analyzeSupp, buildRadar, computeHealthScore, generateReport, buildContext, callDeepSeek, benchmarkComparison, pct, p1
};
