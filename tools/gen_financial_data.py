# -*- coding: utf-8 -*-
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
os.makedirs(DATA, exist_ok=True)

# ===== 单一数据源：所有报表 =====
# 三大主表（上传格式：首列科目，第二列 期末/本期，第三列 期初/上期）
BALANCE = {
    "headers": ["科目名称", "期末", "期初"],
    "rows": [
        ["货币资金", 8200, 7100], ["应收账款", 13500, 10800], ["应收票据", 800, 600],
        ["预付款项", 1400, 1100], ["其他应收款", 1600, 1400], ["存货", 9800, 8200],
        ["发出商品", 3600, 2900], ["流动资产合计", 38900, 31100],
        ["固定资产", 12500, 11800], ["在建工程", 2200, 1600], ["无形资产", 3200, 2900],
        ["开发支出", 1900, 1300], ["商誉", 0, 0], ["递延所得税资产", 650, 500],
        ["非流动资产合计", 20450, 18100], ["资产总计", 59350, 49200],
        ["短期借款", 6500, 5200], ["应付账款", 5800, 4900], ["预收款项", 3400, 2600],
        ["应付职工薪酬", 1900, 1650], ["应交税费", 1500, 1200], ["其他应付款", 1100, 950],
        ["一年内到期的非流动负债", 800, 600], ["流动负债合计", 21000, 17100],
        ["长期借款", 4500, 3800], ["递延收益", 900, 700], ["非流动负债合计", 5400, 4500],
        ["负债合计", 26400, 21600], ["实收资本", 10000, 10000], ["资本公积", 8500, 8500],
        ["盈余公积", 2200, 1700], ["未分配利润", 12250, 7400], ["所有者权益合计", 32950, 27600],
    ],
}
INCOME = {
    "headers": ["科目名称", "本期", "上期"],
    "rows": [
        ["营业收入", 45900, 38000], ["营业成本", 18360, 12920], ["税金及附加", 520, 430],
        ["销售费用", 17442, 14250], ["管理费用", 3100, 2700], ["研发费用", 2300, 1900],
        ["财务费用", 780, 650], ["资产减值损失", 620, 480], ["其他收益", 150, 120],
        ["营业利润", 2928, 4790], ["利润总额", 2900, 4800], ["所得税费用", 725, 1200],
        ["净利润", 2175, 3600], ["归母净利润", 2150, 3580],
    ],
}
CASHFLOW = {
    "headers": ["科目名称", "本期", "上期"],
    "rows": [
        ["销售商品提供劳务收到的现金", 44500, 40000], ["收到的税费返还", 200, 200],
        ["经营活动现金流入小计", 44700, 40200], ["购买商品接受劳务支付的现金", 17500, 13000],
        ["支付给职工以及为职工支付的现金", 4200, 3400], ["支付的各项税费", 3800, 3200],
        ["支付其他与经营活动有关的现金", 17500, 14600], ["经营活动现金流出小计", 43000, 34200],
        ["经营活动现金流量净额", 1700, 6000], ["投资活动现金流量净额", -5500, -4900],
        ["筹资活动现金流量净额", 4900, 0], ["现金及现金等价物净增加额", 1100, 1100],
    ],
}
# 补充附表
AR_AGE = {
    "title": "应收账款账龄分析表", "headers": ["客户类别", "账龄区间", "账面余额", "占比", "坏账准备", "净值"],
    "rows": [
        ["经销商", "1年以内", 8900, "65.9%", 445, 8455], ["经销商", "1-2年", 2800, "20.7%", 560, 2240],
        ["经销商", "2-3年", 980, "7.3%", 392, 588], ["经销商", "3年以上", 520, "3.9%", 520, 0],
        ["电商直营", "1年以内", 300, "2.2%", 15, 285], ["合计", "", 13500, "100%", 1932, 11568],
    ],
}
INV = {
    "title": "存货明细及跌价准备表", "headers": ["存货类别", "金额", "其中:临期(12个月内到期)", "跌价准备", "备注"],
    "rows": [
        ["原材料", 2200, 200, 120, "进口原料批次"], ["在产品", 1300, 0, 0, "正常生产"],
        ["产成品", 4800, 1900, 380, "保健品效期风险集中"], ["发出商品", 3600, 1100, 620, "渠道在途/未实现销售"],
        ["包装物及其他", 1500, 150, 30, ""], ["合计", 13400, 3350, 1150, ""],
    ],
}
SELL = {
    "title": "销售费用明细表", "headers": ["费用项目", "本期金额", "占销售费用比", "占营业收入比", "合规性提示"],
    "rows": [
        ["广告宣传费", 5200, "29.8%", "11.3%", "注意广告法宣称合规"],
        ["推广服务费", 6800, "39.0%", "14.8%", "拟上市审核重点/反商业贿赂"],
        ["渠道返利及折扣", 2600, "14.9%", "5.7%", "需有真实交易支撑"],
        ["销售人员薪酬", 1600, "9.2%", "3.5%", ""],
        ["电商佣金及平台费", 900, "5.2%", "2.0%", ""],
        ["会务及促销费", 342, "2.0%", "0.7%", ""],
        ["合计", 17442, "100%", "38.0%", ""],
    ],
}
GM = {
    "title": "分产品毛利表", "headers": ["产品系列", "营业收入", "营业成本", "毛利", "毛利率", "同比毛利率"],
    "rows": [
        ["基础营养品(维生素/矿物质)", 18000, 7200, 10800, "60.0%", "63.0%"],
        ["功能性保健品(护肝/助眠)", 16500, 6100, 10400, "63.0%", "66.0%"],
        ["高端滋补品", 7200, 2400, 4800, "66.7%", "70.0%"],
        ["健康个护及其他", 4200, 2660, 1540, "36.7%", "42.0%"],
        ["合计", 45900, 18360, 27540, "60.0%", "66.0%"],
    ],
}
CHANNEL = {
    "title": "渠道库存与终端动销表", "headers": ["渠道类型", "期末发出商品", "渠道库存", "终端动销率", "库存周转(天)", "风险信号"],
    "rows": [
        ["经销商", 2600, 5200, "78%", 95, "动销率偏低,关注压货"],
        ["电商直营", 500, 800, "92%", 35, "健康"],
        ["药店连锁", 400, 1500, "85%", 60, "正常"],
        ["直营门店", 100, 300, "90%", 40, "健康"],
        ["合计", 3600, 7800, "84%", "", ""],
    ],
}
RD = {
    "title": "研发支出明细表", "headers": ["研发项目", "费用化", "资本化", "合计", "资本化率", "备注"],
    "rows": [
        ["新品配方与功效研究", 1200, 900, 2100, "42.9%", "符合资本化条件"],
        ["生产工艺改进", 500, 400, 900, "44.4%", ""],
        ["批文/注册申报", 300, 500, 800, "62.5%", "保健品备案/注册"],
        ["平台与中试", 300, 100, 400, "25.0%", ""],
        ["合计", 2300, 1900, 4200, "45.2%", "整体资本化率偏高需关注"],
    ],
}
RELATED = {
    "title": "关联交易明细表", "headers": ["关联方", "交易类型", "金额", "占同类交易比", "定价政策"],
    "rows": [
        ["母公司(控股公司)", "采购原材料", 1800, "9.8%", "成本加成"],
        ["关联方A(实控人控制)", "销售产品", 2600, "5.7%", "公允市价"],
        ["关联方B(参股公司)", "推广服务", 900, "5.2%", "公允市价"],
        ["关键管理人员", "薪酬", 350, "", "工资"],
        ["合计", "", 5650, "", ""],
    ],
}
CONCENT = {
    "title": "客户供应商集中度表", "headers": ["类别", "排名", "名称(脱敏)", "金额", "占总额比"],
    "rows": [
        ["客户", 1, "客户甲(连锁药店)", 6800, "14.8%"], ["客户", 2, "客户乙(电商代运营)", 5200, "11.3%"],
        ["客户", 3, "客户丙(区域经销商)", 4100, "8.9%"], ["客户", 4, "客户丁(经销商)", 3300, "7.2%"],
        ["客户", 5, "客户戊(电商)", 2600, "5.7%"], ["客户", "", "前五大合计", 22000, "47.9%"],
        ["供应商", 1, "供应商甲(原料)", 3100, "16.5%"], ["供应商", 2, "供应商乙(包材)", 2400, "12.8%"],
        ["供应商", 3, "供应商丙(原料)", 1800, "9.6%"], ["供应商", "", "前三大合计", 7300, "38.9%"],
    ],
}

MAIN = [("资产负债表", BALANCE), ("利润表", INCOME), ("现金流量表", CASHFLOW)]
SUPP = [("应收账款账龄分析表", AR_AGE), ("存货明细及跌价准备表", INV), ("销售费用明细表", SELL),
        ("分产品毛利表", GM), ("渠道库存与终端动销表", CHANNEL), ("研发支出明细表", RD),
        ("关联交易明细表", RELATED), ("客户供应商集中度表", CONCENT)]

SAFE = lambda s: s.replace("/", "-").replace("\\", "-")[:31]

hdr_fill = PatternFill("solid", fgColor="DDEBF7")
hdr_font = Font(bold=True, color="1F4E78")
title_font = Font(bold=True, size=13, color="1F4E78")


def write_xlsx(name, spec, is_main):
    wb = Workbook()
    ws = wb.active
    ws.title = SAFE(name)
    r = 1
    if not is_main:
        ws.cell(r, 1, spec.get("title", name)).font = title_font
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(spec["headers"]))
        r += 1
    for c, h in enumerate(spec["headers"], 1):
        cell = ws.cell(r, c, h)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center")
    for row in spec["rows"]:
        r += 1
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
    # 合计行加粗
    for row in spec["rows"]:
        if str(row[0]).startswith("合计") or str(row[0]).startswith("前"):
            for c in range(1, len(row) + 1):
                ws.cell(r, c).font = Font(bold=True)
    path = os.path.join(DATA, name + ".xlsx")
    wb.save(path)
    return path


print("写入 Excel：")
for name, spec in MAIN:
    print(" ", write_xlsx(name, spec, True))
for name, spec in SUPP:
    print(" ", write_xlsx(name, spec, False))

# ===== 指标计算（用于预览页与校验）=====
bal = {r[0]: r[1:] for r in BALANCE["rows"]}
inc = {r[0]: r[1:] for r in INCOME["rows"]}
cf = {r[0]: r[1:] for r in CASHFLOW["rows"]}
assets, liab, eq = bal["资产总计"][0], bal["负债合计"][0], bal["所有者权益合计"][0]
recon = "通过（资产 = 负债 + 权益）" if abs(assets - liab - eq) < max(1, assets * 0.01) else f"不平衡（差额 {assets-liab-eq:.0f}）"
rev, rev_p = inc["营业收入"]
cogs, cogs_p = inc["营业成本"]
gm = (rev - cogs) / rev
gm_p = (rev_p - cogs_p) / rev_p
gm_drop = gm - gm_p
sell = inc["销售费用"][0]
sell_rate = sell / rev
ar_e, ar_s = bal["应收账款"]
ar_days = 365 / (rev / ((ar_e + ar_s) / 2))
ocf = cf["经营活动现金流量净额"][0]
net = inc["净利润"][0]
cash_q = ocf / net

warnings = []
if sell_rate > 0.35:
    warnings.append(("黄色关注", f"销售费用率 {sell_rate*100:.1f}%，超过 35% 偏紧阈值，拟上市审核重点（反商业贿赂/广告合规）"))
if ar_days > 90:
    warnings.append(("黄色关注", f"应收账款周转 {ar_days:.0f} 天，高于 90 天行业参考，回款偏慢、坏账风险上升"))
if gm_drop < -0.05:
    warnings.append(("黄色关注", f"毛利率同比 {gm_drop*100:.1f}pct（{gm_p*100:.1f}% → {gm*100:.1f}%），盈利质量承压"))
if cash_q < 0.8:
    warnings.append(("黄色关注", f"利润含金量 {cash_q:.2f}（经营现金流/净利润），账面利润缺现金支撑"))

w_html = "".join(f'<div class="warn"><span class="badge yellow">黄</span>{m}</div>' for _, m in warnings)

all_tables = MAIN + SUPP
cards = ""
for name, spec in all_tables:
    head = "".join(f"<th>{h}</th>" for h in spec["headers"])
    trs = ""
    for row in spec["rows"]:
        cls = ' class="total"' if (str(row[0]).startswith("合计") or str(row[0]).startswith("前")) else ""
        tds = "".join(f"<td>{c}</td>" for c in row)
        trs += f"<tr{cls}>{tds}</tr>"
    note = "" if spec is BALANCE or spec is INCOME or spec is CASHFLOW else ""
    cards += f'<section class="card"><h2>{name}</h2><table><thead><tr>{head}</tr></thead><tbody>{trs}</tbody></table></section>'

html = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>保健品企业模拟财务数据包 · 预览</title>
<style>
  :root {{ --green:#2f6b4f; --green2:#3f8f6a; --bg:#f5f8f6; --card:#fff; --line:#e3ebe6; --ink:#243b32; --muted:#6b877a; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif; background:var(--bg); color:var(--ink); line-height:1.6; }}
  header {{ background:linear-gradient(135deg,var(--green),var(--green2)); color:#fff; padding:34px 28px; }}
  header h1 {{ margin:0 0 6px; font-size:24px; }}
  header p {{ margin:0; opacity:.92; font-size:14px; }}
  .wrap {{ max-width:1080px; margin:0 auto; padding:24px 18px 60px; }}
  .summary {{ background:#fff; border:1px solid var(--line); border-left:5px solid var(--green); border-radius:10px; padding:18px 20px; margin:20px 0 28px; }}
  .summary h2 {{ margin:0 0 10px; font-size:17px; color:var(--green); }}
  .kv {{ display:flex; flex-wrap:wrap; gap:10px 26px; font-size:14px; color:var(--muted); }}
  .kv b {{ color:var(--ink); }}
  .warn {{ background:#fff8e6; border:1px solid #f3e0a8; border-radius:8px; padding:9px 12px; margin:8px 0; font-size:14px; }}
  .badge {{ display:inline-block; width:20px; height:20px; line-height:20px; text-align:center; border-radius:5px; font-size:12px; color:#fff; margin-right:8px; }}
  .badge.yellow {{ background:#d99a00; }}
  .card {{ background:var(--card); border:1px solid var(--line); border-radius:12px; padding:18px 20px; margin:16px 0; box-shadow:0 1px 3px rgba(0,0,0,.04); }}
  .card h2 {{ margin:0 0 12px; font-size:17px; color:var(--green); border-bottom:2px solid #eef4f0; padding-bottom:8px; }}
  table {{ width:100%; border-collapse:collapse; font-size:13.5px; }}
  th,td {{ border:1px solid var(--line); padding:7px 10px; text-align:right; }}
  th:first-child,td:first-child {{ text-align:left; }}
  thead th {{ background:#eef4f0; color:var(--green); font-weight:600; }}
  tr.total td {{ background:#f3f8f5; font-weight:600; }}
  footer {{ text-align:center; color:var(--muted); font-size:12.5px; padding:20px; }}
</style>
</head>
<body>
<header>
  <h1>保健品企业模拟财务数据包</h1>
  <p>大健康 · 保健品 · 产研销一体 · 民企拟上市 · 风格保守 ｜ 单位：万元 ｜ 模拟数据 ｜ 本数据包为 Excel 格式</p>
</header>
<div class="wrap">
  <div class="summary">
    <h2>数据质量速览（智能体将自动提示）</h2>
    <div class="kv">
      <span>勾稽校验：<b>{recon}</b></span>
      <span>营收同比：<b>+{(rev-rev_p)/rev_p*100:.1f}%</b></span>
      <span>综合毛利率：<b>{gm*100:.1f}%</b>（上期 {gm_p*100:.1f}%）</span>
      <span>销售费用率：<b>{sell_rate*100:.1f}%</b></span>
      <span>应收周转：<b>{ar_days:.0f} 天</b></span>
      <span>利润含金量：<b>{cash_q:.2f}</b></span>
    </div>
    <div style="margin-top:12px">{w_html}</div>
  </div>
  {cards}
  <footer>本数据包为模拟演示用途，不含任何真实企业信息。三大主表（资产负债表/利润表/现金流量表）为 .xlsx 格式，可直接上传至财务总监智能体。</footer>
</div>
</body>
</html>'''

out = os.path.join(DATA, "财务数据包预览.html")
with open(out, "w", encoding="utf-8") as f:
    f.write(html)
print("预览页：", out)
print("勾稽：", recon, "｜ 预警条数：", len(warnings))
