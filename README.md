# CFO Agent · 财务总监智能体

> 一个**纯前端、零后端、数据本地化**的财务分析驾驶舱。面向大健康/保健品/拟上市民营企业 CFO 与财务团队，上传 Excel 即可生成上市审核风险诊断报告。

[![License: CC BY-NC-ND 4.0](https://img.shields.io/badge/License-CC%20BY--NC--ND%204.0-lightgrey.svg)](LICENSE)
[![GitHub Pages](https://img.shields.io/badge/Deploy-GitHub%20Pages-blue)](https://pages.github.com/)
[![Demo](https://img.shields.io/badge/在线演示-点击查看-teal)](https://你的用户名.github.io/cfo-agent/)

![财务总监智能体驾驶舱全览](docs/screenshots/dashboard-full.png)

---

## 一、这是什么

财务总监智能体（CFO Agent）把 CFO 最关心的「三大报表 + 八张专项附表」装进一个静态网页：

- 不需要安装，双击 `index.html` 或用浏览器打开链接就能跑；
- 不需要服务器，所有计算在浏览器本地完成；
- 不需要把真实财务数据发到云端，只有启用「DeepSeek 追问」时才发送**脱敏后的指标数字**；
- 自带一套**勾稽自洽的大健康拟上市企业模拟数据**，开箱即可演示。

一句话定位：**给 CFO 的上市审核风险体检仪**。

---

## 二、核心能力

| 模块 | 功能 | 解决的问题 |
|------|------|-----------|
| ① 数据接入 | 一次性多选上传三大报表（Excel/CSV） | 减少重复操作 |
| ② 数据整理 | 自动识别资产负债表 / 利润表 / 现金流量表，做勾稽校验 | 避免科目错位、表不平 |
| ③ 财务健康总评 | 0–100 综合评分 + 九维风险雷达 | 一眼看清哪里要爆 |
| ④ 重点监控指标 | 营收、毛利、净利、现金流、ROE 等 12 项核心指标 | 抓住经营主脉 |
| ⑤ 四类财务比率 | 偿债 / 营运 / 盈利 / 成长，带行业基准对照 | 知道好与坏的参照系 |
| ⑥ 雷区预警卡 | 毛利率、销售费用率、经营现金流/净利润、应收周转等阈值预警 | 提前发现审核雷区 |
| ⑦ 八大专精风险驾驶舱 | 应收账龄、存货跌价、销售费用、分产品毛利、渠道库存、研发资本化、关联交易、客户/供应商集中度 | 大健康拟上市企业专项排查 |
| ⑧ 个性化设置 | 可调整关注重点、阈值、行业基准 | 适配不同企业风格 |
| ⑨ 对话问答 | 接入 DeepSeek，可追问归因与建议（可选） | 把数字翻译成可执行结论 |

### 一键导出

底部支持**一键生成《上市审核风险诊断报告》**，可直接打印或转 PDF，包含总评、雷达、行业对标、八大专精分析、六大审核重点与行动建议。

---

## 三、快速开始

### 方式 1：在线演示（推荐给观众）

直接访问 GitHub Pages 链接：

```text
https://你的用户名.github.io/cfo-agent/
```

页面默认加载内置示例数据，打开即可看到完整看板。

### 方式 2：本地打开（推荐自己用真实数据）

1. 下载本仓库；
2. 双击打开 `index.html`；
3. 在「① 数据接入」处上传你自己的 Excel/CSV；
4. 点击「应用设置并重算」，看板自动刷新。

> 本地打开使用 `file://` 协议，DeepSeek 追问可能因浏览器 CORS 策略受限；建议部署到静态托管或本地启动一个简单 HTTP 服务。

### 方式 3：本地 HTTP 服务

```bash
# 进入项目目录
cd cfo-agent

# Python 3
python -m http.server 8080

# 或 Node.js
npx serve .
```

然后访问 `http://localhost:8080`。

---

## 四、数据格式

### 4.1 三大主表

| 文件/工作表 | 列结构 | 示例 |
|------------|--------|------|
| 资产负债表 | 科目名称 / 期末 / 期初 | 货币资金 / 8200 / 7100 |
| 利润表 | 科目名称 / 本期 / 上期 | 营业收入 / 45900 / 38000 |
| 现金流量表 | 科目名称 / 本期 / 上期 | 经营活动现金流 / 1695 / 2880 |

支持两种方式：

- **多文件上传**：分别或一次性选择三个 Excel/CSV；
- **单文件多工作表**：一个 Excel 包含三个工作表，系统按科目自动识别。

### 4.2 八张专项附表

上传后会自动按表头识别类型并合并分析：

- `应收账款账龄分析表.xlsx`
- `存货明细及跌价准备表.xlsx`
- `销售费用明细表.xlsx`
- `分产品毛利表.xlsx`
- `渠道库存与终端动销表.xlsx`
- `研发支出明细表.xlsx`
- `关联交易明细表.xlsx`
- `客户供应商集中度表.xlsx`

详细格式说明见 [`data/README.md`](data/README.md)。

### 4.3 示例数据

`data/` 目录下包含一套完整的大健康拟上市企业模拟数据，与 `js/finance.js` 中内置的 `SAMPLE` 同源。可用 Python 脚本重新生成：

```bash
python tools/gen_financial_data.py
```

> 示例数据全部为虚构数据，不含任何真实企业信息，仅用于演示与测试。

---

## 五、隐私与安全

- **本地优先**：所有财务计算在浏览器本地完成，不上传任何原始数据；
- **可选 AI 追问**：仅在「⑨ 对话问答」中启用并填写 DeepSeek API Key 后，才会把**脱敏后的指标数字**发往模型；
- **无 Cookie/追踪**：除 localStorage 中保存的 LLM 配置外，不存储任何用户信息；
- **静态托管友好**：零依赖后端，可部署到 GitHub Pages / Cloudflare Pages / Vercel / 任意静态服务器。

---

## 六、部署到 GitHub Pages

本仓库已包含 GitHub Actions 工作流 [`.github/workflows/deploy.yml`](.github/workflows/deploy.yml)。

### 6.1 自动部署（推荐）

1. 把 `cfo-agent` 文件夹上传为 GitHub 仓库，仓库名建议 `cfo-agent`；
2. 进入仓库 **Settings → Pages → Build and deployment**；
3. Source 选择 **GitHub Actions**；
4. 向 `main` 分支 push 任意提交，工作流会自动部署；
5. 部署完成后，访问 `https://你的用户名.github.io/cfo-agent/`。

### 6.2 手动分支部署

如果不想用 Actions：

1. 把 `index.html` 推到仓库的 `gh-pages` 分支，或把 Source 设为 **Deploy from a branch → main / (root)**；
2. 稍等 1–2 分钟即可访问。

---

## 七、技术栈

- 原生 HTML5 + CSS3 + ES6（无框架依赖）
- [Chart.js](https://www.chartjs.org/) 图表
- [SheetJS](https://sheetjs.com/) Excel/CSV 解析
- [PDF.js](https://mozilla.github.io/pdf.js/) PDF 预览支持
- Python + openpyxl 示例数据生成

---

## 八、许可证与使用范围

本作品采用 [Creative Commons Attribution-NonCommercial-NoDerivatives 4.0 International](LICENSE) 许可。

用大白话说：

- ✅ 可以自由观看、学习、培训演示；
- ✅ 可以 Fork 到自己仓库作为个人学习记录；
- ✅ 引用时请保留原作者与链接；
- ❌ **禁止用于商业用途**；
- ❌ **禁止修改后二次发布或分发**；
- ❌ **禁止改写后声称是自己的产品**。

如需商业授权，请联系作者。

---

## 九、更新日志

见 [CHANGELOG.md](CHANGELOG.md)。

---

## 十、致谢

本项目由 Fay 与 WorkBuddy 共同迭代完成，作为「AI 把想法变成产品」的实战案例。感谢开源社区提供的 Chart.js、SheetJS、PDF.js 等优秀工具。

---

*Made with ☕ + 🤝 by Fay & WorkBuddy*
