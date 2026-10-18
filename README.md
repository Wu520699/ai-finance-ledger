# AI 票据智能台账（业财融合实践 v0.2）

面向小微餐饮门店的「票据识别 → 自动入账 → 经营复盘」小工具。
职业方向：智能财务 / 业财融合。

## 一句话说明

把店里的收款截图、进货单、水电缴费单丢进来，AI 认字段，脚本按会计科目自动入账，
生成台账 + 成本结构 + 毛利 + 经营小结，让财务数据直接回到经营决策上。

## 流程

1. 票据 / 收款截图 → AI 多模态识别（日期、摘要、金额、收付、支付方式、票据号）
2. 结构化流水写入 `data/raw_tickets_v2.csv`（7 列，含「票据号」）
3. `src/build_ledger_v2.py` 按规则映射会计科目（食材、包装、水电、房租、人工、平台佣金…），并做数据质量校验、现金日结、月度汇总
4. 输出 `out/台账_v2.xlsx`（明细台账 / 待复核清单 / 科目汇总 / 月度汇总 / 现金日结 / 经营小结）
5. `src/build_dashboard_v2.py` 生成单文件看板 `web/dashboard_v2.html`（离线可用）

## 目录

```
ai-finance-ledger/
├── data/
│   ├── raw_tickets.csv          # v0.1 示例流水（6 列）
│   └── raw_tickets_v2.csv       # v0.2 当前流水（7 列，含票据号）
├── src/
│   ├── build_ledger.py          # v0.1：科目映射 + 汇总 + 出表
│   ├── build_ledger_v2.py       # v0.2：校验 + 现金日结 + 月度汇总 + 出表
│   ├── build_dashboard.py       # v0.1 看板（web/dashboard.html）
│   └── build_dashboard_v2.py    # v0.2 看板（web/dashboard_v2.html）
├── tools/
│   └── gh_push.py               # GitHub REST API 推送小工具
├── web/
│   ├── index.html               # 静态入口页
│   ├── dashboard.html           # v0.1 看板产物
│   ├── dashboard_v2.html        # v0.2 看板产物
│   └── vendor/echarts.min.js
├── docs/
│   ├── index.html               # GitHub Pages 发布的 v0.2 看板
│   └── vendor/echarts.min.js
├── out/
│   ├── 台账.xlsx                # v0.1 台账产物
│   ├── 台账_v2.xlsx             # v0.2 台账产物
│   └── 经营小结.txt             # v0.1 经营小结
├── requirements.txt             # 第三方依赖（openpyxl）
├── CHANGE_REPORT.md             # 改动与验证记录
└── README.md
```

## 安装

```bash
pip install -r requirements.txt
```

仅需 `openpyxl`（出表用），其余均为 Python 标准库。

## 用法

v0.1（兼容旧数据）：

```bash
python3 src/build_ledger.py
```

v0.2（当前主流程）：

```bash
# 默认仍读 data/raw_tickets.csv；v0.2 演示请显式指定 v2 数据
python3 src/build_ledger_v2.py --src data/raw_tickets_v2.csv --out out/台账_v2.xlsx

# 指定期初库存现金（现金日结的累计起点，单位元，默认 0）
python3 src/build_ledger_v2.py --src data/raw_tickets_v2.csv --out out/台账_v2.xlsx --cash-begin 300
```

`--cash-begin` 用于现金日结：门店抽屉里原有的零钱 / 备用金计入累计起点，避免把「期初现金」误报成当日收入或误报负库存。默认 0，即假设开门时抽屉没有现金。

看板（与台账使用同一份数据和同一个 `--cash-begin`）：

```bash
python3 src/build_dashboard_v2.py --src data/raw_tickets_v2.csv --out web/dashboard_v2.html --cash-begin 300

# 需要发布到 GitHub Pages 时（本仓库当前不自动覆盖 docs/index.html）
python3 src/build_dashboard_v2.py --src data/raw_tickets_v2.csv --out docs/index.html --cash-begin 300
```

四个脚本都支持 `--help`。

## 当前示例数据结果（`data/raw_tickets_v2.csv`）

| 指标 | 数值 |
| --- | --- |
| 票据笔数 | 33 笔 |
| 收入合计 | 7968.20 元 |
| 支出合计 | 1704.40 元 |
| 净额 | 6263.80 元 |
| 毛利率（食材口径） | 91.16% |

## 指标口径

- **待复核行数（去重）**：`明细台账` 中「校验」列为「待复核」的行数。同一行有多个问题只算一行；现金日结这类日级问题会定位到当日最后一笔现金流水行，也计入该行。
- **校验问题条数（一行可多条）**：`待复核清单` 中的问题条目总数。同一行可有多条，因此 `校验问题条数 ≥ 待复核行数`；两数之差就是「一行多个问题」多出来的条目。
- **校验通过率（按行）**：`1 - 待复核行数 / 票据笔数`，按明细行而不是按问题条目计算。
- **毛利率（食材口径）**：`（收入 − 食材成本）/ 收入`。只扣直接食材成本，未扣人工、房租、水电、包装等费用，是毛利上界估计，不等同于净利率。

以 `--cash-begin 300` 运行当前示例：待复核 2 行（第 18、28 行），校验问题 3 条（第 18 行同时命中「票据号重复」「同一张图对应多笔」，第 28 行「金额无法解析」）。默认 `--cash-begin 0` 时会再报 3 条负库存（第 13、23、34 行），即待复核 5 行、校验问题 6 条。

## 已实现（v0.1）

- 收支分流、9 类费用科目 + 其他支出的关键词映射
- 明细台账、科目汇总（含占比）、日汇总（含当日净额）
- 毛利率、食材成本占比、成本结构、经营提示自动成文

## 已实现（v0.2）

`src/build_ledger_v2.py`，输出 `out/台账_v2.xlsx`（6 张表）：

- **数据质量校验与「待复核清单」**：重复票号、疑似重复记录（日期+金额+摘要）、日期格式异常、收付方向异常、金额缺失、同一张图对应多笔
- **现金日结与库存现金校验**：现金收付逐日结平，累计为负自动报警，可加 `--cash-begin` 指定期初库存现金；报警定位到真实 CSV 行号，不再出现「第-行」
- **月度汇总**：收入 / 支出 / 净额 / 食材成本 / 毛利率（食材口径）/ 净额环比
- 明细台账新增「票据号」「校验」列，可按票号追溯、按行复核；「校验」列与待复核行数同口径

## 待做（v0.3）

- 票据图片批量识别（多模态模型直连，替代手工录 CSV）
- 业财看板导出 PDF，供门店月度复盘使用
- 异常检测：单笔金额偏离均值 N 倍自动标注
- 校验规则可配置化（含税勾稽、发票号校验位）

## 数据说明

示例数据为脱敏演示用，字段与真实门店一致。v0.2 请替换 `data/raw_tickets_v2.csv`（保留「票据号」列才能启用重复票号与一图多笔校验）；`data/raw_tickets.csv` 仅保留给 v0.1 脚本使用。
