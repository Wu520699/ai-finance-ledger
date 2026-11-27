#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AI 票据智能台账 v0.2（业财融合实践 · 小微餐饮）
在 v0.1 基础上补三块：
  1. 数据质量校验与「待复核清单」（重复票号 / 疑似重复 / 金额与日期异常 / 一图多笔）
  2. 现金日结与库存现金校验（现金收付逐日结平，负数报警）
  3. 月度汇总与环比、毛利率（食材口径，按食材成本估算）

输入：data/raw_tickets_v2.csv（AI 从票据 / 收款截图识别出的结构化数据，7 列含「票据号」）
输出：out/台账_v2.xlsx（明细台账 / 待复核清单 / 科目汇总 / 月度汇总 / 现金日结 / 经营小结）
用法：python3 src/build_ledger_v2.py [--src data/raw_tickets_v2.csv] [--out out/台账_v2.xlsx] [--cash-begin 300]
"""
import argparse
import csv
import math
import os
from collections import defaultdict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_SRC = os.path.join(BASE, "data", "raw_tickets_v2.csv")
DEFAULT_OUT = os.path.join(BASE, "out", "台账_v2.xlsx")
DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日")
MONEY_FMT = "#,##0.00"
PERCENT_FMT = "0.00%"

# ---------- 科目映射：小微餐饮最小科目集 ----------
EXPENSE_RULES = [
    (("面粉", "酵母", "芝麻", "豆沙", "馅", "糖", "食用油", "调和油", "牛奶", "黄油", "原料", "食材"), "主营业务成本-食材"),
    (("包装", "纸袋", "餐盒", "一次性", "袋子"), "主营业务成本-包装耗材"),
    (("电费", "水费", "燃气", "煤气", "充电"), "管理费用-水电燃气"),
    (("房租", "租金", "摊位", "物业"), "销售费用-房租"),
    (("工资", "临时工", "兼职", "人工"), "销售费用-人工"),
    (("美团", "饿了么", "佣金", "平台服务费"), "销售费用-平台佣金"),
    (("运费", "快递", "配送"), "销售费用-配送费"),
    (("设备", "维修", "烤炉", "周转箱"), "管理费用-设备维修"),
    (("税", "发票"), "税金及附加"),
]
OTHER_EXPENSE = "其他支出"
INCOME_ACCOUNT = "主营业务收入"
CASH_KEYS = ("现金",)


def classify(direction, summary):
    if direction == "收":
        return INCOME_ACCOUNT
    for keys, acc in EXPENSE_RULES:
        for k in keys:
            if k in summary:
                return acc
    return OTHER_EXPENSE


def parse_amount(text):
    """宽口径解析金额：去空白 / 千分位 / 常见币种符号；非法或非有限值返回 None。"""
    s = str(text if text is not None else "").replace(",", "").replace("，", "").strip()
    for ch in ("￥", "¥", "元", "$"):
        s = s.replace(ch, "")
    s = s.strip()
    if not s:
        return None
    try:
        v = float(s)
    except ValueError:
        return None
    if not math.isfinite(v):
        return None
    return v


def parse_date(text):
    """解析常见日期写法，返回 (标准化为 YYYY-MM-DD 的日期, 是否合法)。"""
    s = (text or "").strip()
    if not s:
        return "", False
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d"), True
        except ValueError:
            continue
    return s, False


def load(src):
    """读入并逐行校验；返回 (rows, issues, hints)。

    issues 是校验问题（计入待复核行数 / 校验问题条数）；
    hints 是提示类（如票据号缺失），单独记录、不计入「校验问题」口径。
    两者元素均为 (行号, 类型, 说明)。
    """
    rows, issues, hints = [], [], []
    with open(src, "r", encoding="utf-8-sig", newline="") as f:
        for idx, r in enumerate(csv.DictReader(f), start=2):
            r = r or {}
            raw_date = (r.get("日期") or "").strip()
            summary = (r.get("摘要") or "").strip()
            direction = (r.get("收付") or "").strip()
            amt_text = (r.get("金额") or "").strip()
            pay = (r.get("支付方式") or "").strip()
            img = (r.get("来源图片") or "").strip()
            tno = (r.get("票据号") or "").strip()
            if not raw_date and not summary:
                continue

            date, date_ok = parse_date(raw_date)
            if not raw_date:
                issues.append((idx, "日期为空", ""))
            elif not date_ok:
                issues.append((idx, "日期格式异常", raw_date))

            if direction not in ("收", "支"):
                issues.append((idx, "收付方向异常", direction or "空"))

            amt = parse_amount(amt_text)
            if amt is None:
                issues.append((idx, "金额无法解析", amt_text or "空"))
                amt = 0.0
            elif amt <= 0:
                issues.append((idx, "金额非正数", amt_text))

            # 票据号缺失只提示、不算错误：现金临时工等本就没有票，标出来让人看一眼即可
            if not tno:
                hints.append((idx, "票据号缺失", "非必填，请确认是否确无票据（如现金临时工）"))

            rows.append({
                "行号": idx,
                "日期": date,
                "月份": date[:7] if date_ok else "未知",
                "摘要": summary,
                "收付": direction,
                "金额": amt,
                "支付方式": pay,
                "来源图片": img,
                "票据号": tno,
                "科目": classify(direction, summary),
                "校验": "OK",
            })

    # 重复票号
    by_no = defaultdict(list)
    for r in rows:
        if r["票据号"]:
            by_no[r["票据号"]].append(r["行号"])
    for no, lines in by_no.items():
        if len(lines) > 1:
            issues.append((lines[1], "票据号重复", "%s（另见第 %s 行）" % (no, lines[0])))

    # 疑似重复（无票号时按 日期+金额+摘要）
    by_key = defaultdict(list)
    for r in rows:
        if not r["票据号"]:
            by_key[(r["日期"], r["金额"], r["摘要"])].append(r["行号"])
    for k, lines in by_key.items():
        if len(lines) > 1:
            issues.append((lines[1], "疑似重复记录", "%s %s %s 元" % (k[0], k[2], k[1])))

    # 一图多笔
    by_img = defaultdict(list)
    for r in rows:
        if r["来源图片"]:
            by_img[r["来源图片"]].append(r["行号"])
    for img, lines in by_img.items():
        if len(lines) > 1:
            issues.append((lines[1], "同一张图对应多笔", img))

    mark_review(rows, issues, hints)
    return rows, issues, hints


def review_stats(issues):
    """统一复核口径：返回 (待复核行号去重列表, 校验问题条目数)。

    待复核按明细行去重（一行多个问题只算一行）；校验问题按条目计数。
    """
    lines = sorted({i[0] for i in issues if i[0] > 0})
    return lines, len(issues)


def hint_stats(hints):
    """提示类口径：返回 (提示行号去重列表, 提示条目数)。

    提示（如票据号缺失）单列，不参与「校验问题」的计数。
    """
    lines = sorted({i[0] for i in hints if i[0] > 0})
    return lines, len(hints)


def mark_review(rows, issues, hints=None):
    """回写明细台账「校验」列：待复核（有问题）> 提示（仅提示）> OK。"""
    flag = set(review_stats(issues)[0])
    hint = set(hint_stats(hints or [])[0])
    for r in rows:
        if r["行号"] in flag:
            r["校验"] = "待复核"
        elif r["行号"] in hint:
            r["校验"] = "提示"
        else:
            r["校验"] = "OK"


def cash_check(rows, issues, begin=0.0):
    """现金日结：逐日结平，累计不能为负（begin 为期初库存现金）。

    负数报警定位到该日期最后一笔现金流水的 CSV 行号，避免出现「第-行」这种无法回查的占位行号。
    """
    days = defaultdict(lambda: [0.0, 0.0, 0])  # [现金收入, 现金支出, 该日最后一笔现金行的 CSV 行号]
    for r in rows:
        if not any(k in r["支付方式"] for k in CASH_KEYS):
            continue
        if r["收付"] == "收":
            days[r["日期"]][0] += r["金额"]
        elif r["收付"] == "支":
            days[r["日期"]][1] += r["金额"]
        else:
            continue
        days[r["日期"]][2] = r["行号"]
    out, balance = [], float(begin)
    for d in sorted(days):
        inc, exp, last_row = days[d]
        balance += inc - exp
        out.append({"日期": d, "现金收入": inc, "现金支出": exp, "日净额": inc - exp, "累计库存": balance})
        if balance < 0:
            issues.append((last_row, "库存现金出现负数", "%s 累计 %s 元" % (d, round(balance, 2))))
    return out


def monthly(rows):
    m = defaultdict(lambda: [0.0, 0.0, 0.0])  # 收 / 支 / 食材成本
    for r in rows:
        if r["收付"] == "收":
            m[r["月份"]][0] += r["金额"]
        else:
            m[r["月份"]][1] += r["金额"]
            if r["科目"] == "主营业务成本-食材":
                m[r["月份"]][2] += r["金额"]
    out, prev = [], None
    for mo in sorted(m):
        inc, exp, food = m[mo]
        net = inc - exp
        gross_rate = (inc - food) / inc if inc else 0.0
        mom = None
        if prev is not None and prev != 0:
            mom = (net - prev) / abs(prev)
        out.append({"月份": mo, "收入": inc, "支出": exp, "净额": net,
                    "食材成本": food, "毛利率": gross_rate, "净额环比": mom})
        prev = net
    return out


def write_excel(path, rows, issues, hints, cash, months, kpi):
    wb = Workbook()
    head_font = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    def sheet(title, headers, data, widths=None):
        ws = wb.create_sheet(title)
        ws.append(headers)
        for c in ws[1]:
            c.font = head_font
            c.fill = head_fill
        for d in data:
            ws.append(d)
        ws.freeze_panes = "A2"
        for i, w in enumerate(widths or [], start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        return ws

    def numfmt(ws, cols, fmt):
        """给指定列（字母）去掉表头后的单元格设置数字格式。"""
        for col in cols:
            for cell in list(ws[col])[1:]:
                cell.number_format = fmt

    # 明细台账
    ws = wb.active
    ws.title = "明细台账"
    headers = ["行号", "日期", "摘要", "收付", "金额", "支付方式", "科目", "票据号", "来源图片", "校验"]
    ws.append(headers)
    for c in ws[1]:
        c.font = head_font
        c.fill = head_fill
    for r in rows:
        ws.append([r["行号"], r["日期"], r["摘要"], r["收付"], round(r["金额"], 2), r["支付方式"],
                   r["科目"], r["票据号"], r["来源图片"], r["校验"]])
    ws.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHIJ", [6, 12, 22, 6, 10, 12, 22, 20, 14, 10]):
        ws.column_dimensions[col].width = w
    numfmt(ws, ["E"], MONEY_FMT)

    # 待复核清单
    sheet("待复核清单", ["行号", "问题类型", "说明"],
          [[a, b, c] for a, b, c in issues], [6, 20, 46])

    # 提示清单（单独记录，不计入校验问题条数）
    sheet("提示清单", ["行号", "提示类型", "说明"],
          [[a, b, c] for a, b, c in hints], [6, 20, 46])

    # 科目汇总
    by_acc = defaultdict(float)
    for r in rows:
        if r["收付"] == "支":
            by_acc[r["科目"]] += r["金额"]
    total_exp = sum(by_acc.values()) or 1.0
    ws_acc = sheet("科目汇总", ["支出科目", "金额", "占比"],
                   [[k, round(v, 2), round(v / total_exp, 4)] for k, v in sorted(by_acc.items(), key=lambda x: -x[1])],
                   [24, 12, 10])
    numfmt(ws_acc, ["B"], MONEY_FMT)
    numfmt(ws_acc, ["C"], PERCENT_FMT)

    # 月度汇总
    ws_month = sheet("月度汇总", ["月份", "收入", "支出", "净额", "食材成本", "毛利率（食材口径）", "净额环比"],
                     [[m["月份"], round(m["收入"], 2), round(m["支出"], 2), round(m["净额"], 2),
                       round(m["食材成本"], 2), round(m["毛利率"], 4),
                       ("-" if m["净额环比"] is None else round(m["净额环比"], 4))] for m in months],
                     [10, 12, 12, 12, 12, 18, 12])
    numfmt(ws_month, ["B", "C", "D", "E"], MONEY_FMT)
    numfmt(ws_month, ["F", "G"], PERCENT_FMT)

    # 现金日结
    ws_cash = sheet("现金日结", ["日期", "现金收入", "现金支出", "日净额", "累计库存"],
                    [[c["日期"], round(c["现金收入"], 2), round(c["现金支出"], 2),
                      round(c["日净额"], 2), round(c["累计库存"], 2)] for c in cash],
                    [12, 12, 12, 12, 12])
    numfmt(ws_cash, ["B", "C", "D", "E"], MONEY_FMT)

    # 经营小结
    ws = wb.create_sheet("经营小结")
    ws.append(["项目", "数值"])
    for c in ws[1]:
        c.font = head_font
        c.fill = head_fill
    for k, v in kpi:
        ws.append([k, v])
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 64
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical="center")

    out_dir = os.path.dirname(os.path.abspath(path))
    os.makedirs(out_dir, exist_ok=True)
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(
        description="AI 票据智能台账 v0.2：数据校验、现金日结、月度汇总并输出 Excel 台账。",
        epilog="指标口径：待复核行数 = 明细台账「校验」列为「待复核」的行数（同一行多个问题只算一行，"
               "含现金日结这类能定位到现金行的日级问题）；校验问题条数 = 「待复核清单」中的问题条目总数"
               "（同一行可有多条，故通常大于等于待复核行数）；票据号缺失等提示单列于「提示清单」，"
               "不计入校验问题条数。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    ap.add_argument("--src", default=DEFAULT_SRC, help="票据流水 CSV 路径")
    ap.add_argument("--out", default=DEFAULT_OUT, help="台账 Excel 输出路径")
    # 300 是已提交看板（web/dashboard_v2.html）对应的期初现金，不是估值；若改成 0，
    # 9/2、9/6 的现金支出会把累计库存压成负数（9/12 的 300 元现金采购更会到 -249）。
    ap.add_argument("--cash-begin", type=float, default=300.0, help="期初库存现金（现金日结累计起点）")
    args = ap.parse_args()

    if not os.path.isfile(args.src):
        ap.error("找不到数据文件：%s" % args.src)

    rows, issues, hints = load(args.src)
    cash = cash_check(rows, issues, args.cash_begin)
    mark_review(rows, issues, hints)  # 现金日结问题也要回写到明细行的「校验」列
    months = monthly(rows)

    income = sum(r["金额"] for r in rows if r["收付"] == "收")
    expense = sum(r["金额"] for r in rows if r["收付"] == "支")
    food = sum(r["金额"] for r in rows if r["收付"] == "支" and r["科目"] == "主营业务成本-食材")
    days = len({r["日期"] for r in rows if r["日期"]})
    review_lines, issue_count = review_stats(issues)
    hint_lines, hint_count = hint_stats(hints)
    review = len(review_lines)
    worst = max(rows, key=lambda r: r["金额"]) if rows else None

    kpi = [
        ("票据笔数", len(rows)),
        ("有交易天数", days),
        ("收入合计", round(income, 2)),
        ("支出合计", round(expense, 2)),
        ("净额", round(income - expense, 2)),
        ("食材成本", round(food, 2)),
        ("毛利率（食材口径）", round((income - food) / income, 4) if income else 0),
        ("日均支出", round(expense / days, 2) if days else 0),
        ("最大单笔", "%s 元（%s）" % (round(worst["金额"], 2), worst["摘要"]) if worst else "-"),
        ("待复核行数（去重）", review),
        ("校验问题条数（一行可多条）", issue_count),
        ("提示条数（不计入校验问题）", hint_count),
        ("校验通过率（按行）", round(1 - review / len(rows), 4) if rows else 0),
        ("指标口径", "待复核行数=有问题的明细行去重；校验问题条数=问题条目总数，同一行可多条（含现金日结）；"
                     "票据号缺失等提示单列，不计入校验问题"),
    ]
    write_excel(args.out, rows, issues, hints, cash, months, kpi)

    print("已生成：%s" % args.out)
    print("票据 %d 笔｜收入 %.2f｜支出 %.2f｜净额 %.2f｜毛利率（食材口径）%.2f%%"
          % (len(rows), income, expense, income - expense, ((income - food) / income * 100) if income else 0))
    print("待复核 %d 行（去重），校验问题 %d 条（一行可多条，含现金日结）；提示 %d 条（不计入校验问题）："
          % (review, issue_count, hint_count))
    for line, kind, note in issues:
        print("  第%d行 %s %s" % (line, kind, note))
    for line, kind, note in hints:
        print("  第%d行 [提示] %s %s" % (line, kind, note))
    for m in months:
        print("  %s 收入 %.2f 支出 %.2f 净额 %.2f 毛利率（食材口径）%.2f%% 环比 %s"
              % (m["月份"], m["收入"], m["支出"], m["净额"], m["毛利率"] * 100,
                 "-" if m["净额环比"] is None else "%.2f%%" % (m["净额环比"] * 100)))


if __name__ == "__main__":
    main()
