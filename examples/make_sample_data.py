"""Generate synthetic sample files (no real data) to try the tool.

Usage: python examples/make_sample_data.py [output_dir]
Creates bank.xlsx (title rows above the header, balance column, like
real exports), ledger.csv and ledger.xlsx (with voucher numbers).
Committed copies live beside this script as bank_sample.xlsx /
ledger_sample.xlsx so a fresh clone can try the tool immediately.

Planted cases (v0.2):
  8 exact matches, 2 window matches (date off by 1-2 days),
  1 tolerance pair (bank -100.00 vs ledger -99.99, needs --tolerance 0.05),
  1 split group (bank -3000 团建费 = ledger -1800 + -1200),
  3 unmatched bank (incl. duplicate extra), 2 unmatched ledger, 1 duplicate pair in bank,
  1 duplicated voucher number in ledger, balance column continuous.
Try: excel-reconcile bank.xlsx ledger.csv --tolerance 0.05 --mask
"""
import csv
import sys
from pathlib import Path

# (date, amount, summary, counterparty) in chronological order
BANK = [
    ("2026-12-01", 50000.00, "货款收入", "甲公司"),
    ("2026-12-02", -3200.50, "办公用品", "乙商贸"),
    ("2026-12-03", -12000.00, "房租", "物业公司"),
    ("2026-12-05", 8600.00, "服务费", "丙科技"),
    ("2026-12-06", -450.00, "快递费", "顺丰"),
    ("2026-12-06", -450.00, "快递费", "顺丰"),        # duplicate pair
    ("2026-12-08", -9800.00, "工资", "员工工资"),
    ("2026-12-10", 15200.75, "货款收入", "丁贸易"),
    ("2026-12-12", -600.00, "水电费", "供电局"),
    ("2026-12-13", -3000.00, "团建费", "团建服务商"),  # split in ledger
    ("2026-12-15", 3000.00, "退款", "戊公司"),          # ledger 12-14 (window)
    ("2026-12-16", -100.00, "转账手续费", "银行"),      # ledger -99.99 (tolerance)
    ("2026-12-18", -2100.00, "差旅费", "携程"),         # ledger 12-20 (window)
    ("2026-12-20", -88.00, "银行手续费", "银行"),       # unmatched bank
    ("2026-12-22", 777.00, "利息收入", "银行"),         # unmatched bank
]

# (date, amount, summary, counterparty, voucher)
LEDGER = [
    ("2026-12-01", 50000.00, "销售收入", "甲公司", "记-001"),
    ("2026-12-02", -3200.50, "办公费", "乙商贸", "记-002"),
    ("2026-12-03", -12000.00, "租赁费", "物业公司", "记-003"),
    ("2026-12-05", 8600.00, "服务收入", "丙科技", "记-004"),
    ("2026-12-06", -450.00, "快递费", "顺丰", "记-005"),
    ("2026-12-08", -9800.00, "工资", "员工工资", "记-006"),
    ("2026-12-10", 15200.75, "销售收入", "丁贸易", "记-007"),
    ("2026-12-12", -600.00, "水电费", "供电局", "记-008"),
    ("2026-12-13", -1800.00, "团建餐费", "团建服务商", "记-009"),
    ("2026-12-13", -1200.00, "团建交通", "团建服务商", "记-009"),  # dup voucher
    ("2026-12-14", 3000.00, "退款", "戊公司", "记-010"),
    ("2026-12-16", -99.99, "手续费", "银行", "记-011"),
    ("2026-12-20", -2100.00, "差旅费", "携程", "记-012"),
    ("2026-12-25", -1500.00, "预提费用", "", "记-013"),          # unmatched
    ("2026-12-26", 2000.00, "应收账款", "己公司", "记-014"),      # unmatched
]

OPENING_BALANCE = 100000.00


def main(out_dir: str = ".") -> None:
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "银行流水"
    ws.append(["示例银行对账单（合成数据）"])
    ws.append(["账号", "6222 **** **** 0000", "币种", "CNY"])
    ws.append(["交易日期", "交易金额", "摘要", "对方户名", "余额"])
    balance = OPENING_BALANCE
    for d, amount, summary, counterparty in BANK:
        balance = round(balance + amount, 2)
        ws.append([d, amount, summary, counterparty, balance])
    wb.save(out / "bank.xlsx")

    with (out / "ledger.csv").open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["日期", "金额", "摘要", "对方", "凭证号"])
        writer.writerows(LEDGER)
    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "账本"
    ws2.append(["日期", "金额", "摘要", "对方", "凭证号"])
    for row in LEDGER:
        ws2.append(list(row))
    wb2.save(out / "ledger.xlsx")

    print(f"Wrote {out / 'bank.xlsx'}, {out / 'ledger.csv'} and {out / 'ledger.xlsx'}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else ".")
