import csv
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_reconcile.core import (Entry, parse_amount, parse_date,
                                  read_entries, reconcile)
from excel_reconcile.report import write_report


def entry(row, d, amount, summary="", counterparty=""):
    return Entry(row=row, date=d, amount=Decimal(str(amount)),
                 summary=summary, counterparty=counterparty)


# ---- parsing -------------------------------------------------------------

@pytest.mark.parametrize("raw,expected", [
    ("2026-12-01", date(2026, 12, 1)),
    ("2026/12/1", date(2026, 12, 1)),
    ("20261201", date(2026, 12, 1)),
    ("2026年12月1日", date(2026, 12, 1)),
    ("2026-12-01 10:30:00", date(2026, 12, 1)),
    ("", None),
    ("不是日期", None),
])
def test_parse_date(raw, expected):
    assert parse_date(raw) == expected


@pytest.mark.parametrize("raw,expected", [
    ("1,234.50", Decimal("1234.50")),
    ("-3200.5", Decimal("-3200.50")),
    ("(1,000.00)", Decimal("-1000.00")),
    ("¥88.00", Decimal("88.00")),
    ("500元", Decimal("500.00")),
    (42, Decimal("42.00")),
    ("", None),
    ("--", None),
])
def test_parse_amount(raw, expected):
    assert parse_amount(raw) == expected


# ---- reading -------------------------------------------------------------

def test_read_xlsx_with_title_rows_and_chinese_headers(tmp_path):
    wb = Workbook(); ws = wb.active
    ws.append(["某银行对账单"])
    ws.append(["账号", "6222****0000"])
    ws.append(["交易日期", "交易金额", "摘要", "对方户名"])
    ws.append(["2026-12-01", 50000, "货款", "甲公司"])
    ws.append(["2026-12-02", -3200.5, "办公用品", "乙商贸"])
    ws.append([None, None, None, None])
    path = tmp_path / "bank.xlsx"; wb.save(path)
    entries = read_entries(path)
    assert len(entries) == 2
    assert entries[0].amount == Decimal("50000.00")
    assert entries[0].counterparty == "甲公司"
    assert entries[1].row == 5


def test_read_csv_debit_credit_columns(tmp_path):
    path = tmp_path / "ledger.csv"
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["日期", "借方金额", "贷方金额", "摘要"])
        w.writerow(["2026-12-01", "", "1000", "收入"])
        w.writerow(["2026-12-02", "250.5", "", "支出"])
    entries = read_entries(path)
    assert [e.amount for e in entries] == [Decimal("1000.00"), Decimal("-250.50")]


def test_read_english_headers(tmp_path):
    path = tmp_path / "bank.csv"
    path.write_text("Date,Amount,Description,Payee\n2026-12-01,-99.9,Coffee,Shop\n",
                    encoding="utf-8")
    (e,) = read_entries(path)
    assert e.amount == Decimal("-99.90") and e.summary == "Coffee"


def test_read_rejects_unknown_layout(tmp_path):
    path = tmp_path / "x.csv"
    path.write_text("a,b,c\n1,2,3\n", encoding="utf-8")
    with pytest.raises(ValueError, match="header row"):
        read_entries(path)


# ---- matching ------------------------------------------------------------

def test_exact_and_window_and_unmatched():
    bank = [entry(2, date(2026, 12, 1), 100),
            entry(3, date(2026, 12, 5), -50),
            entry(4, date(2026, 12, 9), 777)]
    ledger = [entry(2, date(2026, 12, 1), 100),
              entry(3, date(2026, 12, 7), -50),   # 2 days later -> window
              entry(4, date(2026, 12, 20), 200)]
    result = reconcile(bank, ledger, window_days=3)
    kinds = sorted(m.kind for m in result.matches)
    assert kinds == ["exact", "window"]
    assert [e.amount for e in result.unmatched_bank] == [Decimal("777")]
    assert [e.amount for e in result.unmatched_ledger] == [Decimal("200")]


def test_window_respects_limit_and_prefers_closest():
    bank = [entry(2, date(2026, 12, 10), -50)]
    ledger = [entry(2, date(2026, 12, 13), -50),
              entry(3, date(2026, 12, 11), -50)]
    result = reconcile(bank, ledger, window_days=3)
    assert len(result.matches) == 1
    assert result.matches[0].ledger.row == 3  # closest date wins
    result2 = reconcile(bank, ledger, window_days=0)
    assert result2.matches == []


def test_one_to_one_no_double_match():
    bank = [entry(2, date(2026, 12, 1), 100), entry(3, date(2026, 12, 1), 100)]
    ledger = [entry(2, date(2026, 12, 1), 100)]
    result = reconcile(bank, ledger)
    assert len(result.matches) == 1
    assert len(result.unmatched_bank) == 1


def test_duplicates_flagged():
    bank = [entry(2, date(2026, 12, 6), -450, "快递费", "顺丰"),
            entry(3, date(2026, 12, 6), -450, "快递费", "顺丰"),
            entry(4, date(2026, 12, 7), -450, "快递费", "顺丰")]
    result = reconcile(bank, [])
    assert [e.row for e in result.duplicates_bank] == [2, 3]


def test_report_workbook_created(tmp_path):
    bank = [entry(2, date(2026, 12, 1), 100, "货款", "甲公司")]
    result = reconcile(bank, bank)
    out = write_report(result, tmp_path / "报告.xlsx")
    assert Path(out).exists() and Path(out).stat().st_size > 0
