"""v0.2 features: tolerance, similarity, groups, balance, duplicate
refs, config column mapping, masked/audited report."""
import csv
import json
from datetime import date
from decimal import Decimal

from openpyxl import load_workbook

from excel_reconcile.core import (Entry, check_balance, entry_similarity,
                                  find_duplicate_refs, read_entries,
                                  reconcile, text_similarity)
from excel_reconcile.report import write_report


def entry(row, d, amount, summary="", counterparty="", ref="", invoice="",
          balance=None):
    return Entry(row=row, date=d, amount=Decimal(str(amount)), summary=summary,
                 counterparty=counterparty, ref=ref, invoice=invoice,
                 balance=Decimal(str(balance)) if balance is not None else None)


D = date(2026, 12, 1)


# ---- tolerance -----------------------------------------------------------

def test_tolerance_match_and_default_off():
    bank = [entry(2, D, "-100.00", "手续费")]
    ledger = [entry(2, D, "-99.99", "手续费")]
    assert reconcile(bank, ledger).matches == []
    result = reconcile(bank, ledger, tolerance=Decimal("0.05"))
    assert len(result.matches) == 1
    m = result.matches[0]
    assert m.kind == "tolerance" and m.amount_diff == Decimal("0.01")
    assert "容差" in m.explanation


def test_tolerance_prefers_exact_amount_competitor():
    bank = [entry(2, D, "100.00")]
    ledger = [entry(2, D, "100.04"), entry(3, D, "100.00")]
    result = reconcile(bank, ledger, tolerance="0.05")
    assert result.matches[0].ledger.row == 3
    assert result.matches[0].kind == "exact"


# ---- similarity ----------------------------------------------------------

def test_text_similarity_chinese():
    assert text_similarity("快递费", "快递费") == 1.0
    assert text_similarity("货款收入", "销售收入") > 0.3
    assert text_similarity("房租", "工资") < 0.3
    assert text_similarity("", "房租") == 0.0


def test_similarity_breaks_tie_between_equal_amounts():
    bank = [entry(2, D, "-450", "快递费", "顺丰")]
    ledger = [entry(2, D, "-450", "办公用品", "乙商贸"),
              entry(3, D, "-450", "快递费", "顺丰")]
    result = reconcile(bank, ledger)
    assert result.matches[0].ledger.row == 3
    assert result.matches[0].similarity == 1.0
    assert "一致" in result.matches[0].explanation


def test_same_ref_means_similarity_one():
    a = entry(2, D, "1", "甲", ref="记-001")
    b = entry(2, D, "1", "乙", ref="记-001")
    assert entry_similarity(a, b) == 1.0


# ---- group matching ------------------------------------------------------

def test_split_one_bank_many_ledger():
    bank = [entry(2, D, "-3000", "团建费")]
    ledger = [entry(2, D, "-1800", "团建餐费"), entry(3, D, "-1200", "团建交通"),
              entry(4, D, "-999", "别的")]
    result = reconcile(bank, ledger)
    assert len(result.group_matches) == 1
    g = result.group_matches[0]
    assert [e.row for e in g.ledger] == [2, 3]
    assert result.unmatched_bank == []
    assert [e.row for e in result.unmatched_ledger] == [4]


def test_combined_many_bank_one_ledger():
    bank = [entry(2, D, "600", "货款"), entry(3, D, "400", "货款")]
    ledger = [entry(2, D, "1000", "销售收入")]
    result = reconcile(bank, ledger)
    assert len(result.group_matches) == 1
    assert len(result.group_matches[0].bank) == 2
    assert result.unmatched_ledger == []


def test_groups_can_be_disabled_and_are_bounded():
    bank = [entry(2, D, "-3000")]
    ledger = [entry(2, D, "-1800"), entry(3, D, "-1200")]
    assert reconcile(bank, ledger, group_matching=False).group_matches == []
    many = [entry(i + 2, D, "-600") for i in range(5)]   # needs 5 > max 4
    assert reconcile(bank, many, max_group=4).group_matches == []


def test_group_respects_date_window_and_sign():
    bank = [entry(2, D, "-3000")]
    ledger = [entry(2, date(2026, 12, 20), "-1800"),
              entry(3, date(2026, 12, 20), "-1200")]
    assert reconcile(bank, ledger, window_days=3).group_matches == []
    ledger2 = [entry(2, D, "1800"), entry(3, D, "-4800")]
    assert reconcile(bank, ledger2).group_matches == []


# ---- balance continuity --------------------------------------------------

def test_balance_continuity_ok_and_break():
    ok = [entry(2, D, "100", balance="1100"),
          entry(3, date(2026, 12, 2), "-50", balance="1050")]
    assert check_balance(ok) == []
    broken = [entry(2, D, "100", balance="1100"),
              entry(3, date(2026, 12, 2), "-50", balance="900")]
    (issue,) = check_balance(broken)
    assert issue.row == 3 and issue.expected == Decimal("1050")
    assert issue.diff == Decimal("-150")


def test_balance_reverse_chronological_export():
    rows = [entry(2, date(2026, 12, 2), "-50", balance="1050"),
            entry(3, D, "100", balance="1100")]
    assert check_balance(rows) == []


def test_no_balance_column_no_issues():
    assert check_balance([entry(2, D, "100"), entry(3, D, "5")]) == []


# ---- duplicate refs / invoices -------------------------------------------

def test_duplicate_voucher_and_invoice():
    rows = [entry(2, D, "1", ref="记-009"), entry(3, D, "2", ref="记-009"),
            entry(4, D, "3", invoice="FP123"), entry(5, D, "4", invoice="FP123"),
            entry(6, D, "5", ref="记-010")]
    assert [e.row for e in find_duplicate_refs(rows)] == [2, 3, 4, 5]


def test_read_balance_and_invoice_columns(tmp_path):
    p = tmp_path / "bank.csv"
    with p.open("w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["交易日期", "交易金额", "摘要", "余额", "发票号码"])
        w.writerow(["2026-12-01", "100", "货款", "1100", "FP001"])
    (e,) = read_entries(p)
    assert e.balance == Decimal("1100.00") and e.invoice == "FP001"


# ---- config column mapping ------------------------------------------------

def test_custom_column_mapping(tmp_path):
    p = tmp_path / "weird.csv"
    p.write_text("业务日期,净额,业务说明,往来单位\n2026-12-01,-42.5,打车,出租公司\n",
                 encoding="utf-8")
    (e,) = read_entries(p, column_map={"date": "业务日期", "amount": "净额",
                                       "summary": "业务说明",
                                       "counterparty": "往来单位"})
    assert e.amount == Decimal("-42.50") and e.counterparty == "出租公司"


def test_config_file_via_cli(tmp_path, capsys):
    from excel_reconcile.cli import main
    bank = tmp_path / "b.csv"; ledger = tmp_path / "l.csv"; cfg = tmp_path / "c.json"
    bank.write_text("业务日期,净额\n2026-12-01,100\n", encoding="utf-8")
    ledger.write_text("业务日期,净额\n2026-12-01,100\n", encoding="utf-8")
    cfg.write_text(json.dumps({"columns": {"date": "业务日期", "amount": "净额"},
                               "mask": True}), encoding="utf-8")
    rc = main([str(bank), str(ledger), "-o", str(tmp_path / "r.xlsx"),
               "--config", str(cfg)])
    assert rc == 0
    assert "精确匹配 exact matches : 1" in capsys.readouterr().out


# ---- report: mask + audit --------------------------------------------------

def test_report_mask_and_audit(tmp_path):
    bank = [entry(2, D, "50000", "货款6222021234567890", "甲公司", ref="记-001")]
    result = reconcile(bank, bank)
    out = write_report(result, tmp_path / "r.xlsx", mask=True, no_names=True,
                       audit={"银行流水文件名": "secret-bank.xlsx",
                              "银行流水 SHA-256": "abc123",
                              "账本 SHA-256": "def456"})
    wb = load_workbook(out)
    matched = list(wb["已匹配 Matched"].iter_rows(values_only=True))
    flat = " ".join(str(c) for row in matched for c in row if c is not None)
    assert "甲公司" not in flat                 # counterparty omitted
    assert "6222021234567890" not in flat       # account digits masked
    audit = {r[0]: r[1] for r in wb["审计信息 Audit"].iter_rows(values_only=True)}
    assert audit["银行流水 SHA-256"] == "abc123"
    assert "银行流水文件名" not in audit          # dropped with no_names
    from excel_reconcile import __version__
    assert __version__ in str(audit["工具"])
    for sheet in ("汇总 Summary", "合并拆分匹配", "重复凭证发票", "余额检查"):
        assert sheet in wb.sheetnames


def test_report_unmasked_keeps_names(tmp_path):
    bank = [entry(2, D, "1", "货款", "甲公司")]
    out = write_report(reconcile(bank, bank), tmp_path / "r.xlsx")
    wb = load_workbook(out)
    flat = " ".join(str(c) for row in wb["已匹配 Matched"].iter_rows(values_only=True)
                    for c in row if c is not None)
    assert "甲公司" in flat
