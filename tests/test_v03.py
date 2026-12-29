"""v0.3: --sheet / --header-row selection, committed synthetic samples."""
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_reconcile.cli import main, run
from excel_reconcile.core import read_entries

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"


def _multi_sheet(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "说明"
    ws.append(["这张表不是数据"])
    ws2 = wb.create_sheet("流水")
    ws2.append(["示例银行对账单"])
    ws2.append(["账号", "6222 **** **** 0000"])
    ws2.append(["交易日期", "交易金额", "摘要", "对方户名"])
    ws2.append(["2026-12-01", 100.00, "货款", "甲公司"])
    ws2.append(["2026-12-02", -50.00, "快递费", "顺丰"])
    wb.save(path)
    return path


def test_sheet_by_name_and_index(tmp_path):
    p = _multi_sheet(tmp_path / "bank.xlsx")
    for sheet in ("流水", "#2", 2):
        entries = read_entries(p, sheet=sheet)
        assert len(entries) == 2
        assert entries[0].amount == Decimal("100.00")


def test_sheet_missing_lists_available(tmp_path):
    p = _multi_sheet(tmp_path / "bank.xlsx")
    with pytest.raises(ValueError, match="流水"):
        read_entries(p, sheet="不存在")
    with pytest.raises(ValueError, match="does not exist"):
        read_entries(p, sheet="#9")


def test_header_row_override_beyond_autodetect(tmp_path):
    wb = Workbook()
    ws = wb.active
    for i in range(12):  # >10 title rows: auto-detect would give up
        ws.append([f"标题行{i}"])
    ws.append(["日期", "金额", "摘要"])
    ws.append(["2026-12-01", 88.00, "利息"])
    p = tmp_path / "deep.xlsx"
    wb.save(p)
    with pytest.raises(ValueError):
        read_entries(p)
    entries = read_entries(p, header_row=13)
    assert len(entries) == 1 and entries[0].amount == Decimal("88.00")
    with pytest.raises(ValueError, match="out of range"):
        read_entries(p, header_row=99)
    with pytest.raises(ValueError, match="no recognisable"):
        read_entries(p, header_row=1)


def test_cli_sheet_and_header_row(tmp_path, capsys):
    bank = _multi_sheet(tmp_path / "bank.xlsx")
    ledger = tmp_path / "ledger.csv"
    ledger.write_text("日期,金额,摘要,对方\n2026-12-01,100.00,货款,甲公司\n"
                      "2026-12-02,-50.00,快递费,顺丰\n", encoding="utf-8")
    rc = main([str(bank), str(ledger), "--bank-sheet", "流水",
               "--bank-header-row", "3", "-o", str(tmp_path / "r.xlsx")])
    assert rc == 0
    assert "精确匹配 exact matches : 2" in capsys.readouterr().out


def test_committed_samples_reconcile_as_documented(tmp_path):
    result, bank, ledger, _ = run(
        EXAMPLES / "bank_sample.xlsx", EXAMPLES / "ledger_sample.xlsx",
        output=tmp_path / "r.xlsx", tolerance=Decimal("0.05"), mask=True)
    kinds = [m.kind for m in result.matches]
    assert (len(bank), len(ledger)) == (15, 15)
    assert kinds.count("exact") == 8
    assert kinds.count("window") == 2
    assert kinds.count("tolerance") == 1
    assert len(result.group_matches) == 1
    assert len(result.unmatched_bank) == 3
    assert len(result.unmatched_ledger) == 2
