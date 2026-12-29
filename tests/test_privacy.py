"""Privacy guarantees, enforced automatically.

The headline promise of this tool is that financial data never leaves
the machine. These tests fail the build if that ever stops being true.
"""
import ast
import csv
import hashlib
from pathlib import Path

from excel_reconcile.cli import main
from excel_reconcile.privacy import (mask_digits, mask_name, mask_ref,
                                    mask_summary, sha256_file)

SRC = Path(__file__).resolve().parent.parent / "src" / "excel_reconcile"
BANNED = {"socket", "urllib", "requests", "http", "httplib", "ftplib",
          "smtplib", "telnetlib", "websocket", "websockets", "aiohttp",
          "httpx", "curl_cffi", "paramiko", "boto3"}


def test_no_network_imports_anywhere_in_source():
    offenders = []
    for py in SRC.rglob("*.py"):
        tree = ast.parse(py.read_text(encoding="utf-8"), filename=str(py))
        for node in ast.walk(tree):
            names = []
            if isinstance(node, ast.Import):
                names = [a.name for a in node.names]
            elif isinstance(node, ast.ImportFrom) and node.module:
                names = [node.module]
            for name in names:
                if name.split(".")[0] in BANNED:
                    offenders.append(f"{py.name}: {name}")
    assert offenders == [], f"network imports found: {offenders}"


def test_no_dynamic_import_or_eval_escape_hatches():
    banned_calls = {"eval", "exec", "__import__"}
    offenders = []
    for py in SRC.rglob("*.py"):
        tree = ast.parse(py.read_text(encoding="utf-8"), filename=str(py))
        for node in ast.walk(tree):
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
                if node.func.id in banned_calls:
                    offenders.append(f"{py.name}: {node.func.id}")
    assert offenders == []


def test_mask_name_and_digits_and_ref():
    assert mask_name("甲公司") == "甲**"
    assert mask_name("张三") == "张**"
    assert mask_name("") == ""
    assert mask_digits("账号6222021234567890") == "账号62************90"
    assert mask_digits("金额100元") == "金额100元"          # short runs untouched
    assert mask_summary("转账13812345678") == "转账13*******78"
    assert mask_ref("记-2026-009") == "***-009"
    assert mask_ref("") == ""


def test_sha256_file(tmp_path):
    p = tmp_path / "a.bin"
    p.write_bytes(b"hello")
    assert sha256_file(p) == hashlib.sha256(b"hello").hexdigest()


def _write_csv(path, rows):
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        csv.writer(fh).writerows(rows)


def test_cli_console_never_prints_row_contents(tmp_path, capsys):
    bank = tmp_path / "bank.csv"; ledger = tmp_path / "ledger.csv"
    _write_csv(bank, [["日期", "金额", "摘要", "对方"],
                      ["2026-12-01", "50000", "秘密货款", "绝密公司"],
                      ["2026-12-02", "-88", "未匹配摘要", "神秘对方"]])
    _write_csv(ledger, [["日期", "金额", "摘要", "对方"],
                        ["2026-12-01", "50000", "销售收入", "绝密公司"]])
    rc = main([str(bank), str(ledger), "-o", str(tmp_path / "r.xlsx"), "--mask"])
    out = capsys.readouterr().out
    assert rc == 0
    for secret in ("绝密公司", "秘密货款", "神秘对方", "未匹配摘要", "50000"):
        assert secret not in out


def test_error_message_does_not_echo_file_contents(tmp_path, capsys):
    bad = tmp_path / "bad.csv"
    bad.write_text("x,y\n绝密公司,6222021234567890\n", encoding="utf-8")
    good = tmp_path / "good.csv"
    _write_csv(good, [["日期", "金额"], ["2026-12-01", "1"]])
    rc = main([str(bad), str(good), "-o", str(tmp_path / "r.xlsx")])
    err = capsys.readouterr().err
    assert rc == 2
    assert "绝密公司" not in err and "6222021234567890" not in err
