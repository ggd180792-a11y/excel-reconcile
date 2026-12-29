"""Write the reconciliation report workbook and console summary.

Privacy: console output contains counts only, never row contents.
The workbook can mask names/numbers (--mask) and omit counterparty
names and input file names entirely (--no-report-names).
"""
from __future__ import annotations

from pathlib import Path

from . import __version__
from .core import Entry, Result
from .privacy import mask_name, mask_ref, mask_summary

_HEADERS = ["行号", "日期", "金额", "摘要", "对方", "凭证/流水号", "发票号", "余额"]


def _row(e: Entry, mask: bool = False, no_names: bool = False) -> list:
    summary, counterparty, ref, invoice = e.summary, e.counterparty, e.ref, e.invoice
    if no_names:
        counterparty = ""
    if mask:
        summary = mask_summary(summary)
        counterparty = mask_name(counterparty) if counterparty else ""
        ref, invoice = mask_ref(ref), mask_ref(invoice)
    return [e.row, e.date.isoformat() if e.date else "", float(e.amount),
            summary, counterparty, ref, invoice,
            float(e.balance) if e.balance is not None else ""]


def write_report(result: Result, out_path: str | Path, *,
                 mask: bool = False, no_names: bool = False,
                 audit: dict | None = None) -> Path:
    """audit: optional dict with input file names / SHA-256 / parameters.
    File names are dropped when no_names is set; hashes always kept."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    bold = Font(bold=True)

    def sheet(title: str, headers: list[str], rows: list[list], first=False):
        ws = wb.active if first else wb.create_sheet()
        ws.title = title
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = bold, header_fill
        for r in rows:
            ws.append(r)
        ws.freeze_panes = "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions
        for j, h in enumerate(headers, start=1):
            width = max(len(str(h)) * 2 + 4,
                        max((len(str(r[j - 1])) for r in rows), default=0) + 2)
            ws.column_dimensions[get_column_letter(j)].width = min(max(width, 10), 46)
        return ws

    def R(e: Entry) -> list:
        return _row(e, mask=mask, no_names=no_names)

    exact = sum(1 for m in result.matches if m.kind == "exact")
    window = sum(1 for m in result.matches if m.kind == "window")
    tolerance = sum(1 for m in result.matches if m.kind == "tolerance")
    sheet("汇总 Summary", ["项目", "数量"], [
        ["匹配成功（日期+金额一致）", exact],
        ["匹配成功（金额一致，日期在窗口内）", window],
        ["匹配成功（金额在容差内）", tolerance],
        ["合并/拆分匹配组数", len(result.group_matches)],
        ["银行流水未匹配", len(result.unmatched_bank)],
        ["账本未匹配", len(result.unmatched_ledger)],
        ["银行流水疑似重复", len(result.duplicates_bank)],
        ["账本疑似重复", len(result.duplicates_ledger)],
        ["重复凭证/发票号（银行）", len(result.duplicate_refs_bank)],
        ["重复凭证/发票号（账本）", len(result.duplicate_refs_ledger)],
        ["余额不连续处（银行）", len(result.balance_issues_bank)],
        ["余额不连续处（账本）", len(result.balance_issues_ledger)],
    ], first=True)

    kind_cn = {"exact": "精确", "window": "窗口", "tolerance": "容差"}
    sheet("已匹配 Matched",
          ["匹配方式", "日期差(天)", "金额差", "摘要相似度", "说明"]
          + [f"银行-{h}" for h in _HEADERS] + [f"账本-{h}" for h in _HEADERS],
          [[kind_cn.get(m.kind, m.kind), m.day_diff, float(m.amount_diff),
            round(m.similarity, 2), m.explanation] + R(m.bank) + R(m.ledger)
           for m in result.matches])

    group_rows = []
    for i, g in enumerate(result.group_matches, start=1):
        for e in g.bank:
            group_rows.append([i, "银行流水", g.explanation, float(g.amount_diff),
                               round(g.similarity, 2)] + R(e))
        for e in g.ledger:
            group_rows.append([i, "账本", g.explanation, float(g.amount_diff),
                               round(g.similarity, 2)] + R(e))
    sheet("合并拆分匹配", ["组号", "来源", "说明", "金额差", "摘要相似度"] + _HEADERS,
          group_rows)

    sheet("银行未匹配", _HEADERS, [R(e) for e in result.unmatched_bank])
    sheet("账本未匹配", _HEADERS, [R(e) for e in result.unmatched_ledger])
    sheet("疑似重复",
          ["来源"] + _HEADERS,
          [["银行流水"] + R(e) for e in result.duplicates_bank] +
          [["账本"] + R(e) for e in result.duplicates_ledger])
    sheet("重复凭证发票",
          ["来源"] + _HEADERS,
          [["银行流水"] + R(e) for e in result.duplicate_refs_bank] +
          [["账本"] + R(e) for e in result.duplicate_refs_ledger])
    sheet("余额检查",
          ["来源", "行号", "日期", "应有余额", "实际余额", "差额"],
          [["银行流水", i.row, i.date.isoformat() if i.date else "",
            float(i.expected), float(i.actual), float(i.diff)]
           for i in result.balance_issues_bank] +
          [["账本", i.row, i.date.isoformat() if i.date else "",
            float(i.expected), float(i.actual), float(i.diff)]
           for i in result.balance_issues_ledger])

    audit_rows = [["工具", f"excel-reconcile {__version__}"],
                  ["运行方式", "纯本地，无网络请求"],
                  ["脱敏", "是" if mask else "否"],
                  ["报告含对方名称", "否" if no_names else "是"]]
    if audit:
        for key, value in audit.items():
            if no_names and key.endswith("文件名"):
                continue
            audit_rows.append([key, value])
    sheet("审计信息 Audit", ["项目", "内容"], audit_rows)

    out_path = Path(out_path)
    wb.save(out_path)
    return out_path


def summary_text(result: Result, bank_total: int, ledger_total: int) -> str:
    """Counts only — never prints names, summaries or account numbers."""
    exact = sum(1 for m in result.matches if m.kind == "exact")
    window = sum(1 for m in result.matches if m.kind == "window")
    tolerance = sum(1 for m in result.matches if m.kind == "tolerance")
    return "\n".join([
        "对账完成 Reconciliation done（纯本地运行，数据未上传）",
        f"  银行流水 bank entries : {bank_total}",
        f"  账本记录 ledger entries: {ledger_total}",
        f"  精确匹配 exact matches : {exact}",
        f"  窗口匹配 window matches: {window}",
        f"  容差匹配 tolerance matches: {tolerance}",
        f"  合并/拆分匹配 group matches: {len(result.group_matches)}",
        f"  银行未匹配 unmatched bank  : {len(result.unmatched_bank)}",
        f"  账本未匹配 unmatched ledger: {len(result.unmatched_ledger)}",
        f"  疑似重复 duplicates: bank {len(result.duplicates_bank)} / ledger {len(result.duplicates_ledger)}",
        f"  重复凭证/发票 duplicate refs: bank {len(result.duplicate_refs_bank)} / ledger {len(result.duplicate_refs_ledger)}",
        f"  余额不连续 balance breaks: bank {len(result.balance_issues_bank)} / ledger {len(result.balance_issues_ledger)}",
    ])
