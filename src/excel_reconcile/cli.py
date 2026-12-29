"""Command line interface.

  excel-reconcile 银行流水.xlsx 账本.csv [--mask] [--tolerance 0.05]
  excel-reconcile            (no arguments -> graphical window)
  Dragging two files onto the Windows .exe also works: Windows passes
  the file paths as arguments.

Privacy: console prints counts only, never row contents.
"""
from __future__ import annotations

import argparse
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

from . import __version__
from .core import load_config, read_entries, reconcile
from .privacy import sha256_file
from .report import summary_text, write_report


def _parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="excel-reconcile",
        description="本地对账：银行流水 vs 账本（xlsx/csv），纯本地运行、不联网、数据不出本机。"
                    " Local-only bank-statement vs ledger reconciliation.",
    )
    p.add_argument("bank", nargs="?", help="银行流水文件 .xlsx/.csv")
    p.add_argument("ledger", nargs="?", help="账本文件 .xlsx/.csv")
    p.add_argument("-o", "--output", default="对账报告.xlsx",
                   help="报告输出路径 (default: 对账报告.xlsx)")
    p.add_argument("--window", type=int, default=None,
                   help="金额相同、日期允许相差天数 (default: 3)")
    p.add_argument("--tolerance", default=None,
                   help="金额容差，如 0.05 表示差5分内也算匹配 (default: 0)")
    p.add_argument("--mask", action="store_true",
                   help="报告脱敏：对方名称、账号类数字、凭证/发票号打码")
    p.add_argument("--no-report-names", action="store_true",
                   help="报告不含对方名称和输入文件名（只留 SHA-256 指纹）")
    p.add_argument("--no-groups", action="store_true",
                   help="关闭一对多合并/拆分匹配")
    p.add_argument("--max-group", type=int, default=4,
                   help="合并/拆分一组最多几笔 (default: 4)")
    p.add_argument("--config", help="JSON 配置文件：自定义列名映射与默认参数")
    p.add_argument("--sheet", help="xlsx 工作表名，或 #2 表示第2个表（两个文件都用）")
    p.add_argument("--bank-sheet", help="只给银行流水选工作表（覆盖 --sheet）")
    p.add_argument("--ledger-sheet", help="只给账本选工作表（覆盖 --sheet）")
    p.add_argument("--header-row", type=int, help="表头在第几行（1起，两个文件都用，跳过自动识别）")
    p.add_argument("--bank-header-row", type=int, help="银行流水表头行（覆盖 --header-row）")
    p.add_argument("--ledger-header-row", type=int, help="账本表头行（覆盖 --header-row）")
    p.add_argument("--gui", action="store_true", help="打开图形界面")
    p.add_argument("--version", action="version", version=f"excel-reconcile {__version__}")
    return p


def run(bank_path, ledger_path, output="对账报告.xlsx", window=3,
        tolerance=Decimal("0"), mask=False, no_names=False,
        group_matching=True, max_group=4, config: dict | None = None,
        bank_sheet=None, ledger_sheet=None,
        bank_header_row=None, ledger_header_row=None):
    """Shared by CLI and GUI. Returns (result, bank, ledger, out_path)."""
    cfg = config or {}
    bank_map = {**cfg.get("columns", {}), **cfg.get("bank_columns", {})} or None
    ledger_map = {**cfg.get("columns", {}), **cfg.get("ledger_columns", {})} or None
    bank = read_entries(bank_path, column_map=bank_map, sheet=bank_sheet,
                        header_row=bank_header_row)
    ledger = read_entries(ledger_path, column_map=ledger_map, sheet=ledger_sheet,
                          header_row=ledger_header_row)
    result = reconcile(bank, ledger, window_days=window, tolerance=tolerance,
                       group_matching=group_matching, max_group=max_group)
    audit = {
        "银行流水文件名": Path(bank_path).name,
        "银行流水 SHA-256": sha256_file(bank_path),
        "账本文件名": Path(ledger_path).name,
        "账本 SHA-256": sha256_file(ledger_path),
        "参数": f"window={window} tolerance={tolerance} "
                f"groups={'on' if group_matching else 'off'} max_group={max_group} "
                f"bank_sheet={bank_sheet or 'active'} ledger_sheet={ledger_sheet or 'active'} "
                f"bank_header_row={bank_header_row or 'auto'} "
                f"ledger_header_row={ledger_header_row or 'auto'}",
    }
    out = write_report(result, output, mask=mask, no_names=no_names, audit=audit)
    return result, bank, ledger, out


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv:
        from .gui import launch
        return launch()
    args = _parser().parse_args(argv)
    if args.gui:
        from .gui import launch
        return launch()
    if not args.bank or not args.ledger:
        _parser().print_usage(sys.stderr)
        print("错误: 需要两个文件（银行流水和账本），或不带参数打开图形界面。", file=sys.stderr)
        return 2

    config: dict = {}
    if args.config:
        try:
            config = load_config(args.config)
        except (ValueError, FileNotFoundError) as exc:
            print(f"错误: 配置文件读不了 ({exc})", file=sys.stderr)
            return 2
    window = args.window if args.window is not None else int(config.get("window", 3))
    tol_raw = args.tolerance if args.tolerance is not None else config.get("tolerance", "0")
    try:
        tolerance = Decimal(str(tol_raw))
    except InvalidOperation:
        print(f"错误: --tolerance 不是有效金额: {tol_raw}", file=sys.stderr)
        return 2
    mask = args.mask or bool(config.get("mask", False))
    no_names = args.no_report_names or bool(config.get("no_report_names", False))

    try:
        result, bank, ledger, out = run(
            args.bank, args.ledger, output=args.output, window=window,
            tolerance=tolerance, mask=mask, no_names=no_names,
            group_matching=not args.no_groups, max_group=args.max_group,
            config=config,
            bank_sheet=args.bank_sheet or args.sheet or config.get("bank_sheet") or config.get("sheet"),
            ledger_sheet=args.ledger_sheet or args.sheet or config.get("ledger_sheet") or config.get("sheet"),
            bank_header_row=args.bank_header_row or args.header_row or config.get("bank_header_row") or config.get("header_row"),
            ledger_header_row=args.ledger_header_row or args.header_row or config.get("ledger_header_row") or config.get("header_row"))
    except (ValueError, FileNotFoundError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 2

    print(summary_text(result, len(bank), len(ledger)))
    print(f"  报告 report: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
