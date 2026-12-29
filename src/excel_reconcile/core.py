"""Core reading, normalisation and matching logic.

Everything runs locally. No network access, no telemetry — enforced by
an automated source scan in tests/test_privacy.py.
"""
from __future__ import annotations

import csv
import json
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from difflib import SequenceMatcher
from itertools import combinations
from pathlib import Path

# Header aliases, Chinese first because the primary audience exports
# bank / accounting-software sheets with Chinese headers.
ALIASES: dict[str, tuple[str, ...]] = {
    "date": ("日期", "交易日期", "记账日期", "发生日期", "凭证日期", "date", "transaction date", "posting date"),
    "amount": ("金额", "交易金额", "发生额", "借贷金额", "amount", "value"),
    "debit": ("借方", "借方金额", "支出", "付出", "debit", "withdrawal"),
    "credit": ("贷方", "贷方金额", "收入", "存入", "credit", "deposit"),
    "summary": ("摘要", "用途", "备注", "说明", "description", "summary", "memo", "note"),
    "counterparty": ("对方", "对方户名", "对方账号", "户名", "counterparty", "payee", "payer"),
    "ref": ("凭证号", "流水号", "交易流水号", "单号", "reference", "ref", "id"),
    "invoice": ("发票号", "发票号码", "发票代码", "invoice", "invoice no", "invoice number"),
    "balance": ("余额", "账户余额", "当前余额", "balance", "running balance"),
}

FIELDS = tuple(ALIASES)


@dataclass
class Entry:
    row: int                      # 1-based source row (header is row 1)
    date: date | None
    amount: Decimal               # signed; income positive, expense negative
    summary: str = ""
    counterparty: str = ""
    ref: str = ""
    invoice: str = ""
    balance: Decimal | None = None
    raw: dict = field(default_factory=dict)

    def key_exact(self):
        return (self.date, self.amount)

    def key_dup(self):
        return (self.date, self.amount, self.summary.strip(), self.counterparty.strip())


@dataclass
class Match:
    bank: Entry
    ledger: Entry
    kind: str                     # "exact" | "window" | "tolerance"
    day_diff: int
    amount_diff: Decimal = Decimal("0")
    similarity: float = 0.0       # 0..1 summary/counterparty similarity
    explanation: str = ""


@dataclass
class GroupMatch:
    """One entry on one side matching several entries on the other
    (e.g. one bank payment split across several invoices)."""
    bank: list[Entry]
    ledger: list[Entry]
    amount_diff: Decimal = Decimal("0")
    similarity: float = 0.0
    explanation: str = ""


@dataclass
class BalanceIssue:
    row: int
    date: date | None
    expected: Decimal
    actual: Decimal
    diff: Decimal                 # actual - expected


@dataclass
class Result:
    matches: list[Match]
    unmatched_bank: list[Entry]
    unmatched_ledger: list[Entry]
    duplicates_bank: list[Entry]
    duplicates_ledger: list[Entry]
    group_matches: list[GroupMatch] = field(default_factory=list)
    duplicate_refs_bank: list[Entry] = field(default_factory=list)
    duplicate_refs_ledger: list[Entry] = field(default_factory=list)
    balance_issues_bank: list[BalanceIssue] = field(default_factory=list)
    balance_issues_ledger: list[BalanceIssue] = field(default_factory=list)


# ---------------------------------------------------------------- parsing

_DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d", "%d/%m/%Y", "%m/%d/%Y",
                 "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S")


def parse_date(value) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    # Excel serial numbers sometimes leak through CSV exports.
    if re.fullmatch(r"\d{5}(\.\d+)?", text):
        return date(1899, 12, 30) + timedelta(days=int(float(text)))
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    m = re.search(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", text)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return None


def parse_amount(value) -> Decimal | None:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value)).quantize(Decimal("0.01"))
    text = str(value).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("元", "").replace(" ", "")
    if text in ("", "-", "--"):
        return None
    negative = False
    if text.startswith("(") and text.endswith(")"):   # accounting (1,234.00)
        negative, text = True, text[1:-1]
    if text.endswith("-"):
        negative, text = True, text[:-1]
    try:
        amount = Decimal(text).quantize(Decimal("0.01"))
    except InvalidOperation:
        return None
    return -amount if negative else amount


def _detect_columns(headers: list[str],
                    column_map: dict[str, str | list[str]] | None = None) -> dict[str, int]:
    lowered = [str(h).strip().lower() for h in headers]
    found: dict[str, int] = {}
    # User-supplied mapping wins over built-in aliases.
    if column_map:
        for field_name, names in column_map.items():
            if field_name not in ALIASES:
                continue
            if isinstance(names, str):
                names = [names]
            for name in names:
                if str(name).strip().lower() in lowered:
                    found[field_name] = lowered.index(str(name).strip().lower())
                    break
    for field_name, aliases in ALIASES.items():
        if field_name in found:
            continue
        for alias in aliases:
            if alias.lower() in lowered:
                found[field_name] = lowered.index(alias.lower())
                break
    return found


def load_config(path: str | Path) -> dict:
    """Load a JSON config: custom column mapping + default options.

    Example:
        {
          "columns": {"date": "业务日期", "amount": "净额"},
          "bank_columns": {"counterparty": "收款人"},
          "ledger_columns": {"ref": "凭证字号"},
          "window": 5, "tolerance": "0.05", "mask": true
        }
    """
    with Path(path).open(encoding="utf-8") as fh:
        cfg = json.load(fh)
    if not isinstance(cfg, dict):
        raise ValueError("config must be a JSON object")
    return cfg


def _rows_from_xlsx(path: Path, sheet: str | int | None = None) -> list[list]:
    """Rows from one worksheet.

    `sheet` is a worksheet name, or "#2" / 2 for the 2nd sheet
    (1-based). None = the active sheet (previous behaviour).
    """
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet is None:
            ws = wb.active
        else:
            index = None
            if isinstance(sheet, int):
                index = sheet
            elif isinstance(sheet, str) and sheet.startswith("#") and sheet[1:].isdigit():
                index = int(sheet[1:])
            if index is not None:
                if not 1 <= index <= len(wb.sheetnames):
                    raise ValueError(
                        f"{path.name}: sheet #{index} does not exist "
                        f"(workbook has {len(wb.sheetnames)} sheet(s))")
                ws = wb.worksheets[index - 1]
            elif sheet in wb.sheetnames:
                ws = wb[sheet]
            else:
                raise ValueError(
                    f"{path.name}: no worksheet named {sheet!r}; "
                    f"available: {', '.join(wb.sheetnames)}")
        return [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _rows_from_csv(path: Path) -> list[list]:
    for encoding in ("utf-8-sig", "gb18030"):
        try:
            with path.open(newline="", encoding=encoding) as fh:
                sample = fh.read(4096)
                fh.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
                except csv.Error:
                    dialect = csv.excel
                return list(csv.reader(fh, dialect))
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Cannot decode {path.name} as utf-8 or gb18030")


def read_entries(path: str | Path,
                 column_map: dict[str, str | list[str]] | None = None,
                 sheet: str | int | None = None,
                 header_row: int | None = None) -> list[Entry]:
    """Read an .xlsx/.csv sheet into normalised entries.

    The header row is auto-detected: the first row (within 10) that
    contains a recognisable date column and an amount/debit/credit column.
    Bank exports often carry title/account rows above the real header.
    `column_map` (field -> header name(s)) overrides auto-detection,
    for exports whose headers we do not know yet.
    `sheet` picks a worksheet by name or "#2" (xlsx only; ignored for
    CSV). `header_row` (1-based) forces that row as the header instead
    of auto-detection, for exports with >10 title rows or look-alike
    rows above the real header.
    """
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        rows = _rows_from_xlsx(path, sheet=sheet)
    elif suffix in (".csv", ".tsv", ".txt"):
        rows = _rows_from_csv(path)
    else:
        raise ValueError(f"Unsupported file type: {suffix} (use .xlsx or .csv)")

    header_idx = None
    columns: dict[str, int] = {}
    if header_row is not None:
        if header_row < 1 or header_row > len(rows):
            raise ValueError(
                f"{path.name}: --header-row {header_row} is out of range "
                f"(file has {len(rows)} rows)")
        i = header_row - 1
        cols = _detect_columns(
            [c if c is not None else "" for c in rows[i]], column_map)
        if "date" in cols and ("amount" in cols or "debit" in cols or "credit" in cols):
            header_idx, columns = i, cols
        else:
            raise ValueError(
                f"{path.name}: row {header_row} has no recognisable date + "
                "amount columns. Check the row number, or use --config to "
                "map your column names.")
    for i, row in enumerate(rows[:10]) if header_idx is None else []:
        cols = _detect_columns([c if c is not None else "" for c in row], column_map)
        if "date" in cols and ("amount" in cols or "debit" in cols or "credit" in cols):
            header_idx, columns = i, cols
            break
    if header_idx is None:
        # Deliberately do NOT echo file contents in the error: rows may
        # contain account numbers and names (privacy).
        raise ValueError(
            f"{path.name}: could not find a header row with a date column "
            "(日期/date) and an amount column (金额/借方/贷方/amount). "
            "Use --config to map your column names."
        )
    headers = [str(c).strip() if c is not None else f"col{j}" for j, c in enumerate(rows[header_idx])]

    entries: list[Entry] = []
    for i, row in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        if row is None or all(c is None or str(c).strip() == "" for c in row):
            continue

        def cell(name: str):
            idx = columns.get(name)
            return row[idx] if idx is not None and idx < len(row) else None

        if "amount" in columns:
            amount = parse_amount(cell("amount"))
        else:
            debit = parse_amount(cell("debit")) or Decimal("0")
            credit = parse_amount(cell("credit")) or Decimal("0")
            amount = credit - debit if (debit or credit) else None
        if amount is None:
            continue  # subtotal / blank lines
        entries.append(Entry(
            row=i,
            date=parse_date(cell("date")),
            amount=amount,
            summary=str(cell("summary") or "").strip(),
            counterparty=str(cell("counterparty") or "").strip(),
            ref=str(cell("ref") or "").strip(),
            invoice=str(cell("invoice") or "").strip(),
            balance=parse_amount(cell("balance")),
            raw={headers[j]: row[j] for j in range(min(len(headers), len(row)))},
        ))
    return entries


# ---------------------------------------------------------------- similarity

def _norm_text(text: str) -> str:
    return re.sub(r"[\s\-_·,，。:：;；()（）\[\]/\\]+", "", (text or "").lower())


def text_similarity(a: str, b: str) -> float:
    """0..1 similarity that works for Chinese summaries (char bigrams)
    as well as latin text (sequence ratio)."""
    a, b = _norm_text(a), _norm_text(b)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if a in b or b in a:
        return 0.9
    seq = SequenceMatcher(None, a, b).ratio()
    def bigrams(s: str) -> set[str]:
        return {s[i:i + 2] for i in range(len(s) - 1)} or {s}
    ba, bb = bigrams(a), bigrams(b)
    jac = len(ba & bb) / len(ba | bb) if ba | bb else 0.0
    return round(max(seq, jac), 4)


def entry_similarity(bank: Entry, ledger: Entry) -> float:
    """Combined summary + counterparty similarity, 0..1."""
    parts = []
    if bank.summary and ledger.summary:
        parts.append(text_similarity(bank.summary, ledger.summary))
    if bank.counterparty and ledger.counterparty:
        parts.append(text_similarity(bank.counterparty, ledger.counterparty))
    if bank.ref and ledger.ref and bank.ref == ledger.ref:
        return 1.0
    if bank.invoice and ledger.invoice and bank.invoice == ledger.invoice:
        return 1.0
    return round(sum(parts) / len(parts), 4) if parts else 0.0


# ---------------------------------------------------------------- checks

def find_duplicates(entries: list[Entry]) -> list[Entry]:
    counts = Counter(e.key_dup() for e in entries)
    return [e for e in entries if counts[e.key_dup()] > 1]


def find_duplicate_refs(entries: list[Entry]) -> list[Entry]:
    """Same voucher/reference or invoice number appearing more than once."""
    seen: Counter = Counter()
    for e in entries:
        if e.ref:
            seen[("ref", e.ref.strip())] += 1
        if e.invoice:
            seen[("invoice", e.invoice.strip())] += 1
    out = []
    for e in entries:
        if (e.ref and seen[("ref", e.ref.strip())] > 1) or \
           (e.invoice and seen[("invoice", e.invoice.strip())] > 1):
            out.append(e)
    return out


def check_balance(entries: list[Entry]) -> list[BalanceIssue]:
    """Verify running-balance continuity where a balance column exists.

    Handles both chronological and reverse-chronological exports.
    A break usually means a missing/duplicated row in the export.
    """
    dated = [e for e in entries if e.balance is not None]
    if len(dated) < 2:
        return []
    ordered = list(entries)
    dates = [e.date for e in entries if e.date is not None]
    if len(dates) >= 2 and dates[0] > dates[-1]:
        ordered = list(reversed(entries))
    issues: list[BalanceIssue] = []
    prev: Entry | None = None
    for e in ordered:
        if e.balance is None:
            continue
        if prev is not None and prev.balance is not None:
            expected = prev.balance + e.amount
            if abs(e.balance - expected) > Decimal("0.005"):
                issues.append(BalanceIssue(
                    row=e.row, date=e.date, expected=expected,
                    actual=e.balance, diff=e.balance - expected))
        prev = e
    return issues


# ---------------------------------------------------------------- matching

def _explain(kind: str, day_diff: int, amount_diff: Decimal, sim: float) -> str:
    bits = {"exact": "日期金额一致", "window": f"金额一致，日期差{day_diff}天",
            "tolerance": f"金额差{amount_diff}在容差内"}.get(kind, kind)
    if sim >= 0.99:
        bits += "；摘要/对方/凭证号一致"
    elif sim >= 0.5:
        bits += f"；摘要相似度{sim:.0%}"
    return bits


def _group_candidates(target: Entry, pool: list[Entry], window_days: int,
                      tolerance: Decimal, max_group: int) -> list[Entry] | None:
    """Find 2..max_group entries in pool summing to target.amount.

    Bounded search: same sign, each no larger than the target, dates
    within the window, pool capped at 15 closest/most-similar entries.
    """
    if target.date is None or target.amount == 0:
        return None
    cands = []
    for e in pool:
        if e.date is None or e.amount == 0:
            continue
        if (e.amount > 0) != (target.amount > 0):
            continue
        if abs(e.amount) > abs(target.amount) + tolerance:
            continue
        if abs((e.date - target.date).days) > window_days:
            continue
        cands.append(e)
    cands.sort(key=lambda e: (abs((e.date - target.date).days),
                              -entry_similarity(target, e), e.row))
    cands = cands[:15]
    best: tuple | None = None
    for size in range(2, max_group + 1):
        for combo in combinations(cands, size):
            total = sum((e.amount for e in combo), Decimal("0"))
            diff = abs(total - target.amount)
            if diff <= tolerance:
                sim = sum(entry_similarity(target, e) for e in combo) / size
                score = (diff, size, -sim)
                if best is None or score < best[0]:
                    best = (score, list(combo))
        if best is not None:
            break  # prefer smallest group
    return best[1] if best else None


def reconcile(bank: list[Entry], ledger: list[Entry], window_days: int = 3,
              tolerance: Decimal | str | float = Decimal("0"),
              group_matching: bool = True, max_group: int = 4) -> Result:
    """Match bank entries against ledger entries.

    Pass 1: same date, amount within tolerance.
    Pass 2: amount within tolerance, date within ±window_days.
    Pass 3 (optional): one-to-many split/combined groups (bounded).
    Within a pass, candidates are taken greedily by smallest day gap,
    then smallest amount difference, then highest summary similarity —
    so identical amounts go to the entry whose text matches best.
    """
    tolerance = Decimal(str(tolerance))
    remaining_bank = list(bank)
    remaining_ledger = list(ledger)
    matches: list[Match] = []

    for max_day_diff in (0, window_days):
        candidates = []
        for b in remaining_bank:
            if b.date is None:
                continue
            for l in remaining_ledger:
                if l.date is None:
                    continue
                amount_diff = abs(b.amount - l.amount)
                if amount_diff > tolerance:
                    continue
                day_diff = abs((b.date - l.date).days)
                if max_day_diff == 0 and day_diff != 0:
                    continue
                if max_day_diff > 0 and not (0 < day_diff <= max_day_diff):
                    continue
                sim = entry_similarity(b, l)
                candidates.append((day_diff, amount_diff, -sim, b.row, l.row, b, l, sim))
        candidates.sort(key=lambda c: c[:5])
        used_b, used_l = set(), set()
        for day_diff, amount_diff, _ns, _br, _lr, b, l, sim in candidates:
            if id(b) in used_b or id(l) in used_l:
                continue
            used_b.add(id(b)); used_l.add(id(l))
            kind = "tolerance" if amount_diff > 0 else ("exact" if day_diff == 0 else "window")
            matches.append(Match(b, l, kind, day_diff, amount_diff, sim,
                                 _explain(kind, day_diff, amount_diff, sim)))
        remaining_bank = [b for b in remaining_bank if id(b) not in used_b]
        remaining_ledger = [l for l in remaining_ledger if id(l) not in used_l]
        if window_days == 0:
            break

    group_matches: list[GroupMatch] = []
    if group_matching and max_group >= 2:
        # one bank entry = several ledger entries, then the reverse
        for _ in range(2):
            progressed = True
            while progressed:
                progressed = False
                for b in list(remaining_bank):
                    combo = _group_candidates(b, remaining_ledger, window_days,
                                              tolerance, max_group)
                    if combo:
                        total = sum((e.amount for e in combo), Decimal("0"))
                        sim = sum(entry_similarity(b, e) for e in combo) / len(combo)
                        group_matches.append(GroupMatch(
                            bank=[b], ledger=combo,
                            amount_diff=abs(total - b.amount), similarity=round(sim, 4),
                            explanation=f"一笔流水拆{len(combo)}笔账本，合计相符"))
                        remaining_bank.remove(b)
                        for e in combo:
                            remaining_ledger.remove(e)
                        progressed = True
                        break
                if progressed:
                    continue
                for l in list(remaining_ledger):
                    combo = _group_candidates(l, remaining_bank, window_days,
                                              tolerance, max_group)
                    if combo:
                        total = sum((e.amount for e in combo), Decimal("0"))
                        sim = sum(entry_similarity(l, e) for e in combo) / len(combo)
                        group_matches.append(GroupMatch(
                            bank=combo, ledger=[l],
                            amount_diff=abs(total - l.amount), similarity=round(sim, 4),
                            explanation=f"{len(combo)}笔流水合并对一笔账本，合计相符"))
                        remaining_ledger.remove(l)
                        for e in combo:
                            remaining_bank.remove(e)
                        progressed = True
                        break

    matches.sort(key=lambda m: (m.bank.date or date.min, m.bank.row))
    return Result(
        matches=matches,
        unmatched_bank=remaining_bank,
        unmatched_ledger=remaining_ledger,
        duplicates_bank=find_duplicates(bank),
        duplicates_ledger=find_duplicates(ledger),
        group_matches=group_matches,
        duplicate_refs_bank=find_duplicate_refs(bank),
        duplicate_refs_ledger=find_duplicate_refs(ledger),
        balance_issues_bank=check_balance(bank),
        balance_issues_ledger=check_balance(ledger),
    )
