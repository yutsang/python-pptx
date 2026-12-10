"""The other tables on an account's own tab: the ones beside or below the main schedule.

An account tab carries more than the schedule the pipeline parses. Beside it or under it the preparer lays out what the
report's tables are built from: the balance grouped by nature, an ageing split, the phases of a building, the terms of a
capital agreement, the adjusted view of an expense. The 2026-11-09 evidence locator found the team's report quoting 22 of 95
figures the writer never saw, and six of them sat in such a block on the same tab (none were on a hidden sheet).

This reads them, deterministically and without a model: every rectangle of filled cells on the tab outside the main
schedules, with a label column, a header row and at least three numbers. Hidden sheets are never read (the caller checks).
"""

from __future__ import annotations

import re
from collections import deque
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

import pandas as pd

from ..financial_common import cell_text, coerce_numeric

Region = Tuple[int, int, int, int]          # first row, last row, first column, last column (0-based, inclusive)

_WORKING = ("check", "差异", "差額", "差额", "对账", "核对", "diff", "variance to", "tie-out", "勾稽")
_TOTAL = ("total", "合计", "总计", "小计", "合計", "總計", "小計")
_RATE_HEADER = ("%", "率", "rate", "比例", "占比")
# columns that count or size something other than money: a fixed-asset table's 折旧月数 (hundreds of months) was read as an
# amount and scaled with the table's 千元 into hundreds of thousands of yuan (client file, 2026-11-09)
_COUNT_HEADER = ("月数", "年限", "期限", "天数", "面积", "数量", "单价", "平方米", "㎡", "months", "useful life", "years of", "area",
                 "quantity", "unit price")
_ROW_MEASURE = re.compile("|".join([re.escape(w) for w in ("%", "率", "占比", "比例", "单价", "面积", "数量", "平方米", "㎡", "月数", "年限", "天数")]
                                   + [r"\b" + w + r"\b" for w in ("rate", "ratio", "unit price", "area", "quantity")]), re.I)
#: a unit written at the end of the label that is no money: （元/平方米/日）, （%）
_ROW_UNIT = re.compile(r"[（(][^）)]*(?:/|%|％|㎡|平方米)[^）)]*[）)]\s*$")


def _names_a_measure(label: str, figures: Sequence[float] = ()) -> bool:
    """A ROW that is a rate, a price or a count, not money: the column test above (`_COUNT_HEADER`, `_RATE_HEADER`) never saw it, so a table of
    revenue by kind with 出租率 (92.4%) and a unit price (0.68 元/平方米/日) under it had both scaled by its 千元 and shown as 0.09 and 0.07万元
    (a review of 2026-12-09, A.5). English words are whole words: "Corporate" is not a rate. A unit written at the end of the label that is no money
    says it. A word alone does not: a first version dropped 2.5%质保尾款, 汇率变动影响额, 防空地下室易地建设费-补面积 and 净营业收入（NOI）*X%, which are
    amounts (2026-12-10, on the real file); such a word makes a measure only when every figure of the row is a fraction (at most 1)."""
    label = str(label or "")
    if _ROW_UNIT.search(label):
        return True
    return bool(_ROW_MEASURE.search(label)) and all(abs(v) <= 1.0 for v in figures)


_THOUSAND = ("千元", "'000", "’000", "k cny")
# columns that number or date an entry rather than measure it (a voucher listing has them all)
_CODE_HEADER = ("凭证", "编码", "编号", "代码", "序号", "期间", "日期", "code", "no.", "voucher", "date", "account no")
_TEN_THOUSAND = ("万元", "萬元")
_YUAN = ("单位：元", "单位:元", "(元)", "（元）", "人民币元", "rmb", "cny")


def column_letter(index: int) -> str:
    out = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        out = chr(65 + rem) + out
    return out


def where(region: Region) -> str:
    r0, r1, c0, c1 = region
    return f"{column_letter(c0)}{r0 + 1}:{column_letter(c1)}{r1 + 1}"


def _is_working(text: str) -> bool:
    low = str(text or "").strip().lower()
    return bool(low) and any(w in low for w in _WORKING)


def _filled(raw: pd.DataFrame, col_gap: int = 2) -> List[List[bool]]:
    """Which cells hold something. A tie-out row ('Check' and its differences, up to the next gap wider than `col_gap`) is
    left out: it sits right under a schedule or a table, and counted as filled it joins the table below to the row above
    and gives the table a check figure for a title."""
    grid = [[bool(cell_text(v)) for v in raw.iloc[r].tolist()] for r in range(len(raw))]
    for r in range(len(raw)):
        row = raw.iloc[r].tolist()
        c = 0
        while c < len(row):
            if grid[r][c] and coerce_numeric(row[c]) is None and _is_working(cell_text(row[c])):
                blank = 0
                while c < len(row) and blank <= col_gap:
                    blank = 0 if grid[r][c] else blank + 1
                    grid[r][c] = False
                    c += 1
                continue
            c += 1
    return grid


def _inside(r: int, c: int, regions: Iterable[Region]) -> bool:
    return any(r0 <= r <= r1 and c0 <= c <= c1 for r0, r1, c0, c1 in regions)


def _components(grid: List[List[bool]], exclude: Sequence[Region], row_gap: int = 1, col_gap: int = 2) -> List[Region]:
    """Bounding boxes of the filled cells outside `exclude`, two cells joined when they share a row with at most two blank
    columns between them, or a column with at most one blank row between them (a table has blank cells inside it). Never
    diagonally: two tables that only touch at a corner stay two tables."""
    rows = len(grid)
    seen = set()
    boxes: List[Region] = []
    for r in range(rows):
        for c in range(len(grid[r])):
            if not grid[r][c] or (r, c) in seen or _inside(r, c, exclude):
                continue
            queue = deque([(r, c)])
            seen.add((r, c))
            r0 = r1 = r
            c0 = c1 = c
            while queue:
                y, x = queue.popleft()
                r0, r1, c0, c1 = min(r0, y), max(r1, y), min(c0, x), max(c1, x)
                steps = [(0, dx) for dx in range(-col_gap - 1, col_gap + 2) if dx] + \
                        [(dy, 0) for dy in range(-row_gap - 1, row_gap + 2) if dy]
                for dy, dx in steps:
                    ny, nx = y + dy, x + dx
                    if (ny, nx) in seen or not (0 <= ny < rows) or not (0 <= nx < len(grid[ny])):
                        continue
                    if grid[ny][nx] and not _inside(ny, nx, exclude):
                        seen.add((ny, nx))
                        queue.append((ny, nx))
            boxes.append((r0, r1, c0, c1))
    return boxes


def _split_at_gaps(grid: List[List[bool]], region: Region, exclude: Sequence[Region], raw: Optional[pd.DataFrame] = None, gap: int = 2) -> List[Region]:
    """A region cut where `gap` or more columns are blank in every row of it, when what is on each side is a table of its own. `_components` joins two
    cells that share a row with up to two blank columns between them (a table has blank cells inside it), which also joins two tables laid side by side
    with two blank columns between: the left table's labels then carried the right table's figures (a review of 2026-12-09, A.5: a pivot of deposits by
    kind beside a list of customers, each customer given the figure of a kind). A single blank column stays inside its table: a spacer between the label
    and its amounts is common.

    What stands on the right of a gap is not always a table. The same review, on the real file (2026-12-10), found an 应收账款 tab whose adjustments sit
    two columns to the right of the receivables, one figure a customer of the left: cut there, its rows were labelled '2024' and '870.6'. A side is a table
    of its own when the first column it fills holds labels (words, not figures) and it fills other rows than the side before it (a pivot is shorter than a
    list); otherwise the region is not cut. Each part is cut to the rows it fills."""
    r0, r1, c0, c1 = region
    rows = [r for r in range(r0, min(r1, len(grid) - 1) + 1)]
    used = [any(c < len(grid[r]) and grid[r][c] and not _inside(r, c, exclude) for r in rows) for c in range(c0, c1 + 1)]
    cuts: List[Tuple[int, int]] = []
    start, blank = c0, 0
    for i, has in enumerate(used):
        c = c0 + i
        if has:
            if blank >= gap and c - blank > start:
                cuts.append((start, c - blank - 1))
                start = c
            blank = 0
        else:
            blank += 1
    cuts.append((start, c1))
    if len(cuts) == 1:
        return [region]

    def filled_rows(a: int, b: int) -> List[int]:
        return [r for r in rows if any(c < len(grid[r]) and grid[r][c] and not _inside(r, c, exclude) for c in range(a, b + 1))]

    def labelled(a: int, b: int) -> bool:
        if raw is None:
            return True
        col = next((c for c in range(a, b + 1) if any(c < len(grid[r]) and grid[r][c] and not _inside(r, c, exclude) for r in rows)), a)
        cells = [cell_text(raw.iat[r, col]) for r in rows if col < raw.shape[1] and r < len(raw) and cell_text(raw.iat[r, col])]
        return bool(cells) and sum(1 for t in cells if coerce_numeric(t) is None) >= 0.6 * len(cells)

    for (a1, b1), (a2, b2) in zip(cuts, cuts[1:]):
        left, right = set(filled_rows(a1, b1)), set(filled_rows(a2, b2))
        if not labelled(a2, b2) or len(left ^ right) < max(2, 0.2 * max(len(left), len(right))):
            return [region]                              # an extension of the table on its left, not a table beside it
    out: List[Region] = []
    for a, b in cuts:
        seen = filled_rows(a, b)
        out.append((min(seen), max(seen), a, b) if seen else (r0, r1, a, b))
    return out


def _unit(texts: Iterable[str], default: float) -> float:
    blob = " ".join(texts).lower()
    if any(m in blob for m in _TEN_THOUSAND):
        return 10000.0
    if any(m.lower() in blob for m in _THOUSAND):
        return 1000.0
    if any(m.lower() in blob for m in _YUAN):
        return 1.0
    return default


def _period(text: str, periods: Sequence[str]) -> Optional[str]:
    """The account period a header names, or None. Only headers with date punctuation or a year-month shape count: a bare
    number in a header row is an amount far more often than a date."""
    from .statements import parse_date
    t = str(text or "").strip()
    if not t or not re.search(r"\d{4}\s*[-/.年]|\d{1,2}M\d{2}|FY\s*\d{2,4}", t, re.I):
        return _year_period(t, periods)
    parsed = parse_date(t, allow_bare_number=False)
    if parsed is None or not hasattr(parsed, "strftime"):
        return _year_period(t, periods)
    iso = parsed.strftime("%Y-%m-%d")
    return iso if iso in periods else ""


def _year_period(text: str, periods: Sequence[str]) -> Optional[str]:
    """A header or title that names only a year ('2020 Total', '2022'): that year's period, '' when the account reports no
    such year, None when no year is named. Read as the latest period instead, a pivot of 2020 by tenant was filed as the
    2022 figures on a local databook."""
    years = set(re.findall(r"(?<!\d)(20\d{2})(?!\d)", str(text or "")))
    if len(years) != 1:
        return None
    year = years.pop()
    matches = [p for p in periods if p.startswith(year)]
    return matches[-1] if matches else ""


def _title_period(texts: Sequence[str], periods: Sequence[str]) -> Optional[str]:
    """The period a table's title gives ('固定资产 - 截至2026年3月31日', '2022'), '' when it names one the account does not
    report, None when it names none."""
    for t in texts:
        m = re.search(r"\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", str(t or ""))
        if m:
            q = _period(m.group(0), periods)
            if q is not None:
                return q
    for t in texts:
        q = _year_period(t, periods)
        if q is not None:
            return q
    return None


def read_block(raw: pd.DataFrame, region: Region, *, periods: Sequence[str], multiplier: float, max_rows: Optional[int] = 25,
               max_columns: Optional[int] = 6) -> Optional[Dict[str, Any]]:
    """One rectangle as a table: {title, where, unit, columns: [{header, period, assumed}], rows: [{label, values}]}.
    None when it is not a table of amounts (no label column, fewer than three numbers, a rate grid, a tie-out).
    Pass None for either limit to retain every qualifying row/column for source inspection."""
    r0, r1, c0, c1 = region
    cells = {(r, c): raw.iat[r, c] for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)}
    text = {k: cell_text(v) for k, v in cells.items()}
    num = {k: coerce_numeric(v) for k, v in cells.items()}
    is_num = {k for k, v in num.items() if v is not None and text[k] and not re.fullmatch(r"\d{4}", text[k].strip())}
    # label column: the column with the most text cells that are not numbers
    label_col, best = None, 0
    for c in range(c0, c1 + 1):
        n = sum(1 for r in range(r0, r1 + 1) if text[(r, c)] and (r, c) not in is_num)
        if n > best:
            label_col, best = c, n
    if label_col is None or best < 2:
        return None
    # header row: the first row with at least two filled cells right of the label column and no more numbers than text
    def unit_only(t: str) -> bool:
        low = t.lower().replace(" ", "")
        return bool(low) and len(low) <= 12 and _unit([low], 0.0) != 0.0 and not re.search(r"\d{4}", low)
    header = None
    for r in range(r0, r1 + 1):
        right = [c for c in range(label_col + 1, c1 + 1) if text[(r, c)] and not unit_only(text[(r, c)])]
        if len(right) >= 1 and sum(1 for c in right if (r, c) in is_num) < len(right) and \
                any(any(cc > label_col and (rr, cc) in is_num for cc in range(label_col + 1, c1 + 1)) for rr in range(r + 1, r1 + 1)):
            header = r
            break
    if header is None:
        return None
    title_bits = [text[(r, c)] for r in range(r0, header) for c in range(c0, c1 + 1)
                  if text[(r, c)] and (r, c) not in is_num and not unit_only(text[(r, c)]) and not _is_working(text[(r, c)])]
    unit_bits = [text[(r, c)] for r in range(r0, header + 1) for c in range(c0, c1 + 1) if unit_only(text[(r, c)])]
    above = [t for t in (cell_text(raw.iat[r, c]) for r in range(max(0, r0 - 2), r0) for c in range(c0, min(c1 + 1, raw.shape[1])))
             if t and coerce_numeric(t) is None and not _is_working(t)]       # a check row's difference is not a title
    title = " ".join(above[-1:] + title_bits)[:80].strip() or text[(header, label_col)]
    unit_texts = above + title_bits + unit_bits + [text[(header, c)] for c in range(c0, c1 + 1)]
    unit = _unit(unit_texts, multiplier)
    unit_marked = _unit(unit_texts, 0.0) != 0.0
    from .inspector import canonical_stage_label
    # A second header row (the dates under a stage row) when the row under the header carries no number to the right.
    head_rows = [header]
    if header + 1 <= r1 and not any((header + 1, c) in is_num for c in range(label_col + 1, c1 + 1)) and \
            any(text[(header + 1, c)] for c in range(label_col + 1, c1 + 1)):
        head_rows.append(header + 1)
    first_data = head_rows[-1] + 1
    carried: Dict[int, str] = {}
    for h in head_rows[:-1] if len(head_rows) > 1 else []:
        last = ""
        for c in range(label_col + 1, c1 + 1):             # a merged stage cell names every column under it
            last = text[(h, c)] or last
            carried[c] = last
    columns: List[Dict[str, Any]] = []
    titled = _title_period(above[-1:] + title_bits + [text[(header, label_col)]], periods)   # a column naming no period takes the title's, else the latest
    for c in range(label_col + 1, c1 + 1):
        parts = [carried.get(c, "")] if len(head_rows) > 1 else []
        parts += [text[(head_rows[-1], c)] or (text[(header - 1, c)] if len(head_rows) == 1 and header - 1 >= r0 else "")]
        head = " ".join(t for t in parts if t).strip()
        if not text[(head_rows[-1], c)] and not (len(head_rows) == 1 and head):
            continue                                   # a column nobody named is a working calculation, not a measure
        if not head or any(h in head.lower() for h in _RATE_HEADER + _CODE_HEADER + _WORKING + _COUNT_HEADER):
            continue
        if coerce_numeric(text[(head_rows[-1], c)]) is not None and not re.search(r"[A-Za-z一-鿿]", text[(head_rows[-1], c)]):
            continue                                   # a figure in the header row (a check's difference) names nothing
        values = [num[(r, c)] for r in range(first_data, r1 + 1) if (r, c) in is_num]
        nonzero = [v for v in values if v]
        if not values or (nonzero and all(abs(v) <= 1.0 for v in nonzero)):
            continue                                   # empty, or a column of rates / ratios (a nil year is kept: it says nil)
        p = None
        for t in parts:
            q = _period(t, periods)
            if q is not None:
                p = q
                break
        if p is None and titled is not None:
            p = titled
        if p == "":
            continue                                   # a date this account does not report (a month, an older year)
        columns.append({"col": c, "header": head, "period": p or (periods[-1] if periods else ""), "assumed": p is None,
                        "stage": next((canonical_stage_label(t) for t in parts if canonical_stage_label(t)), None)})
    if any(col["stage"] for col in columns):
        # Stage columns (audited, management, adjusted) are the same date read three ways: only the adjusted one is the
        # deck's figure. Without an adjusted column the stages are kept, each named by its header.
        adjusted = [col for col in columns if col["stage"] == "Indicative adjusted"]
        if adjusted:
            columns = adjusted
    if not columns:
        return None
    if max_columns is not None:
        columns = columns[:max_columns]
    rows: List[Dict[str, Any]] = []
    for r in range(first_data, r1 + 1):
        label = text[(r, label_col)]
        if not label or any(w in label.lower() for w in _WORKING):
            continue
        values = {}
        for col in columns:
            v = num[(r, col["col"])]
            if v is not None and (r, col["col"]) in is_num:
                values[col["col"]] = round(v * unit, 2)
        if values and _names_a_measure(label, [num[(r, col["col"])] for col in columns if (r, col["col"]) in is_num]):
            continue
        if values:
            rows.append({"label": label, "row": r, "values": values, "total": any(t in label.lower() for t in _TOTAL)})
    if sum(len(x["values"]) for x in rows) < 3 or len(rows) < 2:
        return None
    # The same line under several sections, each closed by its own subtotal ("一期合计", "二期合计"): each is named by its section.
    # Read as written, phase one's 房屋建筑物 was taken for the whole account's and a sentence gave phase one's houses as the
    # account's when both phases together were nearly twice that (client file, 2026-11-09 review).
    plain = [x["label"] for x in rows if not x["total"]]
    if len(plain) != len(set(plain)):
        start = 0
        for i, x in enumerate(rows):
            m = re.fullmatch(r"\s*(.+?)\s*(?:合计|小计|subtotal|total)\s*", x["label"], re.I)
            if x["total"] and m and m.group(1).strip():
                section = m.group(1).strip()
                for y in rows[start:i]:
                    if not y["total"] and not y["label"].startswith(section):
                        y["label"] = section + y["label"]
                start = i + 1
    if not any(abs(v) > 0.005 for x in rows for v in x["values"].values()):
        return None                                    # every figure nil: nothing to say
    entry_like = sum(1 for x in rows if re.fullmatch(r"\s*(\d{4}[/.-]\d{1,2}[/.-]\d{1,2}.*|\d{4,}\s*)", x["label"]))
    if entry_like * 2 >= len(rows):
        return None                                    # labelled by dates or codes: a listing of entries, not a breakdown
    if max_rows is not None and len(rows) > max_rows:
        keep = {id(x) for x in sorted(rows, key=lambda x: -max(abs(v) for v in x["values"].values()))[:max_rows]}
        keep |= {id(x) for x in rows if x["total"]}
        rows = [x for x in rows if id(x) in keep]
    return {"title": title, "where": where(region), "unit": unit, "unit_marked": unit_marked, "label_col": label_col, "header_row": header,
            "columns": [{k: v for k, v in col.items()} for col in columns], "rows": rows}


def _names_another_entity(title: str, entity: str) -> bool:
    """A title that ends ' - <entity>' naming a different company: a tab holding several entities' blocks side by side."""
    m = re.search(r"\s[-–—]\s*([^-–—]+)$", str(title or ""))
    if not m or not entity:
        return False
    name, own = m.group(1).strip().lower(), str(entity).strip().lower()

    def marks(text: str) -> set:
        cjk = re.findall(r"[一-鿿]+", text)
        return {run[i:i + 2] for run in cjk for i in range(len(run) - 1)} | set(re.findall(r"[a-z]{4,}", text))
    return bool(marks(name)) and not (marks(name) & marks(own))


def _is_template(block: Dict[str, Any]) -> bool:
    """A layout left unfilled: a placeholder date in the title ("2023年ZZ月ZZ日") or placeholder rows (客商1, 客商2). On the
    client file a model wrote "账龄分析显示…" from an empty ageing template (2026-11-09)."""
    if re.search(r"(?:ZZ|XX|xx)\s*[年月日]|\b20(?:ZZ|XX|xx)\b", str(block.get("title") or "")):
        return True
    labels = [str(x.get("label") or "").strip() for x in block.get("rows") or []]
    return sum(1 for label in labels if re.fullmatch(r"(?:客商|供应商|客户|公司|项目|租户|supplier|customer|tenant|company|vendor)\s*[-#]?\s*\d+", label, re.I)) >= 2


def find_supporting_blocks(raw: pd.DataFrame, exclude: Sequence[Region], *, periods: Sequence[str], multiplier: float = 1.0,
                           entity: str = "", max_blocks: int = 4, scale: float = 0.0) -> List[Dict[str, Any]]:
    """The tables on a tab outside `exclude` (the main schedules), largest first, at most `max_blocks`. A table titled for
    another company (' - <name>') is left out.

    `scale` is the account's largest balance in yuan. A table that names no unit is read in the schedule's unit; when that
    makes its largest figure more than ten times the account, the table was kept in yuan (a working block under a 千元
    schedule on the DEMO databook read as 4,037亿 for a 4亿 transfer), so it is read in yuan, and left out if even that is
    too large."""
    if raw is None or raw.empty:
        return []
    grid = _filled(raw)
    out = []
    read: List[Tuple[Region, Optional[Dict[str, Any]]]] = []
    for whole in _components(grid, exclude):
        parts = _split_at_gaps(grid, whole, exclude, raw)
        halves = [(part, read_block(raw, part, periods=periods, multiplier=multiplier)) if part[1] - part[0] >= 2 and part[3] - part[2] >= 1 else (part, None)
                  for part in parts] if len(parts) > 1 else []
        if sum(1 for _part, block in halves if block is not None) >= 2:
            read.extend(halves)                          # two tables side by side: each is read on its own
        elif whole[1] - whole[0] >= 2 and whole[3] - whole[2] >= 1:
            # one table and something that is not (a column of remarks beside it): the region is read whole, as it was before the split existed
            read.append((whole, read_block(raw, whole, periods=periods, multiplier=multiplier)))
    for region, block in read:
        if block is None or _names_another_entity(block["title"], entity) or _is_template(block):
            continue
        block["size"] = max((abs(v) for x in block["rows"] for v in x["values"].values()), default=0.0)
        if scale > 0 and block["size"] > 10 * scale:
            if block.get("unit_marked") or multiplier == 1 or block["size"] / multiplier > 10 * scale:
                continue
            for x in block["rows"]:
                x["values"] = {c: round(v / multiplier, 2) for c, v in x["values"].items()}
            block.update(unit=1.0, size=block["size"] / multiplier, unit_inferred=True)
        out.append(block)
    out.sort(key=lambda b: -b["size"])
    return out[:max_blocks]


def main_region(attrs: Dict[str, Any], width: int, last_row: Optional[int] = None) -> Optional[Region]:
    """Where an account's main schedule sits on its tab: its rows (with the title and header rows above the data) and every
    column up to its rightmost value column, plus the remark columns beside it.

    `last_row` is the last sheet row the schedule took a figure from. The extractor's block end runs on to the last row with
    any number in the schedule's columns, so a table laid out under the schedule falls inside it: on the client file's
    2026-11-09 locator the fixed-asset block ended at row 61 for a schedule that ends at row 34, and the phase table under it
    (B40:F50) was excluded as part of the schedule; so were the payables table at W41:Y57 and the receivables block at
    B84:D87."""
    integrity = attrs.get("integrity") or {}
    start, end = integrity.get("block_start_row"), integrity.get("block_end_row")
    if start is None or end is None:
        return None
    if last_row is not None and int(start) <= int(last_row) < int(end):
        end = int(last_row)
    cols = [c.get("col_idx") for c in attrs.get("normalized_columns") or [] if c.get("col_idx") is not None]
    cols += [c.get("col_idx") for c in attrs.get("adjacent_detail_columns") or [] if c.get("col_idx") is not None]
    right = max(cols) if cols else width - 1
    return (max(0, int(start) - 6), int(end) + 1, 0, int(right))


def _disjoint_regions(grid: List[List[bool]], region: Region, exclude: Sequence[Region]) -> List[Region]:
    """Split component boxes on wholly blank rows/columns and excluded ranges.

    The legacy reader bridges small gaps to tolerate sparse tables. For source
    candidates, that must not combine two tables separated by a blank column or
    row, or give a candidate a range that includes part of the main schedule.
    """
    r0, r1, c0, c1 = region
    for er0, er1, ec0, ec1 in exclude:
        a, b, x, y = max(r0, er0), min(r1, er1), max(c0, ec0), min(c1, ec1)
        if a > b or x > y:
            continue
        pieces = [(r0, a - 1, c0, c1), (b + 1, r1, c0, c1),
                  (a, b, c0, x - 1), (a, b, y + 1, c1)]
        return [box for piece in pieces if piece[0] <= piece[1] and piece[2] <= piece[3]
                for box in _disjoint_regions(grid, piece, exclude)]
    filled = [(r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1) if grid[r][c]]
    if not filled:
        return []
    r0, r1 = min(r for r, _ in filled), max(r for r, _ in filled)
    c0, c1 = min(c for _, c in filled), max(c for _, c in filled)
    for r in range(r0 + 1, r1):
        if not any(grid[r][c] for c in range(c0, c1 + 1)):
            return (_disjoint_regions(grid, (r0, r - 1, c0, c1), exclude) +
                    _disjoint_regions(grid, (r + 1, r1, c0, c1), exclude))
    for c in range(c0 + 1, c1):
        if not any(grid[r][c] for r in range(r0, r1 + 1)):
            return (_disjoint_regions(grid, (r0, r1, c0, c - 1), exclude) +
                    _disjoint_regions(grid, (r0, r1, c + 1, c1), exclude))
    return [(r0, r1, c0, c1)]


def _provenance(sheet: str, region: Region, origin: str) -> Dict[str, Any]:
    cells = where(region)
    quoted = str(sheet).replace("'", "''")
    return {"sheet": sheet, "range": cells, "source": f"'{quoted}'!{cells}",
            "region": list(region), "origin": origin, "coordinate_basis": "worksheet_zero_based"}


def _source_cells(raw: pd.DataFrame, region: Region, sheet: str,
                  grid: Optional[List[List[bool]]] = None) -> List[Dict[str, Any]]:
    r0, r1, c0, c1 = region
    cells = []
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            if grid is not None and not grid[r][c]:
                continue
            value = raw.iat[r, c]
            text = cell_text(value)
            if text:
                cells.append({"row": r, "col": c, "cell": f"{column_letter(c)}{r + 1}",
                              "sheet": sheet, "text": text, "number": coerce_numeric(value)})
    return cells


def find_same_tab_candidates(raw: pd.DataFrame, exclude: Sequence[Region], *, sheet_name: str,
                             periods: Sequence[str], multiplier: float = 1.0,
                             entity: str = "") -> List[Dict[str, Any]]:
    """All disjoint supporting blocks on this one bound tab, with cell provenance.

    This is an inspection API, not an account-detail selector. Text-only notes,
    unrelated workpapers, other-entity blocks and templates remain identifiable
    candidates; none is promoted to a fact, permission or presentation table.
    Parsed amount tables reuse read_block (including its adjusted-stage rule),
    but have no top-four/top-25/top-six budget. The raw cells retain all stages.
    Hidden tabs must be refused by the caller, just as for the legacy reader.
    """
    if raw is None or raw.empty:
        return []
    grid = _filled(raw)
    for r0, r1, c0, c1 in exclude:
        for r in range(max(0, r0), min(len(grid), r1 + 1)):
            for c in range(max(0, c0), min(len(grid[r]), c1 + 1)):
                grid[r][c] = False
    regions = sorted(set(box for component in _components(grid, [])
                         for box in _disjoint_regions(grid, component, exclude)))
    candidates = []
    for region in regions:
        cells = _source_cells(raw, region, sheet_name, grid)
        if not cells:
            continue
        table = read_block(raw, region, periods=periods, multiplier=multiplier,
                           max_rows=None, max_columns=None)
        title = (table or {}).get("title") or next((c["text"] for c in cells if c["number"] is None), cells[0]["text"])
        provenance = _provenance(sheet_name, region, "same_tab_supporting_block")
        candidates.append({"sheet": sheet_name, "where": where(region), "title": title,
                           "provenance": provenance, "cells": cells, "table": table,
                           "binding_status": "candidate", "requires_binding": True,
                           "eligible_as_account_detail": False,
                           "other_entity": _names_another_entity(title, entity),
                           "template": _is_template(table) if table else False})
    return candidates


def collect_source_inputs(raw: pd.DataFrame, attrs: Dict[str, Any], *, sheet_name: str = "",
                          exclude: Sequence[Region] = ()) -> Dict[str, Any]:
    """Build the additive source-input view without modifying legacy attributes.

    Normalized frames carry this as attrs['source_inputs']. A source-session
    caller can also rebuild it with its raw bound sheet and attrs, optionally
    excluding all other schedules bound on that same sheet. No workbook search,
    provider or OCR operation is performed here.
    """
    sheet = str(sheet_name or (attrs.get("integrity") or {}).get("sheet_name") or attrs.get("sheet_name") or "")
    region = attrs.get("main_source_region")
    if region is None:
        region = main_region(attrs, raw.shape[1])
    if region is None or raw.empty:
        return {"sheet": sheet, "adjacent_columns": [], "adjacent_cells": [], "supporting_candidates": []}
    r0, r1, c0, c1 = (int(v) for v in region)
    r0, r1, c0, c1 = max(0, r0), min(len(raw) - 1, r1), max(0, c0), min(raw.shape[1] - 1, c1)
    columns = list(attrs.get("adjacent_detail_columns") or [])
    rhs_cols = [int(c["col_idx"]) for c in columns if c.get("col_idx") is not None]
    rhs = (r0, r1, min(rhs_cols), max(rhs_cols)) if rhs_cols else None
    # An explicitly recorded source region is the numeric schedule only. The
    # contiguous RHS belongs to it; disjoint blocks beyond its separator do not.
    exclusions = [(r0, r1, c0, max([c1] + rhs_cols)), *exclude]
    periods = sorted({str(c["date"]) for c in attrs.get("normalized_columns") or [] if c.get("date")})
    integrity = attrs.get("integrity") or {}
    return {"sheet": sheet,
            "main_table": _provenance(sheet, (r0, r1, c0, c1), "main_schedule"),
            "adjacent_range": _provenance(sheet, rhs, "rhs_columns") if rhs else None,
            "adjacent_columns": [{**c, "provenance": _provenance(sheet, (r0, r1, int(c["col_idx"]), int(c["col_idx"])),
                                                                  "rhs_columns")} for c in columns],
            "adjacent_cells": _source_cells(raw, rhs, sheet) if rhs else [],
            "supporting_candidates": find_same_tab_candidates(
                raw, exclusions, sheet_name=sheet, periods=periods,
                multiplier=float(attrs.get("source_multiplier") or 1), entity=str(attrs.get("entity_name") or "")),
            "authority": {"preferred_stage": integrity.get("preferred_stage"),
                          "effective_stage": integrity.get("effective_stage"),
                          "rule": "Candidates do not replace indicative adjusted or Financials authority."}}
