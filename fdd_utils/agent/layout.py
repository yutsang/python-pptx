"""Where an account's figures come from, how its rows are grouped, and how a tab's columns can be read differently.

The extractor reads one column of a tab as the row label. A tab that keeps a category in one column and the counterparty in the next
(分类 | 供应商) comes out with the category as every row's label, six rows called 应付购货款 and no vendor in sight, and one with the
vendor as its label has no heading over the vendors of one kind. This module lets a person, or the agent proposing it to a person, say
which column is the item and which is the category. The two are written into the label column of the tab's cells as `category-item`
before the extractor reads it, which is the shape the deck's table already turns into a heading over its items (pptx/helpers.py
_group_plan_rows_by_category), so nothing about drawing changes. The figures are never touched: only label text is rewritten, and the
total of the tab stays the total of the tab.

    describe_account(session, account)   what the tab holds, column by column, and the rows as read (read only)
    propose_layout(session, account, ...)  what the labels would be with a given item and category column (read only; applies nothing)
    layout_overrides_of(session)         {sheet: {"item_col": "C", "category_col": "B"}} in force
    apply_layout(raw, layout)            the tab's cells with the labels rewritten (the extractor calls this)

Only a person applies a layout (the same rule as a mapping override): the agent proposes, the app shows the difference, a click applies.
"""
from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from ..financial_common import cell_text, coerce_numeric

MAX_COLUMNS = 14
_DATE_COLUMN = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_TOTAL_LABEL = re.compile(r"^(合计|总计|小计|合\s*计|total|grand total)$", re.IGNORECASE)


def letter(index: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA."""
    out = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        out = chr(65 + rem) + out
    return out


def index_of(letters: str) -> int:
    n = 0
    for ch in str(letters).strip().upper():
        if not "A" <= ch <= "Z":
            raise ValueError(f"{letters!r} is not a column letter (A, B, ... AA)")
        n = n * 26 + ord(ch) - 64
    if n == 0:
        raise ValueError("an empty column letter")
    return n - 1


def clean_layout(layout: Any) -> Optional[Dict[str, Any]]:
    """{"item_col": "C", "category_col": "B"} (letters upper-cased) and/or {"block_headings": True}; None when it says neither."""
    if not isinstance(layout, dict):
        return None
    out: Dict[str, Any] = {}
    if str(layout.get("item_col") or "").strip():
        out["item_col"] = str(layout["item_col"]).strip().upper()
        index_of(out["item_col"])
        if str(layout.get("category_col") or "").strip():
            out["category_col"] = str(layout["category_col"]).strip().upper()
            index_of(out["category_col"])
    if layout.get("block_headings"):
        out["block_headings"] = True
    return out or None


def clean_overrides(overrides: Any) -> Dict[str, Dict[str, str]]:
    return {str(sheet): lay for sheet, raw in (overrides or {}).items() if sheet and (lay := clean_layout(raw))}


def label_column(raw: pd.DataFrame) -> Optional[int]:
    """The column the extractor reads row labels from (the one it finds by its unit marker or its text)."""
    from ..workbook.statements import _find_description_column
    return _find_description_column(raw)


def _is_data_row(raw: pd.DataFrame, r: int, first_figure_col: int) -> bool:
    """A row with a figure to the right of the label columns: headers (dates are text) and notes are not."""
    for c in range(first_figure_col, raw.shape[1]):
        v = raw.iat[r, c]
        if not isinstance(v, str) and coerce_numeric(v) is not None:
            return True
    return False


def labels_for(raw: pd.DataFrame, layout: Dict[str, str]) -> Tuple[Dict[int, str], int]:
    """({raw row: the label that row gets}, the column those labels are written into). Rows without an item, headers and totals get none."""
    item = index_of(layout["item_col"])
    cat = index_of(layout["category_col"]) if layout.get("category_col") else None
    target = label_column(raw)
    if target is None or item >= raw.shape[1] or (cat is not None and cat >= raw.shape[1]):
        return {}, -1
    first_figure_col = max(item, target, cat if cat is not None else 0) + 1
    labels: Dict[int, str] = {}
    carried = ""
    for r in range(raw.shape[0]):
        if not _is_data_row(raw, r, first_figure_col):
            continue
        item_text = cell_text(raw.iat[r, item])
        category = cell_text(raw.iat[r, cat]) if cat is not None else ""
        if cat is not None:
            if category:
                carried = category
            else:
                category = carried                      # a category written once over its block (merged cells) reads as blank below it
        if not item_text or _TOTAL_LABEL.match(item_text) or coerce_numeric(item_text) is not None:
            continue
        labels[r] = item_text if (not category or category == item_text) else f"{category}-{item_text}"
    return labels, target


def block_heading_labels(raw: pd.DataFrame, table: Optional[Dict[str, Any]]) -> Dict[int, str]:
    """{raw row: label} for the rows of the tab's ready-made block that sit under a heading row (text in the label column, no figure on the
    row): the label becomes `heading-item`, which the deck's table turns into a heading over its items. The block is the one the extractor
    found (table: its header row and label column); it ends at its total row."""
    if raw is None or not table or table.get("header_row") is None or table.get("label_col") is None:
        return {}
    header, label_col = int(table["header_row"]), int(table["label_col"])
    if label_col >= raw.shape[1]:
        return {}
    width = min(len(table.get("periods") or []) + 3, 12)
    labels: Dict[int, str] = {}
    heading = ""
    for r in range(header + 1, min(raw.shape[0], header + 151)):
        text = cell_text(raw.iat[r, label_col])
        if _TOTAL_LABEL.match(text):
            break
        pattern = _pattern(raw, r, label_col, label_col + width)
        if not text:
            continue
        if pattern.startswith("T") and "N" not in pattern:
            heading = text
        elif heading and "N" in pattern and not text.startswith(heading):
            labels[r] = f"{heading}-{text}"
    return labels


def apply_layout(raw: pd.DataFrame, layout: Optional[Dict[str, Any]], probe: Any = None) -> pd.DataFrame:
    """A copy of the tab's cells with labels rewritten: `category-item` from two columns (item_col, category_col), and under block_headings
    each row of the ready-made block under the heading above it. `probe(frame)` returns the block the extractor finds in a frame (the
    caller owns the extractor); block_headings needs it."""
    if raw is None or not layout:
        return raw
    out = raw
    if layout.get("item_col"):
        labels, target = labels_for(out, layout)
        if labels:
            out = out.copy()
            out[out.columns[target]] = out[out.columns[target]].astype(object)
            for r, text in labels.items():
                out.iat[r, target] = text
    if layout.get("block_headings") and probe is not None:
        table = probe(out)
        labels = block_heading_labels(out, table)
        if labels:
            label_col = int(table["label_col"])
            out = out.copy() if out is raw else out
            out[out.columns[label_col]] = out[out.columns[label_col]].astype(object)
            for r, text in labels.items():
                out.iat[r, label_col] = text
    return out


# ---------------------------------------------------------------------------------------------------------------------------
# what the session holds
# ---------------------------------------------------------------------------------------------------------------------------

def layout_overrides_of(session: Any) -> Dict[str, Dict[str, str]]:
    return clean_overrides((getattr(session, "load_params", None) or {}).get("layout_overrides"))


def _frame_rows(df: pd.DataFrame, limit: int) -> List[Dict[str, Any]]:
    label_col = df.columns[0]
    periods = [c for c in df.columns if _DATE_COLUMN.match(str(c))]
    latest = periods[-1] if periods else None
    rows = []
    for _, row in df.iterrows():
        idx = row.get("__source_row_idx")
        value = row.get(latest) if latest else None
        rows.append({"excel_row": int(idx) + 1 if isinstance(idx, (int, float)) and not pd.isna(idx) else None,
                     "label": cell_text(row[label_col]), "latest": None if value is None or pd.isna(value) else float(value),
                     "is_total": bool(_TOTAL_LABEL.match(cell_text(row[label_col])))})
    return rows[:limit] if limit else rows


def _column_profile(raw: pd.DataFrame, first: int, last: int, period_cols: set, label_idx: Optional[int], shape: bool) -> List[Dict[str, Any]]:
    out = []
    for c in range(min(raw.shape[1], MAX_COLUMNS)):
        cells = [raw.iat[r, c] for r in range(first, last + 1)]
        texts = [cell_text(v) for v in cells if isinstance(v, str) and cell_text(v)]
        numbers = sum(1 for v in cells if not isinstance(v, str) and coerce_numeric(v) is not None)
        header = ""
        for r in range(first - 1, max(first - 6, -1), -1):
            h = cell_text(raw.iat[r, c])
            if h:
                header = h
                break
        distinct = sorted(set(texts))
        entry: Dict[str, Any] = {"col": letter(c), "header": "" if shape else header[:30], "text_rows": len(texts), "number_rows": numbers,
                                 "distinct_text": len(distinct), "role": ("label (read by the extractor)" if c == label_idx
                                                                       else "figures" if (c in period_cols or (numbers and not texts))
                                                                       else "text" if texts else "")}
        if not shape:
            entry["examples"] = [t[:24] for t in distinct[:3]]
        out.append(entry)
    return out


def suggest(columns: List[Dict[str, Any]], label_idx: Optional[int], repeated: int) -> Optional[Dict[str, str]]:
    """When the label column repeats (the same label on several rows) and another text column mostly does not, that column is the item and
    the label column is the category. None when nothing repeats or no column fits."""
    if label_idx is None or repeated < 2:
        return None
    label = next((c for c in columns if c["col"] == letter(label_idx)), None)
    if not label or not label["text_rows"]:
        return None
    best = None
    for c in columns:
        if c["col"] == label["col"] or c["role"] != "text" or c["text_rows"] < 0.6 * label["text_rows"]:
            continue
        ratio = c["distinct_text"] / max(c["text_rows"], 1)
        if ratio >= 0.7 and ratio > label["distinct_text"] / label["text_rows"] + 0.15 and (best is None or ratio > best[0]):
            best = (ratio, c["col"])
    return {"item_col": best[1], "category_col": label["col"]} if best else None


def _tie(rows: List[Dict[str, Any]]) -> Dict[str, Any]:
    total = next((r for r in rows if r["is_total"] and r["latest"] is not None), None)
    parts = [r["latest"] for r in rows if not r["is_total"] and r["latest"] is not None]
    if total is None or not parts:
        return {"checked": False}
    diff = round(sum(parts) - total["latest"], 2)
    return {"checked": True, "total": total["latest"], "sum_of_rows": round(sum(parts), 2), "difference": diff, "ties": abs(diff) <= max(1.0, 1e-6 * abs(total["latest"]))}


def _repeated(rows: List[Dict[str, Any]], shape: bool) -> List[Dict[str, Any]]:
    seen: Dict[str, List[int]] = {}
    for r in rows:
        if r["label"] and not r["is_total"]:
            seen.setdefault(r["label"], []).append(r["excel_row"])
    groups = [(k, v) for k, v in seen.items() if len(v) > 1]
    groups.sort(key=lambda kv: -len(kv[1]))
    return [{"label": f"#{i + 1}" if shape else k[:40], "times": len(v), "excel_rows": v[:12]} for i, (k, v) in enumerate(groups[:10])]


def _pattern(raw: pd.DataFrame, r: int, c0: int, c1: int) -> str:
    """One character per cell: N a figure, T text, . blank."""
    out = ""
    for c in range(c0, c1):
        v = raw.iat[r, c] if c < raw.shape[1] else None
        out += "N" if (not isinstance(v, str) and coerce_numeric(v) is not None) else "T" if cell_text(v) else "."
    return out


def report_view(df: pd.DataFrame, raw: Optional[pd.DataFrame], shape: bool = False) -> Optional[Dict[str, Any]]:
    """The table the deck draws for an account when its tab carries one ready-made (a block titled 示意性调整后…, often far to the right
    of the schedule): where it is, how many rows the deck got from it, and what its rows look like cell kind by cell kind, runs of alike
    rows folded into one line and every row that holds text and no figure (a block heading) on its own. This is where a category over
    its counterparties would be, and whether it was dropped on the way to the deck is what the heading rows say."""
    t = df.attrs.get("presentation_detail_table") or {}
    if raw is None or not t or t.get("header_row") is None or t.get("label_col") is None:
        return None
    header, label_col = int(t["header_row"]), int(t["label_col"])
    width = min(len(t.get("periods") or []) + 3, 12)
    stop = min(raw.shape[0] - 1, header + 150)
    end = stop
    for r in range(header + 1, stop + 1):
        if _TOTAL_LABEL.match(cell_text(raw.iat[r, label_col]) if label_col < raw.shape[1] else ""):
            end = r
            break
    runs: List[Dict[str, Any]] = []
    for r in range(header, end + 1):
        pattern = _pattern(raw, r, label_col, label_col + width)
        text = cell_text(raw.iat[r, label_col]) if label_col < raw.shape[1] else ""
        heading = pattern.startswith("T") and "N" not in pattern and r > header
        last = runs[-1] if runs else None
        if last and not heading and not last.get("heading") and last["pattern"] == pattern:
            last["rows"][1] = r + 1
            last["n"] += 1
            continue
        entry: Dict[str, Any] = {"rows": [r + 1, r + 1], "pattern": pattern, "n": 1}
        if heading:
            entry.update(heading=True, text=f"heading {len([x for x in runs if x.get('heading')]) + 1}" if shape else text[:40])
        runs.append(entry)
    return {"title": "" if shape else str(t.get("title") or "")[:60], "header_row": header + 1, "label_col": letter(label_col),
            "rows_in_deck": len(t.get("rows") or []), "ties": t.get("tie_status"), "last_row_read": end + 1,
            "headings_in_the_source": sum(1 for x in runs if x.get("heading")), "runs": runs}


def _account_key(session: Any, account: str) -> str:
    key = session.resolve_account(str(account or ""))
    if key is None:
        raise ValueError(f"no account {account!r}; the accounts are: {', '.join(list(session.contracts)[:40])}")
    return key


def _raw_of(session: Any, df: pd.DataFrame) -> Tuple[str, Optional[pd.DataFrame]]:
    from ..workbook.inspector import load_workbook_frames
    sheet = str(df.attrs.get("source_sheet_name") or "")
    frames = load_workbook_frames(session.workbook_path) if session.workbook_path else {}
    return sheet, frames.get(sheet)


def describe_account(session: Any, account: str, *, rows: int = 60, shape: bool = False) -> Dict[str, Any]:
    """What an account's tab holds and how it was read. shape=True leaves out every piece of text from the workbook (headers, examples,
    labels), so what is printed describes the layout without naming a counterparty."""
    key = _account_key(session, account)
    df = session.dfs[key]
    sheet, raw = _raw_of(session, df)
    frame = _frame_rows(df, 0)
    out: Dict[str, Any] = {"account": key, "sheet": sheet, "rows_read": len(frame), "layout_in_force": layout_overrides_of(session).get(sheet),
                           "periods": [c for c in df.columns if _DATE_COLUMN.match(str(c))]}
    try:
        # the resolver's record is filed under the mapping key (AP), the account under its display name (应付账款): find it by the sheet
        resolved = next((v for v in ((session.resolution or {}).get("resolved") or {}).values()
                         if isinstance(v, dict) and v.get("sheet_name") == sheet), {})
        out["mapping"] = {"method": resolved.get("resolution_method"), "score": resolved.get("score"), "matched_alias": resolved.get("matched_alias"),
                          "override": str(resolved.get("resolution_method") or "").startswith("manual_")}
    except Exception:                                                # noqa: BLE001 -- the mapping record is context, not the answer
        out["mapping"] = None
    shown = [{"excel_row": r["excel_row"], "label": f"row {r['excel_row']}" if shape else r["label"], "latest": r["latest"],
              "total": r["is_total"]} for r in frame[:rows]]
    out["rows"] = shown
    out["rows_not_shown"] = max(len(frame) - len(shown), 0)
    out["repeated_labels"] = _repeated(frame, shape)
    out["tie"] = _tie(frame)
    out["figures_in"] = "yuan as read (the tab's own unit multiplied through)"
    if raw is None:
        out["report_view"] = None
        out["columns"] = []
        out["suggestion"] = None
        out["note"] = "the tab's cells could not be read again"
        return out
    idxs = [int(r["excel_row"]) - 1 for r in frame if r["excel_row"]]
    label_idx = label_column(raw)
    period_cols = {c.get("col_idx") for c in (df.attrs.get("normalized_columns") or []) if c.get("col_idx") is not None}
    out["report_view"] = report_view(df, raw, shape)
    out["columns"] = _column_profile(raw, min(idxs), max(idxs), period_cols, label_idx, shape) if idxs else []
    out["suggestion"] = suggest(out["columns"], label_idx, len(out["repeated_labels"]))
    if out["report_view"] and out["report_view"]["headings_in_the_source"] and not (out["layout_in_force"] or {}).get("block_headings"):
        out["suggestion"] = {**(out["suggestion"] or {}), "block_headings": True}
    return out


def _groups(labels: List[Any]) -> int:
    seen: Dict[str, int] = {}
    for x in labels:
        if x:
            seen[str(x)] = seen.get(str(x), 0) + 1
    return sum(1 for n in seen.values() if n > 1)


def propose_layout(session: Any, account: str, item_col: str = "", category_col: str = "", block_headings: bool = False) -> Dict[str, Any]:
    """The labels the account's rows would have with this reading, next to the ones they have. Applies nothing. The reading is an item (and
    category) column of the schedule, and/or block_headings: the rows of the tab's ready-made block take the heading row above them as their
    category."""
    key = _account_key(session, account)
    df = session.dfs[key]
    sheet, raw = _raw_of(session, df)
    if raw is None:
        raise ValueError(f"the tab of {key!r} ({sheet!r}) could not be read again")
    layout = clean_layout({"item_col": item_col, "category_col": category_col, "block_headings": block_headings})
    if layout is None:
        raise ValueError("name the item column by its letter, e.g. C, or ask for block_headings")
    before = _frame_rows(df, 0)
    by_row = {r["excel_row"]: r for r in before if r["excel_row"]}
    pairs: List[Dict[str, Any]] = []
    written: List[str] = []
    if layout.get("item_col"):
        labels, target = labels_for(raw, layout)
        if not labels:
            raise ValueError(f"column {layout['item_col']} gives no label: it holds no text on the rows that carry figures")
        pairs += [{"excel_row": r + 1, "was": by_row[r + 1]["label"] if r + 1 in by_row else None, "becomes": text} for r, text in sorted(labels.items())]
        written.append(letter(target))
    if layout.get("block_headings"):
        table = df.attrs.get("presentation_detail_table") or {}
        labels = block_heading_labels(raw, table)
        if not labels:
            raise ValueError("the account has no ready-made block with heading rows (text, no figure) over its items to carry into the labels")
        lc = int(table["label_col"])
        pairs += [{"excel_row": r + 1, "was": cell_text(raw.iat[r, lc]), "becomes": text} for r, text in sorted(labels.items())]
        written.append(letter(lc))
    categories: Dict[str, int] = {}
    for x in pairs:
        head = re.split(r"\s*[-－—]\s*", x["becomes"], maxsplit=1)
        if len(head) == 2:
            categories[head[0]] = categories.get(head[0], 0) + 1
    return {"account": key, "sheet": sheet, "layout": layout, "rows_relabelled": len(pairs), "rows_in_account": len(before), "preview": pairs[:14],
            "headings": sum(1 for n in categories.values() if n >= 2), "categories": len(categories),
            "repeated_before": _groups([x["was"] for x in pairs]), "repeated_after": _groups([x["becomes"] for x in pairs]),
            "figures_changed": False, "total_ties_before": _tie(before),
            "needs": "a person applies this; the agent only proposes it", "label_column_written": ",".join(written)}
