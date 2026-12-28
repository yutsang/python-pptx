from __future__ import annotations

"""Cross-cutting financial helpers shared across workbook, AI, UI, and PPTX."""

import os
import re
from typing import Any, Dict, Iterable, List, Sequence

import pandas as pd
import yaml


def package_file_path(filename: str) -> str:
    """A file of this product by the name the copied modules ask for. config.yml, template.pptx, logs and output are the product's own locations
    (paths.py); everything else is a data file inside the package. The first product kept all of them inside its package folder."""
    from . import paths
    return paths.routed(filename)


def load_yaml_file(path: str) -> Dict[str, Any]:
    # A machine that has not written its config.yml yet still reads workbooks, lays out decks and runs the offline model: everything but a
    # provider's keys has a default in code. Only the product's own config path is forgiven; any other missing file is still an error.
    if not os.path.exists(path):
        from . import paths
        if os.path.abspath(path) == os.path.abspath(str(paths.config_path())):
            return {}
    with open(path, "r", encoding="utf-8") as handle:
        return yaml.safe_load(handle) or {}


def load_required_yaml_file(path: str) -> Dict[str, Any]:
    if not os.path.exists(path):
        raise FileNotFoundError(f"Config file not found: {path}")
    config = load_yaml_file(path)
    if config is None or not config:
        raise ValueError(f"Config file is empty: {path}")
    return config


def row_text(row: Any) -> str:
    """Whitespace-joined text of one DataFrame row, for keyword matching.

    Deliberately NOT `" ".join(row.astype(str).values)`, which is what every
    call site used to be. Under pandas' new string dtype -- the default from
    pandas 3.0, and reachable in 2.3 via future.infer_string -- astype(str)
    returns a `str`-dtype Series that KEEPS missing values as np.nan instead of
    materialising the literal "nan". np.nan is a Python float, so the join then
    dies with "sequence item 0: expected str instance, float found".

    That is not hypothetical: a roll-up workbook whose header rows begin with a
    blank cell hit it on all seven entities of a real portfolio run, and because
    the extractor swallowed the traceback it surfaced only as both statements
    coming back empty -- which in turn cost the reconciliation (nothing to
    compare against, so it fell back to every extracted account) and the deck's
    BS and IS tables. It passes on pandas 2.1, so the machine that develops this
    and the machine that runs it disagreed silently.

    str() per element gives byte-identical output to the old astype(str) path on
    both pandas generations (NaN -> "nan", 1.5 -> "1.5", a Timestamp -> the same
    "%Y-%m-%d %H:%M:%S"), so this is a compatibility fix, not a behaviour change.
    Use cell_text() instead where blanks should read as empty rather than "nan".
    """
    return " ".join(str(value) for value in row.values)


def cell_text(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    if hasattr(value, "strftime"):
        try:
            return value.strftime("%Y-%m-%d")
        except Exception:
            pass
    return str(value).strip()


def coerce_numeric(value: Any) -> float | None:
    if value is None or pd.isna(value):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return None
    cleaned = text.replace(",", "").replace("，", "")
    cleaned = cleaned.replace("(", "-").replace(")", "")
    try:
        return float(cleaned)
    except (TypeError, ValueError):
        return None


def dedupe_non_empty(values: Iterable[Any]) -> List[str]:
    seen = set()
    normalized: List[str] = []
    for value in values:
        text = str(value or "").strip()
        if not text or text in seen:
            continue
        seen.add(text)
        normalized.append(text)
    return normalized


def visible_descriptions(df: pd.DataFrame) -> set[str]:
    if df is None or df.empty or len(df.columns) == 0:
        return set()
    return {str(value).strip() for value in df.iloc[:, 0].tolist() if str(value).strip()}


def contains_chinese_text(text: str) -> bool:
    return bool(re.search(r"[\u4e00-\u9fff]", str(text or "")))


def contains_predominantly_chinese_text(text: str, threshold: float = 0.3) -> bool:
    normalized = str(text or "")
    if not normalized:
        return False
    chinese_chars = sum(1 for char in normalized if "\u4e00" <= char <= "\u9fff")
    total_chars = len(normalized)
    if total_chars == 0:
        return False
    return (chinese_chars / total_chars) > threshold


def extract_result_text_content(value: Any) -> str:
    if isinstance(value, dict):
        value = value.get("output") or value.get("final_content") or value.get("content") or ""
    return str(value or "")


def get_pipeline_result_text(
    result_dict: Any,
    priority: Sequence[str] = ("final", "subagent_4", "subagent_3", "subagent_2", "subagent_1"),
) -> str:
    if isinstance(result_dict, str):
        return result_dict
    if not isinstance(result_dict, dict):
        return ""

    for key in priority:
        content = extract_result_text_content(result_dict.get(key, ""))
        if content.strip():
            return content
    return ""


def clean_english_placeholders(text: str) -> str:
    if not isinstance(text, str):
        return text

    placeholder_patterns = {
        r"_status": "",
        r"_type": "",
        r"_name": "",
        r"_code": "",
        r"_id": "",
        r"leasing_status_status": "租赁状态",
        r"leasing_": "租赁",
        r"status_": "",
        r"_\w+_\w+": "",
    }

    cleaned_text = text
    for pattern, replacement in placeholder_patterns.items():
        cleaned_text = re.sub(pattern, replacement, cleaned_text, flags=re.IGNORECASE)

    if re.search(r"[a-zA-Z_]{3,}", cleaned_text):
        cleaned_text = re.sub(r"[a-zA-Z]+_[a-zA-Z_]+", "", cleaned_text)
    return cleaned_text.strip()


#: whitespace as a header cell holds it: a line break inside the cell, a no-break or an ideographic space
_CELL_WHITESPACE = re.compile(r"[\s 　​]+")


def one_line(text: Any) -> str:
    """A header as one line of a table: a date the sheet breaks over two ("2026年\n6月30日", "30 Sep\n2024") is one text. A cell with a line break in it is two
    paragraphs in PowerPoint."""
    text = str(text or "")
    return _CELL_WHITESPACE.sub("" if re.search(r"[年月日]", text) else " ", text).strip()


def normalize_financial_date_label(date_str: Any) -> Any:
    if isinstance(date_str, str) and re.search(r"[年月日]", date_str):
        # A Chinese date broken across a line or spaced out ("2023年\n12月31日", "2023 年 12 月 31 日") is one date. Until
        # 2026-11-17 none of these parsed, so the sheet's real date row scored zero hits and a row that did parse took its place:
        # on one client book 15 of 21 source tabs got 2023-01-01, 2024-01-01, 2025-01-01 for year ends, and every sentence
        # that named a date inherited the wrong one from evidence the verifier trusts. Only strings that name 年/月/日 are
        # squeezed: a note that merely contains a space elsewhere is untouched.
        date_str = _CELL_WHITESPACE.sub("", date_str)
    if isinstance(date_str, str):
        if re.fullmatch(r"FY\d{2}", date_str):
            year = int("20" + date_str[2:])
            return f"{year}-12-31"
        if re.fullmatch(r"\d{1,2}M\d{2}", date_str) and "月" not in date_str:
            try:
                months, year_suffix = date_str.split("M")
                year = int("20" + year_suffix)
                end_month = int(months)
                if end_month <= 12:
                    result = pd.to_datetime(f"{year}-{end_month}-01") + pd.tseries.offsets.MonthEnd(0)
                    return result.strftime("%Y-%m-%d")
            except ValueError:
                pass

        match_full_date = re.match(r"(\d{4})年(\d{1,2})月(\d{1,2})日$", date_str)
        if match_full_date:
            year, month, day = match_full_date.groups()
            return f"{year}-{month.zfill(2)}-{day.zfill(2)}"

        match_period = re.match(r"(\d{4})年(\d{1,2})-(\d{1,2})月$", date_str)
        if match_period:
            year, _start_month, end_month = match_period.groups()
            last_day = pd.to_datetime(f"{year}-{end_month}-01") + pd.tseries.offsets.MonthEnd(0)
            return last_day.strftime("%Y-%m-%d")

        match_year_only = re.match(r"(\d{4})年$", date_str)
        if match_year_only:
            year = match_year_only.group(1)
            return f"{year}-12-31"

    return date_str


def build_income_statement_period_label(
    effective_date: Any,
    *,
    months: int | None = None,
    fiscal_year_end_month: int | None = None,
    fiscal_year_end_day: int | None = None,
    language: str = "Eng",
) -> str:
    normalized = normalize_financial_date_label(effective_date)
    parsed = pd.to_datetime(normalized, errors="coerce")
    if pd.isna(parsed):
        return str(effective_date or "").strip()

    resolved_months: int | None = None
    fiscal_anchor = None
    if isinstance(fiscal_year_end_month, (int, float)):
        anchor_month = int(fiscal_year_end_month)
        anchor_day = int(fiscal_year_end_day) if isinstance(fiscal_year_end_day, (int, float)) else int(parsed.day)
        if 1 <= anchor_month <= 12 and 1 <= anchor_day <= 31:
            fiscal_anchor = (anchor_month, anchor_day)

    if isinstance(months, (int, float)):
        candidate = int(months)
        if 0 < candidate < 12:
            resolved_months = candidate
    if resolved_months is None:
        if fiscal_anchor and (int(parsed.month), int(parsed.day)) != fiscal_anchor:
            derived_months = (int(parsed.month) - fiscal_anchor[0]) % 12
            if derived_months <= 0:
                derived_months = int(parsed.month)
            if 0 < derived_months < 12:
                resolved_months = derived_months
        elif not fiscal_anchor and int(parsed.month) != 12:
            resolved_months = int(parsed.month)

    year = int(parsed.year)
    label_year = year
    if fiscal_anchor:
        label_year = year if (int(parsed.month), int(parsed.day)) <= fiscal_anchor else year + 1

    if language == "Chi":
        if resolved_months:
            return f"{label_year}年1-{resolved_months}月"
        return f"{label_year}年度"

    year_short = str(label_year)[-2:]
    if resolved_months:
        return f"{resolved_months}M{year_short}"
    return f"FY{year_short}"


