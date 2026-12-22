"""The sources a report session works against: one workbook (and its Financials), read once, with an evidence contract per account.

Lifted from the first product's `agent/session.py` at 94c7f03 and cut down to the reading. A session records the source version it was read at; every
tool result, citation and deck element carries that version, and a session whose workbook has changed on disk since it was read is stale and says so
instead of answering from figures that are no longer there.

The session holds no model, no prompt and no draft. What is written from it is the report's (report/session.py). What was left behind with the first
product: the candidate paragraphs of its claim verifier, the base run a paragraph could be spliced from, the overview's bookkeeping, and
`add_related_evidence`, which copied the balances and notes of a fixed list of account pairs onto each other at load. Here any account's evidence is
reached through the same tools, and a paragraph may cite another account's figure directly (report/evidence.py).
"""
from __future__ import annotations

import hashlib
import json
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from ..ai import evidence_contract as ec
from ..run_identity import build_identity, file_sha256
from ..workbook.visibility import (  # noqa: F401  (re-exported: the hidden-sheet rule is the shared one)
    HiddenSheetError, filter_visible, find_visible_financials_sheet as find_financials_sheet, refuse_hidden, sheet_states,
)

def _sha16(obj: Any) -> str:
    return hashlib.sha256(json.dumps(obj, sort_keys=True, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()[:16]


def derived_recipe(item: Dict[str, Any]) -> Dict[str, Any]:
    """How a derived figure was computed, so it can be computed again in a fresh reading (and keep its D number)."""
    return {"kind": item.get("kind"), "periods": list(item.get("periods") or []), "period": item.get("period"),
            "line": item.get("line"), "inputs": list(item.get("inputs") or [])}


def replay_derived(contract: ec.EvidenceContract, recipes: List[Dict[str, Any]]) -> List[str]:
    """Compute the figures again, in order, so the same D numbers come out. Returns the ids that could not be rebuilt."""
    from ..ai import figures as cl
    missing: List[str] = []
    for r in recipes:
        kind, periods = r.get("kind"), list(r.get("periods") or [])
        try:
            if kind == cl.KIND_MOVEMENT and len(periods) == 2:
                cl.derive_movement(contract, periods[0], periods[1])
            elif kind == cl.KIND_SHARE:
                cl.derive_share(contract, r.get("line") or "", r.get("period") or "")
            elif kind == cl.KIND_SUM:
                cl.derive_sum(contract, list(r.get("inputs") or []))
            elif kind == cl.KIND_DIFFERENCE:
                cl.derive_difference(contract, r.get("period") or "")
            elif kind == cl.KIND_ANNUALIZED:
                cl.derive_annualized(contract, r.get("period") or "")
            else:
                missing.append(str(r))
        except Exception:                                           # noqa: BLE001
            missing.append(str(r))
    return missing


# Which data an account was written from: a fingerprint of its frame. A saved run (and a saved agent session) records each
# account's fingerprint, so an account whose workbook changed can be told from one that merely did not finish, and a base
# run can be checked against the workbook it is laid out against (check_base_run below). It lived in ai/evidence.py, a
# module of nothing else, until 2026-12-09.
#: attrs a RUN writes onto the frames while rendering (prompts.py stashes the
#: budget and the computed remainder there). Not workbook content, so not part
#: of a fingerprint: a frame that has been rendered once must still match the
#: same frame fresh from the workbook.
_RUN_WRITTEN_ATTRS = frozenset({
    "prompt_budget", "prompt_budget_exclude", "prompt_residual", "prompt_budget_residual",
})


def _canonical(value: Any, depth: int = 0) -> Any:
    """A JSON-able, process-independent picture of a frame and its attrs.
    Never a repr of an unknown object: one carrying an address would change
    in every process and make every resume look like a different workbook."""
    if depth > 8:
        return "..."
    if value is None or isinstance(value, bool) or isinstance(value, str):
        return value
    if hasattr(value, "itertuples") and hasattr(value, "columns"):  # a DataFrame, duck-typed
        attrs = getattr(value, "attrs", None) or {}
        return {
            "columns": [str(c) for c in value.columns],
            "rows": [[_canonical(v, depth + 1) for v in row] for row in value.itertuples(index=False)],
            "attrs": _canonical({k: v for k, v in attrs.items() if str(k) not in _RUN_WRITTEN_ATTRS}, depth + 1),
        }
    if isinstance(value, dict):
        return {str(k): _canonical(v, depth + 1) for k, v in value.items() if str(k) not in _RUN_WRITTEN_ATTRS}
    if isinstance(value, (set, frozenset)):
        return sorted((_canonical(v, depth + 1) for v in value), key=repr)
    if isinstance(value, (list, tuple)):
        return [_canonical(v, depth + 1) for v in value]
    iso = getattr(value, "isoformat", None)
    if callable(iso):
        try:
            return iso()
        except Exception:
            pass
    tolist = getattr(value, "tolist", None)
    if callable(tolist):
        try:
            return _canonical(tolist(), depth + 1)
        except Exception:
            pass
    try:
        number = float(value)
    except (TypeError, ValueError):
        return type(value).__name__
    if number != number or number in (float("inf"), float("-inf")):
        return None
    return round(number, 6)


def frame_fingerprint(df: Any) -> Optional[str]:
    """Which data an account was written from: a hash of its frame's values,
    labels and workbook-derived attrs (the nested analysis frame, notes,
    remarks, detail tables), taken before anything renders.

    A checkpoint line and an evidence file carry it, so a resume can tell an
    account whose workbook changed from one that merely died mid-run. Without
    it, a resume onto an edited workbook re-used every old draft and every old
    pool and said nothing.
    """
    if df is None:
        return None
    try:
        blob = json.dumps(_canonical(df), ensure_ascii=False, sort_keys=True, default=str)
    except Exception:
        return None
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()[:16]


def _titled_for(df: Any, titles: Dict[str, Any]) -> Tuple[Any, str]:
    """(the titled tables of the tab an account was read from, the company its own table is titled for), or (None, '') when it names none."""
    from ..workbook import INTERNAL_ROW_KEY
    tab = titles.get(str(df.attrs.get("source_sheet_name") or ""))
    if tab is None or INTERNAL_ROW_KEY not in df.columns:
        return None, ""
    own = tab.name_over(df[INTERNAL_ROW_KEY].tolist(), [c.get("col_idx") for c in df.attrs.get("normalized_columns") or []])
    return (tab, own) if own else (None, "")


def leave_out_theirs(df: Any, titles: Dict[str, Any]) -> None:
    """The notes and remarks read with an account, without the text of a table beside it that is titled for another company. The reader joins the
    text cells of a row with ' | ', whatever table each stands in; what a sister company's table says is no reason for this one's figures."""
    tab, own = _titled_for(df, titles)
    theirs = tab.texts_of_others(own) if tab is not None else set()
    if not theirs:
        return

    def kept(note: str) -> str:
        parts = str(note).split(" | ")
        left = [part for part in parts if part not in theirs]
        return note if len(left) == len(parts) else " | ".join(left) if len(left) > 1 else ""      # one part left is the row's own label, no note
    df.attrs["supporting_notes"] = [text for note in df.attrs.get("supporting_notes") or [] if (text := kept(note))]
    remarks = []
    for remark in df.attrs.get("table_linked_remarks") or []:
        if remark.get("source") == "row_note":
            text = kept(remark.get("summary") or "")
            remarks += [{**remark, "summary": text}] if text else []
        elif not any(str(item.get("value") or "") in theirs for item in remark.get("remarks") or []):
            remarks.append(remark)
    df.attrs["table_linked_remarks"] = remarks


def attach_supporting_tables(workbook: str, dfs: Dict[str, Any], contracts: Dict[str, Any], digest: Optional[Dict[str, Any]], titles: Dict[str, Any]) -> None:
    """The other tables on each account's own tab (beside or below its schedule) filed as citable facts. Visible tabs only:
    a hidden sheet is never read. Every schedule on the tab is excluded, not only the account's own."""
    from ..workbook import supporting as sp
    from ..workbook.inspector import load_workbook_frames
    from .explore import parse_a1
    try:
        frames = load_workbook_frames(workbook)
    except Exception:
        return
    sheets: Dict[str, List[str]] = {}
    for key, df in dfs.items():
        sheet, hidden = ec._sheet_hidden(df, digest)
        if sheet and not hidden and sheet in frames:
            sheets.setdefault(sheet, []).append(key)
    for sheet, keys in sheets.items():
        raw = frames[sheet]

        def last_row(key: str) -> Optional[int]:
            rows = [int(f["row"]) for f in contracts[key].facts
                    if f.get("row") is not None and f.get("role") in (ec.ROLE_TOTAL, ec.ROLE_COMPONENT)]
            return max(rows) if rows else None
        regions = [r for r in (sp.main_region(dfs[k].attrs, raw.shape[1], last_row(k)) for k in keys if k in contracts) if r]
        for key in keys:
            attrs = dfs[key].attrs
            try:
                scale = max((abs(float(f["value"])) for f in contracts[key].facts if f.get("role") == ec.ROLE_TOTAL), default=0.0)
                blocks = sp.find_supporting_blocks(raw, regions, periods=contracts[key].periods,
                                                   multiplier=float(attrs.get("source_multiplier") or 1),
                                                   entity=str(attrs.get("entity_name") or ""), scale=scale)
            except Exception:
                continue        # a tab this reader cannot make sense of keeps the evidence it had
            from .tab_context import candidate_ok, column_checks, promotable_columns
            inputs = attrs.get("source_inputs") or {}
            # A table titled for a sister company is not this account's support. supporting.py asks whether the two names share a word, and the
            # companies of one group do: on a real databook of three, two had the others' schedules filed as facts (2026-12-22). Here the title
            # that stands over the table is asked, as it is for a cell the agent reads or pins.
            tab, own = _titled_for(dfs[key], titles)

            def of_another(region: Any) -> bool:
                return bool(tab is not None and region and tab.others_in(region, own))
            blocks = [b for b in blocks if not of_another(parse_a1(str(b.get("where") or "")))]
            # On a shared sheet the account's own scan can contain its neighbour's
            # headline. Exclude every mapped headline before making a prompt.
            if len(keys) > 1 or not inputs:
                inputs = sp.collect_source_inputs(raw, attrs, sheet_name=sheet, exclude=regions)
                attrs["source_inputs"] = inputs
            for candidate in inputs.get("supporting_candidates") or []:
                candidate["other_entity"] = bool(candidate.get("other_entity")) or of_another((candidate.get("provenance") or {}).get("region"))
            if len(keys) > 1:
                # No unambiguous owner for separate workpapers: not reportable,
                # even when two accounts happen to have the same balance.
                blocks = []
                inputs["shared_sheet"] = True
            else:
                seen = {b.get("where") for b in blocks}
                for c in inputs.get("supporting_candidates") or []:
                    good = promotable_columns(contracts[key], c) if candidate_ok(c) and not inputs.get("requires_main_range_binding") else []
                    if good and c.get("where") not in seen:
                        blocks.append(dict(c["table"], columns=good))
                        seen.add(c["where"])
            for b in blocks:
                b["column_checks"] = column_checks(contracts[key], b)
            ec.add_supporting_tables(contracts[key], blocks, max_tables=8)


def workbook_name(workbook: str, entity: str) -> str:
    """The name the workbook is read under for the entity a person chose or typed: the workbook's own name for it, '' when it uses none that
    could be meant (a project's name: the first table of each tab is then read, as when no entity is chosen). Asked once for the whole
    workbook: tab by tab, a typed "Project X" was read from one company's table on one tab and from another's on the next, for the word
    "project" (2026-12-22, a real databook of three companies)."""
    from ..workbook import build_workbook_preflight, extract_entity_names_from_preflight
    from ..workbook.titles import is_a_time, name_meant
    if not str(entity or "").strip():
        return ""
    try:
        names = [n for n in extract_entity_names_from_preflight(build_workbook_preflight(str(workbook))) or [] if not is_a_time(n)]
    except Exception:                                                        # noqa: BLE001 -- a workbook whose names cannot be listed is read under the name given
        return str(entity)
    return name_meant(entity, names)


class SourceSession:
    def __init__(
        self, *, binding: ec.SourceBinding, dfs: Dict[str, pd.DataFrame], contracts: Dict[str, ec.EvidenceContract],
        selection: Any = None, bs_is_results: Optional[Dict[str, Any]] = None, mappings: Optional[Dict[str, Any]] = None,
        language: str = "Chi", digest: Optional[Dict[str, Any]] = None, workbook_path: str = "",
        financials_from: Optional[str] = None, financials_sheet: Optional[str] = None, entity_name: str = "",
        reconciliation: Any = None, resolution: Optional[Dict[str, Any]] = None,
        financials_by_key: Optional[Dict[str, Dict[str, float]]] = None,
    ) -> None:
        self.binding = binding
        self.dfs = dfs
        self.contracts = contracts
        # One source version for the whole session: a citation stamped with it must hold against any account's contract, so the contracts
        # take the session's binding.
        for contract in contracts.values():
            contract.binding = binding.to_dict()
        self.selection = selection
        self.bs_is_results = bs_is_results
        self.mappings = mappings or {}
        self.language = language
        self.digest = digest
        self.workbook_path = workbook_path
        self.financials_from = financials_from
        self.financials_sheet = financials_sheet
        self.entity_name = entity_name
        #: the workbook's own name for that entity, which it was read under ('' when it uses none that the person's could mean)
        self.read_as: str = entity_name
        #: the person ticked "inc NAV&QoE" for this book; the bridge tables found in the workbook for it (read off the file, never saved)
        self.include_bridges: bool = False
        self.bridges: Dict[str, Any] = {}
        self.bridge_located: Any = None
        self.reconciliation = reconciliation
        self.resolution = resolution
        #: {account key: {ISO period: Financials value}}, kept so the cross-account tie-outs can be run on request
        self.financials_by_key = financials_by_key or {}
        #: parsed text of the visible sheets, per file reading (search_notes)
        self.text_cache: Dict[str, Any] = {}
        self.events: List[Dict[str, Any]] = []
        #: what load() was called with, so refresh() can read the same sources again
        self.load_params: Dict[str, Any] = {}
        #: whether load() was handed a reading of the workbook that matched, and so did not read it again
        self.extraction_reused: bool = False
        #: layouts the agent proposed and nobody applied yet, {account: propose_layout's answer}; a person applies one
        self.proposals: Dict[str, Dict[str, Any]] = {}
        #: the book's working paper (sources/state.py), built on first use
        self.book_state: Any = None

    # -- loading -----------------------------------------------------------------

    @classmethod
    def load(
        cls, workbook: str, *, entity: str = "", sheet: Optional[str] = None, financials_from: Optional[str] = None,
        financials_sheet: Optional[str] = None, mapping_overrides: Optional[Dict[str, str]] = None,
        layout_overrides: Optional[Dict[str, Dict[str, str]]] = None, extraction: Optional[Dict[str, Any]] = None,
    ) -> "SourceSession":
        """Read the workbook (and Financials), settle which accounts are in scope, and build every account's contract. Deterministic; no model call.

        extraction: {"key", "state"}, a reading of this same workbook the caller made and hands over (workbook.entity.extraction_key says what a
        reading depends on; the page takes it when it processes a file). The state is used as it is, so the caller owns nothing of it afterwards.
        When the key is not the one these arguments give (another sheet, a saved file, a changed reading), it is ignored and the workbook is read."""
        from ..ai.facts import build_financials_by_key
        from ..workbook.entity import batch_extract_entity_data, extraction_key

        fin_sheet = financials_sheet if financials_from else (sheet or find_financials_sheet(workbook))
        refuse_hidden(financials_from or workbook, fin_sheet)   # raises HiddenSheetError
        overrides = {str(k): str(v) for k, v in (mapping_overrides or {}).items() if k and v}
        from .layout import clean_overrides
        layouts = clean_overrides(layout_overrides)             # {sheet: {"item_col": "C", "category_col": "B"}}: a person's reading of a tab's columns
        read_as = workbook_name(workbook, entity)
        read_with = dict(temp_path=workbook, entity_name=read_as, selected_sheet=(None if financials_from else fin_sheet),
                         financials_from=financials_from, financials_sheet=(financials_sheet if financials_from else None),
                         mapping_overrides=overrides or None, layout_overrides=layouts or None)
        handed = None
        if extraction and extraction.get("state") is not None and extraction.get("key"):
            handed = extraction["state"] if extraction_key(**read_with) == extraction["key"] else None
        extracted = batch_extract_entity_data(**read_with, state=handed)
        if extracted.get("status") != "ok":
            raise RuntimeError(extracted.get("error") or "the workbook could not be read")
        internal = extracted["_internal"]
        state, dfs, mappings = internal["raw_state"], internal["dfs"], internal["mappings"]
        bs_is = state.get("bs_is_results") or {}
        identity = build_identity(
            workbook=workbook, entity=entity or "", sheet=fin_sheet, financials_from=financials_from,
            financials_sheet=financials_sheet or fin_sheet, language=str(state.get("language") or ""),
            model_type="", model_name=None, accounts=list(dfs))
        binding = ec.SourceBinding.from_identity(identity, statement_source=str(bs_is.get("statement_source") or ""))
        binding.mapping = _sha16(sorted(overrides.items()) + ([("layout", sorted((s, sorted(v.items())) for s, v in layouts.items()))] if layouts else [])) \
            if (overrides or layouts) else ""
        digest = (state.get("resolution") or {}).get("workbook_digest")
        fin: Dict[str, Dict[str, float]] = {}
        for statement in ("balance_sheet", "income_statement"):
            for key, values in build_financials_by_key({statement: bs_is.get(statement)}, dfs, mappings).items():
                fin.setdefault(key, {}).update(values)
        from ..workbook.titles import read_titles
        titles = read_titles(digest)
        contracts = {}
        for key, df in dfs.items():
            leave_out_theirs(df, titles)
            stype = str((df.attrs.get("integrity") or {}).get("statement_type") or "")
            contracts[key] = ec.build_contract(key, df, statement_type=stype, financials=fin.get(key),
                                               binding=binding, digest=digest)
        attach_supporting_tables(workbook, dfs, contracts, digest, titles)
        from .tab_context import file_source_notes
        for key, contract in contracts.items():
            file_source_notes(contract, dfs[key].attrs.get('source_inputs') or {})
        session = cls(
            binding=binding, dfs=dfs, contracts=contracts, selection=internal.get("selection"), bs_is_results=bs_is,
            mappings=mappings, language=str(state.get("language") or "Chi"), digest=digest, workbook_path=workbook,
            financials_from=financials_from, financials_sheet=financials_sheet or fin_sheet,
            entity_name=entity or "", financials_by_key=fin,
            reconciliation=internal.get("reconciliation"), resolution=internal.get("resolution"))
        session.extraction_reused = handed is not None
        session.read_as = read_as
        session.load_params = {"workbook": workbook, "entity": entity, "sheet": sheet, "financials_from": financials_from,
                               "financials_sheet": financials_sheet, "mapping_overrides": overrides, "layout_overrides": layouts}
        return session

    def snapshot(self) -> Dict[str, Dict[str, Any]]:
        """Fact values, check statuses and periods per account: enough to say, later, what changed."""
        out: Dict[str, Dict[str, Any]] = {}
        for account, contract in self.contracts.items():
            out[account] = {"facts": {f["id"]: f["value"] for f in list(contract.facts) + list(contract.derived) if f.get("value") is not None},
                            "checks": {f"{c['period']}|{c['kind']}": c["status"] for c in contract.checks},
                            "periods": list(contract.periods)}
        return out

    def refresh(self) -> Dict[str, Dict[str, Any]]:
        """Read the same sources again; returns the snapshot of what was there before. What was written against the old reading stays in the
        report but no longer counts as checked: its source version no longer matches (report/checks.py)."""
        if not self.load_params:
            raise RuntimeError("this session was not loaded from a workbook; there is nothing to read again")
        before = self.snapshot()
        fresh = SourceSession.load(**self.load_params)
        for name in ("binding", "dfs", "contracts", "selection", "bs_is_results", "mappings", "language", "digest", "read_as",
                     "reconciliation", "resolution", "financials_by_key", "load_params", "extraction_reused"):
            setattr(self, name, getattr(fresh, name))
        self.text_cache = {}
        self.bridges, self.bridge_located = {}, None                  # read off the file again when they are next needed
        self.book_state = None
        return before

    # -- state -----------------------------------------------------------------------

    @property
    def source_version(self) -> str:
        return self.binding.source_version

    def stale_reason(self) -> Optional[str]:
        """Why this session no longer describes the workbook, or None. Compared by hash, so a file touched without being changed is not stale."""
        if not self.workbook_path or not self.binding.workbook_sha256:
            return None
        now = file_sha256(self.workbook_path)
        if now != self.binding.workbook_sha256:
            return f"the workbook changed on disk since this session read it ({os.path.basename(self.workbook_path)})"
        if self.financials_from and self.binding.financials_sha256 and file_sha256(self.financials_from) != self.binding.financials_sha256:
            return f"the Financials workbook changed on disk since this session read it ({os.path.basename(self.financials_from)})"
        return None

    def contract(self, account: str) -> Optional[ec.EvidenceContract]:
        return self.contracts.get(self.resolve_account(account) or "")

    def resolve_account(self, name: str) -> Optional[str]:
        """An account key from a name: exact, then case/space-insensitive, then a unique substring. Ambiguous or unknown returns None (the caller
        reports the choices)."""
        want = str(name or "").strip()
        if want in self.contracts:
            return want
        low = re.sub(r"\s+", "", want).lower()
        hits = [k for k in self.contracts if re.sub(r"\s+", "", k).lower() == low]
        if not hits and low:
            hits = [k for k in self.contracts if low in re.sub(r"\s+", "", k).lower()]
        return hits[0] if len(hits) == 1 else None

    def in_scope(self, account: str) -> bool:
        if self.selection is None:
            return True
        decision = self.selection.by_key().get(account)
        return True if decision is None else bool(decision.admitted)

    def log(self, **event: Any) -> None:
        self.events.append(event)
