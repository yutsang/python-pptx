"""The workspace of a single file. Processing the file starts the comments of every account by itself (a paid run, the page shows its progress);
when it is done the page is one review, two layers to choose the account (BS or IS, then the account), and one button, Make the deck, that writes
the deck from what is accepted at that moment. The account is chosen with radio buttons and not st.tabs, so the page always knows which account is
open, on any Streamlit (st.tabs says so only in a recent release; where it does not, the agent asked "Which account?" and forgot what it was asked).
An account is four panes:

    top left      the workbook's own tab, the rows and columns that were read shaded
    bottom left   what was read from it, as the deck will draw it (千元)
    top right     the comment (a statement to the chat is an edit of it, and replaces it only when the verifier passes it)
    bottom right  the chat with the agent, one for the page, across accounts. A statement is an edit of that account's comment, a sentence ending
                  in a question mark, or one about the workbook's tab, is a question, and a reading the agent proposes comes back as a card in
                  the chat. yes applies it.

Where Python found something in the tab (describe_account's suggestion: a label column that repeats beside a text column that does not, heading
rows the deck drops) a card with the reading it would use and an Apply goes across the top of the account. If the run fails the page shows what
was read and nothing else, as it always has, no comparison with the workbook's tab, and the run's own error has its Try again.

Apply on a card (or typing yes) is the person's, the agent never applies a reading. A proposed reading is read ahead on another thread
(SourceSession.prepare_reading) while the person is looking, so applying it takes no time and no model call. Applying one moves labels only: the
figures and checks stay, a draft is checked again against the new reading, and one that stands is accepted again (the account's other lines
moved, so the rebinding had withdrawn the acceptance). The chat is about the account that is open, and a sentence that names one other account
is about that one. The page shows no language, no "detected" line and
no processing time (bare_page): the language is chosen before the file is processed. While the run writes, the page is busy and typing would
stop it. The model a question goes to is the sidebar's
choice now. The mapping of tabs to accounts and the drawing of the deck are the code that was there. Everything runs on the session in
session_state (agent_run.WORK_KEY), so a reading applied here is the one the whole-book run reads.
"""
from __future__ import annotations

import os
import re
from typing import Any, Callable, Dict, List, Optional

import pandas as pd
import streamlit as st

from .agent_panel import EXPORT_KEY, KEY, _open_work, _show_export, reading_text


THREAD = "ws_chat"          # the one conversation of the page: it stays while the person moves from account to account
FOUND_BY_THE_PAGE = "page"  # a proposal the page itself made from describe_account's suggestion: a card on the tab; yes in the chat does not take it


def workspace_on(session_state: Any) -> bool:
    """The workspace is the page of a single file. A batch of entities and the replayed demo keep the page they had."""
    if not session_state.get("workspace_mode", True) or session_state.get("batch_entity_order"):
        return False
    from .ai_panel import _is_demo_file
    return not _is_demo_file(session_state)


def writing_all(session_state: Any) -> bool:
    """The whole-book run is asked for and has not finished: the page below is busy and typing here would stop it."""
    return bool(session_state.get("ai_run_requested")) and session_state.get("ai_results") is None and not session_state.get("book_error")


def stage(session_state: Any) -> str:
    """'data' until the comments exist, then 'comments'."""
    return "comments" if session_state.get("ai_results") else "data"


def _say(role: str, text: str, account: str = "") -> None:
    st.session_state.setdefault(THREAD, []).append({"role": role, "text": text, "account": account})


def _turn_text(turn: Any, via: str = "") -> str:
    lines: List[str] = []
    if turn.text:
        lines.append(str(turn.text))
    lines += [f"- {u}" for u in turn.unresolved]
    if turn.question:
        lines.append(str(turn.question))
    if (turn.report or {}).get("model_error"):
        lines.append(f"The model did not answer{f' ({via})' if via else ''}: {turn.report['model_error']}")
    elif not turn.ok and turn.stop_reason:
        lines.append(f"(it stopped: {str(turn.stop_reason).replace('_', ' ')})")
    return "\n".join(lines) or "I found nothing to change."


def _k(value: Any) -> Any:
    try:
        return None if value is None or pd.isna(value) else round(float(value) / 1000.0, 1)
    except (TypeError, ValueError):
        return None


def _scrape_rows(df: Any) -> List[Dict[str, Any]]:
    """What was read, as the deck will draw it (千元): the tab's ready-made block when it has one, else the schedule's rows, with the rows
    that share a category grouped under a heading by the deck's own rule."""
    from ..pptx.helpers import _group_plan_rows_by_category
    t = df.attrs.get("presentation_detail_table") or {}
    labels = t.get("period_labels") or {}
    if t.get("rows"):
        periods = list(t.get("periods") or [])
        entries = [{"kind": "data", "label": str(r.get("label")), "values": dict(r.get("values") or {}), "children": r.get("children")} for r in t["rows"]]
        total = t.get("total_row")
    else:
        periods = [c for c in df.columns if re.match(r"^\d{4}-\d{2}-\d{2}$", str(c))]
        rows = [(str(r[df.columns[0]]), {p: r.get(p) for p in periods}) for _, r in df.iterrows()]
        total = None
        entries = [{"kind": "data", "label": a, "values": b} for a, b in rows]
    if not any(e.get("children") for e in entries):
        entries = _group_plan_rows_by_category([{k: v for k, v in e.items() if k != "children"} for e in entries])
    out: List[Dict[str, Any]] = []
    for e in entries:
        kind = e.get("kind")
        head = {"": ("▸ " if kind == "group" else "      " if kind == "grouped" else "") + str(e.get("label"))}
        out.append({**head, **({} if kind == "group" else {labels.get(p, p): _k((e.get("values") or {}).get(p)) for p in periods})})
        for child in e.get("children") or []:
            out.append({"": "      " + str(child.get("label")), **{labels.get(p, p): _k((child.get("values") or {}).get(p)) for p in periods}})
    if total:
        out.append({"": str(total.get("label") or "合计"), **{labels.get(p, p): _k((total.get("values") or {}).get(p)) for p in periods}})
    return out


def _cell(value: Any) -> str:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, float):
        return f"{value:,.2f}".rstrip("0").rstrip(".")
    if isinstance(value, int) and not isinstance(value, bool):
        return f"{value:,}"
    return str(value)


def _read_columns(df: Any) -> List[int]:
    """The columns of the tab the figures were read from (0-based): the period columns of the stage the extraction settled on. A tab that carries
    several stages side by side (management, audited, adjusted...) is read from one of them, often far to the right of what the eye starts on."""
    stage = (df.attrs.get("integrity") or {}).get("effective_stage")
    return sorted({int(c["col_idx"]) for c in (df.attrs.get("normalized_columns") or []) if stage and c.get("stage") == stage and c.get("col_idx") is not None})


def _excel_view(work: Any, df: Any, d: Dict[str, Any]) -> Optional[Any]:
    """The cells of the account's tab as Excel shows them (row numbers, column letters), a window around what was read, the cells of the schedule
    shaded yellow (the rows read, in the columns read) and the ready-made block the deck draws shaded blue. When the figures are read from
    columns beyond the first screen, those columns follow the label columns instead of being out of sight."""
    from ..agent import layout as LY
    sheet, raw = LY._raw_of(work.source, df)
    if raw is None or raw.empty:
        return None
    rows = [int(x) for x in df.get("__source_row_idx", []) if x is not None and not pd.isna(x)]
    lay = d.get("layout_in_force") or {}
    if lay.get("item_col"):                 # rows a reading gave a new label move into the deck's detail table and leave the schedule: they were read all the same
        rows = sorted(set(rows) | set(LY.labels_for(raw, lay)[0]))
    rv = d.get("report_view")
    first = min(rows + ([rv["header_row"] - 1] if rv else []) or [0])
    last = max(rows + ([rv["last_row_read"] - 1] if rv else []) or [0])
    r0 = max(first - 4, 0)
    r1 = min(raw.shape[0], max(last + 8, first + 40), first + 160)
    c1 = min(raw.shape[1], max(16, (LY.index_of(rv["label_col"]) + 8) if rv else 16), 48)
    read = [c for c in _read_columns(df) if c < raw.shape[1]]
    keep = list(range(c1))
    if read and max(read) >= c1:
        keep = sorted(set(range(min(4, raw.shape[1]))) | set(read) | (set(range(LY.index_of(rv["label_col"]), min(LY.index_of(rv["label_col"]) + 8, raw.shape[1]))) if rv else set()))
    view = raw.iloc[r0:r1, keep].map(_cell)
    view.index = [r + 1 for r in range(r0, r1)]
    view.columns = [LY.letter(c) for c in keep]
    shade = pd.DataFrame("", index=view.index, columns=view.columns)
    yellow = [LY.letter(c) for c in keep if c in read or c < 3] if read else list(view.columns[: min(c1, 14)])
    for r in rows:
        if r0 <= r < r1:
            shade.loc[r + 1, yellow] = "background-color: rgba(255, 200, 0, 0.22)"
    if rv:
        c0 = LY.index_of(rv["label_col"])
        blue = [LY.letter(c) for c in keep if c0 <= c < c0 + 8]
        for r in range(rv["header_row"], min(rv["last_row_read"], r1) + 1):
            if r0 < r <= r1:
                shade.loc[r, blue] = "background-color: rgba(70, 150, 255, 0.25)"
    return view.style.apply(lambda _: shade, axis=None)


# ---------------------------------------------------------------------------------------------------------------------------

TABLE_HEIGHT = 300          # the workbook's tab (top left)
READ_HEIGHT = 440           # what was read (bottom left): about twelve rows before it scrolls (a table of 22 rows was shown through a slot of six)
COMMENT_HEIGHT = 300        # the comment (top right) ...
GRID_CHAT_HEIGHT = 380      # ... and the box of messages under it (bottom right): with the line to type in, the right side ends where the left one does
PANES = [5, 3]              # left (the workbook's tab over what was read), right (the comment over the chat)

#: what a person types to take what the agent proposed: no model is asked, the reading the agent prepared is applied
_YES = {"yes", "y", "yep", "yeah", "ok", "okay", "sure", "apply", "applyit", "doit", "go", "goahead", "好", "好的", "好啊", "可以", "行", "是", "是的",
        "係", "对", "對", "确定", "確定", "应用", "應用", "套用", "照做", "就这样", "就這樣"}


def is_yes(text: str) -> bool:
    return re.sub(r"[\s.!！。,，~～]+", "", str(text).strip().lower()) in _YES


def _box(height: int) -> Any:
    """A scrolling box of a fixed height; a Streamlit old enough to have no such container gets a plain one."""
    try:
        return st.container(height=height, border=True)
    except TypeError:
        return st.container()


def _bordered() -> Any:
    """A container with a border; a Streamlit old enough to have none gets a plain one."""
    try:
        return st.container(border=True)
    except TypeError:
        return st.container()


def apply_proposal(work: Any, key: str, session_state: Any) -> bool:
    """Read the tab with what the agent proposed. The workbook was already read that way while the agent was talking (SourceSession.
    prepare_reading), so this takes no model call and, when that finished, no waiting."""
    proposal = work.source.proposals.get(key)
    if not proposal:
        return False
    lay = proposal["layout"]
    accepted = [a for a, c in work.source.candidates.items() if c.accepted]
    try:
        with st.spinner("Applying…"):
            result = work.set_layout(key, lay.get("item_col", ""), lay.get("category_col", ""), bool(lay.get("block_headings")))
    except Exception as exc:                                                # noqa: BLE001
        _say("assistant", f"The reading failed: {type(exc).__name__}: {exc}", key)
        return False
    session_state["layout_overrides"] = dict(work.layout_overrides)
    stands = _accept_again(work, accepted)
    if work.source.candidates:
        session_state["pptx_ready"] = False                 # a deck made before this reading draws the old labels
    _say("assistant", (f"Done. {key} is read with {reading_text(lay)}." + (f" The comment of {', '.join(stands)} stands: its figures did not move."
                                                                          if stands else "")) if result.get("ok")
         else f"The reading failed: {result.get('error')}", key)
    return True


def _accept_again(work: Any, accepted: List[str]) -> List[str]:
    """A reading moves labels and nothing else, but the rebinding that follows it asks again for every draft whose account's other lines moved
    (measured on a real book: 8 lines new and 8 gone in one account, its draft kept and verified, its acceptance withdrawn). The person who
    just applied the reading has seen exactly that: a draft that is still valid is accepted again, one that is not stays as the rebinding left it."""
    again: List[str] = []
    for account in accepted:
        candidate = work.source.candidates.get(account)
        if candidate is not None and not candidate.accepted and not candidate.invalid_reason and work.accept(account):
            again.append(account)
    return again


def _proposal(work: Any, key: str, session_state: Any, in_chat: bool = True) -> None:
    """A reading proposed for an account, as a card: in the chat above the line the person types in (the agent proposed it), or on the account's
    tab in step 2 (Python found it: the words and Apply on one line, what changes under them). Apply (or typing yes in the chat) is the person's;
    typing something else leaves it."""
    proposal = work.source.proposals.get(key)
    if not proposal or (proposal.get("found_by") == FOUND_BY_THE_PAGE) != (not in_chat):         # a reading is a card in one place: the tab (the page found it) or the chat (the agent did)
        return
    lay = proposal["layout"]
    words = (f"**{key}**: read the tab with {reading_text(lay)}. " if in_chat else f"**A different reading of this tab:** {reading_text(lay)}. ") + \
        f"{proposal['rows_relabelled']} rows get a new label, {proposal['headings']} heading(s) in the deck, the figures stay."
    shown = proposal["preview"][:4 if in_chat else 3]
    # the Excel row leads the first column: a column of its own took a third of the width
    rows = ([{"would be": f"{x['excel_row']} · {x['becomes']}"} for x in shown] if in_chat
            else [{"now": f"{x['excel_row']} · {x.get('was') or ''}", "would be": x["becomes"]} for x in shown])

    def table() -> None:
        st.dataframe(rows, use_container_width=True, hide_index=True, height=38 + 35 * len(rows))

    with (st.chat_message("assistant") if in_chat else _bordered()):
        if in_chat:
            st.markdown(words)
            table()
            apply = st.button("Apply", key=f"ws_apply_{key}")
        else:
            left, right = st.columns([6, 1])
            left.markdown(words)
            apply = right.button("Apply", key=f"ws_apply_{key}", use_container_width=True)
            table()
        if apply:
            apply_proposal(work, key, session_state)
            st.rerun()


def _comment(work: Any, key: str) -> None:
    view = next((v for v in work.candidates_view() if v["account"] == key), None)
    if view is None:
        st.caption("No comment was written for this account. Tell the agent what to write.")
        return
    st.markdown(view["text"])
    v = view["verification"]
    st.caption(f"{v['verified']} verified, {v['inference']} inference, {v['failed']} failed, {v['unverified']} unverified"
               + (f" · {view['invalid_reason']}" if view["invalid_reason"] else ""))
    candidate = work.source.candidates.get(key)
    for verdict in (candidate.outcome.get("verdicts") if candidate else None) or []:
        if verdict.get("verdict") in ("failed", "unverified"):
            finding = next((f for f in verdict.get("findings") or [] if f.get("severity") in ("failed", "review")), {})
            st.warning(f"Refused: {verdict.get('text')}  \n{finding.get('message') or verdict.get('verdict')}")


def _scrape(df: Any, height: int = TABLE_HEIGHT) -> None:
    rows = _scrape_rows(df)
    if rows:
        try:                                # the label column wide enough to read a counterparty's name (column_config: Streamlit 1.23 on)
            config = {"": st.column_config.TextColumn("", width="medium")}
        except AttributeError:
            config = None
        shown = pd.DataFrame(rows).style.format(lambda v: f"{v:,.1f}".rstrip("0").rstrip(".") if isinstance(v, (int, float)) else v, na_rep=" ")   # a heading row has no figure: blank, not None
        height = min(height, 42 + 35 * len(rows))                       # a short table is as tall as its rows, not padded with blank ones
        st.dataframe(shown, use_container_width=True, height=height, hide_index=True, **({"column_config": config} if config else {}))


def _digest(work: Any, key: str) -> Any:
    candidate = work.source.candidates.get(key)
    return (candidate.claims_digest, bool(candidate.accepted)) if candidate else None


def _via(work: Any) -> str:
    """Which model a question went to, for the line that says it did not answer (never a key)."""
    return f"{getattr(work, 'model_type', '') or 'agent.models.primary'} / {getattr(work, 'model_name', '') or 'default model'}"


#: a sentence about the workbook's tab (what was read) and not about the wording: it goes to the agent as a question, where a different reading can
#: come back as a card. A heuristic that fails harmlessly: an edit is checked by the verifier before it replaces anything, a question changes nothing.
_ABOUT_THE_TAB = re.compile(r"excel|\bcolumns?\b|\brows?\b|\bheadings?\b|\bheaders?\b|categor|counterpart|schedule|欄|栏|表格|工作表|標題行|标题行|表頭|表头|分組|分组|客商", re.I)
_ABOUT_THE_WORDING = re.compile(r"comment|sentence|paragraph|wording|shorter|longer|rewrite|concise|tone|評論|评论|句子|段落|措辭|措辞|語氣|语气|精簡|精简|縮短|缩短|改寫|改写", re.I)


def about_the_tab(text: str) -> bool:
    return bool(_ABOUT_THE_TAB.search(text)) and not _ABOUT_THE_WORDING.search(text)


def _reply(work: Any, key: str, text: str) -> str:
    """What the agent answers in step 3 (key is the account the sentence is about). A statement is an instruction for that account's comment: the
    agent rewrites the paragraph from the evidence it has, the verifier checks it, and only a paragraph that passes replaces the comment. A sentence
    that ends with a question mark, or is about the workbook's tab, is a question: a different reading comes back as a proposal."""
    if text.strip().endswith(("?", "？")) or about_the_tab(text):
        return _turn_text(work.ask(f"[{key}] {text}"), _via(work))
    before = _digest(work, key)
    turn = work.edit(text, key, accept=True)
    after = _digest(work, key)
    if after is not None and after != before and after[1]:
        return f"Changed. The comment of {key} is the new one." + "".join(f"\n- {u}" for u in turn.unresolved)
    return _turn_text(turn, _via(work)) + "\n\nThe comment stays as it was."


def _named(text: str, accounts: List[str]) -> List[str]:
    """The accounts a sentence names, a name inside a longer name that is also named left out."""
    def in_text(a: str) -> bool:
        if a.isascii():                           # AR is not in WARN, FA is not in FAIR
            return re.search(r"(?<![A-Za-z0-9])" + re.escape(a) + r"(?![A-Za-z0-9])", text) is not None
        return a in text
    hits = [a for a in accounts if a and in_text(a)]
    return [a for a in hits if not any(a != b and a in b for b in hits)]


def _follow_model_choice(work: Any, session_state: Any) -> None:
    """The model the sidebar names now, and the key config.yml holds now, are what the next question goes to. The session was opened with the
    model the sidebar named at that time, and kept the client it built at the first question (key included): a person who changed the dropdown
    or put a new key in config.yml after a refusal went on asking with the old ones (three refusals in 16 minutes, one identical error text),
    while the whole-book run, which opens its own session, used the new ones. agent.models in config.yml, when it names a primary model, wins
    as it does in open_book."""
    if getattr(work, "model", None) is not None:
        return
    clients = getattr(work, "_clients", None)
    if isinstance(clients, dict):
        clients.clear()                                         # built again from config.yml as it is now (a few milliseconds)
    from ..agent import flag as F
    try:
        if F.role_config(getattr(work, "config", None), "primary").get("provider"):
            return
    except Exception:                                                       # noqa: BLE001
        return
    work.model_type = session_state.get("model_type", "local") or "local"
    work.model_name = session_state.get("model_name")


def _chat(work: Any, accounts: List[str], current: str, session_state: Any, height: int = GRID_CHAT_HEIGHT) -> None:
    """The one chat room of step 3, under the comment: the messages in a box that scrolls, a card for each reading the agent proposed (any
    account), one line to type in. It stays as the person moves between accounts. `current` is the account that is open, always known, and
    a sentence is about it unless it names exactly one other account."""
    st.caption(f"Agent · {current}")
    waiting = [a for a in accounts if a in work.source.proposals and work.source.proposals[a].get("found_by") != FOUND_BY_THE_PAGE]    # the agent's
    with _box(height):
        if not st.session_state.get(THREAD) and not waiting:             # an empty room says what it is for
            st.caption(f"Ask about a figure, or tell me what to change in the comment of {current}. To talk about another account, open it or name it.")
        for message in st.session_state.get(THREAD, [])[-24:]:
            with st.chat_message(message["role"]):
                st.markdown((f"**{message['account']}** · " if message["role"] == "user" and message.get("account") else "") + message["text"])
        for account in waiting:                              # the readings still waiting, last in the room where the person is looking
            _proposal(work, account, session_state)
    text = st.chat_input("yes to apply, or tell the agent what to change" if waiting else "Tell the agent what to change, or ask", key="ws_input")
    if not text:
        return
    named = _named(text, accounts)
    about = named[0] if len(named) == 1 else current
    _say("user", text, about)
    if waiting and is_yes(text):
        target = about if about in waiting else waiting[0] if len(waiting) == 1 else ""
        if target:
            apply_proposal(work, target, session_state)
        else:
            _say("assistant", "Readings wait for " + ", ".join(waiting) + ". Press Apply on the one you mean, or say its name.")
        st.rerun()
        return
    _follow_model_choice(work, session_state)
    try:
        with st.spinner("The agent is working on it…"):
            _say("assistant", _reply(work, about, text), about)
        session_state["pptx_ready"] = False
    except Exception as exc:                                                # noqa: BLE001
        _say("assistant", f"I could not run ({_via(work)}): {type(exc).__name__}: {exc}", about)
    st.rerun()


def _detect(work: Any, key: str, d: Dict[str, Any], ahead: bool) -> None:
    """Python looks at the tab (describe_account's suggestion, no model): where it finds a label column that repeats beside a text column that
    does not, or heading rows the deck drops, it keeps the reading it would use as the account's proposal, for the card on the tab. `ahead` is
    the tab the person has open: only that one is read ahead on another thread, so a Streamlit that draws every tab does not start one per account."""
    if d.get("layout_in_force") or key in work.source.proposals or not d.get("suggestion"):
        return
    s = d["suggestion"]
    args = (key, s.get("item_col", ""), s.get("category_col", ""), bool(s.get("block_headings")))
    try:
        if ahead:
            work.propose_layout(*args)
        else:
            from ..agent import layout as LY
            proposal = LY.propose_layout(work.source, *args)
            work.source.proposals[proposal["account"]] = proposal
        work.source.proposals.get(key, {})["found_by"] = FOUND_BY_THE_PAGE
    except Exception:                                                       # noqa: BLE001 -- a tab that cannot be read again has nothing to propose
        return


def _described(work: Any, key: str) -> Optional[Dict[str, Any]]:
    from ..agent import layout as LY
    try:
        return LY.describe_account(work.source, key, rows=200)
    except Exception as exc:                                                # noqa: BLE001
        st.warning(f"{type(exc).__name__}: {exc}")
        return None


def _card(work: Any, key: str, d: Dict[str, Any], session_state: Any, ahead: bool) -> None:
    """What Python found in the tab, as a card with Apply (nothing at all when it found nothing)."""
    _detect(work, key, d, ahead)
    _proposal(work, key, session_state, in_chat=False)


def _original(work: Any, key: str, d: Dict[str, Any], height: int) -> None:
    """The workbook's own tab, the rows and columns that were read shaded."""
    rv = d.get("report_view")
    st.caption(f"Excel · {d['sheet']} · 🟨 read" + (" · 🟦 table" if rv else ""))
    view = _excel_view(work, work.source.dfs[key], d)
    if view is not None:
        st.dataframe(view, use_container_width=True, height=height)


def _read_table(work: Any, key: str, d: Dict[str, Any], height: int, session_state: Any) -> None:
    """What was read, as the deck will draw it, and the Undo of a reading in force."""
    tie = d.get("tie") or {}
    rv = d.get("report_view")
    # only the good news: the check adds every row, so a schedule that carries its own subtotal rows "differs" (6 of 26 tabs of one book, 长期借款
    # by exactly its total) although what the deck draws is right
    notes = ["✓ adds up" if tie.get("ties") else ""]
    if d["repeated_labels"]:
        notes.append(f"⚠ {len(d['repeated_labels'])} label(s) on several rows")
    if rv and rv["headings_in_the_source"] and not (d.get("layout_in_force") or {}).get("block_headings"):
        notes.append(f"⚠ {rv['headings_in_the_source']} heading row(s) not shown")
    st.caption(" · ".join(["Read (千元)"] + [n for n in notes if n]))
    _scrape(work.source.dfs[key], height)
    if d.get("layout_in_force") and st.button("Undo the new reading of this tab", key=f"ws_undo_{key}"):
        work.clear_layout(key)
        session_state["layout_overrides"] = dict(work.layout_overrides)
        st.rerun()


def _tab_grid(work: Any, key: str, accounts: List[str], current: str, session_state: Any) -> None:
    """One account of the review, four panes: the workbook's tab (top left), what was read from it (bottom left), the comment (top right) and the
    chat with the agent (bottom right). What Python found in the tab is a card across the top, over the four. Only the open account is drawn, so
    the chat in it is the one chat of the page."""
    d = _described(work, key)
    if d is None:
        return
    _card(work, key, d, session_state, ahead=True)
    left, right = st.columns(PANES)
    with left:
        _original(work, key, d, TABLE_HEIGHT)
        _read_table(work, key, d, READ_HEIGHT, session_state)
    with right:
        st.caption("Comment")
        with _box(COMMENT_HEIGHT):
            _comment(work, key)
        _chat(work, accounts, current, session_state, GRID_CHAT_HEIGHT)


def _data_view(work: Any, key: str, session_state: Any) -> None:
    """One account when the run failed: what Python found, and what was read, as the page has always shown it, no comparison with the
    workbook's tab, no comment and no agent."""
    d = _described(work, key)
    if d is None:
        return
    _card(work, key, d, session_state, ahead=True)
    _read_table(work, key, d, READ_HEIGHT, session_state)


def _statements(work: Any, accounts: List[str]) -> List[Any]:
    """[(BS, its accounts), (IS, its accounts)], an account in the order of the book; a tab that is neither (the evidence of an account says what
    it is) goes under Other."""
    found: Dict[str, List[str]] = {"BS": [], "IS": [], "Other": []}
    for a in accounts:
        statement = str(getattr(work.source.contracts.get(a), "statement_type", "") or "").strip().upper()
        found[statement if statement in ("BS", "IS") else "Other"].append(a)
    return [(name, items) for name, items in found.items() if items]


_RADIO_AS_TABS = """<style>
div[class*="st-key-ws_stmt"] label:has(input:checked), div[class*="st-key-ws_acct_"] label:has(input:checked)
{background: rgba(255, 75, 75, 0.14); border-radius: 0.4rem; font-weight: 600;}
div[class*="st-key-ws_stmt"] label, div[class*="st-key-ws_acct_"] label {padding: 0.1rem 0.5rem;}
</style>"""


def _choose(work: Any, accounts: List[str], session_state: Any) -> str:
    """BS or IS, then the account: two rows of radio buttons, the chosen one marked. A radio and not st.tabs, so the page knows which account is
    open on any Streamlit and the agent never has to ask. What a layer was left on is kept while the person looks at the other one."""
    groups = _statements(work, accounts)
    names = [g for g, _ in groups]
    opened = session_state.get("ws_tab")                       # where the person was (a page that was shown before, or a test that says so)
    opened = opened if opened in accounts else accounts[0]
    for name, items in groups:
        if session_state.get(f"ws_acct_{name}") not in items:
            session_state[f"ws_acct_{name}"] = opened if opened in items else items[0]
    if session_state.get("ws_stmt") not in names:
        session_state["ws_stmt"] = next(g for g, items in groups if opened in items)
    st.markdown(_RADIO_AS_TABS, unsafe_allow_html=True)
    if len(groups) > 1:
        st.radio("Statement", names, horizontal=True, key="ws_stmt", label_visibility="collapsed")
    items = dict(groups)[session_state["ws_stmt"]]
    st.radio("Account", items, horizontal=True, key=f"ws_acct_{session_state['ws_stmt']}", label_visibility="collapsed")
    current = session_state[f"ws_acct_{session_state['ws_stmt']}"]
    session_state["ws_tab"] = current
    return current


def bare_page(session_state: Any) -> bool:
    """The page of the workspace shows no language selector, no "Detected: ..." line and no processing time: the language is chosen before the
    file is processed, and what the page is for is the comments and the data."""
    return workspace_on(session_state)


def render_workspace(session_state: Any, factory: Optional[Callable[[Any], Any]] = None) -> None:
    if not session_state.get("temp_path") or not os.path.exists(str(session_state.get("temp_path"))):
        return
    if writing_all(session_state):
        return                       # the run's own progress bar is the only thing on the page; the review opens when it is done (a click now would stop the run)
    work = session_state.get(KEY)
    if work is None:
        if session_state.get("workspace_error"):
            st.error(session_state["workspace_error"])
            if st.button("Try again", key="ws_retry"):
                session_state.pop("workspace_error", None)
                st.rerun()
            return
        try:
            with st.spinner("Reading the workbook for the agent…"):
                session_state[KEY] = work = (factory or _open_work)(session_state)
        except Exception as exc:                                            # noqa: BLE001
            session_state["workspace_error"] = f"{type(exc).__name__}: {exc}"
            st.rerun()
            return
    work.source.prefetch_readings = True                    # a person is waiting here: a proposed reading is read ahead (SourceSession.prepare_reading)
    accounts = [k for k in work.source.contracts if k in work.source.dfs]
    if not accounts:
        st.info("The agent found no account to work on in this workbook.")
        return

    comments = stage(session_state) == "comments"
    if comments:
        words, ok = st.columns([5, 2])
        words.markdown("**Review**")
        if ok.button("Make the deck", type="primary", key="ws_ok", use_container_width=True,
                     help="Puts the comments that are accepted now into the deck and checks the slides. It can be pressed at any time."):
            with st.spinner("Writing the deck and checking the slides…"):
                session_state[EXPORT_KEY] = work.export()
            st.rerun()
        decision = session_state.get("delivery_decision")
        if decision and decision.get("status") != "ready" and not session_state.get(EXPORT_KEY):     # what the run found, until a deck made now replaces it
            from ..delivery import DeliveryDecision, banner
            (st.error if decision.get("status") == "blocked" else st.warning)(banner(DeliveryDecision.from_dict(decision), limit=3).replace("\n", "  \n"))
        _show_export(session_state.get(EXPORT_KEY))
    else:
        st.markdown("**Data**")

    current = _choose(work, accounts, session_state)
    if comments:
        _tab_grid(work, current, accounts, current, session_state)
    else:
        _data_view(work, current, session_state)                    # the run failed: what was read, no agent
