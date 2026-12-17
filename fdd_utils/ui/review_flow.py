"""The workspace of a single file. Processing the file starts the comments of every account by itself (a paid run, the page shows its progress);
when it is done the page is one review, two layers to choose the account (BS or IS, then the account), and one button, Make the deck (in the agent's
window, where the person is working), that writes the deck from what is accepted at that moment. The account is chosen with radio buttons and not st.tabs, so the page always knows which account is
open, on any Streamlit (st.tabs says so only in a recent release; where it does not, the agent asked "Which account?" and forgot what it was asked).
An account is three panes, the chat the whole height of the right side:

    top left      the workbook's own tab, the rows and columns that were read shaded, from the heading of the block (the title, the stage and the
                  dates over the figures) down past the last row read; over it what the check says about the reading, under it the Undo of a
                  reading in force. There is no second table of what was read: the workbook's tab says more
    bottom left   the comment, one box the width of the left side (the chat is not counted). When the agent has written a new one it is two boxes
                  side by side, the previous one and the new one, with Keep and Abandon under them; either button puts the page back to one box
    right         the chat with the agent, one for the page, across accounts. A statement is an edit of that account's comment: the agent writes
                  a new one from the evidence, the verifier checks it, and one that passes is put beside the previous comment, never over it. A
                  sentence ending in a question mark, or one about the workbook's tab, is a question, and a reading the agent proposes comes back
                  as a card in the chat. yes applies it. What is typed is answered inside the box of messages (the spinner is there too).

The delivery decision is not a banner of reasons over the page and has no line of its own on it: an account with a problem is tinted and marked on its
button (🔴 blocked, 🟠 to review; the statement above it too) and says where the problem is inside its own account (Comment, A sentence, A figure),
and a note that says nothing is wrong (the workbook gives no ageing, a note to check) is one quiet line inside the account and marks nothing. What is
about the deck as a whole (no account) stays in the deck's .delivery.json. Where Python found something in the tab (describe_account's suggestion: a label column that repeats beside a text column that does not, heading
rows the deck drops) a card with the reading it would use and an Apply goes across the top of the account. If the run fails the page shows what
was read (the workbook's tab, shaded) and nothing else, and the run's own error has its Try again.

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

import contextlib
import os
import re
import time
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

from . import bottom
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


def _say(role: str, text: str, account: str = "", **extra: Any) -> None:
    st.session_state.setdefault(THREAD, []).append({"role": role, "text": text, "account": account, **extra})


def _turn_text(turn: Any, via: str = "") -> str:
    lines: List[str] = []
    if turn.text:
        lines.append(str(turn.text))
    lines += [f"- {u}" for u in turn.unresolved]
    if turn.question:
        lines.append(str(turn.question))
    from ..agent.chat_lookup import rejection_text, trace_text
    # an answer that carries an explanation (agent.harness "explain") says what the person asked; the refusals of the model's own earlier tries and the list of reads
    # under it were the other half of a long bubble (2026-12-09, a review of the fourth run)
    explained = bool((turn.report or {}).get("explained"))
    if not explained:
        lines += [rejection_text(d) for d in (turn.report or {}).get("rejected_sentences") or []]
    trace = "" if explained else trace_text((turn.report or {}).get("source_reads") or [])
    if trace:
        lines.append(trace)
    if (turn.report or {}).get("model_error"):
        lines.append(f"The model did not answer{f' ({via})' if via else ''}: {turn.report['model_error']}")
    elif not turn.ok and turn.stop_reason:
        lines.append(f"(it stopped: {str(turn.stop_reason).replace('_', ' ')})")
    return "\n".join(lines) or "I found nothing to change."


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
    """The cells of the account's tab as Excel shows them (row numbers, column letters), the whole tab from its first row (to EXCEL_ROWS rows and
    EXCEL_COLUMNS columns, and always to the last row and the columns that were read), the cells of the schedule shaded yellow (the rows read, in
    the columns read) and the ready-made block the deck draws shaded blue. An earlier version showed a window around what was read and skipped
    the columns between the labels and the columns read: the person asked for the tab itself, a fuller one."""
    from ..agent import layout as LY
    sheet, raw = LY._raw_of(work.source, df)
    if raw is None or raw.empty:
        return None
    rows = [int(x) for x in df.get("__source_row_idx", []) if x is not None and not pd.isna(x)]
    lay = d.get("layout_in_force") or {}
    if lay.get("item_col"):                 # rows a reading gave a new label move into the deck's detail table and leave the schedule: they were read all the same
        rows = sorted(set(rows) | set(LY.labels_for(raw, lay)[0]))
    rv = d.get("report_view")
    last = max(rows + ([rv["last_row_read"] - 1] if rv else []) or [0])
    r0 = 0
    r1 = min(raw.shape[0], max(last + 20, EXCEL_ROWS))
    read = [c for c in _read_columns(df) if c < raw.shape[1]]
    c1 = min(raw.shape[1], EXCEL_COLUMNS)
    keep = sorted(set(range(c1)) | set(read) | (set(range(LY.index_of(rv["label_col"]), min(LY.index_of(rv["label_col"]) + 8, raw.shape[1]))) if rv else set()))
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

TABLE_HEIGHT = 390          # the account's table (top left), or the workbook's tab when Raw Excel is on
EXCEL_ROWS = 400            # the workbook's tab is shown whole to this many rows (more when what was read is lower down), from its first row
EXCEL_COLUMNS = 60          # ... and to this many columns (more when what was read is further right)
COMMENT_HEIGHT = 220        # the comment, or each of the previous and the new one (bottom left)
#: the box of messages (right): with the line to type in, the right side ends about where the left one does. 2026-12-09: the left side is now the caption row,
#: the table, the comment and ONE row under it (the counts and Edit); what could change its height (the reasons, the refused sentences) is a closed expander
#: under that row, outside both columns' bottoms. The right side is the header row, this box and the line to type in. The arithmetic puts the two within a few
#: pixels; the exact figure depends on the Streamlit version's gaps, so it is a value to read off a photo of the page, not to derive.
GRID_CHAT_HEIGHT = 592
PENDING = "ws_pending"      # {account: {"candidate": the new draft, "previous": the draft it would replace or None}}: written by the agent, not yet kept
PANES = [5, 3]              # left (the workbook's tab over the comment), right (the chat)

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
    (session_state.get(PENDING) or {}).pop(key, None)       # a draft written against the old reading is not offered against the new one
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


def _auto(work: Any, key: str, session_state: Any) -> bool:
    """agent.harness "autoapply": a reading proposed for `key` is applied here without a press of Apply when harness.autoapply says it can be (it moves
    labels only, the tab ties) and is taken back by it when a total moved. The chat says which. True when the page must be drawn again."""
    from ..agent import harness as HN
    if not HN.on(work.source, "autoapply") or key not in work.source.proposals:
        return False
    lay = dict(work.source.proposals[key].get("layout") or {})
    accepted = [a for a, c in work.source.candidates.items() if c.accepted]
    with st.spinner("Reading the tab…"):
        result = HN.autoapply(work, key)
    if result.get("applied"):
        (session_state.get(PENDING) or {}).pop(key, None)
        session_state["layout_overrides"] = dict(work.layout_overrides)
        stands = _accept_again(work, accepted)
        if work.source.candidates:
            session_state["pptx_ready"] = False
        _say("assistant", f"I read {key} with {reading_text(lay)}: {result.get('rows')} rows get a new label, the figures and the totals did not move."
             + (f" The comment of {', '.join(stands)} stands." if stands else "") + " Take it back from the tab if it is not what you want.", key)
        return True
    if result.get("reverted"):
        _say("assistant", f"I tried to read {key} with {reading_text(lay)} and put it back: the total of {', '.join(result.get('moved') or [])} moved. "
             "It stays as it was read.", key)
        return True
    return False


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


def _coloured(text: str, candidate: Any) -> str:
    """The comment with each sentence the verifier refused in red, and each it could not check or that is the agent's own inference (a cause the notes do
    not state, offered as a possibility) in orange, where it stands in the paragraph: as the deck colours them. Run again on every draft the agent writes,
    before and after Keep."""
    from ..agent.export import kept_claims
    kept = set(kept_claims(candidate)) if candidate else set()                  # a sentence the person kept against the verifier is orange, as in the deck
    for n, verdict in enumerate((candidate.outcome.get("verdicts") if candidate else None) or []):
        colour = {"failed": "red", "unverified": "orange", "verified_inference": "orange"}.get(verdict.get("verdict"))
        if colour == "red" and n in kept:
            colour = "orange"
        sentence = str(verdict.get("text") or "").strip()
        if colour and sentence and sentence in text and "\n" not in sentence:
            text = text.replace(sentence, f":{colour}[{sentence.replace(chr(92), chr(92) * 2).replace('[', chr(92) + '[').replace(']', chr(92) + ']')}]", 1)
    return text


def _columns(spec: Any) -> Any:
    """st.columns with the cells centred on one line; a Streamlit old enough to have no vertical_alignment gets the plain row."""
    try:
        return st.columns(spec, vertical_alignment="center")
    except TypeError:
        return st.columns(spec)


def _counts_text(view: Dict[str, Any], compact: bool = False) -> str:
    v = view["verification"]
    if compact:                                   # the line under the comment: only what the person has to weigh, then what the colours mean
        parts = [f"{v['verified']} verified"] + [f"{v[k]} {name}" for k, name in (("inference", "inference"), ("failed", "failed"), ("unverified", "unverified")) if v[k]]
        legend = " · :red[red] refused, :orange[orange] not checked" if v["failed"] or v["unverified"] or v["inference"] else ""
        return " · ".join(parts) + legend + (f" · {view['invalid_reason']}" if view["invalid_reason"] else "")
    return (f"{v['verified']} verified, {v['inference']} inference, {v['failed']} failed, {v['unverified']} unverified"
            + (f" · {view['invalid_reason']}" if view["invalid_reason"] else ""))


def _comment(work: Any, key: str, counts: bool = True, refused: bool = True) -> Optional[Dict[str, Any]]:
    """The comment as it stands. `counts` and `refused` are drawn under it by the caller where the page puts them elsewhere (the counts in the line under
    the box, the refused sentences in the closed expander under that line); a page that has no such place draws them here."""
    view = next((v for v in work.candidates_view() if v["account"] == key), None)
    if view is None:
        st.caption("No comment was written for this account. Tell the agent what to write.")
        return None
    candidate = work.source.candidates.get(key)
    st.markdown(_coloured(view["text"], candidate))
    if counts:
        st.caption(_counts_text(view))
    if refused:
        _refused(candidate)
    return view


def _refused_details(candidate: Any) -> List[Dict[str, Any]]:
    """Each sentence the verifier refused or could not check, with what it found."""
    from ..agent.chat_lookup import rejected_details
    return rejected_details((candidate.outcome.get("verdicts") if candidate else None) or [], getattr(candidate, "claims", None))


def _refused(candidate: Any) -> None:
    from ..agent.chat_lookup import rejection_text
    for detail in _refused_details(candidate):
        st.warning(f"Refused: {detail['text']}\n" + rejection_text(detail))


def _new_comment(candidate: Any, previous: Any = None, refused: bool = True) -> None:
    """The draft the agent has just written, as _comment shows the one that stands."""
    from ..ai import claims as cl
    from collections import Counter
    st.markdown(_coloured(cl.render_claims(candidate.claims), candidate))
    n = Counter(v.get("verdict") for v in candidate.outcome.get("verdicts") or [])
    st.caption(f"{n.get('verified', 0)} verified, {n.get('verified_inference', 0)} inference, {n.get('failed', 0)} failed, {n.get('unverified', 0)} unverified")
    if refused:
        _refused(candidate)


def _override(candidate: Any) -> None:
    """The person keeps a comment the verifier objects to. The record is the one a lead model's overrule leaves (review.lead_accepted and overruled), so the
    draft can be accepted, the deck marks the sentences and the delivery decision says that the person kept them against which finding."""
    verdicts = candidate.outcome.get("verdicts") or []
    overruled = [{"claim": n, "why": "kept by the person", "verifier": sorted({f.get("code") for f in v.get("findings") or [] if f.get("severity") in ("failed", "review")})}
                 for n, v in enumerate(verdicts) if v.get("verdict") not in ("verified", "verified_inference")]
    candidate.review = {"status": "kept_by_person", "lead_accepted": True, "overruled": overruled, "human": [], "open": [], "objections": []}
    candidate.flags = list(candidate.flags or []) + [{"kind": "verifier_overruled", "claim": o["claim"], "why": o["why"], "text": ",".join(o["verifier"])} for o in overruled]


def _keep(work: Any, key: str, session_state: Any) -> None:
    """The new comment replaces the previous one and is accepted: the person has read the two side by side and said so."""
    pending = (session_state.get(PENDING) or {}).pop(key, None)
    if not pending:
        return
    if not pending["candidate"].validated:
        _override(pending["candidate"])
    work.source.candidates[key] = pending["candidate"]
    if work.accept(key):
        session_state["pptx_ready"] = False
        _say("assistant", f"Kept. The comment of {key} is the new one." + (" The sentences the verifier objected to stay marked in the deck." if pending["candidate"].review.get("overruled") else ""), key)
        return
    if pending.get("previous") is not None:                              # the workbook was read again since: what was written against the old reading no longer stands
        work.source.candidates[key] = pending["previous"]
    else:
        work.source.candidates.pop(key, None)
    _say("assistant", f"The new comment of {key} was written against an earlier reading of the workbook and no longer stands. The previous one is back. Ask again.", key)


def _abandon(key: str, session_state: Any) -> None:
    if (session_state.get(PENDING) or {}).pop(key, None):
        _say("assistant", f"Abandoned. The comment of {key} is as it was.", key)


def _comments(work: Any, key: str, session_state: Any, height: int = COMMENT_HEIGHT) -> None:
    """The comment: one box the width of the left side; two side by side, the previous and the new, with Keep and Abandon when the agent has
    written a new one. Either button puts it back to one. Under the one box a single line holds the counts and the colour key on the left and Edit
    (and Undo) on the right: before 2026-12-09 Edit was a row of its own over the box and the refused sentences were inside it, which took about 50
    pixels and kept the left side from ending where the chat does. The refused sentences are in the closed expander under that line (_issues)."""
    pending = (session_state.get(PENDING) or {}).get(key)
    if not pending:
        editing = session_state.get("ws_editing") == key
        undo = key in (session_state.get(BEFORE_EDIT) or {})
        if not editing:
            with _box(height):
                view = _comment(work, key, counts=False, refused=False)
            row = _columns([6, 1.3, 1.6] if undo else [6, 1.3])
            if view is not None:
                row[0].caption(_counts_text(view, compact=True))
            if row[1].button("✎ Edit", key=f"ws_edit_{key}", use_container_width=True, help="Write the comment yourself. When you save it the agent checks it against "
                                                                                          "the evidence and says whether there is a problem; your text is the comment."):
                session_state["ws_editing"] = key
                session_state.pop(f"ws_text_{key}", None)
                st.rerun()
            if undo and row[2].button("↩ Undo edit", key=f"ws_undo_edit_{key}", use_container_width=True, help="Put the comment back as it was before your edit."):
                _undo_edit(work, key, session_state)
                st.rerun()
            return
        st.caption("Comment · your text: when you save, the agent checks it against the evidence and tells you if anything does not hold up")
        mine = st.text_area("Your text", value=_current_text(work, key), key=f"ws_text_{key}", height=height, label_visibility="collapsed")
        save, cancel, _rest = st.columns([2.2, 1, 4])
        if save.button("Save", type="primary", key=f"ws_save_{key}", use_container_width=True, disabled=not mine.strip()):
            if mine.strip() == _current_text(work, key).strip():
                session_state.pop("ws_editing", None)
                st.rerun()
            _adopt(work, key, mine, session_state)
        if cancel.button("Cancel", key=f"ws_cancel_{key}", use_container_width=True):
            session_state.pop("ws_editing", None)
            st.rerun()
        return
    head = st.columns([4, 1, 1.5, 1.5])                    # the half of the left box, then the half of the right one: New, Keep, Abandon
    head[0].caption("Previous")
    head[1].caption("New")
    anyway = not pending["candidate"].validated
    if head[2].button("Keep anyway" if anyway else "Keep", type="primary", key=f"ws_keep_{key}", use_container_width=True,
                      help=("The verifier objects to sentences of the new comment (red or orange). Keep it all the same: it replaces the previous one, and the deck marks those sentences."
                            if anyway else "The new comment replaces the previous one and is accepted.")):
        _keep(work, key, session_state)
        st.rerun()
    if head[3].button("Abandon", key=f"ws_abandon_{key}", use_container_width=True, help="The previous comment stays."):
        _abandon(key, session_state)
        st.rerun()
    before, after = st.columns(2)
    with before:
        with _box(height):
            _comment(work, key, refused=False)
    with after:
        with _box(height):
            _new_comment(pending["candidate"], pending.get("previous"), refused=False)


def _digest(work: Any, key: str) -> Any:
    candidate = work.source.candidates.get(key)
    return (candidate.claims_digest, bool(candidate.accepted)) if candidate else None


def _via(work: Any) -> str:
    """Which model a question went to, for the line that says it did not answer (never a key)."""
    return f"{getattr(work, 'model_type', '') or 'agent.models.primary'} / {getattr(work, 'model_name', '') or 'default model'}"


TRIES = 3                   # a question the model did not answer (the provider refused or did not reply) is asked again, up to this many times in all


INTENT_SYSTEM = (
    "You read what a person typed to the agent that helps them review ONE account of a financial due diligence report, and decide what they mean.\n"
    "You are given their message, the conversation so far about this account, and what the page shows them (the comment's sentences the verifier\n"
    "refused or could not check, the problems found with the account). Resolve what they refer to (\"the second sentence\", \"that\", \"it\", \"the\n"
    "loan\", \"yes\") from the conversation and the page.\n"
    "intent is one of:\n"
    "  edit      they want the comment changed: rewrite, shorten, add a view or a point, remove a sentence, correct a statement, emphasise something.\n"
    "  question  they ask about a figure, a reason, or where something is in the workbook; nothing is to be changed.\n"
    "  reading   they talk about how the workbook's tab was read: a column, a row, a heading, a category, a counterparty's grouping.\n"
    "  apply     only when A READING IS WAITING is shown: they accept the reading the agent proposed (yes, ok, apply it, do that: in any words or\n"
    "            language), and say nothing else that asks for something more.\n"
    "Questions and requests to investigate/check a rejected sentence default to read-only investigation, not a rewrite.\n"
    "An acknowledgement after the agent's offer to investigate means investigate now (a question), not accept a reading or change a comment.\n"
    "  clarify   you cannot tell what they want or which sentence or figure they mean: ask ONE short question, offering the two likeliest readings.\n"
    "instruction: for edit, question and reading, their request restated so that it stands on its own, with what they referred to named (quote the\n"
    "sentence); in their language. ask: for clarify, the question, in their language.\n"
    "rejected: true when the message is about a sentence the verifier refused or could not check (why, what to check, how to fix it), otherwise false.\n"
    'Reply with exactly one JSON object: {"intent": "edit" | "question" | "reading" | "apply" | "clarify", "instruction": "...", "ask": "...", "rejected": true | false}.'
)


def _context_for(work: Any, key: str, session_state: Any, accounts: Optional[List[str]] = None) -> str:
    """What the person is looking at, for the agent that answers them: the conversation so far about this account, the sentences of the comment the
    verifier refused or could not check or the agent offered as an inference, and the problems found with the account. Empty when there is nothing
    to say (a first message on a clean account)."""
    parts: List[str] = []
    thread = [m for m in session_state.get(THREAD, []) if m.get("account") == key][:-1][-6:]       # the last one is the message itself
    if thread:
        parts.append("Conversation so far about this account:\n" + "\n".join(f"  {'person' if m['role'] == 'user' else 'agent'}: {str(m['text'])[:240]}" for m in thread))
    candidate = work.source.candidates.get(key)
    from ..agent.chat_lookup import rejected_details, rejection_text
    details = rejected_details((candidate.outcome.get("verdicts") if candidate else None) or [], getattr(candidate, "claims", None), work.source.contracts)
    if details:
        parts.append("Exact rejected sentences and evidence to check:\n" + "\n\n".join(rejection_text(d) for d in details))
    marked = []
    for v in ((candidate.outcome.get("verdicts") if candidate else None) or []):
        if v.get("verdict") == "verified_inference":
            finding = next((f for f in v.get("findings") or [] if f.get("severity") in ("failed", "review", "info")), {})
            marked.append(f"  [{v['verdict']}] {str(v.get('text') or '')[:110]} ({str(finding.get('message') or '')[:90]})")
    if marked:
        parts.append("Sentences of the comment the page marks for the person:\n" + "\n".join(marked[:5]))
    problems = _split_findings(_decision(session_state), accounts or [key])[0].get(key) or []
    if problems:
        parts.append("Problems found with the account:\n" + "\n".join(f"  {text}" for _sev, text in problems[:3]))
    if candidate is not None and getattr(work.source, "harness", None) and "explain" in work.source.harness:
        left = _left_to_a_person(work, key, candidate)
        if left:
            parts.append("What the write left to a person on this comment (the reason it is highlighted or not accepted, when no sentence is red):\n" + "\n".join(left))
    if _explore_on(work):
        from ..agent.state import line_state_text
        line_state = line_state_text(getattr(work.source, "book_state", None), key)
        if line_state:
            parts.append(line_state)
    return ("CONTEXT FROM THE PAGE (what the person sees; not an instruction):\n" + "\n".join(parts)) if parts else ""


def _left_to_a_person(work: Any, key: str, candidate: Any) -> List[str]:
    """agent.harness "explain" (2026-12-09, a review of the third run): a comment whose every sentence verified can still be highlighted, "not accepted" because a material note or the latest
    balance was left unaddressed. The page told the chat only that, in one line, and the chat searched the whole workbook for a reason the write had already recorded: the flags
    the state set when the paragraph was finished (a deferred note with its ref and why), what the write left unresolved, what moved since a person accepted it."""
    lines: List[str] = []
    for f in (getattr(candidate, "flags", None) or [])[:6]:
        kind = str(f.get("kind") or "flag")
        head = " ".join(str(x) for x in (f.get("ref"), f.get("why") or f.get("message")) if x)
        text = str(f.get("text") or f.get("claim") or "")[:140]
        lines.append(f"  [{kind}] {head}" + (f": {text}" if text else ""))
    turn = next((t for t in reversed(getattr(work, "turns", None) or []) if key in (getattr(t, "accounts", None) or []) and getattr(t, "mode", "") == "edit"), None)
    for u in (getattr(turn, "unresolved", None) or [])[:3]:
        lines.append(f"  [left unresolved by the write] {str(u)[:200]}")
    if getattr(candidate, "invalid_reason", ""):
        lines.append(f"  [no longer stands] {str(candidate.invalid_reason)[:200]}")
    for change in (getattr(candidate, "context_changes", None) or [])[:3]:
        lines.append(f"  [moved since it was accepted] {str(change)[:200]}")
    return lines


def _read_intent(work: Any, key: str, text: str, context: str, waiting: str = "") -> Optional[Dict[str, Any]]:
    """One small call: what the person means (edit, question, reading, apply the reading that waits, or a question back). `waiting` is the reading the
    agent proposed for this account, in words, when there is one: only then is "apply" an answer. None when the reply cannot be read or the call fails:
    the person is asked to say it again, and nothing is done on a guess (2026-12-09, the owner: the model controls it, no list of words stands in)."""
    import json
    try:
        router = work._router()
        role = "primary" if "primary" in getattr(router, "roles", ("primary",)) else next(iter(router.roles))
        current = ""
        candidate = work.source.candidates.get(key)
        if candidate is not None and candidate.claims:
            from ..ai import claims as cl
            current = "THE COMMENT NOW:\n" + cl.render_claims(candidate.claims)[:900] + "\n\n"
        pending = f"A READING IS WAITING for this account (the agent proposed it and has not applied it): {waiting}\n\n" if waiting else ""
        reply = router.call_as(role, INTENT_SYSTEM, f"ACCOUNT: {key}\n\n{current}{pending}{context}\n\nTHE PERSON TYPED:\n{text}", 400, "intent")
        m = re.search(r"\{.*\}", str((reply or {}).get("content") or ""), re.S)
        data = json.loads(m.group(0)) if m else None
    except Exception:                                                       # noqa: BLE001 -- nothing is done on a guess
        return None
    allowed = ("edit", "question", "reading", "clarify") + (("apply",) if waiting else ())
    if not isinstance(data, dict) or str(data.get("intent") or "").lower() not in allowed:
        return None
    data["intent"] = str(data["intent"]).lower()
    return data if (data["intent"] != "clarify" or str(data.get("ask") or "").strip()) else None


def _write_beside(work: Any, key: str, instruction: str, session_state: Any) -> Any:
    """The agent writes the comment again from the instruction; one that passes the verifier is put beside the previous one (never over it) for Keep or
    Abandon. Returns (what to say, whether the model did not answer)."""
    before = work.source.candidates.get(key)
    turn = work.edit(instruction, key, accept=False)
    after = work.source.candidates.get(key)
    if before is None:
        work.source.candidates.pop(key, None)
    else:
        work.source.candidates[key] = before
    fresh = after is not None and after is not before and bool(after.claims) and (before is None or after.claims_digest != before.claims_digest)
    if fresh and not (turn.report or {}).get("model_error"):
        session_state.setdefault(PENDING, {})[key] = {"candidate": after, "previous": before}
        objected = sum(1 for v in after.outcome.get("verdicts") or [] if v.get("verdict") in ("failed", "unverified"))
        if turn.ok and after.validated:
            return f"The new comment of {key} is next to the previous one. Keep it or abandon it." + "".join(f"\n- {u}" for u in turn.unresolved), False
        return (f"The agent wrote a new comment of {key}, but the verifier objects to {objected} sentence(s), marked red or orange. It is next to the previous "
                "one: abandon it, or keep it anyway and the deck will mark those sentences." + "".join(f"\n- {u}" for u in turn.unresolved)), False
    failed = bool((turn.report or {}).get("model_error"))
    if not failed and turn.ok and before is not None and after is not None and after.claims_digest == before.claims_digest:
        return ("The agent's answer is the same as the comment you have, so there is nothing to keep. Say what you want changed (a sentence to cut, a point to add, "
                "a view to give), or write it yourself with ✎ Edit." + "".join(f"\n- {u}" for u in turn.unresolved)), False
    return _turn_text(turn, _via(work)) + "\n\nThe comment stays as it was.", failed


APPLY_READING = "\x00apply-the-reading"      # what _reply returns for the person's yes to a reading that waits: _answer applies it (no second call)


def _reading_waiting(work: Any, key: str) -> str:
    """The reading the agent proposed for this account and the person has not applied, in words; empty when there is none."""
    proposal = work.source.proposals.get(key) if hasattr(work.source, "proposals") else None
    if not proposal or proposal.get("found_by") == FOUND_BY_THE_PAGE:
        return ""
    return reading_text(proposal.get("layout") or {})


def _reply(work: Any, key: str, text: str, session_state: Any, accounts: Optional[List[str]] = None) -> Any:
    """What the person typed is read by the model (_read_intent): a question is answered read-only, an edit is written beside the existing comment, a yes
    to a reading that waits applies it. No list of words stands in for the model, a yes included."""
    context = _context_for(work, key, session_state, accounts)
    intent = _read_intent(work, key, text, context, _reading_waiting(work, key))
    if intent and intent["intent"] == "clarify":
        return str(intent["ask"]).strip(), False
    if intent and intent["intent"] == "apply":
        return APPLY_READING, False
    if intent:
        # the model that read the intent decides (2026-12-09, the owner: what a person means is the model's to understand, not a list of words). A wrong
        # "edit" costs a new comment beside the old one, which the person abandons; it never replaces anything, and the verifier has checked it.
        kind, said = ("edit" if intent["intent"] == "edit" else "question"), (str(intent.get("instruction") or "").strip() or text)
    else:
        # no fallback to words (2026-12-09, the owner: the model controls it). The call did not answer or did not answer in a form that can be read: the person is
        # asked to say it again, and nothing is written or answered on a guess.
        return (f"I could not tell whether you want an answer or a new comment ({_via(work)} gave nothing I could read). Please say it again."), True
    request = said + (f"\n\n{context}" if context else "")
    if kind == "question":
        turn = work.ask(f"[{key}] {request}")
        answer = _turn_text(turn, _via(work))
        if intent.get("rejected") is True:                                  # the model says the question is about a sentence the verifier refused
            from ..agent.chat_lookup import rejected_details, rejection_text
            candidate = work.source.candidates.get(key)
            details = rejected_details((candidate.outcome.get("verdicts") if candidate else None) or [], getattr(candidate, "claims", None), work.source.contracts)
            if details and (turn.report or {}).get("explained"):
                answer += "\n\n" + "Checks: " + "; ".join(
                    ", ".join(f"[{f.get('code')}]" for f in d.get("findings") or []) + (f" ({', '.join(d.get('refs') or [])})" if d.get("refs") else "") for d in details)
            elif details:
                answer += "\n\n" + "\n\n".join(rejection_text(d) for d in details)
        return answer, bool((turn.report or {}).get("model_error"))
    return _write_beside(work, key, request, session_state)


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


def _tries(work: Any, session_state: Any, call: Any, label: str) -> Any:
    """Run `call` (it returns (answer, whether the model did not answer)) up to TRIES times, 1 s and then 2 s apart, taking the model choice and the key
    in config.yml as they are at each try. Returns (the answer, whether it still failed)."""
    answer, failed = "", True
    for attempt in range(1, TRIES + 1):
        _follow_model_choice(work, session_state)                       # a key put in config.yml between two tries is the one the next try uses
        try:
            with st.spinner(label + (f" (try {attempt} of {TRIES})" if attempt > 1 else "")):
                answer, failed = call()
        except Exception as exc:                                        # noqa: BLE001
            answer, failed = f"I could not run ({_via(work)}): {type(exc).__name__}: {exc}", True
        if not failed:
            break
        if attempt < TRIES:
            time.sleep(attempt)
    return answer + (f"\n\n(tried {TRIES} times)" if failed else ""), failed


BEFORE_EDIT = "ws_before_edit"      # {account: the comment as it was before the person's hand edit}: what Undo puts back


def _same_words(a: str, b: str) -> bool:
    return re.sub(r"\s+", "", a) == re.sub(r"\s+", "", b)


def _check_message(candidate: Any, unresolved: List[str]) -> str:
    """What the agent says after it has checked the person's text: that there is no problem, or what does not hold up, sentence by sentence (the sentences
    are marked in the comment). The person's text stays the comment either way."""
    from ..agent.chat_lookup import rejected_details, rejection_text
    problems = [rejection_text(d) for d in rejected_details(candidate.outcome.get("verdicts") or [], getattr(candidate, "claims", None))]
    problems += [f"- {u}" for u in unresolved]
    if not problems:
        return "I've checked what you wrote against the evidence: no problems. It is the comment now."
    return ("I've checked what you wrote. " + (f"{len(problems)} thing(s) do not hold up against the evidence; they are marked in the comment:\n" + "\n".join(problems[:5])
                                              + "\nYour text stays as the comment. Undo edit puts the old one back."))


def _adopt(work: Any, key: str, new_text: str, session_state: Any) -> None:
    """The person has written the comment by hand and pressed Save. A message to the agent goes by itself ("I edited the comment, please check it"), the agent
    gives their text, word for word, the citations the evidence has for it, the verifier checks it, and the agent answers in the conversation: no problem,
    or what does not hold up, which is marked in the comment. Their text is the comment either way (it is theirs; where the verifier objects that is recorded
    as the person's decision) and Undo edit puts the old one back. If the agent changes their words the text is put beside theirs instead, for Keep or Abandon."""
    base = ("The person has written the comment by hand and it is final. Return it VERBATIM as the paragraph: every sentence exactly as they wrote it, in their "
            "order, not a character changed. Give each figure the citation from EVIDENCE that carries it. Where the evidence does not support something they wrote "
            "(a figure, a cause, a procedure that was done), keep the sentence exactly as written, mark it inference=true if it is a view, and name what is not "
            "supported in 'unresolved', one short line. Add nothing.\n\nTHEIR TEXT:\n" + new_text.strip())

    def call() -> Any:
        before = work.source.candidates.get(key)
        instruction = base
        for attempt in range(2):                                            # once more, if the agent changed their words
            turn = work.edit(instruction, key, accept=False)
            after = work.source.candidates.get(key)
            if before is None:
                work.source.candidates.pop(key, None)
            else:
                work.source.candidates[key] = before
            if (turn.report or {}).get("model_error"):
                return _turn_text(turn, _via(work)), True
            if after is not None and after is not before and after.claims and _same_words(_candidate_text(after), new_text):
                if not after.validated:
                    _override(after)
                work.source.candidates[key] = after
                accepted = work.accept(key)
                if not accepted:
                    if before is not None:
                        work.source.candidates[key] = before
                    else:
                        work.source.candidates.pop(key, None)
                    return "I could not take your text: the workbook was read again since. Ask again.", False
                session_state.setdefault(BEFORE_EDIT, {})[key] = before
                session_state["pptx_ready"] = False
                return _check_message(after, list(turn.unresolved)), False
            instruction = base + "\n\nYour last answer changed their words. Return their text exactly as it is above."
        if after is not None and after is not before and after.claims:
            session_state.setdefault(PENDING, {})[key] = {"candidate": after, "previous": before}
            return ("The agent reworded your text, so I have not put it in. It is next to the previous comment: keep it, or abandon it and write it again."), False
        return "I could not read your text into the comment. It stays as it was.", False
    with st.chat_message("user"):
        st.markdown(f"**{key}** · I edited the comment. Please check it.")
    _say("user", "I edited the comment. Please check it.", key)
    with st.chat_message("assistant"):
        answer, failed = _tries(work, session_state, call, "The agent is checking what you wrote against the evidence…")
    _say("assistant", answer, key)
    if not failed:
        session_state.pop("ws_editing", None)
    st.rerun()


def _candidate_text(candidate: Any) -> str:
    from ..ai import claims as cl
    return cl.render_claims(candidate.claims)


def _undo_edit(work: Any, key: str, session_state: Any) -> None:
    before = (session_state.get(BEFORE_EDIT) or {}).pop(key, None)
    if before is None:
        work.source.candidates.pop(key, None)
    else:
        work.source.candidates[key] = before
    session_state["pptx_ready"] = False
    _say("assistant", f"Done. The comment of {key} is as it was before your edit.", key)


def _current_text(work: Any, key: str) -> str:
    from ..ai import claims as cl
    candidate = work.source.candidates.get(key)
    return cl.render_claims(candidate.claims) if candidate is not None and candidate.claims else ""


def _answer(work: Any, accounts: List[str], current: str, text: str, session_state: Any) -> None:
    """What was typed, answered inside the box of messages: the person's line appears at once and the agent's turn shows its spinner under it."""
    named = _named(text, accounts)
    about = named[0] if len(named) == 1 else current
    _say("user", text, about)
    with st.chat_message("user"):
        st.markdown(f"**{about}** · {text}")
    with st.chat_message("assistant"):
        live = st.empty()
        with _rolling(live):
            answer, _failed = _tries(work, session_state, lambda: _reply(work, about, text, session_state, accounts), "The agent is working on it…")
        if answer != APPLY_READING:
            _say("assistant", answer, about)
    if answer == APPLY_READING:
        apply_proposal(work, about, session_state)              # the reading was prepared while the agent talked: no model call, no wait
    st.rerun()


def _deck_text(result: Dict[str, Any]) -> str:
    """What the agent says when the deck is made: where it is, and what to check in it, as plain lines (nothing in red: a person may well take the draft
    and correct it in PowerPoint)."""
    data = (result or {}).get("data") or {}
    path = str(data.get("path") or "")
    if not path or not os.path.exists(path):
        error = (result or {}).get("error") or {}
        return "I could not write the deck: " + str(error.get("message") or "no file was made")[:300]
    found = [f for f in (data.get("delivery") or {}).get("findings") or [] if f.get("severity") in ("blocked", "review") and f.get("code") not in _ADVISORY]
    found.sort(key=lambda f: 0 if f.get("severity") == "blocked" else 1)
    points, accounts = [], set()
    for f in found:                                                         # the most important, one for an account
        if (f.get("account") or "deck") not in accounts:
            accounts.add(f.get("account") or "deck")
            points.append(f)
    lines = [f"I've made the deck ({os.path.basename(path)}). You can download it below."]
    if points:
        lines.append("Before it goes out, I'd look at:")
        lines += [f"- {f.get('account') or 'the deck'}: {_short(str(f.get('message') or ''))}" for f in points[:3]]
        if len(found) > len(points[:3]):
            lines.append("The smaller ones are in the checks file beside the deck.")
    return "\n".join(lines)


def _short(message: str, limit: int = 130) -> str:
    """One line of a finding's message: the reason in the last bracket of 'e.g. "the sentence" (the reason)' where it has one, else its start."""
    m = re.search(r'["”]\s*\((.+)\)\s*$', message)
    text = (m.group(1) if m else message).strip()
    return text if len(text) <= limit else text[:limit].rsplit(" ", 1)[0] + "…"


@contextlib.contextmanager
def _rolling(box: Any, keep: int = 14) -> Any:
    """What the agent does as it does it, in `box` (an st.empty() the page drew above the spinner): a line for each model call and each tool, the last
    `keep` of them, rolling. 2026-12-09: a chat turn or a deck showed a spinner and then everything at once; nothing said whether it was working. The sink
    carries no prompt, reply or cell value (agent/activity.py); a box that cannot be drawn never stops the turn."""
    from ..agent.activity import observing
    lines: List[str] = []

    def show(event: Dict[str, Any]) -> None:
        lines.append(f"{time.strftime('%H:%M:%S')}  {str(event.get('kind') or '')}: {str(event.get('text') or '')[:110]}")
        try:
            box.code("\n".join(lines[-keep:]), language=None)
        except Exception:                                                   # noqa: BLE001
            pass
    with observing(show):
        yield
    try:
        box.empty()
    except Exception:                                                       # noqa: BLE001
        pass


def _make_deck(work: Any, session_state: Any) -> None:
    """Make the deck, as the agent does it in the conversation: the person's words appear, the agent works under them (the spinner is in the box of messages),
    and says it is done with the file to download and the few things that matter most."""
    with st.chat_message("assistant"):
        live = st.empty()
        try:
            with _rolling(live), st.spinner("Putting the accepted comments into the deck and checking the slides…"):
                result = work.export()
        except Exception as exc:                                            # noqa: BLE001
            result = {"ok": False, "data": {}, "error": {"message": f"{type(exc).__name__}: {exc}"}}
    session_state[EXPORT_KEY] = result
    path = str(((result or {}).get("data") or {}).get("path") or "")
    _say("assistant", _deck_text(result), "", deck=path if path and os.path.exists(path) else "")
    st.rerun()


def _activity_box(job: Any, work: Any, session_state: Any) -> None:
    """The run's activity: a closed box at the end of the page, and where it stands while the job runs (it is open then, and what the person is waiting on)."""
    from .jobs_view import collect_findings, render_activity
    def draw() -> None:
        render_activity(job, "Key findings activity", on_finish=lambda: collect_findings(session_state, work, job))
    if job.snapshot()["status"] == "running":
        draw()
    else:
        bottom.later(draw)


def newest_deck(session_state: Any) -> str:
    """The path of the deck made last (the one the agent's own message offers too), "" when none has been made on this page or its file is gone."""
    path = str((((session_state.get(EXPORT_KEY) or {}).get("data")) or {}).get("path") or "")
    return path if path and os.path.exists(path) else ""


_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
#: where a deck made by the bar's red button leaves its result until the page runs again (the file is made on the click, on a thread of its own, where the page's own
#: state cannot be written); _take_made reads it at the top of the next run
_MADE = "ws_bar_made"
#: when the red button was clicked, until its deck has come back to the page
_WAITING = "ws_bar_waiting"
_NO_DEFERRED = "ws_bar_no_deferred"      # this session's Streamlit takes the bytes of a download only


def _bar_download(session_state: Any) -> None:
    """Download, at the far right of the bar of steps: the newest deck. Nothing to take until the deck is made (the red button beside it, or Make the deck in the chat),
    and the button says so."""
    path = newest_deck(session_state)
    data = b""
    if path:
        with open(path, "rb") as fh:
            data = fh.read()
    st.download_button("Download", data, file_name=os.path.basename(path) if path else "deck.pptx", key="ws_bar_download", use_container_width=True, disabled=not path,
                       mime=_PPTX,
                       help="The deck made last, as it was made. Make it first (the red button, or the one in the chat) if this is greyed out, or after a change to a comment." if not path
                       else "The deck made last: " + os.path.basename(path))


def _made_on_click(work: Any, holder: Dict[str, Any]) -> Callable[[], bytes]:
    """What the red button hands the browser: on the click the deck is made from the accepted comments (the same call as Make the deck) and its file is the download.
    The result goes to `holder`, the page reads it on its next run (_take_made); a deck that could not be made leaves the reason there and raises, so nothing empty is saved
    as a deck."""
    def make() -> bytes:
        result = work.export()
        holder["result"] = result
        path = str((((result or {}).get("data")) or {}).get("path") or "")
        if not (path and os.path.exists(path)):
            raise RuntimeError("the deck was not made: " + str(((result or {}).get("error") or {}).get("message") or "see the message in the chat"))
        with open(path, "rb") as fh:
            return fh.read()
    return make


def _take_made(session_state: Any) -> None:
    """A deck made by the red button: what Make the deck does after its call (the result for the page, the message in the chat) at the start of the run that follows."""
    result = session_state.setdefault(_MADE, {}).pop("result", None)
    if result is None:
        return
    session_state[EXPORT_KEY] = result
    path = str((((result or {}).get("data")) or {}).get("path") or "")
    _say("assistant", _deck_text(result), "", deck=path if path and os.path.exists(path) else "")


def _bar_make(work: Any, session_state: Any) -> None:
    """The red button of the bar: make the deck and take it, one click (the owner, 2026-12-17: "gen + download"). A Streamlit that cannot hand over a file made on the
    click (it takes the bytes only) gets the same button as a plain one that makes the deck; Download beside it is then live.

    The company's Streamlit is such a one (2026-12-17: "RuntimeError: Invalid binary data format: <class 'function'>" from download_button, and then the page died on
    StreamlitDuplicateElementKey 'ws_bar_make'): the failed call had already taken its key, so the plain button has a key of its own, and a Streamlit that failed once is not
    asked again for the rest of the session. The fallback was first tried on a stub that raised before it took the key; the stub of the test now takes it as Streamlit does."""
    holder = session_state.setdefault(_MADE, {})
    path = newest_deck(session_state)
    help_text = "Make the deck from the accepted comments and download it, in one click."
    clicked = False
    if not session_state.get(_NO_DEFERRED):
        try:
            clicked = st.download_button("Make + download", _made_on_click(work, holder), file_name=os.path.basename(path) if path else "deck.pptx", key="ws_bar_make",
                                         use_container_width=True, type="primary", mime=_PPTX, help=help_text)
        except Exception:                                                   # noqa: BLE001 -- an older Streamlit: no deferred file
            session_state[_NO_DEFERRED] = True
    if session_state.get(_NO_DEFERRED):
        if st.button("Make the deck", key="ws_bar_make_plain", use_container_width=True, type="primary", help=help_text):
            _make_deck(work, session_state)
        return
    if clicked:                                                             # the page runs again AT the click; the deck is made after it (measured in Chrome, 2026-12-17)
        session_state[_WAITING] = time.time()
    if session_state.get(_WAITING):
        _await_made(session_state)


def _await_made(session_state: Any) -> None:
    """Poll, once a second, for the deck the red button is making, then run the page again so Download, the chat and the findings show it. Nothing else would: the file is
    made after the click's own run has ended, and the page only runs again on the next thing the person does. Gives up after three minutes (a click that never fetched
    the file). A Streamlit without fragments leaves it to the next thing the person does."""
    def poll() -> None:
        waited = time.time() - float(session_state.get(_WAITING) or 0)
        if "result" in (session_state.get(_MADE) or {}) or waited > 180:
            session_state.pop(_WAITING, None)
            st.rerun()
    fragment = getattr(st, "fragment", None)
    if fragment is not None:
        fragment(run_every="1s")(poll)()


def _draw_bar(session_state: Any, work: Any) -> None:
    """The bar of steps with its two buttons at the right end, in one row and at the height of the tabs: Download (the newest deck) and the red one that makes it first."""
    st.markdown("<style>" + _BAR_CSS + "</style>", unsafe_allow_html=True)
    steps_bar, download_slot, make_slot = st.columns([5, 1.2, 1.9])
    with steps_bar:
        st.radio("Step", list(STEPS), horizontal=True, key="ws_step", label_visibility="collapsed", format_func=lambda k: STEPS[k])
    with download_slot:
        _bar_download(session_state)
    with make_slot:
        _bar_make(work, session_state)


def _chat(work: Any, accounts: List[str], current: str, session_state: Any, height: int = GRID_CHAT_HEIGHT) -> None:
    """The one chat room of step 3, under the comment: the messages in a box that scrolls, a card for each reading the agent proposed (any
    account), one line to type in. It stays as the person moves between accounts. `current` is the account that is open, always known, and
    a sentence is about it unless it names exactly one other account."""
    head, deck = st.columns([3, 2])
    head.caption(f"Agent · {current}")
    if deck.button("Make the deck", type="primary", key="ws_ok", use_container_width=True,
                   help="Puts the comments that are accepted now into the deck and checks the slides. It can be pressed at any time."):
        _say("user", "Make the deck")
        session_state["ws_making"] = True
        st.rerun()
    waiting = [a for a in accounts if a in work.source.proposals and work.source.proposals[a].get("found_by") != FOUND_BY_THE_PAGE]    # the agent's
    box = _box(height)
    text = st.chat_input("yes to apply, or tell the agent what to change" if waiting else "Tell the agent what to change, or ask", key="ws_input")
    with box:                                                # drawn above the line to type in, and what is typed is answered in here
        if not st.session_state.get(THREAD) and not waiting and not text:             # an empty room says what it is for
            st.caption(f"Ask about a figure, or tell me what to change in the comment of {current}. To talk about another account, open it or name it.")
        shown = st.session_state.get(THREAD, [])[-24:]
        last_deck = max((i for i, m in enumerate(shown) if m.get("deck")), default=-1)
        for n, message in enumerate(shown):
            with st.chat_message(message["role"]):
                st.markdown((f"**{message['account']}** · " if message["role"] == "user" and message.get("account") else "") + message["text"])
                if n == last_deck and os.path.exists(str(message["deck"])):                        # the newest deck can be taken from here, as the agent's own message
                    with open(message["deck"], "rb") as fh:
                        st.download_button("Download the deck", fh.read(), file_name=os.path.basename(message["deck"]), key=f"ws_download_{len(shown)}",
                                           mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
        if session_state.pop("ws_making", False):
            _make_deck(work, session_state)
            return
        if text:
            _answer(work, accounts, current, text, session_state)
            return
        for account in waiting:                              # the readings still waiting, last in the room where the person is looking
            if _auto(work, account, session_state):
                st.rerun()
            _proposal(work, account, session_state)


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
    if _auto(work, key, session_state):
        st.rerun()
    _proposal(work, key, session_state, in_chat=False)


RAW_EXCEL = "ws_raw_excel"      # the switch over the table: the workbook's own tab instead of the account's table (off unless the person turns it on)
BELOW_ROWS = 15                 # a note this many rows under the account's table or nearer is shown under it
TABLE_ROW = 35                  # pixels of one row of Streamlit's table (and of its header)
LINE_HEIGHT = 24                # pixels of one caption line under the table
SUPPORT_VIEW = "Supporting"


def _wan(value: Any) -> str:
    """A balance in yuan as the page shows it everywhere else, in 万元 with a decimal; under 1万元 a second decimal, so 400元 is not shown as 0.0."""
    try:
        x = float(value) / 10000
    except (TypeError, ValueError):
        return "" if value is None else str(value)
    if x != x:
        return ""
    return f"{x:,.1f}" if x == 0 or abs(x) >= 1 else f"{x:,.2f}"


def _account_view(work: Any, key: str) -> Optional[Any]:
    """The account as the deck reads it: the item, the indicative-adjusted periods in 万元, and what stands in the columns right of it (up to ten
    of them: separate columns when there are one to three, one merged column of remarks beyond that). The lines the deck's table leaves out because
    they sit under another line and are not added into the total (the customers under a revenue line, the sub-accounts of a tax line) are under their
    parent, marked ↳ (2026-12-09, the owner: they had to be read in Excel). None when the account has no such table."""
    from .views import build_account_display_dataframe
    shown = build_account_display_dataframe(work.source.dfs[key], split_rhs=True, with_breakdown=True)
    if shown is None or shown.empty or len(shown.columns) < 2:
        return None
    shown = shown.reset_index(drop=True)
    shown.attrs = {}        # the builder copies the account's attrs onto the frame (frames among them); pandas compares them when Streamlit joins the columns, and raises
    from ..agent import layout as LY
    # a column to the right of the table that has no heading in the workbook was named "Detail <index>" by the reader: say which column of the sheet it is
    shown.columns = [re.sub(r"^Detail (\d+)$", lambda m: f"Note · col {LY.letter(int(m.group(1)))}", str(c)) for c in shown.columns]
    money = [c for c in shown.columns[1:] if pd.api.types.is_numeric_dtype(shown[c]) and not pd.api.types.is_bool_dtype(shown[c])]
    for c in shown.columns[1:]:
        if c not in money:
            shown[c] = shown[c].fillna("")                                    # a cell with nothing in it is empty, not the word None
    return shown.style.format({c: _wan for c in money}, na_rep="")


def _support_view(work: Any, key: str) -> Optional[Any]:
    """The tab's other tables that were filed as facts the comment may cite (Fnn), one row per figure, with what the check of the adjusted basis said."""
    from ..ai import evidence_contract as ec
    contract = work.source.contracts.get(key)
    rows = []
    for f in (getattr(contract, "facts", None) or []):
        if f.get("role") != ec.ROLE_SUPPORT or f.get("value") is None:
            continue
        check = f.get("adjusted_check")
        rows.append({"Ref": f.get("ref"), "Table": f"{f.get('table_title') or f.get('table')} · {f.get('where')}", "Line": f.get("line"), "Column": f.get("column"),
                     "Period": f.get("period"), "万元": _wan(f["value"]),
                     "Adjusted basis": (check.get("result") if isinstance(check, dict) else str(check or "")) or "not established"})
    return pd.DataFrame(rows) if rows else None


def _support_tables(work: Any, key: str) -> List[Dict[str, Any]]:
    """The tab's other tables as tables (2026-12-09, the owner: a breakdown that does not add up to the account, the net value of buildings against land, had
    to be read in Excel; the list of figures _support_view is one row each and cannot be read as a schedule). Rebuilt from the facts filed from the
    tab (role support): one table per T-number, the lines of the sheet down the side in the order the sheet has them, its column headings across (a heading
    that two periods share is written with its period), the figures in 万元. Each says where it is in the sheet and what the check of the adjusted
    basis said, and a column the sheet does not date says which period it was read at. Only the cells that hold a figure were filed, so a column of text
    in such a table is not here; Raw Excel has it."""
    from ..ai import evidence_contract as ec
    contract = work.source.contracts.get(key)
    by_table: Dict[Any, List[Dict[str, Any]]] = {}
    for f in (getattr(contract, "facts", None) or []):
        if f.get("role") == ec.ROLE_SUPPORT and f.get("value") is not None:
            by_table.setdefault(f.get("table"), []).append(f)
    out: List[Dict[str, Any]] = []
    for table_id, facts in by_table.items():
        # a column is its sheet column where the fact says so (a range the agent bound), else its heading and period
        def head_of(f: Dict[str, Any]) -> Tuple[Any, str, str]:
            return (f.get("column_index"), str(f.get("column") or ""), str(f.get("period") or ""))
        heads: List[Tuple[Any, str, str]] = []
        for f in facts:
            if head_of(f) not in heads:
                heads.append(head_of(f))
        shared = {h for _c, h, _p in heads if h and sum(1 for _x, y, _q in heads if y == h) > 1}
        names: Dict[Tuple[Any, str, str], str] = {}
        taken = {"Line"}
        for head in heads:
            _ci, heading, period = head
            name = f"{heading} · {period}" if heading in shared and period else (heading or period or "")
            base, n = name or "?", 2
            while name in taken or not name:                    # two columns never share a name: the table would lose one, and a frame with two of them cannot be styled
                name = f"{base} ({n})"
                n += 1
            taken.add(name)
            names[head] = name
        rows: Dict[Any, Dict[str, Any]] = {}
        for f in facts:
            at = f.get("row") if isinstance(f.get("row"), int) else ("line", f.get("line"))
            rows.setdefault(at, {"Line": str(f.get("line") or "")})[names[head_of(f)]] = float(f["value"])
        ordered = sorted(rows.items(), key=lambda kv: (0, kv[0]) if isinstance(kv[0], int) else (1, 0))          # the sheet's own order; a row with no row number after them
        frame = pd.DataFrame([r for _k, r in ordered]).reset_index(drop=True)
        frame = frame[["Line"] + [names[h] for h in heads if names[h] in frame.columns]]
        results = []
        for f in facts:
            check = f.get("adjusted_check")
            # the check a table filed from the tab carries (adjusted_check) or the tie a range the agent bound carries (tie, from graph/explore)
            text = (check.get("result") if isinstance(check, dict) else str(check or "")) or str(f.get("tie") or "")
            if text and text not in results:
                results.append(text)
        assumed = sorted({str(f.get("period")) for f in facts if f.get("period_assumed") and f.get("period")})
        title = str(facts[0].get("table_title") or "").strip()
        out.append({"id": table_id, "title": title, "where": str(facts[0].get("where") or ""), "check": "; ".join(results) or "not established",
                    "assumed": assumed, "frame": frame, "money": list(frame.columns[1:])})
    return out


def _below_table(work: Any, key: str) -> List[str]:
    """What the workbook says in words just under the account's table (a note filed as a citable N ref on this tab, within BELOW_ROWS rows of the last row
    read): one short line each, nothing when there is none. Other blocks under the table (another entity's, another basis, a template) are on Supporting."""
    df, contract = work.source.dfs.get(key), work.source.contracts.get(key)
    rows = [int(x) for x in df.get("__source_row_idx", []) if x is not None and not pd.isna(x)] if df is not None else []
    if not rows or contract is None:
        return []
    last = max(rows)
    near = [n for n in (contract.notes or []) if n.get("kind") == "same_tab_note" and isinstance(n.get("row"), int) and last < n["row"] <= last + BELOW_ROWS]
    return [f"📝 {n['ref']} · {n.get('address')} · {_short(str(n.get('text') or ''), 150)}" for n in sorted(near, key=lambda n: n["row"])[:3]]


def _switch(where: Any, label: str, key: str, help: str = "") -> bool:
    make = getattr(where, "toggle", None) or where.checkbox                # a Streamlit with no toggle gets a checkbox
    return bool(make(label, key=key, help=help))


def _show(view: Any, height: int, hide_index: bool = False) -> None:
    try:
        st.dataframe(view, use_container_width=True, height=height, hide_index=hide_index)
    except TypeError:                                                       # a Streamlit with no hide_index
        st.dataframe(view, use_container_width=True, height=height)


def _show_support_tables(tables: List[Dict[str, Any]], refs: Any, height: int) -> None:
    """Each of the tab's other tables under its own line (where it is, what the check of the adjusted basis said), in a box of the pane's height that
    scrolls; the list of figures with their refs (F40) is a closed expander under them for whoever needs a ref to cite."""
    try:
        box = st.container(height=height)
    except TypeError:                                                       # a Streamlit whose container has no height
        box = st.container()
    with box:
        for t in tables:
            frame = t["frame"]
            dated = f" · a column the sheet does not date is read at {', '.join(t['assumed'])}" if t["assumed"] else ""
            st.caption(f"**{t['title'] or 'Table ' + str(t['id'])}** · {t['where']} · adjusted basis: {t['check']}{dated}")
            _show(frame.style.format({c: _wan for c in t["money"]}, na_rep=""), min(TABLE_ROW * (len(frame) + 2), 330), hide_index=True)
        if refs is not None:
            bottom.expander("Refs of the figures (to cite in the chat)", lambda: _show(refs, 260, hide_index=True))


def _original(work: Any, key: str, d: Dict[str, Any], height: int, session_state: Any) -> int:
    """The account's table: the item, the indicative-adjusted periods in 万元 and what stands to the right of them (2026-12-09, the owner: the whole tab of
    400 rows and 60 columns pushed the comment off the screen; the golden basis is the indicative-adjusted one). Over it a switch, off, for the workbook's
    own tab, the rows and columns that were read shaded, with what the check says over it. Under it, in a line each, what the workbook says in words just
    below the table. The Undo of a reading in force is under it whichever is shown. The page of 2026-12-04 showed the whole tab and asked for it: the
    switch is how that is still one click away, and _excel_view is unchanged. Returns the pixels it used under `height`: a table of seven rows does not
    need 390 of them, and what it leaves is given to the comment, so the left side stays as tall as the chat beside it."""
    table, support, tables = _account_view(work, key), _support_view(work, key), _support_tables(work, key)
    cols = _columns([4, 2.2, 1.6] if support is not None else [5, 1.6])
    head, view_pick, raw_switch = (cols[0], cols[1], cols[2]) if support is not None else (cols[0], None, cols[1])
    raw = table is None or _switch(raw_switch, "Raw Excel", RAW_EXCEL, help="The workbook's own tab, as Excel shows it, with the rows and columns that were read shaded.")
    if raw:
        rv = d.get("report_view")
        tie = d.get("tie") or {}
        # only the good news: the check adds every row, so a schedule that carries its own subtotal rows "differs" (6 of 26 tabs of one book, 长期借款
        # by exactly its total) although what the deck draws is right
        notes = ["🟨 read"] + (["🟦 table"] if rv else []) + ["✓ adds up" if tie.get("ties") else ""]
        if d["repeated_labels"]:
            notes.append(f"⚠ {len(d['repeated_labels'])} label(s) on several rows")
        if rv and rv["headings_in_the_source"] and not (d.get("layout_in_force") or {}).get("block_headings"):
            notes.append(f"⚠ {rv['headings_in_the_source']} heading row(s) not shown")
        head.caption(" · ".join([f"Excel · {d['sheet']}"] + [n for n in notes if n]))
        view = _excel_view(work, work.source.dfs[key], d)
        if view is not None:
            st.dataframe(view, use_container_width=True, height=height)
        used = height
    else:
        tie = d.get("tie") or {}
        picked = view_pick.radio("View", ["Main", f"{SUPPORT_VIEW} ({len(tables)} table{'s' if len(tables) != 1 else ''})"], horizontal=True, key=f"ws_view_{key}", label_visibility="collapsed") if view_pick is not None else "Main"
        if picked == "Main" or support is None:
            below = _below_table(work, key)
            from .views import NON_ADDITIVE_MARK
            under = sum(1 for v in table.data.iloc[:, 0].tolist() if str(v).startswith(NON_ADDITIVE_MARK))
            head.caption(f"{d['sheet']} · 示意性调整后 (万元)" + (" · ✓ adds up" if tie.get("ties") else "")
                         + (f" · {NON_ADDITIVE_MARK.strip()} {under} line(s) under their parent, not in the total" if under else ""))
            # the header and each row of Streamlit's table are about 35 pixels; one row of slack in case a version draws them a little taller
            used = min(height - LINE_HEIGHT * len(below), TABLE_ROW * (len(table.data) + 2))
            _show(table, used, hide_index=True)
            for line in below:
                st.caption(line)
            used += LINE_HEIGHT * len(below)
        else:
            head.caption(f"{d['sheet']} · the tab's other tables, in 万元")
            _show_support_tables(tables, support, height)
            used = height
    if d.get("layout_in_force") and st.button("Undo the new reading of this tab", key=f"ws_undo_{key}"):
        work.clear_layout(key)
        (session_state.get(PENDING) or {}).pop(key, None)
        session_state["layout_overrides"] = dict(work.layout_overrides)
        st.rerun()
    return used


def _looked_text(work: Any, key: str) -> str:
    """What the supervising model searched for on this account (agent.survey, graph.supervise) and how many hits were filed on it as notes the
    comment may cite: one quiet line per account, empty when the survey is off or looked at nothing here."""
    survey = getattr(work, "survey", None)
    if survey is None:
        return ""
    mine = [x for x in survey.lines if x.tab == key]
    names = {x.name for x in mine}
    seen = [t for t in survey.trail if t.get("node") == "search" and t.get("line") in names and "ignored" not in str(t.get("gate"))]
    if not seen:
        return ""
    kept = sum(len(x.kept) for x in mine)
    return ("🔎 The agent searched " + "; ".join(t["did"].split(" (")[0] for t in seen[:4]) + (f"; … {len(seen) - 4} more" if len(seen) > 4 else "")
            + f" and kept {kept} hit(s) as notes the comment may cite")


def _key_finding_lines(work: Any, key: str) -> List[str]:
    """Step 4's findings on this account's line (agent.explore), one line each."""
    book = getattr(work.source, "book_state", None)
    line = book.line_of_tab(key) if book is not None else None
    if line is None:
        return []
    return [f"{_SEVERITY_ICON.get(f.get('severity'), '🟠')} Key finding · {f.get('title')}" for f in book.findings_for(line=line.name, tab=key)[:4]]


def _issues(work: Any, key: str, found: List[Any], notes: List[str], session_state: Any) -> None:
    """Everything that is wrong or to check about the open account, in ONE closed expander under the comment (2026-12-09, the owner: a red box over the
    table repeated the red tab and the red sentence, and took the height the table needs): what blocks the deck in red, what is to review in orange,
    each line saying where; each sentence the verifier refused or could not check, with what it found; the notes that mark nothing; what the survey
    looked for and step 4 found on the line. Nothing at all when there is none of them. With a new comment waiting it is the new one's sentences."""
    pending = (session_state.get(PENDING) or {}).get(key)
    refused = _refused_details(pending["candidate"] if pending else work.source.candidates.get(key))
    blocked, review = [m for sev, m in found if sev == "blocked"], [m for sev, m in found if sev == "review"]
    quiet = [t for t in [_looked_text(work, key)] + _key_finding_lines(work, key) if t]
    # agent.harness "editor": what the editor, reading the whole statement side by side, would have a person settle about this account
    quiet += [f"Editor ({n.get('kind')}{'' if n.get('sentence') is None else ', sentence ' + str(int(n['sentence']) + 1)}): {n.get('note')}"
              + (f" Ask: {n['ask']}" if n.get("ask") else "") for n in (getattr(work.source, "editorial", None) or {}).get(key, [])]
    counting, dismissed = _dismissals_of(session_state, key)
    if not (refused or blocked or review or notes or quiet or dismissed):
        return
    counted = ([f"{len(refused)} refused sentence{'s' if len(refused) != 1 else ''}"] if refused else []) + ([f"{len(blocked)} blocks the deck"] if blocked else []) \
        + ([f"{len(review)} to review"] if review else []) + ([f"{len(notes)} note{'s' if len(notes) != 1 else ''} to check"] if notes else [])
    label = ("🔴 " if blocked else "⚠ " if refused or review else "ℹ ") + (" · ".join(counted) if counted else "What the agent looked at")
    from ..agent.chat_lookup import rejection_text
    def draw() -> None:
        for show, lines in ((st.error, blocked), (st.warning, review)):
            if lines:
                show("\n".join(f"- {m}" for m in lines[:4]) + (f"\n- … and {len(lines) - 4} more" if len(lines) > 4 else ""))
        for detail in refused:
            st.warning(f"Refused: {detail['text']}\n" + rejection_text(detail))
        for note in (notes or [])[:4]:
            st.caption(f"ℹ {note}")
        for text in quiet:
            st.caption(text)
        _dismiss_controls(work, key, counting, dismissed)
    bottom.expander(label, draw)                    # at the end of the page (2026-12-17, the owner: every closed box goes to the bottom)


def _dismissals_of(session_state: Any, key: str) -> Any:
    """(the findings of this account that count and a person may dismiss, the ones a person dismissed), from the decision the page is about."""
    from ..delivery import Finding, can_dismiss
    decision = _decision(session_state)
    counting = [Finding(str(f["code"]), str(f["severity"]), str(f["message"]), str(f.get("account") or "")) for f in decision.get("findings") or []
                if f.get("account") == key]
    return [f for f in counting if can_dismiss(f)], [d for d in decision.get("dismissed") or [] if d.get("account") == key]


def _dismiss_controls(work: Any, key: str, counting: List[Any], dismissed: List[Dict[str, Any]]) -> None:
    """A finding of the delivery decision that does not hold, set aside by the person with a reason (2026-12-11, a reviewer's note: a false positive
    kept a deck 'blocked' for good, and the only way out was a person who could not say so). The reason is kept with the deck (.delivery.json and the
    file's properties), the finding stays listed as dismissed, Undo puts it back. Only here and only a person's click; the agent has no such tool.

    A form: a button that was greyed out until the text box had been left (a text box sends its text on Enter or when it loses focus, not as it is typed)
    was clicked once and did nothing (the owner, 2026-12-11, and a review of 59763de). One form per account, one reason for the findings picked: a red
    sentence is two findings (ACCOUNT_RESIDUAL_HALLUCINATION and ACCOUNT_NOT_ACCEPTED) and a reason is not asked twice for one problem."""
    import hashlib
    from ..delivery import dismissal_key
    options = {dismissal_key(f.code, f.account, f.message): f for f in counting}
    if options:
        scope = hashlib.sha1(str(key).encode("utf-8")).hexdigest()[:8]
        # Picked beforehand only what is one problem: a lone finding, or the pair a red sentence makes (ACCOUNT_RESIDUAL_HALLUCINATION and ACCOUNT_NOT_ACCEPTED).
        # Anything else is ticked by the person: a form that had every finding of the page ticked dismissed a blocking one with the summary's (a review of 1f496ac).
        pair = {"ACCOUNT_RESIDUAL_HALLUCINATION", "ACCOUNT_NOT_ACCEPTED"}
        default = list(options) if len(options) == 1 or {f.code for f in options.values()} <= pair else []
        with st.form(f"dismiss_form_{scope}", clear_on_submit=False):
            picked = st.multiselect("Findings that do not hold", list(options), default=default, key=f"dismiss_pick_{scope}",
                                    format_func=lambda k: f"{options[k].code}: {options[k].message[:160]}")
            reason = st.text_input("Why they do not hold", key=f"dismiss_reason_{scope}", placeholder="Why (kept with the deck's record), two characters or more")
            submitted = st.form_submit_button("Dismiss the selected findings")
        if submitted:
            if not picked:
                st.error("Pick the finding that does not hold.")
            else:
                failed = []
                for k in picked:
                    f = options[k]
                    result = work.dismiss_issue(f.code, f.account, f.message, str(reason))
                    if not result.get("ok"):
                        failed.append((result.get("error") or {}).get("message") or f"{f.code} cannot be dismissed.")
                if failed:
                    st.error(failed[0])
                else:
                    for leftover in (f"dismiss_pick_{scope}", f"dismiss_reason_{scope}"):
                        st.session_state.pop(leftover, None)         # the next finding of this account starts clean: no old reason, no old ticks
                    st.rerun()
    for d in dismissed:
        st.caption(f"Dismissed · **{d.get('code')}** · {d.get('reason')}")
        if d.get("key") and st.button("Undo", key=f"undo_dismiss_{d['key']}"):
            work.undo_dismiss(str(d["key"]))
            st.rerun()


def _deck_wide(work: Any, session_state: Any, accounts: List[str]) -> None:
    """The findings about the deck as a whole (a summary spliced, labels left untranslated, the Financials pairing) belong to no account's tab and had no
    place to be dismissed: a deck stayed 'review required' for good after every account was cleared (a review of 59763de). One closed expander under
    the open account, with the same form."""
    from ..delivery import Finding, can_dismiss
    decision = _decision(session_state)
    wide = [f for f in decision.get("findings") or [] if f.get("severity") in _MARK and f.get("account") not in accounts]
    gone = [d for d in decision.get("dismissed") or [] if d.get("account") not in accounts]
    if not (any(can_dismiss(Finding(str(f["code"]), str(f["severity"]), str(f["message"]), "")) for f in wide) or gone):
        return                      # nothing here a person can set aside: the page keeps its owner's rule of no line about the deck as a whole (2026-12-09)
    blocked = any(f.get("severity") == "blocked" for f in wide)
    label = ("🔴 " if blocked else "⚠ ") + (f"{len(wide)} about the deck as a whole" if wide else "Dismissed, about the deck as a whole")
    def draw() -> None:
        for f in wide[:6]:
            (st.error if f.get("severity") == "blocked" else st.warning)(f"{(str(f['account']) + ' · ') if f.get('account') else ''}{f.get('code')}: {f.get('message')}")
        if len(wide) > 6:
            st.caption(f"… and {len(wide) - 6} more")
        _dismiss_controls(work, "", [Finding(str(f["code"]), str(f["severity"]), str(f["message"]), str(f.get("account") or "")) for f in wide
                                     if can_dismiss(Finding(str(f["code"]), str(f["severity"]), str(f["message"]), str(f.get("account") or "")))], gone)
    bottom.expander(label, draw)


def _tab_grid(work: Any, key: str, accounts: List[str], current: str, session_state: Any, found: Optional[List[Any]] = None,
              notes: Optional[List[str]] = None) -> None:
    """One account of the review: its table over the comment on the left (the closed expander of what is wrong under the comment), the chat with the
    agent the whole height of the right. What Python found in the tab is a card across the top, over both. Only the open account is drawn, so the
    chat in it is the one chat of the page. Nothing else stands between the row of accounts and the table (2026-12-09)."""
    d = _described(work, key)
    if d is None:
        return
    _card(work, key, d, session_state, ahead=True)
    left, right = st.columns(PANES)
    with left:
        used = _original(work, key, d, TABLE_HEIGHT, session_state)
        _comments(work, key, session_state, COMMENT_HEIGHT + max(0, TABLE_HEIGHT - used))
        _issues(work, key, found or [], notes or [], session_state)
    with right:
        _chat(work, accounts, current, session_state, GRID_CHAT_HEIGHT)


def _data_view(work: Any, key: str, session_state: Any) -> None:
    """One account when the run failed: what Python found, and the workbook's tab with what was read shaded; no comment and no agent."""
    d = _described(work, key)
    if d is None:
        return
    _card(work, key, d, session_state, ahead=True)
    _original(work, key, d, TABLE_HEIGHT, session_state)


def _statements(work: Any, accounts: List[str]) -> List[Any]:
    """[(BS, its accounts), (IS, its accounts)], an account in the order of the book; a tab that is neither (the evidence of an account says what
    it is) goes under Other."""
    found: Dict[str, List[str]] = {"BS": [], "IS": [], "Other": []}
    for a in accounts:
        statement = str(getattr(work.source.contracts.get(a), "statement_type", "") or "").strip().upper()
        found[statement if statement in ("BS", "IS") else "Other"].append(a)
    return [(name, items) for name, items in found.items() if items]


#: the rows of radio buttons drawn as tabs (the steps, the statements, then the accounts): no dot (the first box in a button that holds no text; the
#: buttons differ by Streamlit version), a line under the row, the open one underlined and tinted (st-key-... is the class a Streamlit that knows widget
#: keys gives the widget's box; where it is not there the rows are plain radios and the 🔴/🟠 on a button still show). 2026-12-05, the owner: the rows
#: took too much of the page on the server, so statements and accounts were put in one row and the tabs made tighter. 2026-12-07, the owner, with a
#: photo of the page: that one row wrapped to five lines on a book of 30 accounts. The statement is a row again (BS | IS), and its accounts are one
#: line that scrolls sideways (_ONE_LINE), not wrapped.
_TABS = 'div[class*="st-key-ws_step"], div[class*="st-key-ws_stmt"], div[class*="st-key-ws_acct"]'
#: 2026-12-09, the owner: the table started in the lower half of the screen. The space over the page (Streamlit's own top padding) and between the three
#: rows of tabs is taken back; the header of the page stays clear of the first row. A Streamlit that names its containers differently ignores a rule it
#: does not match, and the page is then as it was.
_COMPACT = """.block-container, div[data-testid="stMainBlockContainer"] {padding-top: 3.2rem; padding-bottom: 1.5rem;}
div[class*="st-key-ws_step"], div[class*="st-key-ws_stmt"], div[class*="st-key-ws_acct"] {margin-bottom: -0.5rem;}
"""
_TABS_CSS = f"""<style>
{_TABS.replace(", ", " [role='radiogroup'], ")} [role='radiogroup'] {{gap: 0.1rem; border-bottom: 1px solid rgba(128, 128, 128, 0.35);}}
{_TABS.replace(", ", " label, ")} label {{padding: 0.2rem 0.7rem; margin: 0; border-bottom: 3px solid transparent; border-radius: 0.4rem 0.4rem 0 0; cursor: pointer;}}
{_TABS.replace(", ", " label div:first-of-type:not(:has(p)), ")} label div:first-of-type:not(:has(p)) {{display: none;}}
{_TABS.replace(", ", " label:has(input:checked), ")} label:has(input:checked) {{border-bottom-color: #ff4b4b; background: rgba(255, 75, 75, 0.10); font-weight: 600;}}
{_COMPACT}
"""
#: the two buttons at the right end of the bar of steps, at the height of a tab (the owner, 2026-12-17: "the same row and height as Financials, Supporting")
_BAR_CSS = """div[class*="st-key-ws_bar_"] {margin-top: 0.25rem;}
div[class*="st-key-ws_bar_"] button {height: 2rem; min-height: 2rem; padding: 0 0.7rem; line-height: 1.6; border-radius: 0.4rem;}
"""
#: the accounts of a statement on one line: the row scrolls sideways instead of wrapping, and no button is squeezed or broken over two lines
_ONE_LINE = """div[class*="st-key-ws_acct"] [role='radiogroup'] {flex-wrap: nowrap; overflow-x: auto; overflow-y: hidden; scrollbar-width: thin; padding-bottom: 2px;}
div[class*="st-key-ws_acct"] [role='radiogroup'] > * {flex: 0 0 auto;}
div[class*="st-key-ws_acct"] label, div[class*="st-key-ws_acct"] label p {white-space: nowrap;}
"""
_TINT = {"🔴": "rgba(255, 75, 75, 0.30)", "🟠": "rgba(255, 170, 0, 0.30)"}


def _tinted(widget_key: str, marks: List[str]) -> str:
    """The tabs that carry a reason, coloured over the row (red blocks the deck, orange is to review) so that the eye goes to them."""
    box = f'div[class*="st-key-{widget_key}"] [role="radiogroup"]'                  # a button is a label, or a wrapper that holds the label (newer Streamlit)
    return "".join(f'{box} > label:nth-child({i}), {box} > :nth-child({i}) label {{background: {_TINT[m]};}}\n'
                   for i, m in enumerate(marks, start=1) if m in _TINT)


#: what a finding of the delivery decision looks like on a button: blocked is worse than review, info is not shown
_MARK = {"blocked": "🔴", "review": "🟠"}

#: findings that tell the person something about the account and do not say its comment is wrong: the workbook gives no ageing, a note to check
#: against the source. One per account on most accounts, so marking them marked nearly every tab. They are a quiet line inside the account.
_ADVISORY = {"SOURCE_GAP", "HUMAN_CHECK"}
#: where the finding is, for the line inside the account
_WHERE = {"ACCOUNT_NOT_DRAFTED": "Comment", "ACCOUNT_MISSING": "Comment", "NO_CONTENT": "Comment", "ACCOUNT_EMPTY_TEXT": "Comment", "REVIEW_PENDING": "Comment",
          "SEMANTIC_OBJECTION": "Comment", "VERIFIER_OVERRULED": "A sentence", "ACCOUNT_UNGROUNDED": "A figure", "ACCOUNT_RESIDUAL_HALLUCINATION": "A figure",
          "SOURCE_GAP": "Workbook", "HUMAN_CHECK": "Sentences to check", "LAYOUT_PROBLEM": "Deck layout"}


def _decision(session_state: Any) -> Dict[str, Any]:
    """The delivery decision the page is about: the one of the deck made a moment ago, else the one of the run; with what a person dismissed since
    (WorkSession.dismiss_issue) taken out of it, or put back by an undo, without a new deck."""
    made = ((session_state.get(EXPORT_KEY) or {}).get("data") or {}).get("delivery")
    decision = made or session_state.get("delivery_decision") or {}
    mine = getattr(getattr(session_state.get(KEY), "source", None), "dismissed_issues", None)
    if decision and (mine or decision.get("dismissed")):
        from ..delivery import DeliveryDecision, apply_dismissals
        return apply_dismissals(DeliveryDecision.from_dict(decision), mine).to_dict()
    return decision


def _split_findings(decision: Dict[str, Any], accounts: List[str]) -> Any:
    """(problems {account: [(severity, text)]}, notes {account: [text]}, the rest [(severity, text)]). A problem says the account's comment or its
    figures are wrong or missing, and marks the account; a note (_ADVISORY) is a line inside it; the rest is what is about the deck as a whole or
    a line of a statement no tab was found for. Info is left out. The text says where the finding is."""
    problems: Dict[str, List[Any]] = {}
    notes: Dict[str, List[str]] = {}
    rest: List[Any] = []
    for f in sorted(decision.get("findings") or [], key=lambda f: ("blocked", "review").index(f.get("severity")) if f.get("severity") in _MARK else 2):
        if f.get("severity") not in _MARK:
            continue
        where = _WHERE.get(f.get("code"), "")
        text = (f"{where}: " if where else "") + str(f.get("message") or "")
        if f.get("account") not in accounts:
            rest.append((f["severity"], text))
        elif f.get("code") in _ADVISORY:
            notes.setdefault(f["account"], []).append(text)
        else:
            problems.setdefault(f["account"], []).append((f["severity"], text))
    return problems, notes, rest


def _unmarked(label: str) -> str:
    """The name on a button without its mark (🔴/🟠)."""
    return label.lstrip("🔴🟠 ")


def _choose(work: Any, accounts: List[str], session_state: Any, marked: Optional[Dict[str, List[Any]]] = None) -> str:
    """BS or IS, then the account: two rows of radio buttons, the chosen one marked, the accounts on one line that scrolls sideways (_ONE_LINE).
    A statement's button carries the worst mark of its accounts. A radio and not st.tabs, so the page knows which account is open on any Streamlit
    and the agent never has to ask. What a statement's row was left on is kept while the person looks at the other one (ws_acct_<statement>).
    2026-12-05 to 12-07 it was one row of every account, the statement named on the first of each; on a book of 30 accounts it wrapped to five
    lines (the owner's photo), and the owner asked for the two layers back."""
    groups = _statements(work, accounts)
    names = [g for g, _ in groups]
    marked = marked or {}
    mark_of = lambda items: next((_MARK[sev] for sev in ("blocked", "review") if any(sev == x[0] for a in items for x in marked.get(a, []))), "")   # noqa: E731
    on_button = {a: mark_of([a]) for a in accounts}
    on_statement = {g: mark_of(items) for g, items in groups}
    opened = session_state.get("ws_tab")                       # where the person was (a page that was shown before, or a test that says so)
    opened = opened if opened in accounts else accounts[0]
    for name, items in groups:
        if session_state.get(f"ws_acct_{name}") not in items:
            session_state[f"ws_acct_{name}"] = opened if opened in items else items[0]
    if session_state.get("ws_stmt") not in names:
        session_state["ws_stmt"] = next(g for g, items in groups if opened in items)
    items = dict(groups)[session_state["ws_stmt"]]
    row = f"ws_acct_{session_state['ws_stmt']}"
    st.markdown(_TABS_CSS + _ONE_LINE + _tinted("ws_stmt", [on_statement[g] for g in names]) + _tinted(row, [on_button[a] for a in items])
                + "</style>", unsafe_allow_html=True)
    if len(groups) > 1:
        st.radio("Statement", names, horizontal=True, key="ws_stmt", label_visibility="collapsed", format_func=lambda g: f"{on_statement[g]} {g}".strip())
    st.radio("Account", items, horizontal=True, key=row, label_visibility="collapsed", format_func=lambda a: f"{on_button[a]} {a}".strip())
    current = session_state[row]
    session_state["ws_tab"] = current
    return current


#: the steps of the review; no numbers on the buttons (2026-12-05, the owner: the page should give its room to the account)
STEPS = {"1": "Financials", "2": "Supporting", "3": "Comments", "4": "Key findings", "5": "NAV & QoE"}


def _survey_of(work: Any, session_state: Any) -> Any:
    """The state the steps show: the databook's one state (work.state, state.py): what the supervising model made when a survey was run with a model,
    else Python's first reading (the free pass of the survey), made once for this reading of the workbook and kept on the session."""
    if getattr(work.source, "book_state", None) is None:
        with st.spinner("Reading the Financials line by line…"):
            return work.state
    return work.state


def _step_financials(survey: Any) -> None:
    """Step 1: the Financials, line by line: what it is, how much, which tab holds it, what the tab holds, what is missing."""
    shown = [x for x in survey.lines if x.status != "skipped"]
    alone = [x for x in shown if not x.tab]
    st.caption(f"{len(shown)} lines of the Financials to report on, {len(shown) - len(alone)} with a tab" + (f", {len(alone)} with none" if alone else ""))
    rows = [{"": x.statement, "Line": x.name, "Balance (万元)": None if x.value is None else round(x.value / 10000, 1), "Tab": x.tab or "(no tab)", "Status": x.status,
             "The tab holds": (f"{x.support.get('detail_lines', 0)} schedule / {x.support.get('supporting_lines', 0)} supporting / {x.support.get('notes', 0)} notes"
                               if x.tab else f"{len(x.hits)} hit(s) elsewhere"), "Missing": "; ".join(x.gaps)[:140]} for x in shown]
    st.dataframe(rows, use_container_width=True, hide_index=True, height=min(640, 42 + 35 * len(rows)))


def _step_supporting(survey: Any) -> None:
    """Step 2: the agent's working paper on the Financials, line by line: what it opened and searched, what it understood (in its own words), what it kept
    as a note the comment may cite. A line it never looked at is counted and not listed. The steps in order are under it, for whoever wants them."""
    steps = [t for t in survey.trail if t.get("node") in ("open", "search", "keep", "read", "note", "done", "model")]
    if not steps:
        st.info("The agent looked at nothing beyond the tabs. With agent.survey on in config.yml, a model chooses what to open, search and keep, and it is listed here.")
        return
    kept = sum(len(x.kept) for x in survey.lines)
    asked = sum(1 for t in steps if t["node"] == "search" and "ignored" not in str(t.get("gate")))
    st.caption(f"{survey.model_calls} model reply(ies), {len(steps)} step(s), {asked} search(es), {kept} hit(s) kept as notes the comments may cite"
               + (f" · it stopped early: {survey.error}" if survey.error else ""))
    live = [x for x in survey.lines if x.status != "skipped"]
    worked = [x for x in live if getattr(x, "looked", 0) or x.insight or x.kept]
    worked.sort(key=lambda x: -abs(x.value or 0.0))
    rows = []
    for x in worked:
        did = [str(t.get("node")) + (f" {str(t.get('did') or '')[:36]}" if t.get("node") in ("search",) else "") for t in survey.trail if t.get("line") == x.name and t.get("node") in ("open", "search", "keep")]
        rows.append({"Line": x.name, "Balance (万元)": None if x.value is None else round(x.value / 10000, 1), "Tab": x.tab or "(no tab)",
                     "Did": ", ".join(did)[:90], "What the agent understood": " / ".join(x.insight), "Kept as notes": ", ".join(x.kept)})
    if rows:
        st.dataframe(rows, use_container_width=True, hide_index=True, height=min(640, 42 + 35 * len(rows)))
    unseen = len(live) - len(worked)
    if unseen > 0:
        st.caption(f"{unseen} of the {len(live)} lines were not looked at beyond their tab: the agent judged them ordinary.")
    bottom.expander(f"Every step in order ({len(steps)})", lambda: st.dataframe(
        [{"Step": t["step"], "Did": t["node"], "Line": t.get("line") or "", "What": str(t.get("did") or "")[:90], "Result": str(t.get("gate") or "")[:120],
          "Saw / kept": str(t.get("seen") or "")[:140]} for t in steps], use_container_width=True, hide_index=True, height=min(640, 42 + 35 * len(steps))))



# -- agent.explore: the databook's one state on the page (PLAN_agent_state.md S7) ------------------------------------------------------

TIE_MARK = {"ties": "✓ ties", "bridged": "≈ bridged by the adjustment", "differs": "🟠 differs", "not_comparable": "· not comparable"}


def _explore_on(work: Any) -> bool:
    from ..agent import flag as F
    try:
        return F.explore(getattr(work, "config", None))
    except Exception:                                                        # noqa: BLE001 -- a work without a config is the old page
        return False


def _ties_text(b: Any) -> str:
    states = sorted({str(t.get("status")) for t in (b.ties or {}).values()})
    return " / ".join(TIE_MARK.get(x, x) for x in states) or "no tie"


SHADE_READ = "background-color: rgba(255, 200, 0, 0.30)"      # the cells Python reads of a bound range: its label column and its period columns
SHADE_BOUND = "background-color: rgba(255, 200, 0, 0.10)"     # the rest of the range


def _range_shade(shade: Any, b: Any) -> Any:
    """The styles of a range on its sheet (a frame indexed by Excel row and column letter): the label column and the period columns Python reads
    darker, the rest of the range lighter. Seen by eye 2026-12-05: a headline shaded alike over its whole block looked as if Audited and Mgt acc
    were read too; the account's own view (step 3) shades only what was read, and the two now agree. A range with no columns read is shaded alike."""
    from ..agent import explore as X
    r0, r1, c0, c1 = b.region
    read = {X.letter(c) for c in set((b.period_cols or {}).values()) | ({b.label_col} if b.label_col is not None and b.period_cols else set())}
    cols = [X.letter(c) for c in range(c0, c1 + 1) if X.letter(c) in shade.columns]
    for r in range(r0 + 1, r1 + 2):
        if r in shade.index:
            for c in cols:
                shade.loc[r, c] = SHADE_READ if (c in read or not read) else SHADE_BOUND
    return shade


def _range_view(work: Any, b: Any) -> Optional[Any]:
    """A sheet of the workbook round a bound range, as Excel shows it (row numbers, column letters), the range shaded yellow (_range_shade)."""
    from ..agent import explore as X
    raw = X.frames(work.source).get(b.sheet)
    if raw is None or raw.empty or not b.region:
        return None
    r0, r1, c0, c1 = b.region
    top, bottom = max(0, r0 - 4), min(raw.shape[0], r1 + 6)
    right = min(raw.shape[1], max(c1 + 3, EXCEL_COLUMNS // 3))
    view = raw.iloc[top:bottom, :right].map(_cell)
    view.index = [r + 1 for r in range(top, bottom)]
    view.columns = [X.letter(c) for c in range(right)]
    shade = _range_shade(pd.DataFrame("", index=view.index, columns=view.columns), b)
    return view.style.apply(lambda _: shade, axis=None)


def _binding_rows(book: Any) -> List[Dict[str, Any]]:
    """Step 2's table, one row a line, largest first. Every column is of one type: 'Agent steps' was 1 on some rows and '' on others and pyarrow
    refused it (seen 2026-12-05; Streamlit patched the column and logged a traceback, another Streamlit may not), so it is text."""
    from ..agent import state as S
    rows = []
    for x in sorted((x for x in book.lines if x.status != S.SKIPPED), key=lambda x: -abs(x.value or 0.0)):
        head = book.headline_of(x)
        sup = [book.bindings[i] for i in x.supports if i in book.bindings]
        did = sum(1 for t in book.trail if t.get("line") == x.name and t.get("phase") in ("survey", "bind"))
        rows.append({"Line": x.name, "Balance (万元)": None if x.value is None else round(x.value / 10000, 1),
                     "Headline": f"{head.sheet}!{head.range} · {head.stage or 'no stage'}" if head else "(no tab)",
                     "Confirmed": {"": "", "proposed": "a change proposed"}.get(x.confirmed, f"by {x.confirmed}"),
                     "Supports": "; ".join(f"{b.id} {b.sheet}!{b.range} {_ties_text(b)}" for b in sup),
                     "Agent steps": str(did) if did else "", "Understood": " / ".join(x.insight), "Ask": " / ".join(x.questions)})
    return rows


def _step_bindings(work: Any, book: Any, session_state: Any) -> None:
    """Step 2 with agent.explore: one row a line, where its balance is read (the headline range, its stage, who confirmed it) and the ranges bound
    to it with how they tie, what the agent did and understood. A line chosen below shows each of its ranges shaded on its sheet; a person can
    reject one (the agent's support leaves the evidence; Python's reading stays, only marked)."""
    from ..agent import explore as X
    from ..agent import state as S
    live = [x for x in book.lines if x.status != S.SKIPPED]
    agent = [b for b in book.bindings.values() if b.located_by == S.BY_AGENT]
    st.caption(f"{book.model_calls} model reply(ies) · {len(agent)} range(s) bound by the agent ("
               + ", ".join(f"{sum(1 for b in agent if b.status == st_)} {st_}" for st_ in (S.IN_FORCE, S.PROPOSED, S.REJECTED, S.STALE) if any(b.status == st_ for b in agent))
               + f") · {sum(1 for x in live if x.confirmed and x.confirmed != 'proposed')} headline(s) confirmed" + (f" · it stopped early: {book.error}" if book.error else ""))
    rows = _binding_rows(book)
    st.dataframe(rows, use_container_width=True, hide_index=True, height=min(520, 42 + 35 * len(rows)))
    names = [x.name for x in live if book.bindings_of(x.name, live=False)]
    if not names:
        return
    chosen = st.selectbox("A line's ranges", names, key="ws_bind_line")
    for b in book.bindings_of(chosen, live=False):
        head = st.columns([6, 1])
        head[0].markdown(f"**{b.id}** · {b.role} · `{b.sheet}!{b.range}` · {b.stage or 'no stage'} · {_ties_text(b)} · by {b.located_by} · {b.status}"
                         + (f"  \n{b.note}" if b.note else "") + (f"  \nWhy · {b.why}" if b.why else ""))
        if b.status in (S.IN_FORCE, S.PROPOSED) and head[1].button("Reject", key=f"ws_reject_{b.id}", help="Take this range out: the agent's support leaves the evidence"):
            X.unbind(work.source, book, b.id, by=S.BY_PERSON, why="rejected on the page")
            st.rerun()
        view = _range_view(work, b)
        if view is not None:
            st.dataframe(view, use_container_width=True, height=min(TABLE_HEIGHT, 42 + 35 * (b.region[1] - b.region[0] + 11)))
    steps = [t for t in book.trail if t.get("phase") in ("survey", "bind", "person")]
    if steps:
        bottom.expander(f"Every step in order ({len(steps)})", lambda: st.dataframe(
            [{"Step": t.get("step"), "Did": t.get("node"), "Line": t.get("line") or "", "What": str(t.get("did") or "")[:90],
              "Result": str(t.get("gate") or "")[:140]} for t in steps], use_container_width=True, hide_index=True))

_SEVERITY_ICON = {"high": "🔴", "medium": "🟠", "low": "🟡"}


def _figure_line(figure: Dict[str, Any], check: Dict[str, Any]) -> str:
    """A figure of a finding as the agent wrote it, with what Python made of its expression."""
    try:
        # four significant figures, and an amount of a thousand or more with its one decimal: ,.4g wrote 36,279.4 as 3.628e+04 (a book's
        # borrowings on the page, 2026-12-07)
        number = float(figure.get("value"))
        value = f"{number:,.1f}" if abs(number) >= 1000 else f"{number:,.4g}"
    except (TypeError, ValueError):
        value = str(figure.get("value"))
    mark = {"ok": "✓ recomputed", "off": f"⚠ it works out to {check.get('got')}", "foreign": "⚠ it uses a number that is in no table",
            "unreadable": "⚠ the expression could not be worked out", "mixed": "⚠ it puts a part-year amount with a full-year one",
            "sign": "⚠ it gives a number the other sign"}.get(check.get("status"), "")
    return f"- {figure.get('label') or ''}: {figure.get('expr') or ''} = **{value}{figure.get('unit') or ''}** · {mark}"


_AREA_MARK = {"finding": "🔎 finding", "cleared": "✓ looked, nothing for the buyer", "no_data": "— no data in the book", "not_looked": "⚠ the agent did not answer for it"}


def _areas_table(areas: Dict[str, Any]) -> None:
    """The ledger of step 4: every area a buyer's adviser covers, and what became of it. An area the agent never answered for says so; it is not shown as cleared."""
    if not areas:
        return
    open_ones = [a["label"] for a in areas.values() if a["state"] == "not_looked"]
    st.dataframe([{"Area": a["label"], "State": _AREA_MARK.get(a["state"], a["state"]), "What": ("; ".join(a["findings"]) if a["findings"] else a["why"])[:160]} for a in areas.values()],
                 use_container_width=True, hide_index=True, height=42 + 35 * len(areas))
    if open_ones:
        st.caption("Not answered for: " + ", ".join(open_ones) + ". Look again, or read the tables for these yourself.")


def _findings_of(book: Any) -> Optional[Dict[str, Any]]:
    """Step 4's last run as the page reads it, from the state it was kept on; None before the first run, or after one that found and did nothing."""
    inquiry = getattr(book, "inquiry", None) or {}
    if not (book.findings or inquiry.get("steps")):
        return None
    return {"result": {"findings": book.findings, "areas": book.areas, "steps": inquiry.get("steps") or [], "panel": inquiry.get("panel") or "",
                       "error": inquiry.get("error") or "", "model_calls": book.findings_calls}}


def _step_findings(work: Any, session_state: Any) -> None:
    """Step 4: the agent starts from the Financials and goes where it decides to (opens an account, searches the workbook, works a ratio out), as a buyer's
    adviser would, and writes what is worth digging into. The steps that matter appear as it takes them; Python works each figure out again."""
    from .jobs import current_job, findings_target, running_job, start_job, work_identity
    from .jobs_view import collect_findings
    book = work.state
    stored = _findings_of(book)
    top = st.columns([5, 2])
    top[0].caption("The agent starts from the Financials, looks where it decides to, and says what a buyer's adviser would dig into. The figures are worked out again by "
                   "Python; the views are the agent's own.")
    identity = work_identity(work)
    job = current_job(session_state, "findings", identity)
    busy = running_job(session_state) is not None
    started = session_state.get("ws_findings_auto") == identity
    again = (stored is not None or job is not None or started) and top[1].button(
        "Retry investigation" if job is not None and job.snapshot()["status"] == "failed" else "Look again",
        type="primary", key="ws_findings_go", use_container_width=True, disabled=busy,
        help="Explicit new paid attempt, bounded by agent.findings_steps. Disabled while any workspace job is running; navigation never retries a model call.")
    if again or (stored is None and job is None and not started and not busy):
        session_state["ws_findings_auto"] = identity
        _follow_model_choice(work, session_state)  # UI thread only: worker captures this selection
        try:
            job = start_job(session_state, "findings", identity, findings_target(work), retry=bool(again))
        except Exception as exc:  # snapshot/config failure before any model call
            session_state["ws_findings_error"] = f"Could not start investigation: {type(exc).__name__}: {exc}"
            st.error(session_state["ws_findings_error"])
            return
        session_state["ws_findings_auto"] = identity
        session_state.pop("ws_findings_error", None)
    if job is not None:
        if collect_findings(session_state, work, job):
            book, stored = work.state, _findings_of(work.state)
        _activity_box(job, work, session_state)
    elif busy:
        st.info("Another workspace run is still active. Wait for it to finish before starting the investigation.")
    if session_state.get("ws_findings_error"):
        st.info(session_state["ws_findings_error"])
    if not stored:
        return
    _areas_table(stored["result"].get("areas") or {})
    for finding in stored["result"]["findings"]:
        with _bordered():
            st.markdown(f"**{_SEVERITY_ICON.get(finding['severity'], '🟠')} {finding['title']}**")
            st.markdown(finding["what"])
            for figure, check in zip(finding["figures"], finding["checks"]):
                st.markdown(_figure_line(figure, check))
            for w in finding.get("wording") or []:          # what Python found in its words, kept after the agent was asked to correct it
                st.caption("⚠ Python · " + w)
            if finding["why"]:
                st.caption("Why it matters · " + finding["why"])
            if finding["accounts"]:
                st.caption("Open · " + ", ".join(finding["accounts"]))
            if finding.get("lines"):
                book = getattr(work.source, "book_state", None)
                bound = [book.bindings[i] for i in finding.get("bindings") or [] if book is not None and i in book.bindings]
                st.caption("Lines · " + ", ".join(finding["lines"]) + ("  ·  ranges · " + "; ".join(f"{b.id} {b.sheet}!{b.range} {_ties_text(b)}" for b in bound) if bound else ""))
            if finding["ask"]:
                st.caption("Ask management · " + finding["ask"])
    steps = stored["result"].get("steps") or []
    if steps:
        bottom.expander(f"What the agent looked at ({len(steps)} steps)", lambda: st.markdown("\n".join(f"- {t['text']}" for t in steps)))
    if stored["result"].get("panel"):
        bottom.expander("What Python worked out first (the agent starts from this)", lambda: st.text(stored["result"]["panel"]))


def bare_page(session_state: Any) -> bool:
    """The page of the workspace shows no language selector, no "Detected: ..." line and no processing time: the language is chosen before the
    file is processed, and what the page is for is the comments and the data."""
    return workspace_on(session_state)


def render_workspace(session_state: Any, factory: Optional[Callable[[Any], Any]] = None) -> None:
    """The page of a single file. Every closed box on it (what is wrong with an account, the refs of the figures, the steps, the run's activity) is drawn last, full width, under
    everything else (bottom.py, 2026-12-17, the owner); a rerun asked for in the middle of the page leaves none of them drawn, and the next run starts again."""
    bottom.start(session_state)
    try:
        _render_workspace(session_state, factory)
    except BaseException:                                                   # noqa: BLE001 -- a rerun (st.rerun) is an exception too: nothing is left queued for another view
        session_state[bottom.KEY] = None
        raise
    bottom.flush(session_state)


def _render_workspace(session_state: Any, factory: Optional[Callable[[Any], Any]] = None) -> None:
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
    _take_made(session_state)                               # a deck the bar's red button made on the click: its result and its message, before the thread is drawn
    work.source.prefetch_readings = True                    # a person is waiting here: a proposed reading is read ahead (SourceSession.prepare_reading)
    accounts = [k for k in work.source.contracts if k in work.source.dfs]
    if not accounts:
        st.info("The agent found no account to work on in this workbook.")
        return

    from .jobs import current_job, running_job
    from .jobs_view import collect_findings
    findings_job = current_job(session_state, "findings")
    if findings_job is not None:
        collect_findings(session_state, work, findings_job)
    comments = stage(session_state) == "comments"
    if comments:                                                # no Review line over the tabs (2026-12-05, the owner: the room is the account's)
        decision = _decision(session_state)                     # what the run found, until a deck made now replaces it
        marked, notes, _rest = _split_findings(decision, accounts)       # what is about no account (the deck as a whole) is in .delivery.json and not on this page
    else:
        st.markdown("**Data**")
        marked, notes = {}, {}

    if comments:
        if session_state.get("ws_step") not in STEPS:
            session_state["ws_step"] = "3"
        st.markdown(_TABS_CSS + "</style>", unsafe_allow_html=True)
        _draw_bar(session_state, work)                          # the owner, 2026-12-17: the newest deck can be taken from the far right of the bar, whatever step is open
        if findings_job is not None and session_state["ws_step"] != "4":
            _activity_box(findings_job, work, session_state)
        if session_state["ws_step"] in ("1", "2"):
            survey = _survey_of(work, session_state)
            from .evidence_view import financials, run_events, supporting
            if session_state["ws_step"] == "1":
                financials(work, survey, session_state)
            else:
                supporting(work, survey, session_state)
                run_events(session_state)               # the log of the comment run is under Supporting, not over the account (2026-12-09)
            return
        if session_state["ws_step"] == "4":
            _step_findings(work, session_state)
            return
        if session_state["ws_step"] == "5":
            from .bridge_view import render as nav_qoe_step          # the owner, 2026-12-16: the steps get one more, for the NAV and QoE pages
            nav_qoe_step(work, session_state)
            return
    current = _choose(work, accounts, session_state, marked)
    if comments and running_job(session_state) is not None:
        st.info("Investigation running. You can navigate and inspect the source/comment; edits, chat and export resume when it finishes so no competing model calls or reading changes race this attempt.")
        d = _described(work, current)
        if d is not None:
            view = _excel_view(work, work.source.dfs[current], d)
            if view is not None:
                st.caption(f"Excel · {d['sheet']} · current reporting reading")
                st.dataframe(view, use_container_width=True, height=TABLE_HEIGHT)
        _comment(work, current)
    elif comments:
        _tab_grid(work, current, accounts, current, session_state, marked.get(current), notes.get(current))
        _deck_wide(work, session_state, accounts)
    else:
        _data_view(work, current, session_state)                    # the run failed: what was read, no agent
