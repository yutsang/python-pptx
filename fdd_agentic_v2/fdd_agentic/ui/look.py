"""How the page looks: its style sheet, and the pieces of HTML it is made of besides Streamlit's own widgets. No `st.` call here.

2026-12-22, the owner: the page was ugly, and should show the work the way a coding assistant's own page does, as a conversation that can be
scrolled back through, with the progress beside it and each step marked as the LLM's or the code's. Until then it kept the first product's
look. The colours of the widgets are in .streamlit/config.toml; the ones here follow the theme the page is shown in (`light-dark()` reads the
color-scheme Streamlit sets on the page), so nothing has to know which of the two it is.

Two voices, everywhere: what the LLM says is set in a serif, in the warm colour; what code did is set in the sans, in the green one."""
from __future__ import annotations

import re
import time
from numbers import Number
from typing import Any, Dict, List, Optional, Tuple

from .record import CODE, LLM, Record, esc, seconds_text, tokens_text, who_now

CSS = """<style>
.stApp {
  --fa-ink: light-dark(#1f1e1d, #f0eee6); --fa-soft: light-dark(#5e5c56, #b8b5a9); --fa-faint: light-dark(#7b7970, #99968b);
  --fa-page: light-dark(#faf9f5, #262624); --fa-card: light-dark(#ffffff, #30302e); --fa-sunk: light-dark(#f3f1ea, #1f1e1d);
  --fa-line: light-dark(rgba(31,30,29,.13), rgba(240,238,230,.13)); --fa-hover: light-dark(rgba(31,30,29,.05), rgba(240,238,230,.06));
  --fa-llm: light-dark(#a34a27, #e8967a); --fa-llm-bg: light-dark(rgba(193,95,60,.13), rgba(217,119,87,.18));
  --fa-code: light-dark(#2a665f, #8fc7bc); --fa-code-bg: light-dark(rgba(42,102,95,.11), rgba(143,199,188,.14));
  --fa-good: light-dark(#2f7a44, #7fbf8b); --fa-warn: light-dark(#8f5f00, #e3b04f); --fa-bad: light-dark(#b3362c, #f0877d);
  --fa-sans: "Source Sans", "PingFang SC", "Microsoft YaHei", sans-serif; --fa-serif: "Source Serif", "Source Serif 4", Georgia, "PingFang SC", "Microsoft YaHei", serif;
  --fa-mono: "Source Code Pro", Consolas, Menlo, "PingFang SC", "Microsoft YaHei", monospace;
}
footer, [data-testid="stDecoration"], [data-testid="stStatusWidget"] {display: none;}
[data-testid="stHeader"] {background: transparent;}
[data-testid="stMain"] {overflow-anchor: none;}
.stMain .block-container, [data-testid="stMainBlockContainer"] {max-width: 1560px; padding: 2.6rem 2.4rem 1.5rem;}
.fa-made {color: var(--fa-faint); font-size: .75rem; text-align: center; padding: 1rem 0 0;}

/* Streamlit draws a markdown element 1rem shorter than it is, for the space a <p> leaves under itself; these pieces end without one */
[data-testid="stMarkdownContainer"] > [class^="fa-"] {margin-bottom: 1rem;}
:where([data-testid="stMarkdownContainer"] > [class^="fa-"]) {font-family: var(--fa-sans);}

/* names */
.fa-brand {font-family: var(--fa-serif); font-size: 1.35rem; font-weight: 600; line-height: 1.3; color: var(--fa-ink); letter-spacing: -.01em; padding: 0 0 .35rem;}
.fa-brand span {color: var(--fa-llm);}
.fa-label {font-size: .75rem; font-weight: 600; line-height: 1.2rem; color: var(--fa-faint); padding: .7rem .55rem 0;}
.fa-h1 {font-family: var(--fa-serif); font-size: 2rem; font-weight: 600; line-height: 1.2; color: var(--fa-ink);}
.fa-lead {color: var(--fa-soft); font-size: 1rem; line-height: 1.55; padding-top: .4rem;}
.fa-title {font-family: var(--fa-serif); font-size: 1.45rem; font-weight: 600; line-height: 1.25; color: var(--fa-ink); overflow-wrap: anywhere;}
.fa-sub {color: var(--fa-soft); font-size: .9rem; padding-top: .15rem; overflow-wrap: anywhere;}
.fa-sub b {font-weight: 600; color: var(--fa-ink);}

/* who did it */
.fa-tag {display: inline-block; min-width: 2.9rem; box-sizing: border-box; text-align: center; font-size: .66rem; font-weight: 700; letter-spacing: .04em; line-height: 1.35rem;
         border-radius: .35rem; padding: 0 .4rem;}
.fa-tag.fa-llm {color: var(--fa-llm); background: var(--fa-llm-bg);}
.fa-tag.fa-code {color: var(--fa-code); background: var(--fa-code-bg);}
.fa-tag.fa-you {color: var(--fa-soft); background: var(--fa-hover);}
.fa-pill {display: inline-block; vertical-align: middle; font-family: var(--fa-sans); font-size: .78rem; font-weight: 600; line-height: 1.5rem; border-radius: 1rem; padding: 0 .7rem; background: var(--fa-hover); color: var(--fa-soft); white-space: nowrap;}
.fa-pill.good {color: var(--fa-good);} .fa-pill.warn {color: var(--fa-warn);} .fa-pill.bad {color: var(--fa-bad);}

/* the progress of a run */
.fa-card {background: var(--fa-card); border: 1px solid var(--fa-line); border-radius: .8rem; padding: .95rem 1.15rem;}
.fa-note {border: 1px dashed var(--fa-line); border-radius: .8rem; padding: .9rem 1.15rem; color: var(--fa-soft); font-size: .92rem;}
.fa-phases {display: grid; grid-template-columns: repeat(3, 1fr); gap: 1.2rem;}
.fa-phase {border-top: 3px solid var(--fa-line); padding-top: .55rem; color: var(--fa-faint);}
.fa-phase.done {border-color: var(--fa-code); color: var(--fa-soft);} .fa-phase.now {border-color: var(--fa-llm); color: var(--fa-ink);}
.fa-phase b {display: block; font-size: .95rem; font-weight: 600; color: inherit;}
.fa-phase small {font-size: .8rem; display: flex; gap: .35rem; align-items: center; flex-wrap: wrap; padding-top: .2rem;}
.fa-bar {height: .5rem; border-radius: .3rem; background: var(--fa-hover); overflow: hidden; margin: .9rem 0 .6rem;}
.fa-bar i {display: block; height: 100%; border-radius: .3rem; background: var(--fa-llm); transition: width .5s;}
.fa-sums {display: flex; flex-wrap: wrap; gap: .3rem 1.4rem; font-size: .84rem; color: var(--fa-soft); font-variant-numeric: tabular-nums;}
.fa-sums b {color: var(--fa-ink); font-weight: 600;}

/* the sections, while they are being written */
.fa-list {font-size: .9rem;}
.fa-list div:not(.fa-label) {display: flex; gap: .45rem; line-height: 1.35rem; padding: .27rem .55rem; color: var(--fa-faint);}
.fa-list span {overflow: hidden; text-overflow: ellipsis; white-space: nowrap;}
.fa-list i {font-style: normal; width: 1rem; text-align: center; flex: none;}
.fa-list .done {color: var(--fa-soft);} .fa-list .done i {color: var(--fa-good);}
.fa-list .now {color: var(--fa-ink); font-weight: 600;} .fa-list .now i {color: var(--fa-llm); animation: fa-pulse 1.4s ease-in-out infinite;}
@keyframes fa-pulse {50% {opacity: .25;}}
@media (prefers-reduced-motion: reduce) {.fa-list .now i, .fa-now .fa-dot {animation: none !important;} .fa-bar i {transition: none;}}

/* the record */
.st-key-fa_follow, .st-key-fa_record {border: 1px solid var(--fa-line); border-radius: .8rem; background: var(--fa-card); padding: .6rem .3rem .6rem 1rem; scrollbar-width: auto;
                                    scrollbar-color: var(--fa-faint) transparent;}
/* as tall as the window leaves room for. Streamlit gives the height it is told to the box around this one, which would stretch it back */
[data-testid="stLayoutWrapper"]:has(> .st-key-fa_follow, > .st-key-fa_record) {flex: none !important; height: auto !important;}
.st-key-fa_follow.st-key-fa_follow, .st-key-fa_record.st-key-fa_record {flex: none; height: calc(100vh - 23.2rem) !important; min-height: 18rem;}
.st-key-fa_follow.st-key-fa_follow {flex-direction: column-reverse; justify-content: flex-start;}
.st-key-fa_follow > *, .st-key-fa_record > * {flex: none; margin-bottom: auto;}
.st-key-fa_follow_flow.st-key-fa_follow_flow, .st-key-fa_record_flow.st-key-fa_record_flow {gap: 0;}
.fa-steps {font-size: .9rem; color: var(--fa-ink);}
.fa-step {display: grid; grid-template-columns: 2.9rem minmax(0, 1fr) auto; gap: 0 .8rem; align-items: start; padding: .22rem .8rem .22rem 0;}
.fa-is-llm {padding-top: .95rem; padding-bottom: .3rem;} .fa-is-you {padding: .5rem .8rem .5rem 0;}
.fa-said {font-family: var(--fa-serif); font-size: 1.03rem; line-height: 1.55; white-space: pre-wrap; overflow-wrap: anywhere;}
.fa-quiet {color: var(--fa-faint);}
.fa-meta {font-size: .76rem; color: var(--fa-faint); white-space: nowrap; font-variant-numeric: tabular-nums; line-height: 1.35rem;}
.fa-is-code {font-size: .86rem; color: var(--fa-soft);} .fa-is-code .fa-body {line-height: 1.35rem;}
.fa-what {color: var(--fa-soft);} .fa-about {color: var(--fa-ink); font-weight: 600; overflow-wrap: anywhere;}
.fa-result {color: var(--fa-faint); padding-left: .7rem;}
.fa-refused .fa-result, .fa-refused .fa-why, .fa-is-llm .fa-why {color: var(--fa-warn);} .fa-broke .fa-result, .fa-broke .fa-what, .fa-broke .fa-why {color: var(--fa-bad);}
.fa-why {font-size: .84rem; line-height: 1.45; padding: .05rem 0 .25rem; overflow-wrap: anywhere;}
.fa-steps summary {cursor: pointer; list-style: none; border-radius: .35rem; margin: 0 -.4rem; padding: 0 .4rem;} .fa-steps summary::-webkit-details-marker {display: none;}
.fa-steps summary::after {content: ""; display: inline-block; width: .3rem; height: .3rem; margin: 0 .2rem .12rem .6rem; border: solid var(--fa-faint); border-width: 0 1.5px 1.5px 0; transform: rotate(-45deg);}
.fa-steps details[open] > summary::after {transform: rotate(45deg); margin-bottom: .2rem;}
.fa-steps summary:hover {background: var(--fa-hover);}
.fa-raw {font-family: var(--fa-mono); font-size: .76rem; line-height: 1.5; background: var(--fa-sunk); color: var(--fa-soft); border-radius: .5rem; padding: .6rem .8rem; margin: .15rem 0 .5rem;
         max-height: 17rem; overflow: auto; white-space: pre-wrap; overflow-wrap: anywhere;}
.fa-io {font-size: .74rem; color: var(--fa-faint); padding-top: .3rem;}
.fa-text {font-family: var(--fa-serif); font-size: .98rem; line-height: 1.6; color: var(--fa-ink); border-left: 3px solid var(--fa-llm); padding: .1rem 0 .1rem .8rem; margin: .3rem 0 .5rem; white-space: pre-wrap;}
.fa-words {white-space: pre-wrap; color: var(--fa-soft); padding-top: .15rem;}
.fa-think summary {font-size: .8rem; color: var(--fa-faint);} .fa-think div {font-size: .84rem; line-height: 1.55; color: var(--fa-soft); white-space: pre-wrap; padding: .2rem 0 .4rem;}
.fa-now {display: flex; align-items: center; gap: .8rem; color: var(--fa-soft); font-size: .9rem; padding: .7rem 0 .4rem;}
.fa-now .fa-dot {width: .5rem; height: .5rem; border-radius: 50%; background: currentColor; animation: fa-pulse 1.2s ease-in-out infinite;}
.fa-now .fa-tag.fa-llm ~ .fa-dot {color: var(--fa-llm);} .fa-now .fa-tag.fa-code ~ .fa-dot {color: var(--fa-code);}

/* the report's text and what is marked in it */
.fa-paper {background: var(--fa-card); border: 1px solid var(--fa-line); border-radius: .8rem; padding: 1rem 1.2rem; line-height: 1.7; font-size: .98rem; color: var(--fa-ink);}
.fa-paper p {margin: 0 0 .8rem;} .fa-paper p:last-child {margin: 0;}
.fa-paper .fa-person {border-left: 3px solid var(--fa-faint); padding-left: .7rem;}
.fa-mark {border-radius: .25rem; padding: .05rem .2rem; box-decoration-break: clone; -webkit-box-decoration-break: clone;}
.fa-mark.red {background: light-dark(rgba(220,70,55,.16), rgba(240,120,108,.26)); border-bottom: 2px solid var(--fa-bad);}
.fa-mark.orange {background: light-dark(rgba(230,150,20,.18), rgba(227,176,79,.24)); border-bottom: 2px solid var(--fa-warn);}
.fa-mark.blue {background: light-dark(rgba(70,120,200,.13), rgba(130,170,235,.2)); border-bottom: 2px solid light-dark(#3f6fb5, #8db1ea);}
.fa-key {display: flex; flex-wrap: wrap; gap: .3rem 1.1rem; font-size: .8rem; color: var(--fa-soft); padding: .5rem 0 .2rem;}
.fa-find {display: grid; grid-template-columns: 5.4rem minmax(6rem, 13rem) minmax(0, 1fr); gap: .15rem 1rem; padding: .55rem 0; border-top: 1px solid var(--fa-line); font-size: .9rem; line-height: 1.5; color: var(--fa-ink);}
.fa-find:first-child {border-top: 0;} .fa-find small {color: var(--fa-faint); font-size: .76rem; overflow-wrap: anywhere;} .fa-find b {font-weight: 600; overflow-wrap: anywhere;}

/* a table of the workbook */
.fa-table {border: 1px solid var(--fa-line); border-radius: .8rem; background: var(--fa-card); overflow: auto; font-size: .86rem; color: var(--fa-ink);}
.fa-table > div {display: table; min-width: 100%; font-variant-numeric: tabular-nums;}
.fa-table > div > div {display: table-row;} .fa-table > div > div:hover {background: var(--fa-hover);}
.fa-table span {display: table-cell; padding: .42rem .8rem; border-top: 1px solid var(--fa-line); vertical-align: top; min-width: 3.5rem;}
.fa-table span:first-child {min-width: 9rem;} .fa-table .n {text-align: right; white-space: nowrap;}
.fa-table .h span {position: sticky; top: 0; border-top: 0; background: var(--fa-card); box-shadow: inset 0 -1px var(--fa-line); color: var(--fa-soft); font-weight: 600; font-size: .8rem;}

/* Streamlit's own pieces */
[data-testid="stSidebar"] {border-right: 1px solid var(--fa-line);}
[data-testid="stSidebarHeader"] {height: 2.6rem; margin-bottom: 0;}
[data-testid="stSidebarUserContent"] {padding-bottom: 2rem;}
[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {gap: .5rem;}
.st-key-fa_sections.st-key-fa_sections {gap: .1rem;}
[class*="st-key-go_"] button {border: 0; background: transparent; box-shadow: none; padding: .1rem .55rem; min-height: 1.9rem; color: var(--fa-soft); font-weight: 400;}
[class*="st-key-go_"] button:hover {background: var(--fa-hover); color: var(--fa-ink);}
[class*="st-key-go_"] button[data-testid="stBaseButton-primary"] {background: var(--fa-llm-bg); color: var(--fa-ink); font-weight: 600;}
[class*="st-key-go_"] button, [class*="st-key-go_"] button div, [class*="st-key-go_"] button span {justify-content: flex-start; text-align: left; min-width: 0;}
[class*="st-key-go_"] button p {overflow: hidden; text-overflow: ellipsis; white-space: nowrap;}
/* the steps: a radio drawn as tabs. What is hidden is the circle, whichever of Streamlit's two markups the version has: every box of the label that is not its text. */
.st-key-ws_step, .st-key-ws_step > div, .st-key-ws_step [role="radiogroup"] {width: 100% !important; max-width: none;}
.st-key-ws_step [role="radiogroup"] {gap: 0; flex-wrap: wrap; border-bottom: 1px solid var(--fa-line);}
.st-key-ws_step [role="radiogroup"] label {margin: 0 0 -1px; padding: .5rem 1rem .6rem; border-bottom: 2px solid transparent; cursor: pointer;}
.st-key-ws_step [role="radiogroup"] label div:not(:has([data-testid="stMarkdownContainer"]), [data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] *) {display: none;}
.st-key-ws_step [role="radiogroup"] label p {font-size: .95rem; color: var(--fa-soft); white-space: nowrap;}
.st-key-ws_step [role="radiogroup"] label:hover p {color: var(--fa-ink);}
.st-key-ws_step [role="radiogroup"] label:has(input:checked) {border-color: var(--fa-llm);} .st-key-ws_step [role="radiogroup"] label:has(input:checked) p {color: var(--fa-ink); font-weight: 600;}
.st-key-fa_setup.st-key-fa_setup {max-width: 46rem; margin: 0 auto; padding-top: 1rem;}
</style>"""


def tag(who: str) -> str:
    return f'<span class="fa-tag fa-{who.lower()}">{who}</span>'


def pill(text: str, tone: str = "") -> str:
    return f'<span class="fa-pill {tone}">{esc(text)}</span>'


#: phase -> (its name while it is to come, going on, over; who does it)
PHASES = {"read": ("Read the workbook", (CODE,)), "write": ("Write the report", (LLM, CODE)), "deck": ("Make the deck", (CODE,))}


def note(text: str) -> str:
    """Something the page has to say that is neither a warning nor an error: a section with nothing in it, a list with nothing on it."""
    return f'<div class="fa-note">{esc(text)}</div>'


def progress(run: Any, record: Record, now: float) -> str:
    """The card over the record: the three phases with who does each, how many sections are dealt with, and what each side has used."""
    from .runner import DECK, READ, WRITE
    scope = run.scope()
    done = sum(1 for k in scope if run.dealt_with(k))
    order = [READ, WRITE, DECK]
    cells = []
    for phase in order:
        name, who = PHASES[phase]
        times = run.times.get(phase)
        state = "done" if (times and len(times) == 2) or phase not in run.phases else "now" if times else ""
        took = seconds_text((times[1] if len(times) == 2 else now) - times[0]) if times else "done before" if phase not in run.phases else ""
        note = f"{done} of {len(scope)} sections" if phase == WRITE and scope else took
        cells.append(f'<div class="fa-phase {state}"><b>{name}</b><small>{"".join(tag(w) for w in who)} {note}</small></div>')
    share = 100 * done / len(scope) if scope else 0
    return (f'<div class="fa-card"><div class="fa-phases">{"".join(cells)}</div><div class="fa-bar"><i style="width:{share:.0f}%"></i></div>'
            f'{sums(record, elapsed=now - run.started)}</div>')


def sums(record: Record, elapsed: float = 0.0) -> str:
    """What each side of a run has done: the LLM's replies, their seconds and tokens; the tools code ran."""
    whole = f'<span><b>{seconds_text(max(1.0, elapsed))}</b> so far</span>' if elapsed else ""
    trouble = (f", {record.refused} refused" if record.refused else "") + (f", {record.broke} broke" if record.broke else "")
    llm = [f"<b>{record.replies}</b> replies", seconds_text(record.llm_seconds) if record.llm_seconds else "", tokens_text(record.tokens) if record.tokens else "", esc(record.model)]
    return (f'<div class="fa-sums">{whole}' + (f'<span>{tag(LLM)} {", ".join(v for v in llm if v)}</span>' if record.replies else "")
            + (f'<span>{tag(CODE)} <b>{record.calls}</b> tool calls, {seconds_text(record.code_seconds)}{trouble}</span>' if record.calls else "") + "</div>")


def now_line(run: Any, record: Record) -> str:
    """The last line of the record while the run goes on: whose turn it is, and what it is doing."""
    from .runner import DECK, READ
    if run.stopping:
        who, doing = CODE, "stopping after the step it is in"
    elif run.phase == READ:
        who, doing = CODE, "reading the workbook and tying each account to the Financials"
    elif run.phase == DECK:
        who, doing = CODE, "making the deck"
    else:
        who, doing = who_now(record)
    waited = time.time() - record.heard if record.heard and not run.stopping else 0
    return f'<div class="fa-now">{tag(who)}<span class="fa-dot"></span><span>{esc(doing)}{f" · {waited:.0f} s" if waited >= 3 else ""}</span></div>'


def checklist(rows: List[Tuple[str, List[Tuple[str, str]]]]) -> str:
    """`rows`: (group, [(name, state)]), state: done | left | now | ''."""
    icon = {"done": "✓", "left": "–", "now": "●", "": "○"}
    out = []
    for group, items in rows:
        out.append(f'<div class="fa-label">{esc(group)}</div>')
        out += [f'<div class="{"done" if state == "left" else state}"><i>{icon[state]}</i><span>{esc(name)}</span></div>' for name, state in items]
    return f'<div class="fa-list">{"".join(out)}</div>'


def findings_html(findings: List[Dict[str, Any]], names: Dict[str, str]) -> str:
    tone = {"blocked": ("Blocked", "bad"), "review": ("To review", "warn"), "info": ("To know", "")}
    rows = []
    for f in findings:
        word, colour = tone.get(str(f.get("severity")), (str(f.get("severity")), ""))
        about = str(f.get("section") or f.get("account") or "")
        rows.append(f'<div class="fa-find"><span>{pill(word, colour)}</span><span><b>{esc(names.get(about, about) or "The report")}</b><br><small>{esc(f.get("code"))}</small></span>'
                    f'<span>{esc(f.get("message"))}</span></div>')
    return f'<div class="fa-card">{"".join(rows)}</div>'


def _cell(value: Any) -> Tuple[str, bool]:
    """(what a cell shows, whether it is a figure). A missing cell shows as nothing, whichever string dtype the machine's pandas uses."""
    if value is None or value != value:
        return "", False
    if isinstance(value, Number) and not isinstance(value, bool):
        number = float(value)
        text = f"{abs(number):,.0f}" if number == int(number) or abs(number) >= 1000 else f"{abs(number):,.4g}"
        return (f"({text})" if number < 0 else text), True
    text = ", ".join(str(v) for v in value) if isinstance(value, (list, tuple)) else str(value)
    return ("", False) if text in ("nan", "NaN", "None", "<NA>", "NaT") else (text, bool(re.fullmatch(r"[(+\-]?[\d,.]+[)%]?", text.strip())))


def table(frame: Any, height: int = 34) -> str:
    """A frame as it was read, for a person: figures to the right, with separators and negatives in brackets as the deck prints them. Built from
    its cells by position and nothing else: the reader's frames carry other frames in `.attrs`, which pandas 3 compares whenever it copies one."""
    columns = [[_cell(v) for v in frame.iloc[:, i].tolist()] for i in range(frame.shape[1])]
    right = [bool(c) and sum(n for _t, n in c) * 2 >= sum(1 for t, _n in c if t) > 0 for c in columns]
    line = lambda cells, css="": f'<div{css}>' + "".join(f'<span{" class=n" if r else ""}>{esc(t)}</span>' for t, r in zip(cells, right)) + "</div>"     # noqa: E731
    rows = "".join(line([c[i][0] for c in columns]) for i in range(len(frame)))
    head = line(["" if str(c).startswith("Unnamed:") else str(c) for c in frame.columns], ' class="h"')
    return f'<div class="fa-table" style="max-height:{height}rem"><div>{head}{rows}</div></div>'


def header(title: str, facts: List[str], status: Optional[Tuple[str, str]] = None) -> str:
    mark = f" &nbsp;{pill(*status)}" if status else ""
    return f'<div class="fa-head"><div class="fa-title">{esc(title)}{mark}</div><div class="fa-sub">{" · ".join(esc(f) for f in facts if f)}</div></div>'
