"""The NAV and QoE pages of a book's deck (2026-12-14, agent.nav_qoe): when to make them, finding the tables, writing about them, and what the delivery says.

A ticked book gets two pages after the others (pptx/bridge_slides.py): the QoE table and the NAV table, drawn from the cells of the databook (workbook/bridges.py).
Each table is also an evidence contract (ai/bridge_contract.py, the accounts `__QoE__` and `__NAV__`), so the agent writes the page's commentary the way it writes an
account's, and every sentence is held to the cells it cites. Only the sentences the verifier passed reach the page; the others are left out and the delivery lists
them, and the ones that say WHY or what lies beyond the table (nothing in the databook supports them) are listed as what the databook does not have (BRIDGE_CONTEXT_NEEDED).
A person's remark for a page (guidance under `__QoE__` / `__NAV__`) is still read as notes of kind person_remark that a sentence may cite, but the app has no box for it
since 2026-12-14 (the owner did not want one): only a script that passes guidance reaches it.

Two switches, both needed. agent.nav_qoe (config, off) is the kill switch; the tick box "inc NAV&QoE" of the left panel (session.include_bridges) is the
person's choice for this book. With either off nothing here runs: no search, no contract, no page, no finding, and the deck is the one it always was.
"""
from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

KINDS = ("QoE", "NAV")
ACCOUNT_OF = {"QoE": "__QoE__", "NAV": "__NAV__"}
#: what the writer is told about a page, by language: the table's structure and the order of the paragraph. No figure and no client's word (the figures are the
#: table's, and what lies beyond it is not said unless a note of the evidence says it).
#: added to the writer's brief of the research pages (2026-12-17, the owner: with no note the agent still traces the source across the tabs and writes it, as far as the databook goes)
_TRACE = {
    "Chi": ("项目的金额也可能写在databook其他tab的某一行：证据的supporting_tables里标题为found for '项目名称'的表，就是Python按该项目的金额找到的行（where是它的位置，每一列是一个期间的金额；"
            "项目由几个子项加总时，每个子项各有一张表）。没有note说明原因时，为每个有这样的表的项目各另写一句来源说明（每一张found for的表都要有一句引用它；一句只写一个项目，不要把几个项目合成一句，同一项目的几个子项可以写在一句里）：用报告正文的写法说这一行是什么、各期金额是多少（行名照databook原样写，每个金额紧跟它自己的期间），"
            "期间的写法跟着这一行的性质：资产负债表的行（期末余额）写“2023年末”“2025年7月末”，利润表的行（收入、成本、费用、税金等一段期间的发生额）写“2023年度”“2025年1-7月”，同一句里不要混用；例如“对应应收账款中某公司的款项，2023年末至2025年7月末均为411.8万元”，“对应税金及附加中的某项，2023年度为35.2万元，2025年1-7月为20.1万元”（tab名后面直接接“中的”，不加“表”字，不写“应收账款表中的”），kind写amount，cites引用那张（或那几张）表的ref，不写cause_cites。"
            "不要写“该金额同时写在某某表的某某行”这类对账用语，不要写行号，也不要写Financials这张表；不满1万元的金额写整数元（116元，不写116.15元）；"
            "只写这一行是什么和它的金额，不写它为什么在那里，也不推测它与该项目有什么关系（同一个数字也可能只是巧合）；这句不要以项目的名称开头。"),
    "Eng": ("The amount of an item may also be written in a row of another tab: a table of EVIDENCE's supporting_tables titled found for '<the item>' is the row Python found by that item's amount "
            "(`where` is its place, each column is a period's amount; an item that adds up several lines has one table for each line). When no note gives an item's reason, write one more sentence "
            "for each such item (every table found for an item is cited by one; a sentence is about ONE item, never two items in one sentence; the lines of one item may share a sentence) that says where its source is, as a report would write it: what that row is and its amount for each period (the row's name as the databook writes it, each amount right after its own "
            "period; the period words follow the row: a balance sheet row (a balance) is 'at the end of 2023' / 'at 31 July 2025', a profit and loss row (income, cost, expense, tax: an amount over a span) is 'in FY2023' / 'in the seven months to July 2025', and one sentence does not mix the two), for example 'corresponds to the receivable from X, 4.1 million at the end of every period' or 'corresponds to the taxes and surcharges in tab Y, 0.35 million in FY2023', with kind amount, the refs of that table (or those tables) in cites and no cause_cites. "
            "Do not write 'this amount is also written in tab X, row Y' or any such reconciliation talk, no row number and not the Financials tab; an amount under 10 thousand yuan is written in whole "
            "yuan (116, not 116.15); say only what the row is and what it holds, never why it is there or what it has to do with the item (the same number can be a coincidence); the sentence does "
            "not begin with the item's name."),
}

_BRIEF = {
    "Chi": {
        "QoE": ("这是盈利质量分析（QoE）页的评论，表格已在页面上，数字全部来自databook里的那张表。表的结构：从报告的EBITDA出发，加上管理层判断的各项调整，得到调整后的EBITDA，"
                "表末的“其他考虑事项”只列出、不计入合计。写法：你写的前三句会放在页面顶部作摘要，各项明细由页面自己列在表格旁边，所以前三句按这个顺序写："
                "第一句写最后的合计在每个期间的金额，称呼它时用证据totals里的name，即表里该行的完整名称（表里有两个名称相近的合计行时，如示意性调整后与正常化调整后，不要把其中一个简写成“调整后EBITDA”），每个金额紧跟在它自己的期间后面；"
                "第二句只写一行比率：名称里带有第一句那个合计的名称的那一行（合计叫“X”，就写“X率”或“X%”那一行）在每个期间的数值，引用证据里它自己的D；表里其他口径的比率行（名称里没有这个合计的名称的）一律不写，即使它们也叫EBITDA率；不要自己算比率，也不要写表里没有的比率；"
                "第三句写示意性会计调整和正常化调整包括哪些项目，只写表里这两部分的项目名称，不写小计和合计，不写金额，也不说哪个项目属于哪一部分、各部分之间是什么关系。"
                "“其他考虑事项”下的项目只列示，不是调整，也不在任何合计里：任何一句都不要把它们称作调整、调减或扣减项，也不要说它们影响了哪个合计。"
                "只写这三句，到此为止（表里已有的金额、比率、变动、各项的关系都不要再写）；只有证据的notes里有原因或背景时，才另写一句并引用该note。"
                "无论哪一句：涉及两个期间时，每个金额紧跟在它自己的期间后面，只属于某一期的调整项单独写一句并写明期间；调整项的方向用“调增”“调减”，同一句里各项方向必须一致，方向不同的分句写；"
                "描述变动时只写表内各项的变化，不要用“由于”“因为”“主要由于”这类原因用语；"
                "表里每个有附注编号的项目，页面会另外逐项列出各期金额，所以任何一句都不要写这些项目的金额，也不要写“其他考虑事项”里的项目。"),
        "NAV": ("这是净资产（NAV）页的评论，表格已在页面上，数字全部来自databook里的那张表。表的结构：从管理层账面净资产出发，加上各项调整，得到调整后的净资产，"
                "表末的“其他考虑事项”只列出、不计入合计。写法：你写的前三句会放在页面顶部作摘要，各项明细由页面自己列在表格旁边，所以前三句按这个顺序写："
                "第一句写我方基于管理层账面净资产提出了哪些示意性调整，只写表里调整部分的项目名称，不写小计，不写金额；"
                "第二句写最新日期调整后的净资产，并说明它由账面净资产加调整而来；证据permissions里某期的why写明画出的各行加起来与合计略有差额时，这些行只是“主要调整”：写“主要调整包括”，不要写“经A、B后得出”，也不要写“经上述调整后得出”这类把前一句的几项说成全部调整的话，也不要把它们的和说成调整的全部；"
                "第三句写建议贵方考虑哪些其他考虑事项，只写表里“其他考虑事项”下的项目名称，名称照表里原样写（名称开头的“调减”“调增”也是名称的一部分），不写金额。"
                "只写这三句，到此为止（表里已有的金额、变动都不要再写）；只有证据的notes里有原因或背景时，才另写一句并引用该note。"
                "无论哪一句：涉及两个日期时，每个金额紧跟在它自己的日期后面；调整项的方向用“调增”“调减”，同一句里各项方向必须一致，方向不同的分句写；"
                "表里每个有附注编号的项目，页面会另外逐项列出各期金额，所以任何一句都不要写这些项目的金额。"),
        "rule": ("调整的原因、背景和管理层的看法，只在证据的notes里有（包括kind为person_remark的使用者说明）时才写，并引用该note；没有就写进unresolved，不要推测。"
                 "一句只写一件事，所有数字来自证据，不要引用表里没有的数字。"),
        #: added when agent.nav_qoe_yi_from is set: the team writes 亿元 from one hundred million yuan, and a figure so written is read back by the verifier like any other
        "yi": "金额的绝对值达到一亿元及以上时用亿元为单位，保留两位小数；低于一亿元仍用万元，保留一位小数。",
        #: added with agent.nav_qoe_research (2026-12-16): the writer may look in the databook for the reason of an item, and writes it under the item's name
        #: agent.nav_qoe_band python (2026-12-17): the page writes the summary and every item's figures itself, so the writer is asked for the reasons alone
        "causes": ("这是{page}页右侧各项目原因的查找任务。页面顶部的摘要句和各项目的金额都由页面自己写，表格也已在页面上：你一句摘要也不要写，不要重复表里的金额。"
                   "证据里NOT IN EVIDENCE列出的是缺少调整原因、处理方式及影响的项目，其中写明了它的数字取自哪些tab。对每个这样的项目，先根据项目名称、它的数字所取自的tab和相关科目的明细表，"
                   "自己决定去哪里查、用什么词查；这次没查到就换一个线索再查（项目名称里的其他词、来源tab的说明或备注列、相关科目的明细表），查找次数有限，不要重复同一个查找。"
                   "查到的单元格文字会成为证据里的note：只有note确实说明了该项目的调整原因、处理方式或影响时，才写一句，以该项目在表里的名称开头，后接冒号，再写原因、处理及影响，"
                   "kind写cause，cause_cites引用该note；只写note里有的内容，不要推测，什么也没查到的项目不写。"),
        "page": {"QoE": "盈利质量分析（QoE）", "NAV": "净资产（NAV）"},
        "research": ("证据里NOT IN EVIDENCE列出的是表中缺少原因的项目：可以按提示在databook里查找（可用的查找和次数见后面的说明）；前三句照常先写，不要因为在查而不写。"
                     "查到的单元格文字会成为证据里的note：只有note确实说明了某个项目的原因或明细时，才另写一句，以该项目在表里的名称开头，后接冒号，再写原因，kind写cause，cause_cites引用该note；"
                     "只写note里有的内容，不要推测，什么也没查到的项目不写。"),
    },
    "Eng": {
        "QoE": ("This is the commentary of the quality of earnings (QoE) page; the table is already on the page and every figure comes from that table of the databook. "
                "The table starts from reported EBITDA, adds the adjustments management judged, and reaches adjusted EBITDA; 'other considerations' under it are listed and "
                "not summed. Write: the first three sentences you write are put at the top of the page as its summary and the page lists every detail itself beside the table, "
                "so write those three in this order: the first gives the last total's amount in every period, calling it by the `name` the evidence's totals give, the full name "
                "of its row in the table (when two totals have similar names, such as the illustratively adjusted and the normalised EBITDA, never shorten either to 'adjusted "
                "EBITDA'), each amount right after its own period; the second gives the ratio row of the table that goes with it (an EBITDA margin) for every period, "
                "write only the one ratio row whose name contains the name of the first sentence's total (a total called 'X' goes with the row 'X margin' or 'X %'), citing its own D of the "
                "evidence; never write another basis of ratio of the table, even when it is also called an EBITDA margin; do not work out a ratio yourself and do not write one the table "
                "does not have; the third says which items the illustrative accounting adjustments and the normalisation adjustments "
                "contain, by the names the table gives them, with no subtotal, no total and no amount, and without saying which item belongs to which part or how the parts relate. "
                "The items under 'other considerations' are only listed: they are not adjustments and are in no total, so no sentence calls them adjustments, reductions or "
                "deductions or says which total they affect. Write those three sentences and stop (do not write again an amount, ratio, movement or relation the table already "
                "has); write a further sentence only when a note of the evidence gives a reason or background, and cite that note. In any sentence: when it names two "
                "periods put each amount right after its own period, and write an adjustment that belongs to one period as a sentence of its own naming that period; give the "
                "direction of adjustments as an increase or a decrease only when every item of the sentence moves the same way, and write items that move differently in separate "
                "sentences; when describing a change, only describe the changes of the items of the table and do not use 'because', 'due to' or 'mainly owing to'; every item of "
                "the table that has a note number is listed by the page itself with its figures for each period, so no sentence gives the amount of such an item, and do not write "
                "the items under 'other considerations'."),
        "NAV": ("This is the commentary of the net assets (NAV) page; the table is already on the page and every figure comes from that table of the databook. "
                "The table starts from management's net assets, adds the adjustments, and reaches adjusted net assets; 'other considerations' under it are listed and not "
                "summed. Write: the first three sentences you write are put at the top of the page as its summary and the page lists every detail itself beside the table, "
                "so write those three in this order: the first says which illustrative adjustments we propose to management's net assets, by the names of the table's adjustment "
                "lines only, with no subtotal and no amount; the second gives the adjusted net assets at the latest date and that they are management's net assets plus "
                "adjustments (when a period's `why` under permissions says the lines drawn do not quite add up to the total, they are only 'the main adjustments': write "
                "'the main adjustments include', never 'after A and B', never 'after the adjustments above' (as if the lines just named were all of them), and never give their sum as all "
                "of the adjustments); the third says which other considerations we suggest the reader weighs, by the names of the items under 'other considerations' only, written "
                "as the table writes them (a name that begins with 'reduction of' or 'addition of' keeps those words), with no amount. Write those three sentences and stop (do not "
                "write again an amount or movement the table already has); write a further sentence only when a note of the evidence gives a reason or background, and cite that note. In any sentence: when it names two "
                "dates put each amount right after its own date; give the direction of adjustments as an increase or a decrease only when every item of the sentence moves the same "
                "way, and write items that move differently in separate sentences; every item of the table that has a note number is listed by the page itself with its figures "
                "for each period, so no sentence gives the amount of such an item."),
        "rule": ("The reason for an adjustment, its background and management's view are written only when a note of the evidence says them (a note of kind person_remark is "
                 "what a person told you), and the sentence cites that note; otherwise put it in 'unresolved' and do not guess. One fact to a sentence, every figure from the "
                 "evidence, no figure the table does not have."),
        "yi": "",
        "causes": ("This is a task to find the reasons beside the items of the {page} page. The page writes its summary sentences and every item's figures itself, and the table is already on it: "
                   "write no summary sentence and do not repeat an amount of the table. The evidence's NOT IN EVIDENCE lists the items that have no reason, treatment or effect, and says which "
                   "tab(s) their figures are taken from. For each, decide yourself from the item's name, the tab its figures come from and the breakdown tab of the account where to look and with "
                   "which word; when a search finds nothing, change the clue (another word of the name, the notes or remarks column of the source tab, the breakdown of the related account) "
                   "and look again: the lookups are limited, so never repeat the same one. What a search finds becomes a note of the evidence: only when a note really gives the reason, "
                   "treatment or effect of an item, write one sentence for it that begins with the item's name as the table writes it, then a colon, then the reason, treatment and effect, "
                   "with kind cause and the note in cause_cites; write only what the note says, never guess, and write nothing for an item you found nothing on."),
        "page": {"QoE": "quality of earnings (QoE)", "NAV": "net assets (NAV)"},
        "research": ("The evidence's NOT IN EVIDENCE lists items of the table whose reason is missing: you may look for it in the databook as the instructions below explain; write the "
                     "three sentences of the page first, as usual, and do not leave them out because you are looking. What a search finds becomes a note of the evidence: only when a "
                     "note really gives the reason or the breakdown of an item, write one more sentence for it that begins with the item's name as the table writes it, then a colon, "
                     "then the reason, with kind cause and the note in cause_cites; write only what the note says, never guess, and write nothing for an item you found nothing on."),
    },
}


def session_of(work: Any) -> Any:
    """The SourceSession of a WorkSession, or the session itself."""
    return getattr(work, "source", work)


def switched_on(session: Any) -> bool:
    """agent.nav_qoe as the session was run with (WorkSession.config; config.yml for a session with no workspace), whatever the tick says: whether the pages can be asked for at all.
    The review's "NAV & QoE" step shows its tables when this is on and the deck carries them only when `enabled` is."""
    session = session_of(session)
    from . import flag as F
    return bool(F.nav_qoe(getattr(getattr(session, "workspace", None), "config", None)))


def enabled(session: Any) -> bool:
    """The flag as the session was run with (WorkSession.config; config.yml for a session with no workspace) and the person's tick."""
    session = session_of(session)
    if not getattr(session, "include_bridges", False):
        return False
    return switched_on(session)


def ensure_bridges(session: Any) -> Any:
    """Search the workbook once per reading of it; the answer is kept on the session (bridges.Located). Where the workbook cannot be read there is none."""
    session = session_of(session)
    located = getattr(session, "bridge_located", None)
    if located is not None:
        return located
    from ..workbook import bridges as B
    try:
        located = B.locate(session.workbook_path, financials_sheet=str(getattr(session, "financials_sheet", "") or ""))
    except Exception:                                                  # noqa: BLE001 -- the pages are an addition: a book that cannot be searched has none
        located = B.Located()
    session.bridge_located, session.bridges = located, dict(located.bridges)
    return located


def blocked_reason(contract: Any) -> str:
    """Why nothing can be written for a contract (its first blocking issue), or ""."""
    return next((str(i.get("message") or i.get("code")) for i in getattr(contract, "issues", []) or [] if i.get("severity") == "blocked"), "")


def remarks_in_force(session: Any, guidance: Optional[Dict[str, str]]) -> Dict[str, str]:
    """The person's remarks for the pages: what is given, or, when nothing is (None), what the last write was given (`bridge_remarks`, kept with the session file). A dict, empty or not,
    is the person's word as it stands now."""
    if guidance is not None:
        return {k: str(v) for k, v in guidance.items()}
    return dict(getattr(session_of(session), "bridge_remarks", None) or {})


def prepare(work: Any, guidance: Optional[Dict[str, str]] = None) -> List[str]:
    """Put the contracts of the bridges found into the session (with the page's remarks as notes) and return the accounts that can be written. [] when either
    switch is off. Built again at each call: the remark may have changed, and a reading of the book again forgets them. What the agent found at this reading of the workbook is
    not forgotten with the contract: the notes its searches filed, and the draft that cites them, are put back on the new one (`_carry_evidence`)."""
    session = session_of(work)
    if not enabled(session):
        return []
    from ..ai import bridge_contract as BC
    located = ensure_bridges(session)
    binding = getattr(session, "binding", None)
    remarks = remarks_in_force(session, guidance)
    keys: List[str] = []
    for kind in KINDS:
        bridge = located.bridges.get(kind)
        if bridge is None:
            continue
        account = ACCOUNT_OF[kind]
        old = session.contracts.get(account)
        contract = BC.build_bridge_contract(bridge, kind, binding=binding.to_dict() if hasattr(binding, "to_dict") else binding, remarks=str(remarks.get(account) or ""))
        session.contracts[account] = contract
        if research_of(session):
            file_traces(session, kind, contract)                   # before the draft is bound again: its cites of these cells keep their refs
        _carry_evidence(work, session, account, old, contract)
        if not blocked_reason(contract):
            keys.append(account)
    return keys


def _carry_evidence(work: Any, session: Any, account: str, old: Any, contract: Any) -> None:
    """A page's contract was built again (a second write, a rerun, the session opened from its file): what the agent found at THIS reading of the workbook goes back onto it.
    2026-12-17, the company's run of 84fad9d: the first export had the reason of an item from AR!A9, and the second write built the contract again, the notes its searches had filed were
    gone (searched notes 1 to 0), the draft's cite no longer pointed at anything, the reason fell off the page and the program did not look again because the page had been "asked".
    Two steps. The notes a search filed (origin "search") come from the old contract, or from the session file (`bridge_searched`), and are filed again unless the new contract has the cell.
    Then the draft that cites notes is bound again (WorkSession._rebind: each cite found by what it points at, the draft verified again); a draft that no longer stands has its ask forgotten, so
    the page is asked again. Nothing here calls a model."""
    saved = (getattr(session, "bridge_searched", None) or {}).pop(account, None) or []
    found = [dict(n) for n in (getattr(old, "notes", None) or []) if n.get("origin") == "search"] + [dict(n) for n in saved]
    for note in found:
        text = " ".join(str(note.get("text") or "").split())
        place = (note.get("sheet"), note.get("address"))
        if not text or any(" ".join(str(n.get("text") or "").split()) == text or (place[0] and (n.get("sheet"), n.get("address")) == place) for n in contract.notes):
            continue
        number = len(contract.notes) + 1
        contract.notes.append({"id": f"{account}|note|{number}", "kind": "searched_remark", "text": text[:400], "period": None, "sheet": note.get("sheet"),
                               "address": note.get("address"), "origin": "search", "query": str(note.get("query") or "")[:80], "ref": f"N{number}"})
    candidate = (getattr(session, "candidates", None) or {}).get(account)
    owner = work if hasattr(work, "_rebind") else getattr(session, "workspace", None)
    if candidate is None or owner is None or candidate.source_version != session.source_version or not hasattr(owner, "_rebind"):
        return
    from .workspace import _sha
    moved = False
    for ref, meta in (candidate.cite_ids or {}).items():
        if meta.get("kind") == "note":
            note = contract.note(ref)
            moved = moved or note is None or _sha(note.get("text")) != meta.get("text_sha") or note.get("id") != meta.get("id")
        else:
            moved = moved or contract.fact(ref) is None or contract.fact(ref).get("id") != meta.get("id")
    if not moved:
        return
    try:
        effect = owner._rebind(candidate)
    except Exception as exc:                                               # noqa: BLE001 -- the page is an addition: a draft that cannot be bound again is asked for again
        effect = {"status": "invalidated", "reasons": [f"{type(exc).__name__}: {exc}"[:160]]}
    if effect.get("status") == "invalidated":
        (getattr(session, "bridge_asked", None) or {}).pop(account, None)


def request_for(kind: str, language: str, yi_from: float = 0, research: bool = False, causes_only: bool = False) -> str:
    """What a page is asked: the brief of its structure and the rule about causes. Nothing from the databook and nothing from the person (their words are notes). With
    `yi_from` (agent.nav_qoe_yi_from) the Chinese brief also says where 亿元 begins."""
    lang = "Chi" if str(language or "").strip() in ("Chi", "Chn", "chinese", "Chinese", "zh") else "Eng"
    text = _BRIEF[lang]
    trace = _TRACE[lang]
    if causes_only:
        return f"{text['causes'].format(page=text['page'][kind])}{trace}{text['rule']}{text['yi'] if yi_from else ''}"
    return f"{text[kind]}{text['rule']}{(text['research'] + trace) if research else ''}{text['yi'] if yi_from else ''}"


def research_of(session: Any) -> bool:
    """agent.nav_qoe_research as the session was run with (the pages are written with the lookups of agent.research and are told which items have no reason)."""
    session = session_of(session)
    from . import flag as F
    return F.nav_qoe_research(getattr(getattr(session, "workspace", None), "config", None))


def _sources_of(bridge: Any, lead: str) -> List[str]:
    """The tabs an item's figures are taken from: the sheets its own formulas refer to, and those of the lines it adds up from (bridges.BridgeRow.refs). Where the writer of a page looks first
    for the reason of an item that has none (2026-12-17)."""
    rows = [r for r in getattr(bridge, "rows", []) if r.label == lead]
    out: List[str] = []
    for row in rows[:1]:
        names = list(row.refs or [])
        by_row = {r.row: r for r in bridge.rows}
        for leaf in bridge.rows_adding_up_to(row.row) or []:
            names += list(getattr(by_row.get(leaf), "refs", []) or [])
        out = [n for n in dict.fromkeys(names) if n and n != getattr(bridge, "sheet", "")]
    return out


#: an amount that is written in more ROWS than this (another tab's rows, the page's own and the other page's left out) tells nothing about where an item comes from (a round figure, a small one).
#: Counted in rows, not in cells: a row of a schedule has the management, audited and adjusted columns of three periods, so the amount of one line is nine cells of ONE row and was thrown out
#: as a coincidence (2026-12-17, the reviewer's reading of the company's deck: five items with the amount on a line of a schedule, all five without a lead)
LEAD_COINCIDENCE = 6
LEAD_PER_ITEM = 3

_CELL_REF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\u4e00-\u9fff]+))!\$?([A-Z]{1,3})\$?(\d+)(?![\d:(])")


def _visible_sheet(session: Any, sheet: str) -> Dict[str, Any]:
    """One tab of the digest, through the filter every reader of it goes through (a hidden tab is never read: test_evidence_contract)."""
    from ..workbook.digest import visible_sheets
    return visible_sheets(getattr(session, "digest", None)).get(sheet) or {}


def _digest_value(session: Any, sheet: str, row: int, col: int) -> Optional[float]:
    cells = _visible_sheet(session, sheet).get("cells") or {}
    for r, c, v in zip(cells.get("r") or [], cells.get("c") or [], cells.get("v") or []):
        if r == row and c == col:
            return float(v)
    return None


def _tab_units(session: Any, sheet: str) -> List[float]:
    """The units, in yuan, a tab says its numbers are in: the markers its digest found in its first rows (CNY'000, 人民币千元, million, 百万), each read alone by unit_multiplier; [] when it
    states none. That is not yuan: the digest looks for those few, and a tab in 万元 or in yuan is marked by nothing it finds. The third feedback on 126e613 (2026-12-21, T8): the scale
    a cell of a source tab was filed in was whichever of yuan, 千元 and 万元 fitted (or the one the formula's factor made of the page's unit), whatever the tab said of itself. A tab that
    states a unit is read in it; one that states none is read as before."""
    from ..ai.bridge_contract import unit_multiplier
    out: List[float] = []
    for marker in _visible_sheet(session, sheet).get("unit_markers") or []:
        k = unit_multiplier(marker)
        if k is not None and float(k) not in out:
            out.append(float(k))
    return sorted(out)


def _row_text(session: Any, sheet: str, row: int) -> str:
    """The name of a row of another tab when the digest found none: the leftmost text cell of the row that has letters in it. The digest takes the text nearest to the LEFT of the row's first number
    as its label, and a tab whose first column is an account code stored as a number (6401000000, then the name in the next column) has no text left of it, so no label (2026-12-18, the company's
    run: a row called 财务尽调费 that holds the amount of the item 财务尽调费调整 was dropped for having no name)."""
    for t in sorted((t for t in _visible_sheet(session, sheet).get("texts") or [] if t and t[0] == row), key=lambda t: t[1]):
        text = str(t[2]).strip()
        if re.search(r"[A-Za-z\u4e00-\u9fff]", text):
            return text[:50]
    return ""


#: the shapes of a formula whose cell Python reads as the source of an item's amount (the third review of 7490578, 2026-12-20, P0-3): one reference with its sign, times or divided by a
#: number (`=-固定资产!Q21`, `=Ledger!C6/1000`, `=-1*Ledger!C6`), or references added and subtracted, each written once. Anything else (a number added beside a reference, a function,
#: brackets, a reference written twice) is no formula Python reads: the cells it names are leads, judged like any other (confirm_leads)
_REF = r"(?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fff]+)!\$?[A-Z]{1,3}\$?\d+"
_NUM = r"\d+(?:\.\d+)?"
_ONE_REF = re.compile(rf"\s*([+-]?)\s*(?:({_NUM})\s*\*\s*)?({_REF})\s*(?:([*/])\s*({_NUM}))?\s*")
_REF_SUM = re.compile(rf"\s*[+-]?\s*{_REF}(?:\s*[+-]\s*{_REF})+\s*")


def _cell_of(ref: str) -> Optional[Tuple[str, int, int]]:
    """(tab, row, column), both from 0, of one reference (`'My tab'!$C$6`), or None."""
    m = _CELL_REF.fullmatch(ref.strip())
    if not m:
        return None
    quoted, bare, letters, number = m.groups()
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - 64)
    return (quoted.replace("''", "'") if quoted else bare), int(number) - 1, col - 1


def _formula_terms(formula: Any) -> Optional[List[Tuple[float, str, int, int]]]:
    """[(the number a cell is multiplied by: its sign, k or 1/k; tab; row; column)] of a formula of a shape Python reads (_ONE_REF, _REF_SUM), or None for any other."""
    text = str(formula or "").strip()
    if not text.startswith("="):
        return None
    body = text[1:]
    one = _ONE_REF.fullmatch(body)
    if one:
        sign, before, ref, op, k = one.groups()
        if before and op:
            return None
        factor = -1.0 if sign == "-" else 1.0
        number = float(before or k or 1.0)
        if number == 0:
            return None
        factor = factor / number if op == "/" else factor * number
        terms = [(factor, ref)]
    elif _REF_SUM.fullmatch(body):
        terms = [(-1.0 if sign == "-" else 1.0, ref) for sign, ref in re.findall(rf"([+-]?)\s*({_REF})", body)]
    else:
        return None
    out = []
    for factor, ref in terms:
        cell = _cell_of(ref)
        if cell is None:
            return None
        out.append((factor,) + cell)
    if len({t[1:] for t in out}) != len(out):
        return None                                                    # a reference written twice: =-40+C6-C6 adds nothing of C6, and Python does not cancel terms to find that out
    return out


def _direct_term(session: Any, terms: List[Tuple[float, str, int, int]], amount: float, multiplier: float, skip: set) -> Optional[Tuple[float, str, int, int, float]]:
    """(factor, tab, row, column, the scale of the cell) of the one reference of a formula (_formula_terms) that gives the item's figure, or None. Every cell is read (an empty cell of a
    visible tab is 0, as it is to the workbook; a tab the digest does not show makes the formula unreadable), the formula is worked out from them, and it must come to the item's figure
    in the page's own unit. One reference must carry all of it (any other is 0), on a tab that may be a source, and its factor must turn the page's unit into yuan, 千元 or 万元: the
    cell's own unit, which is the scale its amount is filed in. A factor that is no unit (*0.25, /12) is a computation, which leaves the cell's unit unknown."""
    from . import explore as X
    values = []
    for _factor, sheet, r, c in terms:
        if not _visible_sheet(session, sheet):
            return None
        value = _digest_value(session, sheet, r, c)
        values.append(0.0 if value is None else float(value))
    worked = sum(t[0] * v for t, v in zip(terms, values))
    if abs(worked - amount) * multiplier > max(1.0, abs(amount * multiplier) * 0.0005):
        return None
    carrying = [t for t, v in zip(terms, values) if v]
    if len(carrying) != 1 or carrying[0][1] in skip:
        return None
    factor, sheet, r, c = carrying[0]
    # the factor turns the cell's unit into the page's, so the page's unit times it is the cell's. A tab that states its unit has it, and a factor that makes another is a formula that
    # contradicts the tab (=-Ledger!C6*10 over a tab headed 千元: not 4万元) or a tab in a unit the three never held (million, *1000): the third feedback, T8
    implied = multiplier * abs(factor)
    scale = next((k for k in (_tab_units(session, sheet) or X.NUMBER_SCALES) if abs(implied - k) <= 1e-6 * k), None)
    return None if scale is None else (factor, sheet, r, c, scale)


def formula_leads(session: Any, bridge: Any, row: Any, multiplier: float) -> List[Dict[str, Any]]:
    """The cells another tab's formula of the item's own row reads (`=-固定资产!Q21`): where the databook itself says the item's figure comes from, which needs no search by number and is no
    coincidence. Kept when the cell, scaled (千元, 万元, yuan), is the amount the item's column has; a formula that adds or scales several cells reads none of them as the amount, and gives no lead.
    The page's own tab and the other bridge's are left out, as in the search by number. 2026-12-17, the reviewer: NAV item 2 reads a cell of 固定资产 directly and was still looked for by its amount.

    The third review of 7490578 (2026-12-20, P0-3): the formula was never read, only searched for cell names, so a cell whose name was in it and whose value matched was the source even
    where it added nothing (`=-40+0*Ledger!C6`, `=-40+Ledger!C6-Ledger!C6`, `=IF(Ledger!C6>0,-40,0)`, `=-40*(Ledger!C6/Ledger!C6)`, `=-SUM(Ledger!C6,0)+0`). A cell is now the formula's
    (`formula: True`) only through a formula of a shape Python reads (_formula_terms) that, worked out from the cells, gives the item's figure, with the cell carrying all of it (_direct_term);
    its scale is the formula's, not the first that fits. The cells any other formula names that hold the amount are leads like any other (`formula: False`), which confirm_leads judges by
    the rows they are on. The formulas are read in the order of the page's columns, so the leads do not depend on the order the workbook stored them in (the review's P1)."""
    from . import explore as X
    skip = _bridge_sheets(session) | set(X.financial_sheets(session))                 # the statements are not a place the page names: their line is the schedule's own total
    out: List[Dict[str, Any]] = []
    order = {c: n for n, c in enumerate(getattr(bridge, "value_cols", None) or [])}
    for col, formula in sorted((getattr(row, "formulas", None) or {}).items(), key=lambda kv: (order.get(kv[0], len(order)), str(kv[0]))):
        amount = (getattr(row, "values", None) or {}).get(col)
        if not isinstance(amount, (int, float)) or not amount:
            continue
        target = abs(float(amount) * multiplier)
        terms = _formula_terms(formula)
        direct = _direct_term(session, terms, float(amount), multiplier, skip) if terms else None
        if direct is not None:
            places = [(direct[1], direct[2], direct[3], direct[4], True)]
        else:
            places = []
            for quoted, bare, letters, number in _CELL_REF.findall(str(formula or "")):
                cell = _cell_of(f"'{quoted}'!{letters}{number}" if quoted else f"{bare}!{letters}{number}")
                if cell is None or cell[0] in skip:
                    continue
                value = _digest_value(session, *cell)
                scale = next((k for k in (_tab_units(session, cell[0]) or X.NUMBER_SCALES) if value and abs(abs(value) * k - target) <= max(1.0, target * 0.0005)), None)
                if scale is not None:
                    places.append(cell + (scale, False))
        for sheet, r, c, scale, by_formula in places:
            value = _digest_value(session, sheet, r, c)
            label = str((_visible_sheet(session, sheet).get("row_labels") or {}).get(str(r)) or "")[:50] or _row_text(session, sheet, r)
            if value is None or not label:
                continue
            stage, period = X._stage_lookup(session, sheet, {})(r, c)
            out.append({"where": f"{sheet}!{X.a1(r, c)}", "sheet": sheet, "cell": X.a1(r, c), "row_label": label, "period": str(period or ""), "row": r, "scale": scale, "stage": stage,
                        "formula": by_formula, "col": c, "value": float(value) * scale, "cols": [col], "item_value": float(amount) * multiplier})
    return out


def _bridge_sheets(session: Any) -> set:
    """The tabs of every page found (QoE and NAV): a table that reads the other, or the same figure twice, is not where an amount comes from."""
    return {str(getattr(b, "sheet", "") or "") for b in (getattr(getattr(session, "bridge_located", None), "bridges", None) or {}).values()}


#: a line of a schedule that adds up other lines is looked for by its lines (QoE item 2, 成本费用截止性调整, is the sum of three lines, each of them written in another tab; its own total is written nowhere,
#: and searched by it the item met an unrelated tenant's row): at most this many lines, one lead each
LEAD_CHILDREN = 6
#: the rows a line of such an item may have, when they are the same row in other tabs (the period tabs of the databook each hold the line's amount for their period): at most this many
LEAD_CHILD_ROWS = 3
#: a row of another tab whose name says it adds up others is not where an amount comes from
#: a row that only checks another (the 'Check' row of a schedule that must read 0, 勾稽, 核对) holds the figure because the schedule has it, not because anything was written there; 差异 is not here on
#: purpose: a variance table has a row of that name and so does a real adjustment (汇兑差异)
_TOTAL_ROW = re.compile(r"合计|合計|总计|總計|小计|小計|总额|总数|subtotal|\btotal\b|\bcheck\b|勾稽|核对|核對|校验|校驗|对账|對賬|reconcil", re.I)


def _schedule_sheets(session: Any) -> set:
    """The tabs the agent reads as an account's schedule (the detail of a balance sheet or an income statement line): where the breakdown of an adjustment is written. The period tabs that roll
    every adjustment up into dozens of subtotals (2026-12-17, the reviewer: an amount found in fifteen rows of 2023, 2024 and 7M25 was thrown out as a coincidence) are not among them."""
    return {str((getattr(df, "attrs", None) or {}).get("source_sheet_name") or "") for df in (getattr(session, "dfs", None) or {}).values()} - {""}


#: words that every item's name and every tab's name has, so that sharing one says nothing (2026-12-17: the sheet 其他应付款 met the item 成本费用截止性调整 on 调整/其他/款项)
_GENERIC = re.compile(r"调整|調整|截止性?|其他|其它|公司|有限|款项|款項|项目|項目|金额|余额|影响|事项|计提|adjustments?|others?|company|limited|ltd|\bco\b", re.I)


def _grams(text: Any) -> set:
    """What a name is about: the pairs of characters inside each run of Chinese, and the words of three letters or more (a trailing s cut), once the words every name has are taken out."""
    plain = _GENERIC.sub(" ", str(text or "").casefold())
    out = set()
    for run in re.findall(r"[\u4e00-\u9fff]+", plain):
        out |= {run[i:i + 2] for i in range(len(run) - 1)}
    for word in re.findall(r"[a-z]{3,}", plain):
        out.add(word[:-1] if word.endswith("s") and len(word) > 3 else word)
    return out


def _number_leads(session: Any, row: Any, multiplier: float, skip: set, name: str, why: Optional[List[str]] = None) -> List[Dict[str, Any]]:
    """The rows of other tabs that hold one of the row's amounts to the yuan (explore.grep exact), each row once. A row whose name says it is a total or a check is no source, and neither is a row
    of the two pages' own tabs. A row is kept only when it is about the item: the tab's name or the row's name shares a word with the item's name (`_grams`), or the row holds TWO of the item's
    amounts (the same row across two periods is no coincidence). Of those only the best are kept (a row that holds two amounts first, then the most words in common, then a row of an account's
    schedule before another tab's, so 应收账款 before 其他应收款), and when more than LEAD_COINCIDENCE rows are as good the amount says nothing. How many other rows hold the same amount does not
    matter: 2026-12-17, the company's run, an adjustment whose amount is also on a dozen subtotal rows of the period tabs had the one row called after it ignored. And the other way round, the
    reviewer's reading of the same deck: an amount that happened to be a vendor's balance in 其他应付款 was given as the source of a cost cut-off adjustment; no lead is better than a wrong one.
    `why`, when given, is filled with what became of each amount (the sidecar says it for an item that has no lead). The words in common choose and rank LEADS and nothing else: whether a
    lead's cells are the item's source is confirm_leads's, by what the cells read as (the second review of 2026-12-18, P0)."""
    from . import explore as X
    schedules = _schedule_sheets(session)
    amounts = sorted({abs(round(float(v) * multiplier, 2)) for v in (row.values or {}).values() if isinstance(v, (int, float)) and v}, reverse=True)
    held: Dict[Tuple[str, Any], set] = {}                                     # (tab, row) -> {(an amount of the item, the column of the cell that holds it)}
    crowd: Dict[Tuple[str, Any], int] = {}                                    # (tab, row) -> in how many rows its least ambiguous amount is written
    hits_of: Dict[Tuple[str, Any], Dict[str, Any]] = {}
    for amount in amounts[:4]:
        if amount < X.MIN_NUMBER:
            if why is not None:
                why.append(f"{amount:,.2f}: under {X.MIN_NUMBER:g} yuan, too small to say where it is")
            continue
        result = X.grep(session, number=amount, unit="yuan", max_hits=X.EXACT_MAX_HITS, exact=True)
        if result["truncated"]:
            if why is not None:
                why.append(f"{amount:,.2f}: written in more than {X.EXACT_MAX_HITS} cells")
            continue
        by_row: Dict[Tuple[str, Any], Dict[str, Any]] = {}
        totals = bridges = 0
        for h in result["hits"]:
            if not h.get("row_label"):
                h["row_label"] = _row_text(session, h["sheet"], h.get("row"))
            if h["sheet"] in skip:
                bridges += 1
            elif _TOTAL_ROW.search(str(h.get("row_label") or "")):
                totals += 1
            else:
                by_row.setdefault((h["sheet"], h.get("row")), h)               # the first of a row is the one of the preferred stage, then the nearest
        if why is not None:
            why.append(f"{amount:,.2f}: {result['total']} cell(s), {len(by_row)} row(s) of other tabs" + (f", {totals} total/check cell(s) left out" if totals else "") + (f", {bridges} on the pages' own tabs" if bridges else ""))
        for h in result["hits"]:
            k = (h["sheet"], h.get("row"))
            if k in by_row:
                held.setdefault(k, set()).add((amount, h.get("col")))
        for k, h in by_row.items():
            crowd[k] = min(crowd.get(k, len(by_row)), len(by_row))
            hits_of.setdefault(k, h)
    mine = _grams(name)
    ranked = []
    for k, h in hits_of.items():
        words = len(mine & _grams(f"{h['sheet']} {h.get('row_label') or ''}"))
        # two amounts of the item on TWO cells of the row; one cell that reads as two amounts under two scales (5 as 5 thousand and as 50 thousand) is one
        both = any(a != b and c != d for a, c in held[k] for b, d in held[k])
        if words or both:
            ranked.append(((both, words, k[0] in schedules), crowd[k], h))
    if not ranked:
        if why is not None and hits_of:
            why.append(f"{len(hits_of)} row(s) hold an amount, none has a word in common with the item or holds two of its amounts, e.g. " + "; ".join(f"{k[0]}: {h.get('row_label') or ''}" for k, h in list(hits_of.items())[:3]))
        return []
    best = max(r[0] for r in ranked)
    top = sorted((r for r in ranked if r[0] == best), key=lambda r: r[1])
    if len(top) > LEAD_COINCIDENCE:
        if why is not None:
            why.append(f"{len(top)} rows are about the item and hold its amount: it says nothing of where it comes from")
        return []
    def columns_of(h: Dict[str, Any]) -> List[str]:                          # the columns of the item's own row whose amount this cell is (which period it is, where the tab itself does not say)
        found = abs(float(h.get("value") or 0) * float(h.get("scale") or 1.0))
        return [c for c, v in (row.values or {}).items() if isinstance(v, (int, float)) and v and abs(abs(float(v) * multiplier) - found) <= max(1.0, found * 0.0005)]

    mine_amounts = {c: abs(float(v) * multiplier) for c, v in (row.values or {}).items() if isinstance(v, (int, float)) and v}   # the item's amount of each of its columns (shown with the lead)
    signed = {c: float(v) * multiplier for c, v in (row.values or {}).items() if isinstance(v, (int, float)) and v}            # and with its sign
    return [{"where": f"{h['sheet']}!{h['cell']}", "sheet": h["sheet"], "cell": h["cell"], "row_label": str(h.get("row_label") or ""), "period": str(h.get("period") or ""),
             "row": h.get("row"), "scale": h.get("scale") or 1.0, "stage": h.get("stage"), "col": h.get("col"), "value": float(h.get("value") or 0) * float(h.get("scale") or 1.0),
             "cols": columns_of(h), "amounts": mine_amounts, "signed": signed, "about": name} for _tier, _n, h in top]


def _leads_of(session: Any, bridge: Any, row: Any, multiplier: float, skip: set, name: str, why: Optional[List[str]] = None) -> List[Dict[str, Any]]:
    """Where a row's amount comes from: the cell its own formula reads in another tab when it has one (the databook says so itself, and a search by number is then only a chance to find a
    wrong one), else the rows that hold the amount (`_number_leads`)."""
    return formula_leads(session, bridge, row, multiplier) or _number_leads(session, row, multiplier, skip, name, why)


def amount_leads(session: Any, kind: str, lead: str) -> List[Dict[str, str]]:
    """Where else the amount of an item is written: first the cells its own formulas read in other tabs (`formula_leads`), then the ROWS of other tabs that hold one of its amounts to the yuan
    (`_number_leads`: explore.grep(number=, exact=True), the hand the survey uses), with the name of the row and the period of the column. No model and no token: Python reads the digest.
    2026-12-17, the reviewer's reading of the company's run: the items that are adjustments typed in by hand have no formula to follow (`_sources_of` finds nothing) and a search by the item's name
    never meets the row the amount came from, which has only a company's name and the figure; searching by the number does. An amount written in more than LEAD_COINCIDENCE rows says nothing
    and gives no lead (a result cut at the search's own limit says the same); at most LEAD_PER_ITEM leads, those of the least ambiguous amount first. An item that adds up lines of the table
    (`rows_adding_up_to`) is not searched by its total, which is written nowhere else: each of its lines is, up to LEAD_CHILDREN of them, with the rows of the same name in other tabs (LEAD_CHILD_ROWS), tagged with the line (`child`). [] where the session
    has no digest (a book not read through the survey's reader) or the table has no unit."""
    session = session_of(session)
    digest = getattr(session, "digest", None)
    bridge = (getattr(getattr(session, "bridge_located", None), "bridges", None) or {}).get(kind)
    cache = getattr(session, "text_cache", None)
    key = ("leads", getattr(session, "source_version", ""), kind, lead)
    if cache is not None and key in cache:
        return cache[key]
    out: List[Dict[str, str]] = []
    why: List[str] = []
    try:
        from ..ai.bridge_contract import unit_multiplier
        row = next((r for r in getattr(bridge, "rows", []) if r.label == lead), None)
        multiplier = unit_multiplier(getattr(bridge, "unit", ""))
        if digest and row is not None and multiplier:
            skip = _bridge_sheets(session)
            by_number = {r.row: r for r in bridge.rows}
            lines = [by_number[n] for n in (bridge.rows_adding_up_to(row.row) or []) if n != row.row and n in by_number]
            leads: List[Dict[str, Any]] = []
            if lines:
                for line in lines[:LEAD_CHILDREN]:
                    note: List[str] = []
                    found = [x for x in _leads_of(session, bridge, line, multiplier, skip, f"{lead} {line.label}", note) if x["row_label"]]
                    # the first lead, and the rows of other tabs that carry the same name (the line's amount of the other periods: 2023 and 2024 sit in their own tabs); a cell once
                    # (two formulas of the line can read two cells of one row: the third review of 7490578, P1)
                    mine = [x for n, x in enumerate(found) if x["row_label"] == found[0]["row_label"]
                            and (x["sheet"], x.get("row"), x.get("col")) not in {(y["sheet"], y.get("row"), y.get("col")) for y in found[:n]}][:LEAD_CHILD_ROWS]
                    leads += [dict(entry, child=line.label) for entry in mine]
                    if not mine:
                        why += [f"line '{line.label}': {x}" for x in note] or [f"line '{line.label}': no amount"]
                cap = LEAD_CHILDREN * LEAD_CHILD_ROWS
            else:
                leads = _leads_of(session, bridge, row, multiplier, skip, lead, why)
                cap = LEAD_PER_ITEM
            # each CELL once, in the order found (formula_leads reads the formulas in the page's column order). Until the third review of 7490578 (2026-12-20, P1) each row once:
            # {D: =Ledger!C6, E: =Ledger!D6} kept the cell of whichever formula the workbook stored first, and the page said FY2023 or FY2024 by that order
            seen: set = set()
            for entry in leads:
                if entry["row_label"] and (entry["sheet"], entry["row"], entry.get("col")) not in seen:
                    seen.add((entry["sheet"], entry["row"], entry.get("col")))
                    out.append(entry)
            out = out[:cap]
    except Exception as error:                                         # noqa: BLE001 -- a lead is a help, never a reason to stop: the search by words goes on without it
        out = []
        why.append(f"the search failed: {type(error).__name__}: {error}"[:200])
    if cache is not None:
        cache[key] = out
        cache[("leads_why",) + key[1:]] = why
    return out


def lead_misses(session: Any, kind: str, lead: str) -> List[str]:
    """Why an item has no lead, as `amount_leads` found it (what each of its amounts met), for the sidecar: the company's paste is all there is to read when a row that should be a lead is not."""
    session = session_of(session)
    amount_leads(session, kind, lead)
    cache = getattr(session, "text_cache", None) or {}
    return list(cache.get(("leads_why", getattr(session, "source_version", ""), kind, lead)) or [])


def file_traces(session: Any, kind: str, contract: Any) -> int:
    """File, on the page's contract, the cells that are an item's source (plan_traces: confirm_leads judged its leads, `amount_leads` and the writer's), as facts of the evidence
    (basis located_support, role supporting, tie not_comparable, `trace` = the item), so that a sentence can cite where an item's figure comes from and the verifier holds it to the cell. 2026-12-17,
    the owner: where no note gives a reason the agent still does what it can, which is to trace the source across the tabs and write it. Python reads the row and holds every figure; the cells it
    files say nothing of why (the same number can be a coincidence), and the sentence the writer builds on them says where the amount is also written and what the row is called, not a reason.
    Only periods the page has, only items the databook gives no reason for, only another tab than the page's. The refs follow the ones the contract has, in the order of the table's items, so
    the same workbook gives the same refs when the contract is built again. Filed again from scratch at each call. Returns how many items got a trace.

    A ref once given keeps its meaning at this reading of the workbook (AUDIT.md P0, 2026-12-18): the refs were numbered afresh at each call, so a cell the writer named for a second item
    filed before the first item's cells moved them (F23 was Two!D6, then One!D6) under the sentences and the prompt that cite them. Each filed cell is known by its item, tab, row,
    column, period and amount (`_trace_refs`, kept with the session file); the same cell gets its ref back and a new one a number never given before.

    The second review the same day (P0): what is filed is plan_traces's, which is what the sidecar and a proposal are answered from too; only the cells that hold the item's amounts
    are filed, never the rest of their row (a row holding one of the item's amounts put its other two cells on the slide as the item's FY2024 and 10M2025)."""
    contract.facts[:] = [f for f in contract.facts if not f.get("trace")]
    return _file_plan(session, kind, contract, plan_traces(session, kind, contract))


def _file_plan(session: Any, kind: str, contract: Any, plan: Dict[str, Dict[str, Any]]) -> int:
    """file_traces with the plan already made (propose_sources answers from the same plan it files)."""
    from ..ai import evidence_contract as ec
    contract.facts[:] = [f for f in contract.facts if not f.get("trace")]
    if not plan:
        return 0
    account = ACCOUNT_OF[kind]
    taken = {f["id"] for f in contract.facts}
    given = _trace_refs(session, account)
    last = max([int(f["ref"][1:]) for f in contract.facts if str(f.get("ref") or "")[1:].isdigit()]
               + [int(r[1:]) for r in given.values() if str(r)[1:].isdigit()], default=len(contract.facts))
    used = {f.get("ref") for f in contract.facts}
    items = 0
    for item, planned in plan.items():
        rows: Dict[Tuple[str, Any, bool], List[Dict[str, Any]]] = {}
        for x in planned["filed"]:
            rows.setdefault((x["sheet"], x["row"], x["basis"] == "formula"), []).append(x)
        for (sheet, row, by_formula), cells in rows.items():
            cells = sorted(cells, key=lambda x: x["col"])
            table = f"{account}|trace|{item}|{sheet}|{row}" + ("|formula" if by_formula else "")
            label = str(cells[0].get("label") or "")
            where = f"{sheet}!{cells[0]['cell']}" + (f":{cells[-1]['cell']}" if len(cells) > 1 else "")
            for x in cells:
                key = f"{item}|{sheet}|{x['row']}|{x['col']}|{x['period']}|{round(float(x['value']), 2)}"
                ref = given.get(key)
                if ref is None or ref in used:
                    last += 1
                    ref = given[key] = f"F{last}"
                used.add(ref)
                contract.facts.append({
                    "id": ec._fact_id(account, x["period"], ec.BASIS_LOCATED, f"{table}|{label}|{x['cell']}", taken), "ref": ref, "account": account, "period": x["period"],
                    "basis": ec.BASIS_LOCATED, "role": ec.ROLE_SUPPORT, "line": label, "value": x["value"], "unit": "yuan", "sheet": sheet, "visible": True, "row": x["row"],
                    "column_index": x["col"], "table": table, "table_title": f"found for '{item}': its amount is also written in this row", "where": where,
                    "column": x.get("col_label") or x["period"], "period_assumed": False, "subtotal": False, "binding": "", "stage": x.get("stage"), "tie": "not_comparable",
                    "trace": item, "trace_basis": x["basis"], "parser_version": ec.PARSER_VERSION, **({"trace_link": x["link"]} if x.get("link") else {}),
                    **({"trace_proposed": True} if x.get("proposed") else {})})
        items += 1 if planned["filed"] else 0
    return items


def plan_traces(session: Any, kind: str, contract: Any) -> Dict[str, Dict[str, Any]]:
    """{item: {filed: the cells that are its source (confirm_leads), why: {a lead's place: why it gave none}, leads}} for each item of the page the databook gives no reason for, from
    Python's own leads (amount_leads) and the cells the writer named (propose_source). Nothing is written: file_traces files it, propose_source answers from it, the sidecar says why.

    One row has one reading at this reading of the workbook (the second review of 2026-12-18, P0): a row's cells read in 千元 for one item and in 万元 for another (or for the same item through
    two of its leads) are read neither way, and none of that row is filed. Before, the scale was the first one that fitted the cell the lead started from, so the same cell was filed as
    -40,000 or -400,000 depending on which cell the writer named first. {} without the page or the digest.

    The third review of 7490578 (2026-12-20, P0-5): the cells of a row read two ways were taken out of what confirm_leads had filed, after it had counted them, so S2's FY2024 stayed
    filed as a series it had made with S1's FY2023 (S2 alone files nothing). The leads on such a row are now taken out and the items they were leads of judged again, until no row is
    read two ways: what is filed is what the leads that are left give, judged from scratch."""
    from ..pptx.bridge_slides import item_schedule
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind)
    if bridge is None or contract is None or not getattr(session_of(session), "digest", None):
        return {}
    account = ACCOUNT_OF[kind]
    plan: Dict[str, Dict[str, Any]] = {}
    for part in item_schedule(bridge, str(getattr(session_of(session), "language", "") or ""), yi_from_of(session)):
        if part["type"] != "item" or part.get("why") or not part["lead"]:
            continue
        leads = amount_leads(session, kind, part["lead"]) + _proposed_leads(session, bridge, account, part["lead"])
        filed, why = confirm_leads(session, bridge, contract, part["lead"], leads)
        plan[part["lead"]] = {"filed": filed, "why": why, "leads": leads}
    torn: Dict[Tuple[str, Any], set] = {}
    while True:
        scales: Dict[Tuple[str, Any], set] = {}
        for planned in plan.values():
            for x in planned["filed"]:
                scales.setdefault((x["sheet"], x["row"]), set()).add(float(x["scale"]))
        more = {k: s for k, s in scales.items() if len(s) > 1 and k not in torn}
        if not more:
            break
        torn.update(more)
        for item, planned in plan.items():
            if any((lead.get("sheet"), lead.get("row")) in more for lead in planned["leads"]):
                left = [lead for lead in planned["leads"] if (lead.get("sheet"), lead.get("row")) not in torn]
                planned["filed"], planned["why"] = confirm_leads(session, bridge, contract, item, left)
    for planned in plan.values():
        for lead in planned["leads"]:
            k = (lead.get("sheet"), lead.get("row"))
            if k in torn:
                units = " and ".join(_UNIT_WORD.get(s, f"x{s:g}") for s in sorted(torn[k]))
                planned["why"][lead["where"]] = f"read two ways: row {int(k[1]) + 1} of {k[0]} reads as the page's amounts in {units}; one row has one reading, so none of it is filed"
    return plan


def _trace_refs(session: Any, account: str) -> Dict[str, str]:
    """{a filed cell's identity: the ref it was given} at this reading of the workbook (file_traces), on the session as `bridge_trace_refs` (saved with it): another reading starts afresh."""
    session = session_of(session)
    version = str(getattr(session, "source_version", "") or "")
    book = dict(getattr(session, "bridge_trace_refs", None) or {})
    mine = book.get(account)
    if not isinstance(mine, dict) or mine.get("version") != version or not isinstance(mine.get("refs"), dict):
        mine = book[account] = {"version": version, "refs": {}}
        session.bridge_trace_refs = book
    return mine["refs"]


def _lead_at(session: Any, bridge: Any, item: str, where: str) -> Tuple[Optional[Dict[str, Any]], str]:
    """A cell the page's writer names for an item (`Tab!A1`), read by Python into a lead like the ones its own search finds: the row's name, the period and stage the tab gives the cell, the
    line of the item whose amount it is (`child`, for an item that adds up lines). confirm_leads then reads its row as it reads any lead's and decides; the scale found here only says the
    cell is one of the amounts at all. (None, why) when the cell cannot be the item's: not a cell, not a visible tab, the page's own table or a statement, a total or check row, no number,
    or a number that is none of the amounts of the item or of its lines in any unit."""
    from . import explore as X
    from ..ai.bridge_contract import unit_multiplier
    m = re.fullmatch(r"\s*'?(.+?)'?\s*!\s*\$?([A-Za-z]{1,3})\$?(\d+)\s*", str(where or ""))
    if not m:
        return None, f"'{where}' is not a cell (Tab!A1)"
    sheet, letters, number = m.group(1).replace("''", "'"), m.group(2).upper(), int(m.group(3))
    row = next((r for r in getattr(bridge, "rows", []) if r.label == item), None)
    if row is None:
        return None, f"the page has no item named '{item}'"
    if sheet in _bridge_sheets(session) | set(X.financial_sheets(session)):
        return None, f"{sheet} is the page's own table or a statement: it is no source of an item"
    if not _visible_sheet(session, sheet):
        return None, f"no visible tab named '{sheet}'"
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - 64)
    r, c = number - 1, col - 1
    label = str((_visible_sheet(session, sheet).get("row_labels") or {}).get(str(r)) or "")[:50] or _row_text(session, sheet, r)
    if _TOTAL_ROW.search(label):
        return None, f"{sheet}!{letters}{number} is on a total or check row ('{label}'): no source"
    value = _digest_value(session, sheet, r, c)
    if value is None:
        return None, f"{sheet}!{letters}{number} holds no number"
    multiplier = unit_multiplier(getattr(bridge, "unit", "")) or 1.0
    by_number = {x.row: x for x in bridge.rows}
    lines = [by_number[n] for n in (bridge.rows_adding_up_to(row.row) or []) if n != row.row and n in by_number]
    stated = _tab_units(session, sheet)                            # a tab that states its unit is read in it (T8); one that states none, in each of the three
    for mine in [row] + lines:
        amounts = {k: abs(float(v) * multiplier) for k, v in (getattr(mine, "values", None) or {}).items() if isinstance(v, (int, float)) and v}
        signed = {k: float(v) * multiplier for k, v in (getattr(mine, "values", None) or {}).items() if isinstance(v, (int, float)) and v}
        for scale in stated or X.NUMBER_SCALES:
            found = abs(float(value)) * scale
            cols = [k for k, a in amounts.items() if abs(a - found) <= max(1.0, found * 0.0005)]
            if cols:
                stage, period = X._stage_lookup(session, sheet, {})(r, c)
                lead = {"where": f"{sheet}!{X.a1(r, c)}", "sheet": sheet, "cell": X.a1(r, c), "row_label": label, "period": str(period or ""), "row": r, "scale": scale,
                        "stage": stage, "col": c, "value": float(value) * scale, "cols": cols, "amounts": amounts, "signed": signed, "proposed": True,
                        "about": item if mine is row else f"{item} {mine.label}"}
                if mine is not row:
                    lead["child"] = mine.label
                return lead, ""
    in_words = ", ".join(_UNIT_WORD.get(k, f"x{k:g}") for k in stated) if stated else "yuan, 千元 or 万元"
    return None, f"{sheet}!{letters}{number} holds {float(value):,.2f}, which is none of the amounts of '{item}' or of its lines, in {in_words}" + (" (the tab says its numbers are in it)" if stated else "")


def _proposed_leads(session: Any, bridge: Any, account: str, item: str) -> List[Dict[str, Any]]:
    """The cells the page's writer named for an item at this reading of the workbook (propose_sources), read again: judged again by confirm_leads each time the contract is built. In
    the order of their places, whatever the order they were named in (the third review of 7490578, 2026-12-20, P0-6)."""
    session = session_of(session)
    out = []
    places = sorted({str(p.get("where") or "") for p in ((getattr(session, "bridge_proposed", None) or {}).get(account) or [])
                     if p.get("item") == item and p.get("version") == getattr(session, "source_version", None)})
    for where in places:
        lead, _why = _lead_at(session, bridge, item, where)
        if lead is not None:
            out.append(lead)
    return out


def propose_source(session: Any, account: str, item: str, where: str) -> Dict[str, Any]:
    """agent.adaptive_research (2026-12-18, docs/agentic-fdd/PLAN.md C4): the page's writer names the cell an item's amount comes from (a cell a formula of the item reads, a place it was
    shown, or a cell it read with its hands). The model proposes a place; Python reads the cell (_lead_at) and its row, and files the cell as the item's source only when confirm_leads,
    judging it with the item's other leads exactly as it judges Python's own (plan_traces), files that cell: a proposal adds a place to look at, never a reason to file. Kept on the session
    (`bridge_proposed`, with the reading of the workbook) and judged again whenever the contract is built (file_traces); a proposal of another reading is not used.
    {ok, outcome: filed | not_a_source | refused, code, text, why, refs}: the text is what the writer reads next. One proposal: propose_sources of one.

    The second review of 2026-12-18 (P0): a proposal was judged alone, cell by cell, and filed when the cell held the item's amount in the item's period with its sign, so the writer filed a
    row about something else (Office electricity, FY2024 +10,000) by naming it; and a row was read in the first scale that fitted the cell named first, so naming C6 then D6 filed one row as
    -40,000 / 1,000 / 3,000 and D6 then C6 as -400,000 / 10,000 / 30,000, the same cell under two refs and two values. A cell that was not filed was then not kept (7490578); the third
    review (2026-12-20, P0-6) found that this lost the record of a conflict: R!C6 named for two items in two scales was filed for whichever came first, since the second, not filed, was
    dropped and the first stood alone again. Every proposal of this reading is now kept, filed or not."""
    return propose_sources(session, account, [(item, where)])[0]


def _traced_refs_in(refs: Any) -> List[str]:
    """Refs in the order of their numbers (F2 before F10)."""
    return sorted(refs, key=lambda r: (int(r[1:]) if r[1:].isdigit() else 10 ** 9, r))


def _traced_refs(contract: Any) -> List[str]:
    """The refs of the cells filed as an item's source (file_traces, _file_plan), in the order of their numbers."""
    return _traced_refs_in({str(f["ref"]) for f in contract.facts if f.get("trace") and f.get("ref")})


def propose_sources(session: Any, account: str, places: List[Tuple[str, str]]) -> List[Dict[str, Any]]:
    """The places one reply of the page's writer names for its items, [(item, Tab!A1)], judged together (the third review of 7490578, 2026-12-20, P0-6): each is read (_lead_at) and kept,
    filed or not (`bridge_proposed`, with the reading of the workbook, so a conflict stays on record until the workbook is read again); then the page's sources are planned and filed once
    (plan_traces, which judges every lead of every item at once and in a fixed order), and each place is answered from that one plan, in the order given. What is filed depends on which
    places were named at this reading, never on their order or on how many replies named them. [{ok, outcome, code, text, why, refs}] as propose_source's."""
    session = session_of(session)
    kind = next((k for k, a in ACCOUNT_OF.items() if a == account), "")
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind) if kind else None
    contract = (getattr(session, "contracts", None) or {}).get(account)
    if bridge is None or contract is None:
        return [{"ok": False, "outcome": "refused", "code": "NO_PAGE", "text": "refused: this write is not a page's", "why": "not a page"} for _ in places]
    read = []
    for item, where in places:
        lead, why = _lead_at(session, bridge, item, where)
        read.append((item, lead, why))
        if lead is None:
            continue
        proposals = dict(getattr(session, "bridge_proposed", None) or {})
        mine = [dict(p) for p in proposals.get(account) or []]
        entry = {"item": item, "where": lead["where"], "version": getattr(session, "source_version", ""), "entity": str(getattr(session, "entity_name", "") or "")}
        if entry not in mine:
            mine.append(entry)
        proposals[account] = mine
        session.bridge_proposed = proposals
    plan: Dict[str, Dict[str, Any]] = {}
    filed_before = set(_traced_refs(contract))
    if any(lead is not None for _item, lead, _why in read):
        plan = plan_traces(session, kind, contract)
        _file_plan(session, kind, contract, plan)
    out = []
    for item, lead, why in read:
        if lead is None:
            out.append({"ok": False, "outcome": "refused", "code": "NOT_A_CELL_OF_THE_ITEM", "text": f"refused: {why}", "why": why})
            continue
        planned = plan.get(item) or {"filed": [], "why": {}}
        if not any(x["sheet"] == lead["sheet"] and x["cell"] == lead["cell"] for x in planned["filed"]):
            why = planned["why"].get(lead["where"]) or f"{lead['where']} is not among the cells that hold the item's amounts"
            out.append({"ok": False, "outcome": "not_a_source", "code": "NOT_A_SOURCE", "text": f"not filed: {lead['where']} holds the amount, but {why}", "why": why})
            continue
        # the refs of the row this proposal filed, and only those: every row a proposal ever filed for the item came back with the next one (AUDIT.md P0, 2026-12-18)
        refs = [f["ref"] for f in contract.facts if f.get("trace") == item and f.get("sheet") == lead["sheet"] and f.get("row") == lead.get("row")]
        out.append({"ok": True, "outcome": "filed", "code": "", "refs": refs, "why": "",
                    "text": f"filed: {lead['where']} ('{lead['row_label']}') is the source of '{item}'; cite {', '.join(refs) or 'its refs in EVIDENCE'} to say where the amount comes from"})
    # what this ruling took back: a ref an earlier reply was told to cite that the page no longer holds (the same row read two ways by a later reply, a cell another item now has). The third
    # feedback on 126e613 (2026-12-21, Finding 5.1): the reply said nothing of them, the writer cited them and learnt that they were gone when the sentence was refused. Every reply of the
    # call says it, so the writer need not remember which refs are still good; a ruling that takes none back adds nothing to a reply.
    gone = [r for r in _traced_refs_in(filed_before) if r not in set(_traced_refs(contract))]
    if gone:
        said = f"{', '.join(gone)} {'is' if len(gone) == 1 else 'are'} withdrawn: do not cite {'it' if len(gone) == 1 else 'them'}"
        for answer in out:
            answer["withdrawn"] = list(gone)
            answer["text"] = f"{answer['text']}. {said}"
    return out


def _same_period(tab: Tuple[str, Optional[float]], period: str, months: Optional[float] = None) -> bool:
    """A period a tab's NAME gives (bridge_contract.period_of: 2023, FY24, 7M25) against one of the page's periods, `months` long when the page's header says
    (None when it does not): a year names the year (whatever month the fiscal year ends in) of a twelve-month period, a part year names its last month. The
    window counts too (AUDIT.md P0, 2026-12-18): a tab called FY2025 is twelve months and the page's 10M2025 ten, and before this the same year matched them."""
    date, length = tab
    if length is not None and months is not None and float(length) != float(months):
        return False
    if length == 12.0 and (months == 12.0 or (months is None and str(period)[5:7] == "12")):
        return str(date)[:4] == str(period)[:4]
    return str(date)[:7] == str(period)[:7]


def _page_months(bridge: Any, contract: Any) -> Dict[str, Optional[float]]:
    """{period of the page: the months its header says it covers (FY2023: 12, 10M2025: 10), None when the header does not say}."""
    from ..ai.bridge_contract import period_of
    out: Dict[str, Optional[float]] = {}
    for col, period in zip(getattr(bridge, "value_cols", None) or [], contract.periods or []):
        read = period_of((getattr(bridge, "periods", None) or {}).get(col))
        out[period] = read[1] if read else None
    return out


#: in how many of the page's periods the cells of a row (or of the rows of one name in the tabs of the periods) must read as the item's amounts, under one scale and one sign, to be its
#: source with no formula of the item that reads them: one amount in one period is a coincidence until something else says otherwise (the second review of 2026-12-18, P0)
SOURCE_SERIES = 2
_UNIT_WORD = {1.0: "yuan", 1000.0: "千元", 10000.0: "万元", 1_000_000.0: "百万"}


def _norm_name(text: Any) -> str:
    """A name as two names are compared (a row's against the item's): no blanks and none of the marks a workpaper puts round a name (* quotes dashes brackets colons), in any case."""
    return re.sub(r"[\s*＊'‘’`\"“”·•_\-－—:：()（）\[\]【】]+", "", str(text or "")).casefold()


def _tab_period(sheet: str, contract: Any, months: Dict[str, Optional[float]]) -> Tuple[Optional[str], str]:
    """The one period of the page a tab's NAME says (a period tab: 2023, FY24, 7M25; `_same_period` holds the window too), or (None, why)."""
    from ..ai.bridge_contract import period_of
    tab = period_of(sheet)
    if tab is None:
        return None, f"no period: {sheet} has no date row over the cell and its name names no period, and the amount alone does not say which"
    match = [p for p in contract.periods or [] if _same_period(tab, p, months.get(p))]
    if not match:
        return None, f"another period: the tab {sheet} is {tab[0]}'s ({tab[1] or '?'} months), which is none of the page's periods"
    if len(match) > 1:
        return None, f"no period: the tab {sheet} could be more than one of the page's periods ({', '.join(match)})"
    return match[0], ""


def _amounts_of(bridge: Any, contract: Any, item: str, lead: Dict[str, Any]) -> Tuple[str, Dict[str, float]]:
    """(the name of the line a lead was found for: its `child`, else the item; {period of the page: that line's amount in yuan, with its sign})."""
    from ..ai.bridge_contract import unit_multiplier
    name = str(lead.get("child") or item)
    row = next((r for r in getattr(bridge, "rows", []) if r.label == name), None)
    multiplier = unit_multiplier(getattr(bridge, "unit", "")) or 1.0
    by_column = dict(zip(getattr(bridge, "value_cols", None) or [], contract.periods or []))
    return name, {by_column[c]: float(v) * multiplier for c, v in (getattr(row, "values", None) or {}).items() if c in by_column and isinstance(v, (int, float)) and v}


def _lead_readings(session: Any, bridge: Any, contract: Any, item: str, lead: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], str, Optional[Dict[str, Any]]]:
    """(every reading of a lead's cells as an amount of what it was found for, why none can be read, the lead's own cell as read). Python reads; confirm_leads decides what a reading proves.

    A reading is one cell, under one scale (yuan, 千元, 万元) and one sign, that equals the amount of the item (or of its line, `child`) in the cell's OWN period: the date of its column, or,
    for a tab with no date row, the one period the tab's name says, and then only for the lead's own cell. Under every scale and both signs, so that the reading does not depend on the cell
    a search or a writer started from. A cell of the formula of the item (formula_leads) is read alone: the formula says which cell and its sign; the period is the cell's own, never the
    formula's column, and a cell nobody gives a period to gives no reading. Amounts under explore.MIN_NUMBER are no reading of anything. ([], why, None) for another entity's tab or row.

    2026-12-18, the company's run: two of the three lines of the cut-off item were found in period tabs and filed nowhere; `_own_cell` then gave such a cell the period of whichever of the item's
    amounts it held (one period only). Later the same day (AUDIT.md P0) that went: the amount choosing its own period proves nothing, and the tab's name gives the cell's period or nothing
    does. The second review the same day (P0): a formula `=-Ledger!C6` whose cell C6 had no date took the dated cells of its row with it (D6 and E6 were filed as what the formula reads)."""
    from . import explore as X
    from ..workbook.supporting import _names_another_entity
    session = session_of(session)
    sheet, where = str(lead.get("sheet") or ""), str(lead.get("where") or "")
    entity = str(getattr(session, "entity_name", "") or "")
    if entity and any(_names_another_entity(str(t or ""), entity) for t in (sheet, lead.get("row_label"))):
        return [], f"another entity: {sheet} / {lead.get('row_label')} names a company other than {entity}", None
    target, signed = _amounts_of(bridge, contract, item, lead)
    months = _page_months(bridge, contract)
    base = {"sheet": sheet, "label": str(lead.get("row_label") or ""), "target": target, "lead": where, "proposed": bool(lead.get("proposed"))}
    if lead.get("formula"):
        period = str(lead.get("period") or "")
        if not period:
            period, why = _tab_period(sheet, contract, months)
            if period is None:
                return [], f"{why} (the formula of the item reads {where}: that proves the cell and its sign, not its period)", None
        if period not in (contract.periods or []):
            return [], f"another period off the page: the formula reads {where}, {period}'s", None
        by_column = dict(zip(getattr(bridge, "value_cols", None) or [], contract.periods or []))
        item_period = next((by_column[c] for c in lead.get("cols") or [] if c in by_column), "")
        item_value, value = float(lead.get("item_value") or 0.0), float(lead.get("value") or 0.0)
        turned = item_value * value < 0
        cell = {**base, "cell": lead["cell"], "row": int(lead["row"]), "col": int(lead["col"]), "value": value, "scale": float(lead.get("scale") or 1.0), "stage": lead.get("stage"),
                "period": period, "col_label": "", "sign": -1 if turned else 1, "basis": "formula"}
        if period != item_period or turned:
            cell["link"] = {"item": item_period, "item_value": item_value, "source": where, "source_period": period, "source_value": value, "sign": "reversed" if turned else "same"}
        return [cell], "", cell
    try:
        dated = X.row_figures(session, sheet, int(lead["row"]), 1.0, lead.get("stage"))
    except Exception:                                              # noqa: BLE001 -- a lead is a help: the row that cannot be read is not filed
        dated = []
    if not dated:                                                  # no date row over the row: the lead's own cell, under the one period the tab's name says
        raw = _digest_value(session, sheet, int(lead["row"]), int(lead["col"])) if lead.get("row") is not None and lead.get("col") is not None else None
        if raw is None:
            return [], f"{where} holds no number", None
        period, why = _tab_period(sheet, contract, months)
        if period is None:
            return [], why, None
        dated = [{"cell": lead["cell"], "row": int(lead["row"]), "col": int(lead["col"]), "value": float(raw), "stage": lead.get("stage"), "period": period, "col_label": ""}]
    own = next((x for x in dated if x["cell"] == lead.get("cell")), None)
    readings: List[Dict[str, Any]] = []
    for x in dated:
        a = signed.get(x["period"])
        if a is None or abs(a) < X.MIN_NUMBER:
            continue
        for scale in _tab_units(session, sheet) or X.NUMBER_SCALES:        # a tab that states its unit is read in it (T8)
            value = float(x["value"]) * scale
            for sign in (1, -1):
                if abs(value - sign * a) <= max(1.0, abs(a) * 0.0005):
                    reading = {**base, **x, "value": value, "scale": scale, "sign": sign, "basis": ""}
                    if sign < 0:
                        reading["link"] = {"item": x["period"], "item_value": a, "source": f"{sheet}!{x['cell']}", "source_period": x["period"], "source_value": value, "sign": "reversed"}
                    readings.append(reading)
    return readings, "", own


def _why_not_filed(lead: Dict[str, Any], readings: List[Dict[str, Any]], own: Optional[Dict[str, Any]], signed: Dict[str, float], filed_here: List[str]) -> str:
    """Why the cell a lead names is not the item's source, from what its row read as (confirm_leads; `filed_here`: the cells of its row that are): the sidecar's unfiled_why and what a
    proposal is answered."""
    where = str(lead.get("where") or "")
    if own is None:
        return f"no period: the column of {where} has no date, and the other cells of its row say nothing for it"
    if filed_here:
        return f"{where} is not one of the cells of its row that read as the item's amounts ({', '.join(filed_here)}): only those are filed"
    ways: Dict[Tuple[float, int], List[Dict[str, Any]]] = {}
    for x in readings:
        ways.setdefault((float(x["scale"]), int(x["sign"])), []).append(x)
    for (scale, sign), xs in ways.items():
        if len({x["period"] for x in xs}) >= SOURCE_SERIES and len({round(float(x["value"]), 2) for x in xs}) == 1:
            return (f"the same amount every time: its row reads {float(xs[0]['value']):,.0f} as the item's amount in {', '.join(sorted({x['period'] for x in xs}))} (in "
                    f"{_UNIT_WORD.get(scale, scale)}{', turned over' if sign < 0 else ''}); an amount that is the same in each period it matches says nothing of where the item "
                    "comes from, so it is a lead")
    mine = [x for x in readings if x["cell"] == own["cell"]]
    if len({x["period"] for x in readings}) >= 2:
        said = "; ".join(f"{lead['sheet']}!{x['cell']} as its {x['period']} amount in {_UNIT_WORD.get(x['scale'], x['scale'])}" + (", turned over" if x["sign"] < 0 else "")
                         for x in readings)
        return f"no one reading: its row reads {said}, and no one scale and sign reads two of the item's amounts, so none of it is filed"
    if not mine:
        period, raw = own["period"], float(own["value"])
        others = [p for p, a in signed.items() if p != period and any(abs(abs(raw) * s - abs(a)) <= max(1.0, abs(a) * 0.0005) for s in (1.0, 1000.0, 10000.0))]
        if others:
            return f"another period: {where} is {period}'s and the item has that amount in {', '.join(sorted(others))}"
        a = signed.get(period)
        return f"{where} is {period}'s {raw:,.2f}, which is not the item's {period} amount ({f'{a:,.0f}' if a is not None else 'none'}) in yuan, 千元 or 万元"
    x = mine[0]
    if x["sign"] < 0:
        return (f"{where} holds {x['value']:,.0f} and the item's {x['period']} amount is {-x['value']:,.0f}: a sign turned over is read from a formula of the item, or from its amounts "
                f"turned over in {SOURCE_SERIES} periods of one row, and this row has one")
    return (f"one amount: {where} holds the item's {x['period']} amount ({x['value']:,.0f}, in {_UNIT_WORD.get(x['scale'], x['scale'])}) and no other cell of its row, or of a row of its "
            f"name, holds another of its amounts so read: one amount in one period is a lead, not a source, however the row or the tab is named")


def _lead_order(lead: Dict[str, Any]) -> Tuple[Any, ...]:
    """One order for the leads of an item, whoever found them and in whatever order (confirm_leads)."""
    number = lambda v: int(v) if isinstance(v, (int, float)) else -1                 # noqa: E731
    return (str(lead.get("sheet") or ""), number(lead.get("row")), number(lead.get("col")), str(lead.get("where") or ""), not lead.get("formula"),
            bool(lead.get("proposed")), str(lead.get("child") or ""))


def confirm_leads(session: Any, bridge: Any, contract: Any, item: str, leads: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], Dict[str, str]]:
    """(the cells of an item's leads that are its source, {a lead's place: why it is not}), from every lead of the item at once (Python's and the writer's alike): the answer does not
    depend on the order the leads come in, or on who named them.

    2026-12-18, docs/agentic-fdd/PLAN.md B (docs/agentic-fdd/checks/review_cases.py reproduced both): the same amount is a lead, not a source. Until then a row that held the item's FY2023
    amount in its FY2024 column was filed for the item and written as its source line, and a cell of a tab with no date row was filed under whichever of the item's periods had that amount,
    as if the tab had said so. The rules of that day (confirm_lead, one lead at a time): a formula's cell under its own period with both ends kept (`link`); a cell found by its amount in
    the same period of its row, or of the one period the tab's name says; a sign turned over, or one amount on a row Python found, only on a row or tab 'about the item', which was a word
    of its name in common (`_about_item`); the writer's cell held to itself; another company's tab or row never. AUDIT.md P0, later the same day: a row called Office electricity was filed,
    and written on the slide, as the source of Impairment of receivables, by the writer's choice and by Python's own search, and a formula's cell under the formula's column.

    The second review the same day (P0): the words still made the sources. Impairment of machinery, Trade receivables and an electricity row of a tab called Receivables each held the
    item's FY2023 amount turned over and each was filed with its whole row, so the slide said '对应Ledger中的Impairment of machinery，FY2023为4万元，FY2024为7,000元，10M2025为3,000元'; a
    cell the writer named holding the item's FY2024 amount on a row about nothing of it was filed; the scale was the cell's that came first; a formula's cell with no date filed the dated
    cells of its row. Now a cell is the item's source only for a reason Python can show, and a word in common only ranks leads (_number_leads):
      * `formula`: the cell a formula of the item reads (formula_leads), alone, under its own period (its column's date, else the one period the tab's name says, else no reading), kept
        with both ends (`link`) when it is another period's or the item is its negative;
      * `series`: cells that read as the item's amounts (or its line's) in SOURCE_SERIES of the page's periods or more, each in its own period, under ONE scale and ONE sign: the cells of
        one row, or of the rows of one name in the tabs of the periods (税金及附加 in 2023, 2024 and 7M25). Turned over in every period, each is filed as read with `link` saying the item
        is its negative;
      * `same_name`: a cell with the item's sign on a row called by the item's own name (or its line's), marks and case aside (_norm_name).
    One amount in one period is a lead, however the row or tab is named and whoever named the cell; only the cells that read as the amounts are filed, never the rest of their row; another
    company's tab or row never is. plan_traces then holds one reading per row across the page's items.

    The third review of 7490578 (2026-12-20): the cells of a series were grouped by the row's NAME, so two rows called Trade receivables in one tab, C6 the item's FY2023 and D7 its
    FY2024, were one series (P0-4); and an item of -300 in every period met a row of bank charges, a headcount read in 千元 and days read in 万元 at -300 twice, which is one coincidence
    that happened twice (3.3). A series is now the cells of ONE row (tab and row), and its amounts are not all the same; amounts that are all the same are a lead, unless the row is
    called by the item's own name (`same_name`). The rows of one name in the tabs of the periods (税金及附加 in 2023, 2024 and 7M25) are no longer one series: each is filed only as
    `same_name`, with the item's sign, and otherwise is a lead. The leads are read in one fixed order and what is filed comes out in one, so the answer is the same whatever order
    they are given in."""
    filed: List[Dict[str, Any]] = []
    groups: Dict[Tuple[str, str, int, float, int], List[Dict[str, Any]]] = {}
    read: List[Tuple[Dict[str, Any], List[Dict[str, Any]], str, Optional[Dict[str, Any]]]] = []
    for lead in sorted(leads, key=_lead_order):
        readings, reason, own = _lead_readings(session, bridge, contract, item, lead)
        read.append((lead, readings, reason, own))
        for x in readings:
            if x["basis"] == "formula":
                filed.append(x)
            else:
                groups.setdefault((x["target"], x["sheet"], int(x["row"]), float(x["scale"]), int(x["sign"])), []).append(x)
    for (target, _sheet, _row, _scale, sign), cells in groups.items():
        cells = list({x["cell"]: x for x in cells}.values())           # two leads on one row read the same cells
        if len({x["period"] for x in cells}) >= SOURCE_SERIES and len({round(float(x["value"]), 2) for x in cells}) > 1:
            filed += [dict(x, basis="series") for x in cells]
        elif sign > 0 and _norm_name(cells[0]["label"]) == _norm_name(target):
            filed += [dict(x, basis="same_name") for x in cells]
    kept: Dict[Tuple[str, str, float], Dict[str, Any]] = {}
    for x in filed:                                                # a cell read twice the same way (two leads on one row) is one; read in two scales it is left to plan_traces
        kept.setdefault((x["sheet"], x["cell"], float(x["scale"])), x)
    filed = sorted(kept.values(), key=lambda x: (x["basis"] != "formula", x["sheet"], int(x["row"]), int(x["col"]), float(x["scale"])))
    done = {(x["sheet"], x["cell"]) for x in filed}
    why: Dict[str, str] = {}
    for lead, readings, reason, own in read:
        if (lead.get("sheet"), lead.get("cell")) in done:
            continue
        if reason:
            why.setdefault(lead["where"], reason)
            continue
        here = [f"{x['sheet']}!{x['cell']}" for x in filed if (x["sheet"], x["row"]) == (lead.get("sheet"), lead.get("row"))]
        why.setdefault(lead["where"], _why_not_filed(lead, readings, own, _amounts_of(bridge, contract, item, lead)[1], here))
    return filed, why


def traces_of(session: Any, account: str) -> Dict[str, List[Dict[str, Any]]]:
    """{item: the rows filed for it} from the page's contract: each {table, sheet, where, row_label, refs}."""
    contract = (getattr(session_of(session), "contracts", None) or {}).get(account)
    out: Dict[str, List[Dict[str, Any]]] = {}
    for f in getattr(contract, "facts", None) or []:
        if not f.get("trace"):
            continue
        rows = out.setdefault(f["trace"], [])
        row = next((r for r in rows if r["table"] == f["table"]), None)
        if row is None:
            row = {"table": f["table"], "sheet": f.get("sheet"), "where": f.get("where"), "row_label": f.get("line"), "refs": []}
            rows.append(row)
        row["refs"].append(f["ref"])
        if f.get("trace_link"):
            row["link"] = f["trace_link"]
        if f.get("trace_proposed"):
            row["proposed"] = True
    return out


def page_gaps(session: Any, account: str) -> List[Dict[str, str]]:
    """What the writer of a page is told its evidence lacks (knowledge.missing's form): each item the page lists (a numbered item, and what is under 'other considerations') that has
    no reason beside it, neither the databook's own remark nor the fixed tax sentence. One line each, with the words of its name to search the databook with and the tabs its figures are
    taken from, which is where the search starts (the writer decides the rest: the word, the tab, what to try when the first search finds nothing)."""
    import re
    kind = next((k for k, a in ACCOUNT_OF.items() if a == account), "")
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind) if kind else None
    if bridge is None:
        return []
    from ..pptx.bridge_slides import item_schedule
    gaps: List[Dict[str, str]] = []
    traced = traces_of(session, account)
    for part in item_schedule(bridge, str(getattr(session_of(session), "language", "") or ""), yi_from_of(session)):
        if part["type"] != "item" or part.get("why"):
            continue
        words = re.findall(r"[A-Za-z]{4,}|[\u4e00-\u9fff]{2,}", part["lead"])[:3]
        sources = _sources_of(bridge, part["lead"])
        leads = amount_leads(session, kind, part["lead"])
        gaps.append({"need": f"{account}:{part['lead']}", "facet": "cause",
                     "label": f"why '{part['lead']}' is in the table, how it was treated and what it does (a remark in the databook, or the tab that breaks it down)"
                              + (f"; its figures are taken from the tab(s) {', '.join(sources)}" if sources else "")
                              + ("; the same amount is also written at " + ", ".join(f"{x['where']} (row '{x['row_label']}'{', ' + x['period'] if x.get('period') else ''}{', for its line ' + chr(39) + x['child'] + chr(39) if x.get('child') else ''})" for x in leads)
                                 + (", and the cells of that row are filed in EVIDENCE's supporting_tables, in the table titled \"found for '" + part["lead"] + "'\": cite them to say where the amount is also written"
                                    if traced.get(part["lead"]) else ", so look there, and ask search_notes for that row's name to be able to cite it") if leads else ""),
                     "query": " / ".join(words)})
    return gaps


def page_text_of(session: Any) -> Dict[str, Any]:
    """The words the person's config adds under the pages' tables: `source_labels`, `pptx.source_labels` (the line under every table, the one the statement tables read; the firm's own
    name goes after the default there, not in the code), and `notice`, `pptx.bridge_pages.nav_notice`, the paragraphs of the boxed notice under the NAV table (absent = no box: they
    name the project and what was audited, which no databook says)."""
    config = getattr(getattr(session_of(session), "workspace", None), "config", None)
    pptx = (config.get("pptx") if isinstance(config, dict) else None) or {}
    block = pptx.get("bridge_pages") if isinstance(pptx.get("bridge_pages"), dict) else {}
    labels = pptx.get("source_labels") if isinstance(pptx.get("source_labels"), dict) else {}
    notice = block.get("nav_notice")
    return {"source_labels": {str(k): str(v) for k, v in labels.items() if v},
            "notice": [str(x) for x in notice] if isinstance(notice, (list, tuple)) else ([str(notice)] if isinstance(notice, str) and notice.strip() else [])}


def yi_from_of(session: Any) -> float:
    """agent.nav_qoe_yi_from as the session was run with (0 = never write 亿元)."""
    session = session_of(session)
    from . import flag as F
    return F.nav_qoe_yi_from(getattr(getattr(session, "workspace", None), "config", None))


def band_of(session: Any) -> str:
    """agent.nav_qoe_band as the session was run with: "python" (the default) or "model"."""
    session = session_of(session)
    from . import flag as F
    return F.nav_qoe_band(getattr(getattr(session, "workspace", None), "config", None))


def python_band_of(session: Any, kind: str) -> List[str]:
    """The band of a page written from its table (bridge_slides.python_band), or [] with agent.nav_qoe_band: model, without the table, or where the table lacks what a sentence needs."""
    if band_of(session) != "python":
        return []
    session = session_of(session)
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind)
    if bridge is None:
        return []
    from ..pptx.bridge_slides import python_band
    try:
        return python_band(bridge, kind, str(getattr(session, "language", "") or ""), yi_from_of(session))
    except Exception:                                                  # noqa: BLE001 -- the page keeps the writer's sentences when its own band cannot be made
        return []


#: what a stop reason of a page's writer says about the search (2026-12-17): the caps of a turn or of the run
_BUDGET_STOPS = ("budget_steps", "budget_tokens", "budget_time", "budget_session")
#: how an attempt at a page ended (`bridge_asked[account]["result"]`, 2026-12-17). Only "searched" and "answered" settle the page: the others are tried again at the next write. A draft with no
#: lookup behind it is "no_lookup" (the company's run of 84fad9d: one valid amount claim and zero lookups were taken for an investigation and no item was ever looked for).
RESULT_SEARCHED, RESULT_ANSWERED, RESULT_NO_LOOKUP, RESULT_MODEL_ERROR, RESULT_BUDGET, RESULT_NOT_SETTLED = "searched", "answered", "no_lookup", "model_error", "budget_stopped", "not_settled"
_SETTLED = (RESULT_SEARCHED, RESULT_ANSWERED)


def _asked_ok(session: Any, account: str, remark: str = "") -> bool:
    """The page was asked about at this reading of the workbook, with this remark, and the attempt ended on a draft (not on a model fault or a cap): what it found is reused, not asked again."""
    mark = (getattr(session, "bridge_asked", None) or {}).get(account)
    return bool(mark and mark.get("ok") and mark.get("version") == session.source_version and mark.get("remark") == remark)


def attempt_result(done: Dict[str, Any], row: Dict[str, Any], report: Dict[str, Any], looked: List[Dict[str, Any]], had_gaps: bool) -> str:
    """How the attempt at one page ended (RESULT_*): a model fault, a cap of the run, a draft written without a single lookup although an item lacked its reason, or a draft / "the databook has
    not got it" with the lookups behind it. A model that was asked to look and answered with an amount is not an investigation."""
    stop = str(row.get("stop_reason") or "")
    if done.get("error") or stop == "model_error" or report.get("model_error"):
        return RESULT_MODEL_ERROR
    if stop in _BUDGET_STOPS:
        return RESULT_BUDGET
    if had_gaps and not looked:
        return RESULT_NO_LOOKUP
    if row.get("ok") or stop == "source_gap":
        return RESULT_SEARCHED if had_gaps else RESULT_ANSWERED
    return RESULT_NOT_SETTLED


def pages_to_ask(work: Any, every: List[str], guidance: Optional[Dict[str, str]] = None, force: bool = False) -> Dict[str, str]:
    """{page account: why it is asked}. "model": agent.nav_qoe_band model (the pages as they were), "remark": a person's remark for it, "causes": agent.nav_qoe_research and an item of the table
    has no reason beside it, so the agent looks for one in the databook without being given a remark first (2026-12-17, the owner: "原因明明在 AR!A9，預設模式仍是 0 次查找"). A page
    asked about (for its causes, or for a remark) is not asked again at the same reading of the workbook, with the same remark, once the attempt ended on a draft (a click again, a rerun, the
    export once more); `force` is the person asking again, and an attempt that ended on a model fault or a cap is tried again."""
    session = session_of(work)
    out: Dict[str, str] = {}
    for key in every:
        remark = str((guidance or {}).get(key) or "").strip()
        if band_of(work) == "model":
            out[key] = "model"
        elif remark:
            if force or not _asked_ok(session, key, remark):                  # the same remark at the same reading, answered on a draft: what it found is reused (the deck made again asks no model)
                out[key] = "remark"
        elif research_of(work) and page_gaps(session, key) and (force or not _asked_ok(session, key)):
            out[key] = "causes"
    return out


def write(work: Any, guidance: Optional[Dict[str, str]] = None, on_account: Any = None, force: bool = False) -> Dict[str, Any]:
    """Write the pages' commentary: each bridge account once, by the agent, like any account. Nothing when either switch is off. A fault is a result, not raised.
    agent.nav_qoe_band python (the default): the page writes its three sentences and its items' figures itself, and the agent is asked about a page when a person's remark for it is given
    or an item has no reason yet (pages_to_ask), for the reasons alone (request_for causes_only). It looks in the databook with the lookups of a page (map / grep / read / lookup / search_notes)
    and writes only what a note says."""
    session = session_of(work)
    guidance = remarks_in_force(session, guidance)                      # None: what the last write was given
    every = prepare(work, guidance)
    if not every:
        return {"accounts": [], "rows": [], "ok": [], "not_finished": []}
    session.bridge_remarks = {k: v for k, v in guidance.items() if k in ACCOUNT_OF.values() and str(v or "").strip()}
    # what was found at another reading of the workbook is not this reading's
    for account in [k for k, v in (getattr(session, "bridge_asked", None) or {}).items() if v.get("version") != session.source_version]:
        for table in ("bridge_stops", "bridge_lookups", "bridge_asked"):
            (getattr(session, table, None) or {}).pop(account, None)
        (getattr(session, "bridge_status", None) or {}).pop(next((k for k, a in ACCOUNT_OF.items() if a == account), ""), None)
    asked_why = pages_to_ask(work, every, guidance, force)
    keys = list(asked_why)
    if not keys:
        return {"accounts": [], "rows": [], "ok": [], "not_finished": []}
    language = getattr(session, "language", "")
    gaps_before = {key: bool(page_gaps(session, key)) for key in keys}          # whether an item lacked its reason when the page was asked: then a draft with no lookup behind it is no investigation
    causes_only = band_of(work) == "python" and research_of(work)
    session.bridge_causes_only = set(key for key, why in asked_why.items() if why != "model") if causes_only else set()      # the controller asks nothing of such a page but its reasons
    try:
        done = work.draft_entity(keys, on_account=on_account, instructions={key: request_for(key.strip("_"), language, yi_from_of(work), research_of(work), causes_only=causes_only) for key in keys})
    except Exception as exc:                                           # noqa: BLE001 -- the pages are an addition: the book is made without their commentary
        done = {"accounts": keys, "rows": [], "ok": [], "not_finished": keys, "error": f"{type(exc).__name__}: {exc}"[:200]}
    # why a page has no draft (the model's error, a stop reason): commentary_from says it, so a blank page is not left unexplained
    turns = {getattr(t, "n", None): t for t in getattr(work, "turns", [])}
    stops: Dict[str, str] = dict(getattr(session, "bridge_stops", None) or {})
    for key in keys:
        stops.pop(key, None)
    for row in done.get("rows", []):
        if row.get("account") in keys and not row.get("ok"):
            report = getattr(turns.get(row.get("turn")), "report", None) or {}
            stops[row["account"]] = str(row.get("error") or report.get("model_error") or (report.get("budget") or {}).get("message") or row.get("stop_reason") or "")[:120]
    for key in keys:
        if done.get("error"):
            stops.setdefault(key, str(done["error"])[:120])
    session.bridge_stops = stops
    looked: Dict[str, List[Dict[str, Any]]] = dict(getattr(session, "bridge_lookups", None) or {})
    asked: Dict[str, Dict[str, Any]] = dict(getattr(session, "bridge_asked", None) or {})
    for key in keys:
        looked[key] = []
    for row in done.get("rows", []):
        if row.get("account") in keys:
            looked[row["account"]].extend((getattr(turns.get(row.get("turn")), "report", None) or {}).get("research") or [])
    for key in keys:
        row = next((r for r in done.get("rows", []) if r.get("account") == key), {})
        stop = str(row.get("stop_reason") or "")
        report = getattr(turns.get(row.get("turn")), "report", None) or {}
        # the writer asked for lookups in reply after reply and never wrote: the cap on such replies (controller._research_turn) is the page's search budget
        capped = any("without a draft" in str(x) for x in report.get("source_gap") or [])
        # the attempt counts as made when the writer ended on a draft or on "the databook does not have it" (source_gap) WITH its lookups behind it; a model fault, a cap, an error, or a draft
        # that looked nowhere although an item had no reason is an attempt to make again
        result = attempt_result(done, row, report, looked.get(key) or [], gaps_before.get(key, False) and band_of(work) == "python" and research_of(work))
        made = result in _SETTLED
        asked[key] = {"version": session.source_version, "remark": str((guidance or {}).get(key) or "").strip(), "ok": made, "why": asked_why[key],
                      "stop": stop, "budget": stop in _BUDGET_STOPS or capped or "budget" in stops.get(key, "").lower(), "result": result, "lookups": len(looked.get(key) or [])}
    session.bridge_lookups, session.bridge_asked = looked, asked
    return done


def commentary_from(session: Any) -> Tuple[Dict[str, List[str]], List[tuple]]:
    """({kind: the sentences the verifier passed}, findings) from the drafts the session holds. A sentence that did not pass is not on the page; the findings say how
    many, why, and (BRIDGE_CONTEXT_NEEDED) which of them were causes or outside facts that nothing in the databook supports."""
    from ..pptx.bridge_slides import BAND_SENTENCES, tidy_amounts
    session = session_of(session)
    commentary: Dict[str, List[str]] = {}
    findings: List[tuple] = []
    for kind in KINDS:
        account = ACCOUNT_OF[kind]
        contract, candidate = session.contracts.get(account), session.candidates.get(account)
        if contract is None:
            continue
        reason = blocked_reason(contract)
        if reason:
            findings.append(("BRIDGE_NOT_WRITTEN", "review", f"nothing was written for the {kind} page: {reason}"))
            continue
        band = python_band_of(session, kind)
        none_written = candidate is None or not candidate.claims
        stale = not none_written and (candidate.source_version != session.source_version or bool(candidate.invalid_reason))
        if none_written or stale:
            if stale:
                findings.append(("BRIDGE_DRAFT_STALE", "review", f"the {kind} draft was written against another reading of the workbook and is not used" if candidate.source_version != session.source_version
                                 else f"the {kind} draft no longer stands against what the page cites now ({str(candidate.invalid_reason)[:160]}) and is not used; the next download asks for it again"))
            elif not band:
                stop = str((getattr(session, "bridge_stops", None) or {}).get(account) or "")
                findings.append(("BRIDGE_NOT_WRITTEN", "review", f"the agent produced no sentence for the {kind} page" + (f" (it stopped on: {stop})" if stop else "")))
            if band:
                commentary[kind] = band
                findings.append(("BRIDGE_BAND_PYTHON", "info", _BAND_NOTE.format(kind=kind, n=len(band))))
            if research_of(session) and not stale:
                session.bridge_causes = dict(getattr(session, "bridge_causes", None) or {}, **{kind: {}})
                session.bridge_traced = dict(getattr(session, "bridge_traced", None) or {}, **{kind: {}})
                session.bridge_trace_text = dict(getattr(session, "bridge_trace_text", None) or {}, **{kind: {}})
                python_source_lines(session, kind, contract, {})
                findings += research_findings(session, kind, account, {}, {}, [], [])
            continue
        verdicts = (candidate.outcome or {}).get("verdicts") or []
        passed: List[str] = []
        kinds: List[str] = []
        cause_refs: Dict[str, List[str]] = {}
        cited: Dict[str, List[str]] = {}
        left_out: List[Tuple[str, List[str]]] = []
        needs: List[str] = []
        for claim, verdict in zip(candidate.claims, verdicts):
            text = str(claim.get("text") or "").strip()
            if not text:
                continue
            if verdict.get("verdict") == "verified":
                passed.append(text)
                kinds.append(str(claim.get("kind") or ""))
                cause_refs[text] = [str(r) for r in claim.get("cause_cites") or []]
                cited[text] = [str(r) for r in claim.get("cites") or []]
                continue
            codes = [f.get("code") for f in verdict.get("findings") or [] if f.get("severity") in ("failed", "review")]
            left_out.append((text, codes))
            if "CAUSE_UNSUPPORTED" in codes:
                needs.append(text)
        causes: Dict[str, str] = {}
        if research_of(session):
            # the writer's sentences are all candidates for an item's reason when the band is Python's (it was never asked for one), and the first BAND_SENTENCES are its own band when it wrote them
            passed, kinds, causes, sources = place_causes(session, kind, passed, kinds, cause_refs, contract, skip=0 if band else BAND_SENTENCES, cites=cited)
            causes = {lead: tidy_amounts(text, yi_from_of(session)) for lead, text in causes.items()}
            session.bridge_causes = dict(getattr(session, "bridge_causes", None) or {}, **{kind: causes})
            session.bridge_sources = dict(getattr(session, "bridge_sources", None) or {}, **{kind: sources})
            python_source_lines(session, kind, contract, causes)
            findings += research_findings(session, kind, account, causes, sources, needs, passed)
        if band:
            # the page's own band stands where the writer's three were; what the writer wrote after them (a reason resting on a person's remark) follows, unless the band is short
            # and the writer's first sentence after it would be read as the band's last
            if research_of(session):
                # The writer was asked for reasons alone, and a reason is on the page only under the item it is about (place_causes: a cell that can be named, or the person's word). A sentence it
                # wrote that no item took (a summary, the table's own amounts again, a claim with no note behind it) does not become a free paragraph of the box (2026-12-17, the company's NAV: four
                # tax amounts the left table has were written again above the schedule by a writer that had looked up nothing); it is said in the delivery and nowhere else.
                rest, rest_kinds = [], []
                if passed:
                    findings.append(("BRIDGE_SENTENCES_NOT_ATTACHED", "info", f"the {kind} page: {len(passed)} sentence(s) the writer gave could not be put under an item with a cell of the databook "
                                     "(or the person's word) to rest on, so they are not on the page: " + " | ".join(t[:90] for t in passed[:3])))
            else:
                rest, rest_kinds = passed[BAND_SENTENCES:], kinds[BAND_SENTENCES:]          # the writer wrote the three sentences too: what follows them (a reason resting on a person's remark) follows the band
            findings.append(("BRIDGE_BAND_PYTHON", "info", _BAND_NOTE.format(kind=kind, n=len(band))))
            if len(band) < BAND_SENTENCES and rest:
                findings.append(("BRIDGE_SENTENCES_AFTER_SHORT_BAND", "info", f"the {kind} page's band has {len(band)} sentence(s), so {len(rest)} sentence(s) of the writer after it are left out of the "
                                 "page, which would have read them as the band: " + " | ".join(t[:90] for t in rest[:3])))
                rest, rest_kinds = [], []
            passed, kinds = list(band) + rest, ["band"] * len(band) + rest_kinds
        passed = [tidy_amounts(text, yi_from_of(session)) for text in passed]          # the unit the schedule is in, before a sentence is compared with it
        passed, repeated = without_repeats(session, kind, passed, kinds)
        if repeated:
            findings.append(("BRIDGE_SENTENCES_REPEAT_PAGE", "info", f"the {kind} page: {len(repeated)} sentence(s) after the first {BAND_SENTENCES} say only what the band or the "
                             "schedule beside the table already says (or quote no figure and give no reason), so they are left out of the page: " + " | ".join(t[:90] for t in repeated[:3])))
        if passed:
            commentary[kind] = passed
        if needs:
            findings.append(("BRIDGE_CONTEXT_NEEDED", "review", f"the {kind} page: {len(needs)} sentence(s) give a reason or a fact beyond the table that nothing in the databook "
                             "supports, so they are left out of the page: "
                             + " | ".join(t[:90] for t in needs[:4])))
        others = [(t, c) for t, c in left_out if "CAUSE_UNSUPPORTED" not in c]
        if others:
            findings.append(("BRIDGE_SENTENCES_LEFT_OUT", "review", f"the {kind} page: {len(others)} sentence(s) the verifier did not pass are left out ("
                             + "; ".join(sorted({str(code) for _t, codes in others for code in codes}))[:160] + "): " + " | ".join(t[:80] for t, _c in others[:3])))
        if not passed:
            findings.append(("BRIDGE_NOT_WRITTEN", "review", f"no sentence for the {kind} page passed the verifier"))
        if passed and any(n.get("origin") == "person" for n in contract.notes):
            findings.append(("BRIDGE_PERSON_REMARK", "info", f"the {kind} page has a person's remark in its evidence: a sentence that cites it rests on the person's word, not on the databook"))
    return commentary, findings


_BAND_NOTE = ("the {kind} page: the {n} sentence(s) under the title are written from the table's cells, in the order the team's page has them, with no model "
              "(agent.nav_qoe_band: model asks the writer instead); the agent is asked about a page, for the reasons alone, when a person's remark for it is given or an item has no reason beside it")

#: why an item of a page has no reason, by what was done about it (2026-12-17, the owner: "not searched / no hit / evidence not enough / budget stopped")
STATUS_NOT_SEARCHED, STATUS_NO_HIT, STATUS_INSUFFICIENT, STATUS_BUDGET = "not_searched", "no_hit", "insufficient_evidence", "budget_stopped"
#: added 2026-12-17: the attempt ended on a model fault, so nothing about the item is known; the next write asks again
STATUS_MODEL_ERROR = "model_error"
STATUS_WORDS = {STATUS_NOT_SEARCHED: "not searched", STATUS_NO_HIT: "searched, no hit", STATUS_INSUFFICIENT: "evidence not enough", STATUS_BUDGET: "stopped by the budget",
                STATUS_MODEL_ERROR: "the model failed while searching"}


def refused_leads(session: Any, leads: List[str], refused: List[str], passed: List[str]) -> set:
    """The items among `leads` the writer wrote a reason for that was not used: a sentence the verifier refused as unsupported (`refused`), or one that passed and still was not placed under the
    item (`passed`: no cell to name, or the item already has a reason). Found something and not enough."""
    out = set()
    for text in list(refused) + list(passed):
        body = text[_LEAD_IN.match(text).end():].casefold()
        out.update(lead for lead in leads if body.startswith(lead.casefold()))
    return out


def lookups_of_item(looked: List[Dict[str, Any]], lead: str) -> List[Dict[str, Any]]:
    """The lookups that were about one item: those Python ran for it (`item`) and those whose arguments hold a word of its name (best effort: the writer's own lookups carry no item)."""
    words = [w.casefold() for w in re.findall(r"[A-Za-z]{4,}|[\u4e00-\u9fff]{2,}", lead)[:3]]
    return [x for x in looked if x.get("item") == lead or (not x.get("item") and any(w in str(x.get("args") or "").casefold() for w in words))]


def item_statuses(session: Any, account: str, bare: List[str], refused: set) -> Dict[str, str]:
    """{item: why it has no reason}: STATUS_INSUFFICIENT when the writer wrote one that could not be used; STATUS_MODEL_ERROR when the attempt ended on a model fault; else, by what the writer of the
    page did: STATUS_BUDGET when its attempt ended on a cap (or it used every lookup a page may and none was about this item); STATUS_NOT_SEARCHED when it was not asked, or asked and looked up
    nothing; STATUS_NO_HIT when the searches of the notes about the item (the page's, where none can be told apart) came back without a hit; otherwise STATUS_INSUFFICIENT (cells were found, or only
    read, and none of them gave this item's reason)."""
    from .controller import PAGE_LOOKUPS
    mark = (getattr(session, "bridge_asked", None) or {}).get(account)
    looked = (getattr(session, "bridge_lookups", None) or {}).get(account) or []
    out: Dict[str, str] = {}
    for lead in bare:
        own = lookups_of_item(looked, lead)
        pool = own or looked
        notes = [x for x in pool if x.get("ok") and x.get("tool") == "search_notes"]       # only a search of the notes files a cell a reason may cite; map / grep / read only show where to look
        hits = sum(int(x.get("hits") or 0) for x in notes)
        if lead in refused:
            out[lead] = STATUS_INSUFFICIENT
        elif mark and mark.get("result") == RESULT_MODEL_ERROR:
            out[lead] = STATUS_MODEL_ERROR
        elif mark and (mark.get("budget") or mark.get("result") == RESULT_BUDGET or (len(looked) >= PAGE_LOOKUPS and not own)):
            out[lead] = STATUS_BUDGET
        elif not mark or not looked:
            out[lead] = STATUS_NOT_SEARCHED
        elif notes and hits == 0:
            out[lead] = STATUS_NO_HIT
        else:
            out[lead] = STATUS_INSUFFICIENT
    return out


def status_text(states: Dict[str, str]) -> str:
    """One line for the delivery: the items by why they have no reason, in the order of the states above."""
    parts = []
    for state in (STATUS_NOT_SEARCHED, STATUS_NO_HIT, STATUS_INSUFFICIENT, STATUS_BUDGET, STATUS_MODEL_ERROR):
        names = [lead for lead, value in states.items() if value == state]
        if names:
            parts.append(f"{STATUS_WORDS[state]}: " + "; ".join(names[:8]) + (f" (and {len(names) - 8} more)" if len(names) > 8 else ""))
    return " | ".join(parts)


def research_record(session: Any) -> Dict[str, Any]:
    """What the pages' search for reasons did, for the delivery's sidecar (`.delivery.json`, key bridge_research; 2026-12-17: the company reads the summary only). Per page: whether it was asked
    and why, how the attempt ended (RESULT_*), the stop reason, how many lookups were made, and every item with its state (databook_remark, found with the cell, or why it has none: not_searched,
    no_hit, insufficient_evidence, model_error, budget_stopped) and the lookups that were about it. {} when agent.nav_qoe_research is off: nothing was searched, and the sidecar says nothing."""
    session = session_of(session)
    if not research_of(session):
        return {}
    from ..pptx.bridge_slides import item_schedule
    bridges = getattr(ensure_bridges(session), "bridges", None) or {}
    language = str(getattr(session, "language", "") or "")
    out: Dict[str, Any] = {}
    for kind in KINDS:
        bridge, account = bridges.get(kind), ACCOUNT_OF[kind]
        if bridge is None:
            continue
        mark = (getattr(session, "bridge_asked", None) or {}).get(account) or {}
        looked = list((getattr(session, "bridge_lookups", None) or {}).get(account) or [])
        causes = (getattr(session, "bridge_causes", None) or {}).get(kind) or {}
        sources = (getattr(session, "bridge_sources", None) or {}).get(kind) or {}
        states = (getattr(session, "bridge_status", None) or {}).get(kind) or {}
        traced = (getattr(session, "bridge_traced", None) or {}).get(kind) or {}
        filed = traces_of(session, account)
        contract = (getattr(session, "contracts", None) or {}).get(account)
        plan = plan_traces(session, kind, contract) if contract is not None else {}   # what file_traces files and why the rest is not: the one judgement, read here too
        items = []
        for part in item_schedule(bridge, language, yi_from_of(session)):
            if part["type"] != "item" or not part["lead"]:
                continue
            lead = part["lead"]
            if part.get("why"):
                status, cell = "databook_remark", ""
            elif lead in causes:
                status, cell = "found", sources.get(lead, "")
            elif lead in traced:
                status, cell = "traced", traced[lead]
            else:
                status, cell = states.get(lead) or (STATUS_MODEL_ERROR if mark.get("result") == RESULT_MODEL_ERROR else STATUS_NOT_SEARCHED), ""
            entry: Dict[str, Any] = {"item": lead, "status": status}
            if cell:
                entry["cell"] = cell
            own = lookups_of_item(looked, lead)
            if own:
                entry["lookups"] = [_lookup_line(x) for x in own]
            if filed.get(lead):
                entry["traced"] = [dict({"where": r["where"], "row_label": r["row_label"], "written": lead in traced}, **({"link": r["link"]} if r.get("link") else {}),
                                        **({"proposed_by": "writer"} if r.get("proposed") else {})) for r in filed[lead]]
                if lead in traced:
                    entry["source_line"] = ((getattr(session, "bridge_trace_by", None) or {}).get(kind) or {}).get(lead) or "writer"
            raw = amount_leads(session, kind, lead)
            found_at = [dict({"where": x["where"], "row_label": x["row_label"]}, **({"child": x["child"]} if x.get("child") else {}), **({"formula": True} if x.get("formula") else {})) for x in raw]
            if found_at:                                               # what Python found, whether or not the writer used it (the sidecar is read without the databook)
                entry["leads"] = found_at
                filed_rows = {(r["sheet"], int(m.group(0)) - 1) for r in filed.get(lead, []) for m in [re.search(r"\d+", str(r["where"]).split("!")[-1])] if m}
                left = [x for x in raw if (x["sheet"], x.get("row")) not in filed_rows]
                if left and not part.get("why"):                       # a lead whose row gave no figure in the page's periods (a tab with no stage or date row) is not filed, and nothing else says so
                    entry["unfiled"] = [x["where"] for x in left]
                    why_not = {x["where"]: ((plan.get(lead) or {}).get("why") or {}).get(x["where"], "") for x in left}
                    if any(why_not.values()):                         # why each was not filed (another period, no period, another entity): a lead is not a source
                        entry["unfiled_why"] = {k: v for k, v in why_not.items() if v}
            elif status != "databook_remark":
                missed = lead_misses(session, kind, lead)
                if missed:
                    entry["no_lead"] = missed[:6]
            mine = next((r for r in bridge.rows if r.label == lead), None)
            if mine is not None and getattr(mine, "formulas", None):  # the formulas of the item's own cells, which say where the databook itself takes it from (and why a lead may be missing: a statement's cell is none)
                entry["formulas"] = list(dict.fromkeys(str(f) for f in mine.formulas.values()))[:3]
            items.append(entry)
        out[kind] = {"asked": bool(mark), "why": mark.get("why") or "", "result": mark.get("result") or ("" if not mark else (RESULT_SEARCHED if mark.get("ok") else RESULT_NOT_SETTLED)),
                     "stop": mark.get("stop") or "", "stop_detail": str((getattr(session, "bridge_stops", None) or {}).get(account) or ""), "budget": bool(mark.get("budget")),
                     "lookups": len(looked), "seeded_by_python": sum(1 for x in looked if x.get("seeded")), "items": items, "lookup_log": [_lookup_line(x) for x in looked]}
        if any(x.get("outcome") for x in looked):                     # agent.adaptive_research: the lookups in order, each with what Python found it came to, and who asked
            out[kind]["decision"] = " -> ".join(f"{x.get('tool')}({str(x.get('args') or '')[:90]}) -> {x.get('outcome') or ('ok' if x.get('ok') else 'refused')}"
                                                + (" (Python)" if x.get("seeded") else "") for x in looked)
    return out


def _lookup_line(x: Dict[str, Any]) -> Dict[str, Any]:
    line: Dict[str, Any] = {"tool": x.get("tool"), "args": x.get("args") or "", "ok": bool(x.get("ok"))}
    if x.get("hits") is not None:
        line["hits"] = x.get("hits")
    if x.get("error"):
        line["error"] = str(x.get("error"))
    if x.get("seeded"):
        line["seeded_by_python"] = True
    if x.get("item"):
        line["item"] = x["item"]
    if x.get("outcome"):                                              # agent.adaptive_research: what Python found the lookup came to
        line["outcome"] = x["outcome"]
    return line


def research_findings(session: Any, kind: str, account: str, causes: Dict[str, str], sources: Dict[str, str], needs: List[str], passed: List[str]) -> List[tuple]:
    """What the delivery says about the search for the reasons of a page (agent.nav_qoe_research): the reasons found and the cell each rests on, what the writer looked up, and each item still without
    a reason with why (item_statuses). Also kept on the session (`bridge_status`) for the page to mark each item by it."""
    out: List[tuple] = []
    if causes:
        out.append(("BRIDGE_CAUSES_FOUND", "info", f"the {kind} page: {len(causes)} item(s) have a reason the writer found in the databook and the verifier passed, written under the "
                    "item (the cell each rests on): " + "; ".join(f"{lead} ({sources.get(lead) or 'the table'})" for lead in causes)))
    traced = (getattr(session, "bridge_traced", None) or {}).get(kind) or {}
    by_whom = (getattr(session, "bridge_trace_by", None) or {}).get(kind) or {}
    filed = traces_of(session, account)
    if filed:
        out.append(("BRIDGE_SOURCES_TRACED", "info", f"the {kind} page: the amount of {len(filed)} item(s) is also written in another tab, and Python filed that row as cells the page can cite; "
                    + (f"{len(traced)} of them have the tab and row written under the item, with no reason given for it ({'; '.join(f'{lead} ({where})' for lead, where in traced.items())})"
                       + (f"; {sum(1 for v in by_whom.values() if v == 'python')} of those lines are Python's, from the cells and in the words of the source's level (a formula, "
                          "the same-period amounts of one row, the item's own name)" if "python" in by_whom.values() else "")
                       if traced else "none was written under its item")
                    + ("; not written: " + "; ".join(f"{lead} ({', '.join(r['where'] for r in rows)})" for lead, rows in filed.items() if lead not in traced) if any(lead not in traced for lead in filed) else "")))
    looked = (getattr(session, "bridge_lookups", None) or {}).get(account)
    if looked is not None:
        out.append(("BRIDGE_LOOKUPS", "info", f"the {kind} page: the writer looked in the databook {len(looked)} time(s)" + (": " + " | ".join(
            f"{x.get('tool')}({x.get('args') or ''}) " + (f"{x.get('hits')} hit(s)" if x.get("ok") else f"refused {x.get('error') or ''}".strip()) for x in looked[:8]) if looked else
            " (it asked for none, so a reason it did not look for cannot be in the page)")))
    bare = items_without_reason(session, kind, causes)
    states = item_statuses(session, account, bare, refused_leads(session, bare, needs, passed))
    session.bridge_status = dict(getattr(session, "bridge_status", None) or {}, **{kind: states})
    if bare:
        out.append(("BRIDGE_CAUSES_NOT_FOUND", "info", f"the {kind} page: no reason was found in the databook for {len(bare)} item(s), so none is written, and the page marks each as to be added. "
                    + status_text(states) + ". A remark in a column right of the table (as written), a note from the person, or the tab that breaks the item down adds it"))
    return out


_ZERO_PERIOD = re.compile(r"[，,]\s*[^，,；;。]{1,24}?为-?0(?:\.0+)?(?:万元|亿元|元)(?=[，,；;。]|$)")
_STAR_NAME = re.compile(r"[*＊](?=[A-Za-z\u4e00-\u9fff])")
_SMALL_YUAN = re.compile(r"(?<![\d.,])(-?)(\d{1,4}(?:,\d{3})?)\.(\d+)(?=元)")


def clean_trace(text: str) -> str:
    """A source line as the page writes it: a name without the workpaper's `*` in front of it (the mark of a name that has been anonymised or flagged in the databook, which the verifier needs to
    find the name in the cell and a reader should not see), and an amount under 10,000 yuan in whole yuan (-9,433.96元 -> -9,434元; 万元 and 亿元 figures are not touched). 2026-12-17, the reviewer:
    both were in the company's deck although the brief asks for neither. Python does it after the verifier has passed the sentence, as `tidy_amounts` does."""
    def whole(m: "re.Match[str]") -> str:
        value = float(m.group(2).replace(",", "") + "." + m.group(3))
        return f"{m.group(1)}{round(value):,}" if value < 10000 else m.group(0)
    text = re.sub(r"(?<![\d.])(\d[\d,]*)\.0(万元|亿元)", r"\1\2", _SMALL_YUAN.sub(whole, _STAR_NAME.sub("", text)))
    without = _ZERO_PERIOD.sub("", text)                                   # a period that is nothing ("2025年1-7月为0万元") is left out, as the table's own line leaves it out; never the only figure
    return without if re.search(r"为-?\d*[1-9][\d,]*(?:\.\d+)?(?:万元|亿元|元)", without) else text


_LEAD_IN = re.compile(r"^[\s\"'“”‘’「」『』(（\[]*(?:\d{1,2}\s*[\.、)）]\s*)?[\s\"'“”‘’「」『』]*")
_AFTER_LEAD = re.compile(r"^[\s\"'“”‘’「」『』)）\]：:，,、;；\-–—]+")


def place_causes(session: Any, kind: str, passed: List[str], kinds: List[str], cause_refs: Dict[str, List[str]], contract: Any, skip: int = -1,
                 cites: Optional[Dict[str, List[str]]] = None) -> Tuple[List[str], List[str], Dict[str, str], Dict[str, str]]:
    """(the sentences without the ones placed, their kinds, {item name: the reason written under it}, {item name: the cell it rests on}). A `cause` sentence after the band that begins with the
    name of an item of the page's schedule is that item's reason: it is written under the item, as the team writes a reason under each, and not in the box above the schedule. A sentence
    that begins with no item's name, or says nothing after it, stays where it was. agent.nav_qoe_research (2026-12-16).
    `skip` is how many of the first sentences are the writer's own band, which are never an item's reason: BAND_SENTENCES when the writer wrote the page's three sentences (agent.nav_qoe_band
    model, the default of -1), 0 when the page's band is Python's and every sentence of the writer is a candidate for an item (2026-12-17: the first reason the agent gave was skipped as if it were
    the page's first sentence).
    Where no note gives a reason the page still says what Python traced (file_traces, 2026-12-17): a sentence that is not a `cause` and cites the cells filed for ONE item (`cites`: the refs the
    sentence cites) is that item's source line, written under it whether or not it begins with the item's name; it says where the item's amount is also written, and no reason."""
    from ..pptx.bridge_slides import BAND_SENTENCES, item_schedule
    skip = BAND_SENTENCES if skip < 0 else skip
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind)
    if bridge is None or len(passed) <= skip:
        session_of(session).bridge_traced = dict(getattr(session_of(session), "bridge_traced", None) or {}, **{kind: {}})
        session_of(session).bridge_trace_text = dict(getattr(session_of(session), "bridge_trace_text", None) or {}, **{kind: {}})
        return passed, kinds, {}, {}
    parts = [p for p in item_schedule(bridge, str(getattr(session, "language", "") or ""), yi_from_of(session)) if p["type"] in ("item", "child") and p["lead"]]
    leads = sorted({p["lead"] for p in parts}, key=len, reverse=True)
    has_reason = {p["lead"] for p in parts if p.get("why")}                    # the databook's own remark or the fixed tax sentence is already beside the item
    notes = {str(n.get("ref")): n for n in getattr(contract, "notes", []) or []}
    kept, kept_kinds, placed, sources, traced, trace_lines = list(passed[:skip]), list(kinds[:skip]), {}, {}, {}, {}
    for sentence, sort in zip(passed[skip:], kinds[skip:]):
        item = _traced_item(contract, (cites or {}).get(sentence, [])) if sort != "cause" else None
        if item in leads and item not in has_reason:
            body = sentence[_LEAD_IN.match(sentence).end():]
            text = (_AFTER_LEAD.sub("", body[len(item):]) if body.casefold().startswith(item.casefold()) else sentence).rstrip("。.; ")
            text = clean_trace(text)
            if text:
                # a source line is not a reason: it is kept apart from `placed` (the reasons), so the item still says it lacks one and the delivery still lists it
                if text not in trace_lines.setdefault(item, []):
                    trace_lines[item].append(text)
                traced[item] = ", ".join(dict.fromkeys(str(contract.fact(r).get("where")) for r in cites[sentence] if contract.fact(r) is not None and contract.fact(r).get("trace")))
                continue
        body = sentence[_LEAD_IN.match(sentence).end():] if sort == "cause" else ""
        lead = next((name for name in leads if body.casefold().startswith(name.casefold())), None)
        reason = _AFTER_LEAD.sub("", body[len(lead):]).rstrip("。.; ") if lead else ""
        # a reason goes under an item only when it rests on a cell that can be named (a note with its sheet and address) or on the person's word, and only when the item has no
        # reason yet. The run of 2026-12-16 on the real QoE placed a sentence on the item that already had the fixed tax sentence, resting on a note with no address
        # ("QoE!None"), which is the page's own table read back and explains nothing.
        grounded = any(_grounded(notes[r], bridge) for r in cause_refs.get(sentence, []) if r in notes)
        if not reason or lead in has_reason or not grounded:
            kept.append(sentence)
            kept_kinds.append(sort if grounded or not reason else "fact")        # a cause with no ground is not kept for being one: it is held to the repeat rule
            continue
        if lead not in placed:
            placed[lead] = reason
        elif reason not in placed[lead]:
            placed[lead] += ("；" if re.search(r"[\u4e00-\u9fff]", reason) else "; ") + reason
        cells = [f"{notes[r].get('sheet')}!{notes[r].get('address')}" for r in cause_refs.get(sentence, []) if r in notes and notes[r].get("sheet")]
        sources[lead] = ", ".join(cells) if cells else sources.get(lead, "")
    joint = lambda lines: ("；" if any(re.search(r"[\u4e00-\u9fff]", x) for x in lines) else "; ").join(lines)          # noqa: E731
    session_of(session).bridge_traced = dict(getattr(session_of(session), "bridge_traced", None) or {}, **{kind: traced})
    session_of(session).bridge_trace_text = dict(getattr(session_of(session), "bridge_trace_text", None) or {}, **{kind: {lead: joint(lines) for lead, lines in trace_lines.items()}})
    return kept, kept_kinds, placed, sources


#: a tab that is a period and not an account (2023, 7M25, FY24): "对应7M25中的税金及附加" would name the period as if it were the account, so the line leaves it out
_PERIOD_TAB = re.compile(r"^(?:\d{4}|\d{1,2}M\d{2,4}|FY\d{2,4}|\d{4}[-_]?\d{1,2})$", re.I)
#: the levels of a source the page writes (confirm_leads's bases); anything else is a lead and is not written (the third review of 7490578, 2026-12-20)
_SOURCE_LEVELS = ("formula", "series", "same_name")


def _source_clause(level: str, name: str, sheet: str, negative: bool, tail: str, chinese: bool, own_name: bool) -> str:
    """One clause of an item's source line in the words of its level (python_source_lines): only a formula says the amount is taken from the cell. `own_name`: the row is called by the
    item's own name, which a same-name clause then does not repeat."""
    where_zh, where_en = (f"{sheet}中的" if sheet else ""), (f" in {sheet}" if sheet else "")
    if level == "formula":
        if chinese:
            return f"取自{where_zh}{name}（公式引用），{tail}" + ("（本项金额为该数的相反数）" if negative else "")
        return f"Taken from {name}{where_en} (by formula): {tail}" + (" (the item's amount is its negative)" if negative else "")
    if level == "series":
        if chinese:
            return f"与{where_zh}{name}同期金额{'互为相反数' if negative else '一致'}，{tail}"
        return f"Same-period amounts {'are the negative of' if negative else 'agree with'} {name}{where_en}: {tail}"
    if chinese:
        return f"与{where_zh}同名项目{'' if own_name else name}同额，{tail}"
    return f"Same amount as the item of the same name{'' if own_name else ' (' + name + ')'}{where_en}: {tail}"


def python_source_lines(session: Any, kind: str, contract: Any, causes: Dict[str, str]) -> int:
    """The source line of each item whose row was found and filed (`file_traces`) and for which the writer's own sentence did not land (it wrote none, wrote one for several items, or the verifier did
    not pass it), written by Python from the filed cells: `对应固定资产中的电子设备，2025年7月31日为116元`, the row's name as the databook has it and each period's amount, in the table's own period words.
    The page said it for an item one run and left it bare the next (2026-12-17 21:14 and 2026-12-18 11:48 on the same book: the leads were identical both times), because the sentence was the
    writer's to write; the figures were never the writer's. The writer's sentence stays when it landed (it can say `均为`, and one name for three lines), and an item that has a reason of its own
    or a remark does not get one. Nothing is asked of a model. Returns how many items got a line; `bridge_trace_by[kind]` says which came from Python.

    The third review of 7490578 (2026-12-20, B.6): the line says what Python can show of the source, by its level (confirm_leads's basis), and nothing stronger. `formula`: 取自 the
    cell (公式引用), the only level that says the amount is taken from it; `series`: the same-period amounts agree with the row's (同期金额一致, or 互为相反数); `same_name`: the same
    amount as the row of the item's name (同名项目同额). A lead is never written. Every source line on the page is now Python's, the writer's too where one landed: whether a writer's
    sentence claims more than its level could only be read from its words, by a list of words, which this round was told not to add. An item with a reason of its own still gets none,
    unless the writer wrote one for it, which is then written in its level's words."""
    from ..pptx.bridge_slides import _amount_text, _chinese, item_schedule
    session = session_of(session)
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind)
    account = ACCOUNT_OF[kind]
    filed = traces_of(session, account)
    texts = dict((getattr(session, "bridge_trace_text", None) or {}).get(kind) or {})
    traced = dict((getattr(session, "bridge_traced", None) or {}).get(kind) or {})
    by = {lead: "writer" for lead in texts}
    if bridge is None or not filed:
        session.bridge_trace_by = dict(getattr(session, "bridge_trace_by", None) or {}, **{kind: by})
        return 0
    language = str(getattr(session, "language", "") or "")
    chinese = _chinese(language)
    yi_from = yi_from_of(session)
    words = dict(zip(contract.periods or [], [str(bridge.periods.get(c, "") or "") for c in getattr(bridge, "value_cols", None) or []]))
    wanted = {p["lead"] for p in item_schedule(bridge, language, yi_from) if p["type"] == "item" and p["lead"] and not p.get("why")}
    made = 0
    for lead, rows in filed.items():
        if lead not in wanted or (lead in causes and lead not in texts):
            continue
        clauses = []
        # (level, name, tab, turned over) -> the figures; the rows of one name in the period tabs are one line (税金及附加: 2023, 2024 and 7M25). Each figure by its own link (confirm_leads):
        # a row holding the item's amounts turned over says so (the second review of 2026-12-18: the line gave '4万元' beside an item of -4万元 and said nothing)
        merged: Dict[Tuple[str, str, str, bool], List[Dict[str, Any]]] = {}
        crossed: List[Tuple[str, str, Dict[str, Any], Dict[str, Any]]] = []   # a cell the item's formula reads in ANOTHER period (confirm_leads's link): its own clause, which says the item's period
        for row in rows:
            name, sheet = str(row.get("row_label") or ""), str(row.get("sheet") or "")
            tab = "" if _PERIOD_TAB.match(sheet) else sheet
            for f in (contract.fact(ref) for ref in row["refs"]):
                if f is None or not f.get("value") or f.get("trace_basis") not in _SOURCE_LEVELS:
                    continue
                link = f.get("trace_link") or {}
                if link.get("source_period") and link["source_period"] != link.get("item"):
                    crossed.append((tab, name, f, link))
                    continue
                kept = merged.setdefault((str(f["trace_basis"]), name, tab, link.get("sign") == "reversed"), [])
                if f.get("period") not in {k.get("period") for k in kept}:
                    kept.append(f)
        for (level, name, sheet, negative), facts in merged.items():
            facts = sorted(facts, key=lambda f: str(f.get("period")))
            if not facts:
                continue
            per = [(words.get(str(f["period"])) or str(f["period"]), float(f["value"])) for f in facts]
            if chinese:
                amounts = [_amount_text(v, yi_from) for _p, v in per]
                tail = f"{per[0][0]}至{per[-1][0]}均为{amounts[0]}" if len(per) > 1 and len(set(amounts)) == 1 else "，".join(f"{p}为{a}" for (p, _v), a in zip(per, amounts))
            else:
                tail = "; ".join(f"{p}: RMB {v:,.0f}" for p, v in per)
            clauses.append(_source_clause(level, name, sheet, negative, tail, chinese, _norm_name(name) == _norm_name(lead)))
        for sheet, name, f, link in crossed:
            src, mine, negative = words.get(str(f["period"])) or str(f["period"]), words.get(str(link.get("item"))) or str(link.get("item") or ""), link.get("sign") == "reversed"
            if chinese:
                clauses.append(f"取自{sheet + '中的' if sheet else ''}{name}（公式引用），{src}为{_amount_text(float(f['value']), yi_from)}（本项{mine}金额{'为该数的相反数' if negative else '即该数'}）")
            else:
                clauses.append(f"Taken from {name}{' in ' + sheet if sheet else ''} (by formula): {src}: RMB {float(f['value']):,.0f} "
                               f"(the item's {mine} amount is {'its negative' if negative else 'that amount'})")
        if clauses:
            texts[lead] = clean_trace(("；" if chinese else "; ").join(clauses))
            traced[lead] = ", ".join(str(r["where"]) for r in rows)
            by[lead] = "python"
            made += 1
    session.bridge_trace_text = dict(getattr(session, "bridge_trace_text", None) or {}, **{kind: texts})
    session.bridge_traced = dict(getattr(session, "bridge_traced", None) or {}, **{kind: traced})
    session.bridge_trace_by = dict(getattr(session, "bridge_trace_by", None) or {}, **{kind: by})
    return made


def _traced_item(contract: Any, refs: List[str]) -> Optional[str]:
    """The item whose traced cells (file_traces) a sentence cites, when it cites those of one item and nothing else of the databook that is not the page's own table; else None."""
    facts = [contract.fact(r) for r in refs or []]
    items = {f["trace"] for f in facts if f is not None and f.get("trace")}
    return next(iter(items)) if len(items) == 1 else None


def _grounded(note: Dict[str, Any], bridge: Any = None) -> bool:
    """A note a reason may rest on: a cell of the databook that can be named (sheet and address), or the person's own word. Not the label of one of the table's own rows on the table's own tab:
    that is the table read back, and a reason resting on it only says the item's name again (2026-12-17, the reviewer's reading of the company's deck: "系对应收账款坏账的减值处理" under
    an item called 计提应收账款坏账减值)."""
    if note.get("origin") == "person":
        return True
    if not (note.get("sheet") and note.get("address")):
        return False
    if bridge is not None and note.get("sheet") == getattr(bridge, "sheet", None):
        text = _label_of(note.get("text"))
        if text and text in {_label_of(r.label) for r in getattr(bridge, "rows", [])}:
            return False
    return True


def _label_of(text: Any) -> str:
    return re.sub(r"[\s*＊:：]+", "", str(text or "")).casefold()


def items_without_reason(session: Any, kind: str, causes: Dict[str, str]) -> List[str]:
    """The items of a page's schedule that have no reason beside them: no remark of the databook, no fixed tax sentence, no reason the writer found."""
    from ..pptx.bridge_slides import item_schedule
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind)
    if bridge is None:
        return []
    return [p["lead"] for p in item_schedule(bridge, str(getattr(session, "language", "") or ""), yi_from_of(session)) if p["type"] == "item" and not p.get("why") and p["lead"] not in causes]


def without_repeats(session: Any, kind: str, passed: List[str], kinds: List[str]) -> Tuple[List[str], List[str]]:
    """(the sentences to put on the page, the ones left out). The brief asks for three sentences, the band, and then a sentence only for a reason a note of the evidence gives (a
    `cause`); the page lists every item itself. A sentence after the band is kept when it is a `cause` or quotes a figure the band and the schedule do not have, and left out when
    every figure it quotes is already there, or when it quotes none. The run of 2026-12-16 on the real QoE put the writer's fourth sentence (the tax exposure of each period) above
    the schedule, whose seventh item says the same three figures, and the next run's third band sentence was a fourth one that says the other considerations are not summed,
    which the schedule's own note says. Only the amounts the page writes in the same unit match, so an English page keeps a sentence that repeats the schedule."""
    from ..pptx.bridge_slides import BAND_SENTENCES, item_schedule
    from .pages_compare import figures, same
    bridge = (getattr(ensure_bridges(session), "bridges", None) or {}).get(kind)
    if bridge is None or len(passed) <= BAND_SENTENCES:
        return passed, []
    language = str(getattr(session, "language", "") or "")
    said = figures(" ".join(passed[:BAND_SENTENCES]))
    for part in item_schedule(bridge, language, yi_from_of(session)):
        said += figures(" ".join(str(part.get(key) or "") for key in ("lead", "text", "why")))
    kept, repeated = list(passed[:BAND_SENTENCES]), []
    for sentence, sort in zip(passed[BAND_SENTENCES:], kinds[BAND_SENTENCES:]):
        mine = figures(sentence)
        if sentence in kept or (sort != "cause" and (not mine or all(any(same(m, s) for s in said) for m in mine))):      # a sentence written twice is on the page once
            repeated.append(sentence)
        else:
            kept.append(sentence)
    return kept, repeated


def left_out_lines(session: Any) -> List[str]:
    """Each sentence a page's draft has that the verifier did not pass, in full, with every failed or review finding it gave (code and its own message). The delivery's
    finding cuts a sentence at 80 characters and gives only the codes, which is too little to say whether the verifier or the writer was wrong (2026-12-15: three of the
    pages' core sentences were left out and the paste held their first 80 characters and two codes)."""
    session = session_of(session)
    lines: List[str] = []
    for kind in KINDS:
        candidate = session.candidates.get(ACCOUNT_OF[kind])
        contract = session.contracts.get(ACCOUNT_OF[kind])
        if contract is None or candidate is None or not candidate.claims or candidate.source_version != session.source_version:
            continue
        verdicts = (candidate.outcome or {}).get("verdicts") or []
        for claim, verdict in zip(candidate.claims, verdicts):
            text = str(claim.get("text") or "").strip()
            if not text or verdict.get("verdict") == "verified":
                continue
            lines.append(f"{kind}: not on the page: {text}")
            for found in verdict.get("findings") or []:
                if found.get("severity") in ("failed", "review"):
                    lines.append(f"    {found.get('code')}: {str(found.get('message') or '')[:400]}")
    return lines


def plan_lines(work: Any) -> List[str]:
    """What there is to write, free: each page's table found or not, and why one is blocked. Searches the workbook once (ensure_bridges) and calls no model."""
    session = session_of(work)
    located = ensure_bridges(session)
    lines = [f"[{sev}] {code}: {msg}" for code, sev, msg in findings_for(located, [], "")]
    for kind in KINDS:
        contract = session.contracts.get(ACCOUNT_OF[kind])
        reason = blocked_reason(contract) if contract is not None else ""
        if reason:
            lines.append(f"[review] BRIDGE_NOT_WRITTEN: nothing will be written for the {kind} page: {reason}")
        elif contract is not None:
            lines.append(f"{kind}: ready to write ({len(contract.facts)} facts, {len(contract.derived)} derived figures)")
    return lines


def report_lines(work: Any) -> List[str]:
    """What the pages came to, as a person reads it when no deck was made (fdd_agent.py book --pages-only): per page the sentences that passed, in full, and then every
    finding the delivery would carry about the pages, with the reason a page has none."""
    session = session_of(work)
    located = ensure_bridges(session)
    sentences, findings = commentary_from(session)
    lines: List[str] = []
    for kind in KINDS:
        if kind in located.bridges:
            passed = sentences.get(kind) or []
            lines.append(f"{kind}: {len(passed)} sentence(s) would be on the page" + ("" if passed else "  <- the page would show 'not generated yet'"))
            lines.extend(f"  - {text}" for text in passed)
    lines.extend(f"[{sev}] {code}: {msg}" for code, sev, msg in findings_for(located, [], "") + findings)
    lines.extend(left_out_lines(session))
    return lines


def deck_outline(deck_path: str) -> List[str]:
    """One line a slide of a saved deck: its number, its title, the characters of commentary on it and the tables on it. Read from the file: it says at once whether the
    statements' pages are in the deck and carry their commentary, and where the pages were added."""
    from pptx import Presentation
    lines: List[str] = []
    for number, slide in enumerate(Presentation(deck_path).slides, 1):
        title, chars, tables = "", 0, 0
        for shape in slide.shapes:
            if getattr(shape, "has_table", False) and shape.has_table:
                tables += 1
            elif getattr(shape, "has_text_frame", False):
                if shape.name == "projTitle" and not title:
                    title = shape.text_frame.text.strip().replace("\n", " ")[:50]
                elif shape.name.startswith("textMainBullets"):
                    chars += len(shape.text_frame.text.strip())
        lines.append(f"  slide {number}: {title or '(no title)'} | commentary {chars} characters | {tables} table(s)")
    return lines


def commentary_with_schedule(session: Any, language: str = "") -> Dict[str, List[str]]:
    """{kind: what the page says in words}: the writer's sentences that passed (commentary_from) and the paragraphs of the schedule the page lists itself beside them
    (bridge_slides.item_schedule, the databook's own figures and remarks). What a reader finds on the page, which is what it is held against the team's report with: the run
    of 2026-12-16 counted 8 of 19 of the report's figures where the page, schedule included, quoted 11, because only the writer's sentences were read."""
    session = session_of(session)
    sentences, _findings = commentary_from(session)
    out: Dict[str, List[str]] = {kind: list(lines) for kind, lines in sentences.items()}
    located = ensure_bridges(session)
    from ..pptx.bridge_slides import item_schedule, _plan, _chinese
    language = language or str(getattr(session, "language", "") or "")
    for kind, bridge in located.bridges.items():
        plan = _plan([], item_schedule(bridge, language, yi_from_of(session), (getattr(session, "bridge_causes", None) or {}).get(kind), traces=(getattr(session, "bridge_trace_text", None) or {}).get(kind)), _chinese(language))
        out.setdefault(kind, []).extend("".join(run[0] for run in paragraph["runs"]) for paragraph in plan if paragraph["kind"] != "heading")
    return out


def deck_pages_text(deck_path: str, count: int) -> Tuple[List[str], int]:
    """(lines, pages that still say the commentary has not been generated) for the last `count` slides of a saved deck, which are the pages (append_to_deck adds them
    after the others): every text shape in full and the size of every table. Read from the file, so it is what a reader opens."""
    from pptx import Presentation
    from ..pptx.bridge_slides import _PENDING
    slides = list(Presentation(deck_path).slides)
    lines: List[str] = []
    pending = 0
    for index in range(max(len(slides) - count, 0), len(slides)):
        lines.append(f"slide {index + 1}:")
        texts: List[str] = []
        for shape in slides[index].shapes:
            if getattr(shape, "has_table", False) and shape.has_table:
                lines.append(f"  [table {len(shape.table.rows)} rows x {len(shape.table.columns)} columns]")
            elif getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                texts.append(shape.text_frame.text.strip())
                lines.extend(f"  {part}" for part in shape.text_frame.text.strip().splitlines() if part.strip())
        if any(text in _PENDING.values() for text in (t for block in texts for t in block.splitlines())):
            pending += 1
    return lines, pending


def findings_for(located: Any, added: List[Dict[str, Any]], failed: str = "") -> List[tuple]:
    """(code, severity, message) for what the person should know about the tables and the pages. Nothing is said about a table that was not asked for, because the box
    was ticked."""
    out: List[tuple] = []
    for kind in KINDS:
        if kind in located.ambiguous:
            out.append(("BRIDGE_AMBIGUOUS", "review", f"more than one tab reads as the {kind} table ({len(located.ambiguous[kind])} of them tie to the Financials); "
                        "no page was made for it, because choosing one would be a guess"))
        elif kind not in located.bridges:
            near = [c for c in located.candidates if c.kind == kind]
            # info, not review: the box is ticked by default (2026-12-16) and most workbooks have neither table (2 of 23 had), so a book without one is not a book to look at
            out.append(("BRIDGE_NOT_FOUND", "info", f"no {kind} table was found in the workbook" + (
                " (a tab that looks like one has no CHECK row that reads 0, so it is not taken for one)" if near else "")))
    if failed:
        out.append(("BRIDGE_PAGES_FAILED", "review", f"the NAV and QoE pages could not be added to the deck: {failed}"))
    for page in added:
        if page.get("hidden_drawn"):
            out.append(("BRIDGE_HIDDEN_ROWS_DRAWN", "info", f"the {page['kind']} table draws {len(page['hidden_drawn'])} row(s) the sheet hides because a total adds them, so the table adds up: "
                        + "; ".join(page["hidden_drawn"][:6]) + " (no sentence of the page rests on them)"))
        if page["hidden_with_figures"]:
            out.append(("BRIDGE_HIDDEN_ROWS", "info", f"the {page['kind']} table hides {len(page['hidden_with_figures'])} row(s) that hold figures and are not on the page: "
                        + "; ".join(page["hidden_with_figures"][:6])))
        if page["commentary_pending"]:
            out.append(("BRIDGE_COMMENTARY_PENDING", "info", f"the {page['kind']} page has its table and no commentary"))
        if page.get("pages", 1) > 1:
            out.append(("BRIDGE_COMMENTARY_CONTINUED", "info", f"the {page['kind']} commentary did not fit one page and continues on {page['pages'] - 1} more (slides "
                        + ", ".join(str(n) for n in page["slides"]) + "), as the team's QoE does when its text is long; the pages were measured here, not in PowerPoint"))
        if page.get("left_out"):
            out.append(("BRIDGE_COMMENTARY_TRIMMED", "review", f"the {page['kind']} commentary did not fit even {page.get('pages', 1)} pages; left out: " + "; ".join(page["left_out"][:8])
                        + (f" (and {len(page['left_out']) - 8} more)" if len(page["left_out"]) > 8 else "") + ". The box was measured here, not in PowerPoint: check how full it is"))
        if page.get("remark_items"):
            out.append(("BRIDGE_ITEM_REMARKS_SHOWN", "info", f"the {page['kind']} page shows the databook's own remark beside {page['remark_items']} item(s), as it is written in the sheet "
                        "(not checked: it is the databook's wording, not a sentence of the writer's)"))
        if page.get("remarks_not_shown"):
            out.append(("BRIDGE_REMARK_NOT_SHOWN", "info", f"the {page['kind']} sheet has a remark beside {len(page['remarks_not_shown'])} row(s) that the page does not show: "
                        + "; ".join(f"row {n} ({label}): {why}" for n, label, why in page["remarks_not_shown"][:4])))
        if page.get("schedule_items"):
            missing = list(page.get("reasons_missing") or [])
            # 2026-12-17: the box no longer copies the table's figures under each item; it says why the item is there where the databook (a remark beside the row) or a verified reason has it,
            # and marks the item where neither has. The items to fill in are named here, so the delivery lists them and the person is not left to find them on the page.
            out.append(("BRIDGE_ITEM_CAUSES_NOT_WRITTEN", "info", f"the {page['kind']} page lists {page['schedule_items']} item(s); " + (
                f"{len(missing)} of them have no reason, treatment or effect from the databook (a remark beside the row) or a verified note, and the page marks each as to be added: "
                + "; ".join(missing[:8]) + (f" (and {len(missing) - 8} more)" if len(missing) > 8 else "") + ". Management's explanation, or a remark in a column right of the table, adds them"
                if missing else "every one has a reason from the databook or a verified note")))
        if page.get("rows_not_drawn"):
            out.append(("BRIDGE_ROWS_NOT_DRAWN", "info", f"the {page['kind']} sheet has {len(page['rows_not_drawn'])} row(s) with a note number, a zero or a dash that the table does not draw: "
                        + "; ".join(f"row {n} ({label}{', note ' + note if note else ''}): {why}" for n, label, note, why in page["rows_not_drawn"][:6])
                        + (f" (and {len(page['rows_not_drawn']) - 6} more)" if len(page["rows_not_drawn"]) > 6 else "")
                        + ". If the team's page has one of them, the sheet shows why it is missing here: what hides it, and that no total reads it"))
        if page.get("source_line") is False:
            out.append(("BRIDGE_SOURCE_LINE_DROPPED", "review", f"the {page['kind']} table fills the room of the template's area (its rows with wrapped labels are tall), so the source line under it was not drawn"))
        if page["too_many_rows"]:
            out.append(("BRIDGE_TABLE_LONG", "review", f"the {page['kind']} table has {page['rows']} rows; check that it fits the page"))
    return out


def append_to_deck(session: Any, deck_path: str, template_path: str, delivery: Any, language: str, project_name: Optional[str] = None,
                   commentary: Optional[Dict[str, List[str]]] = None) -> List[Dict[str, Any]]:
    """Add the pages to the deck at `deck_path` and put what the person should know into `delivery`. Does nothing, and says nothing, when the box is not ticked
    or the flag is off. Never raises: a failure is a finding. The commentary is what the session's drafts passed (commentary_from) unless it is given."""
    session = session_of(session)
    if not enabled(session):
        return []
    located = ensure_bridges(session)
    extra: List[tuple] = []
    if commentary is None:
        try:
            if any(kind in located.bridges and ACCOUNT_OF[kind] not in session.contracts for kind in KINDS):
                # a session opened from its file has no page contract until one is built: the drafts it kept are read against it, with the notes its searches filed put back (_carry_evidence)
                prepare(getattr(session, "workspace", None) or session, None)
            commentary, extra = commentary_from(session)
        except Exception as exc:                                       # noqa: BLE001 -- the tables are drawn without their commentary
            commentary, extra = {}, [("BRIDGE_NOT_WRITTEN", "review", f"the commentary of the NAV and QoE pages could not be read: {type(exc).__name__}: {exc}"[:240])]
    added: List[Dict[str, Any]] = []
    failed = ""
    if located.bridges:
        try:
            from ..pptx.bridge_slides import append_bridge_slides
            added = append_bridge_slides(deck_path, template_path, located.bridges, language=language, project_name=project_name, commentary=commentary,
                                         yi_from=yi_from_of(session), causes=getattr(session, "bridge_causes", None), status=getattr(session, "bridge_status", None), traces=getattr(session, "bridge_trace_text", None),
                                         source_labels=page_text_of(session)["source_labels"], notice=page_text_of(session)["notice"])
        except Exception as exc:                                       # noqa: BLE001
            failed = f"{type(exc).__name__}: {exc}"[:200]
    for code, severity, message in findings_for(located, added, failed) + extra:
        delivery.add(code, severity, message)
    try:
        record = research_record(session)
    except Exception as exc:                                           # noqa: BLE001 -- the record is a summary beside the deck: its fault is a finding, not a failed export
        record = {}
        delivery.add("BRIDGE_RESEARCH_RECORD", "info", f"the record of the searches for the NAV and QoE reasons could not be made: {type(exc).__name__}: {exc}"[:200])
    if record:
        delivery.extras["bridge_research"] = record
    return added
