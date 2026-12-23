"""What of the text and the tables beside an account's schedule is filed: which table's columns may give facts, which cells are notes.

Only a separately filed F/D/N ref may support a report sentence.
"""
from __future__ import annotations

import re

from ..ai.evidence_contract import BASIS_ADJUSTED, tie_tolerance

_GRAND_TOTAL = re.compile(r"(?:grand\s+total|total|总计|合计|總計|合計)\s*[:：]?", re.I)


def column_checks(contract, block):
    """Compare each explicitly dated column's own unambiguous grand total. Do not
    add nested lines, compare ageing buckets with the headline, or infer periods."""
    out = {}
    for col in block.get('columns') or []:
        p, ix = col['period'], col['col']
        target = contract.total(p, BASIS_ADJUSTED)
        grand = [r for r in block.get('rows') or [] if _GRAND_TOTAL.fullmatch(str(r.get('label') or '').strip()) and ix in r['values']]
        if (col.get('assumed') or target is None or len(grand) != 1 or not (contract.permissions.get(p) or {}).get('describe_total')
                or block.get('unit_inferred') or not block.get('unit_marked') or col.get('stage') != 'Indicative adjusted'):
            out[ix] = 'not_comparable'
        else:
            v = grand[0]['values'][ix]
            if abs(v - target) > tie_tolerance(v, target):
                out[ix] = 'differs'
            else:
                rows = [r for r in block.get('rows') or [] if ix in r['values']]
                detail = [r['values'][ix] for r in rows if not r.get('total')]
                flat = all(not r.get('total') or r is grand[0] for r in rows)
                out[ix] = ('ties' if flat and detail and abs(sum(detail)-target) <= tie_tolerance(sum(detail),target)
                           else 'not_comparable')
    return out


def promotable_columns(contract, candidate):
    """New (formerly unfiled) numeric blocks: explicit adjusted stage, unit,
    period, grand total, flat detail that ties, no template."""
    if candidate.get('template'):
        return []
    b = candidate.get('table') or {}
    if not b.get('unit_marked'):
        return []
    ties = column_checks(contract, b)
    out = []
    for c in b.get('columns') or []:
        ix, p = c['col'], c['period']
        if c.get('stage') != 'Indicative adjusted' or ties[ix] != 'ties':
            continue
        rows = [r for r in b['rows'] if ix in r['values']]
        if any(r.get('total') and not _GRAND_TOTAL.fullmatch(str(r['label']).strip()) for r in rows):
            continue
        parts = [r['values'][ix] for r in rows if not r.get('total')]
        total = contract.total(p, BASIS_ADJUSTED)
        if parts and abs(sum(parts) - total) <= tie_tolerance(sum(parts), total):
            out.append(c)
    return out


_PLACEHOLDER = re.compile(r"^(supplier|customer|tenant|company|vendor|供应商|客户|客商|租户)\s*[-#]?\s*\d+$", re.I)
_NOTE_WORDS = re.compile(r"账龄|未收回|无法收回|坏账|减值|抵押|质押|冻结|受限|关联方|重分类|提前还款|利率|已偿还|overdue|impairment|pledged|restricted|reclassified|maturity|collateral", re.I)


def candidate_ok(b):
    if b.get('template'):
        return False
    cells = b.get('cells') or []
    if sum(bool(_PLACEHOLDER.fullmatch(str(c.get('text') or '').strip())) for c in cells) >= 2:
        return False
    # A lone page heading, blank-margin row index or unlabeled row of figures
    # is not supporting. Keep a single substantive narrative cell.
    has_text = [str(c.get('text') or '').strip() for c in cells if c.get('number') is None]
    return any(len(t) >= 18 for t in has_text) or bool(b.get('table')) or (len(cells) >= 3 and len(has_text) >= 2)


# What a preparer writes under a table to say how to read it (2026-12-09). A block that starts with one of these headings, or a line that starts
# with one of these marks, is a note of the preparer's whatever words it uses: a short "注：本表不含..." has none of _NOTE_WORDS and is under 18 characters.
_NOTE_HEADING = re.compile(r"^\s*(notes?|remarks?|注|备注|備註|说明|說明|附注|附註)\s*[:：]?\s*$", re.I)
_NOTE_MARK = re.compile(r"^\s*(注|备注|備註|说明|說明|附注|附註|notes?|remarks?)\s*[:：]|^\s*[*＊]|^\s*[（(]\d+[）)]", re.I)
BELOW_ROWS = 15                  # how far under the last row of the table a note is still about that table


def below_notes(inputs):
    """The cells of notes written just under the account's main table: in a block that is not a template, starting
    within BELOW_ROWS rows under the table's last row and not to the right of its last column, either under a Notes heading or marked as a note.
    A figure is never taken from here, only text. Measured on four real books (96 accounts) the rule found one note that the word list had missed,
    which is why it is a narrow rule and not 'every text under the table'."""
    region = (inputs.get('main_table') or {}).get('region') or []
    if len(region) < 4:
        return []
    last_row, last_col = region[1], region[3]
    found = []
    for b in inputs.get('supporting_candidates') or []:
        if b.get('template'):
            continue
        where = (b.get('provenance') or {}).get('region') or []
        if len(where) < 4 or not (last_row < where[0] <= last_row + BELOW_ROWS) or where[2] > last_col:
            continue
        cells = [c for c in b.get('cells') or [] if c.get('number') is None and str(c.get('text') or '').strip()]
        headed = bool(cells) and bool(_NOTE_HEADING.fullmatch(' '.join(str(cells[0]['text']).split())))
        for c in cells:
            text = ' '.join(str(c['text']).split())
            if len(text) >= 4 and not _NOTE_HEADING.fullmatch(text) and (headed or _NOTE_MARK.match(text)):
                found.append(c)
    return found


def file_source_notes(contract, inputs):
    """Actual narrative cells on the account's exclusive sheet (NOT OCR). A note
    remains a source assertion, not proof of its wording or of adjusted make-up."""
    if inputs.get('shared_sheet') or inputs.get('requires_main_range_binding'):
        return
    cells = [(c, False) for c in inputs.get('adjacent_cells') or []]
    for b in inputs.get('supporting_candidates') or []:
        if candidate_ok(b):
            cells.extend((c, False) for c in b.get('cells') or [])
    cells.extend((c, True) for c in below_notes(inputs))        # named as notes by their heading or mark: the word list and the verb do not apply
    seen = {n['text'] for n in contract.notes}; count = 0
    sheet = inputs.get('sheet')
    for c, named in cells:
        text = ' '.join(str(c.get('text') or '').split())
        if not sheet or not c.get('cell') or text in seen or len(text) > 1500:
            continue
        if not named and (len(text) < 18 or not _NOTE_WORDS.search(text)):
            continue
        # Don't promote bare labels / headers. Only a source sentence with an
        # assertion, not a detached title, has an N ref.
        if not named and not re.search(r"预计|已|无法|尚未|不存在|表示|主要为|系因|由于|\b(is|are|was|were|has|have|had|confirmed|expects?)\b", text, re.I):
            continue
        ref = f'N{len(contract.notes)+1}'
        contract.notes.append({'ref': ref, 'id': f"{contract.account}|sheet-note|{sheet}!{c['cell']}", 'kind': 'same_tab_note',
                               'period': None, 'text': text, 'sheet': sheet, 'address': c['cell'], 'row': c['row']})
        seen.add(text); count += 1
        if count >= 20:
            break
