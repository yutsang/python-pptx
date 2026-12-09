"""Non-authoritative same-tab context for the writer, questions and findings.

Only a separately filed F/D/N ref may support a report sentence. Keeping raw
cell/OCR previews in this sibling field, never in contract.notes, is deliberate.
"""
from __future__ import annotations

import re
from typing import Any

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
    period, grand total, flat detail that ties, no template or known other entity."""
    if candidate.get('other_entity') or candidate.get('template'):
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
    if b.get('other_entity') or b.get('template'):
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
    """The cells of notes written just under the account's main table: in a block that does not belong to another entity or a template, starting
    within BELOW_ROWS rows under the table's last row and not to the right of its last column, either under a Notes heading or marked as a note.
    A figure is never taken from here, only text. Measured on four real books (96 accounts) the rule found one note that the word list had missed,
    which is why it is a narrow rule and not 'every text under the table'."""
    region = (inputs.get('main_table') or {}).get('region') or []
    if len(region) < 4:
        return []
    last_row, last_col = region[1], region[3]
    found = []
    for b in inputs.get('supporting_candidates') or []:
        if b.get('other_entity') or b.get('template'):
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


def _cells(items, count, width=120):
    # Show both ends of tall schedules (a material note may be on the last row).
    if len(items) > count:
        half = count // 2
        items = items[:count-half] + items[-half:]
    return [[str(x.get('cell') or ''), str(x.get('text') or '')[:width]] for x in items]


def _images(source, sheet):
    from ..workbook.image_support import get_sheet_image_support
    from ..workbook.visibility import sheet_states
    path = getattr(source, 'workbook_path', '')
    if not path or not sheet or (sheet_states(path) or {}).get(sheet) != 'visible':
        return {}
    cfg = (getattr(getattr(source, 'workspace', None), 'config', None) or {}).get('agent') or {}
    # Cached by workbook identity inside image_support; OCR is local, no provider.
    result = get_sheet_image_support(path, sheet, ocr=bool(cfg.get('image_ocr', True)), config=cfg)
    images = result.get('images') or []
    rows = []
    for image in images:
        ocr = image['ocr']; text = ocr.get('text') or ''
        rows.append({'id': image['image_id'], 'anchor': image['anchor'].get('cell_range'), 'format': image['format'],
                     'status': image['status'], 'ocr_status': ocr['status'], 'text': text[:900],
                     'text_truncated': len(text) > 900 or ocr.get('truncated', False)})
    if not rows and result['status'] == 'ok' and not result.get('warnings'):
        return {}
    return {'pictures': rows, 'image_scan': {'status': result['status'], 'truncated': result['truncated'], 'warnings': result['warnings'][:6]}}


def source_context(source: Any, key: str) -> dict:
    df = (getattr(source, 'dfs', None) or {}).get(key)
    attrs = getattr(df, 'attrs', {})
    inputs = attrs.get('source_inputs') or {}
    sheet = str(inputs.get('sheet') or attrs.get('source_sheet_name') or (attrs.get('integrity') or {}).get('sheet_name') or '')
    if not sheet:
        return {}
    contract = source.contracts[key]
    blocks = [b for b in inputs.get('supporting_candidates') or [] if candidate_ok(b)]
    filed = {f.get('where') for f in contract.facts if f.get('role') == 'supporting'}
    # Amount tables before unlabeled cells; stable sheet order within each rank.
    blocks.sort(key=lambda b: (b.get('where') not in filed, not b.get('table'), -min(len(b.get('cells') or []), 20)))
    entries = []
    for b in blocks[:12]:
        cells = b.get('cells') or []; table = b.get('table') or {}
        entries.append({'range': b.get('where'), 'title': str(b.get('title') or '')[:120],
                        'status': 'has_filed_facts' if b.get('where') in filed else 'candidate_only',
                        'column_checks': [{'head': str(c['header'])[:64], 'period': c['period'], 'result': t} for c, t in
                                          zip(table.get('columns') or [], column_checks(contract, table).values())][:10],
                        'cells': _cells(cells, 20), 'cells_not_shown': max(0, len(cells) - 20)})
    adjacent = inputs.get('adjacent_cells') or []
    result = {'sheet': sheet, 'main_range': (inputs.get('main_table') or {}).get('range'),
              'requires_main_range_binding': bool(inputs.get('requires_main_range_binding')), 'shared_sheet': bool(inputs.get('shared_sheet')),
              'rhs_range': (inputs.get('adjacent_range') or {}).get('range'), 'rhs_cells': _cells(adjacent, 80),
              'rhs_cells_not_shown': max(0, len(adjacent) - 80), 'blocks': entries, 'blocks_not_shown': max(0, len(blocks)-12),
              'excluded_templates_or_uninformative': len(inputs.get('supporting_candidates') or []) - len(blocks)}
    result.update(_images(source, sheet))
    return result


def review_signals(view):
    """Attention cues, never causes or additional figures. Only reference a valid comparable movement."""
    out = []
    for d in view.get('derived') or []:
        if d.get('kind') != 'movement' or not d.get('valid') or not d.get('value'):
            continue
        totals = {t['period']: t['yuan'] for t in view.get('totals') or [] if t.get('basis') == BASIS_ADJUSTED}
        vals = [totals.get(p) for p in d.get('periods') or []]
        if len(vals) != 2 or None in vals:
            continue
        a, b = vals
        if a*b < 0 or not a or not b or abs(d.get('pct') or 0) >= .25:
            out.append({'signal': 'sign_change' if a*b < 0 else 'from_or_to_nil' if not a or not b else 'large_relative_change', 'ref': d['ref']})
    return out[-8:]


def findings_leads(context):
    """A bounded digest per opened sheet: raw context never enters the numeric ledger."""
    return {'sheet': context['sheet'], 'adjacent': context.get('rhs_range'), 'rhs_cells': context.get('rhs_cells', [])[:12],
            'blocks': [{k: b[k] for k in ('range', 'title', 'status', 'column_checks')} | {'preview': b['cells'][:6]}
                       for b in context.get('blocks', [])[:5]],
            'images': [{k: im[k] for k in ('id', 'anchor', 'ocr_status')} | {'unverified_text': im['text'][:320]}
                       for im in context.get('pictures', [])[:4]],
            'additional_blocks': context.get('blocks_not_shown', 0) + max(0, len(context.get('blocks', [])) - 5)}
