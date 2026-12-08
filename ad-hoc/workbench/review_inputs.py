"""Offline: inspect what a clean, default prepared writer can see. No cell text or model call.
Usage: python ad-hoc/workbench/review_inputs.py BOOK.xlsx [--account AR]
"""
from pathlib import Path
import argparse
import json
import statistics
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from fdd_utils.agent import controller as C, routing as R
from fdd_utils.agent.session import SourceSession
from fdd_utils.run_identity import offline_provider_block


def inspect(source, key):
    ctl = C.AgentController(source, lambda *_: (_ for _ in ()).throw(AssertionError('unexpected model')), prepare=True)
    view = ctl._prepare_evidence(key)
    if view is None:
        raise RuntimeError(f'could not read evidence: {key}')
    ctx = view.get('same_tab_leads_not_evidence') or {}
    ctl._must = ctl._must_address(view)
    user = ctl._writer_user('Write this account.', key, view, ctl._required_refs(view), [], {}, [])
    system = C.writer_system_prompt(ctl.language)
    return {'account': key, 'sheet': ctx.get('sheet'), 'main': ctx.get('main_range'), 'rhs': ctx.get('rhs_range'),
            'additional_ranges': [b['range'] for b in ctx.get('blocks', [])], 'more_blocks': ctx.get('blocks_not_shown', 0),
            'excluded': ctx.get('excluded_templates_or_uninformative', 0), 'shared': ctx.get('shared_sheet', False),
            'support_tables': len(view.get('supporting_tables') or []),
            'new_cell_notes': [f"{n['ref']}:{n['sheet']}!{n['address']}" for n in source.contracts[key].notes if n.get('kind') == 'same_tab_note'],
            'signals': len(view.get('review_signals_not_causes') or []), 'ocr': [im['ocr_status'] for im in ctx.get('pictures', [])],
            'estimated_first_input_tokens': R.estimate_tokens(system) + R.estimate_tokens(user)}


def main():
    p = argparse.ArgumentParser(description=__doc__); p.add_argument('databook'); p.add_argument('--account'); args = p.parse_args()
    with offline_provider_block() as calls:
        src = SourceSession.load(args.databook)
        rows = [inspect(src, k) for k in ([args.account] if args.account else src.contracts)]
    for row in rows:
        print(json.dumps(row, ensure_ascii=False))
    print('SUMMARY', json.dumps({'accounts': len(rows), 'with_rhs': sum(bool(r['rhs']) for r in rows),
        'candidate_blocks': sum(len(r['additional_ranges']) + r['more_blocks'] for r in rows), 'excluded': sum(r['excluded'] for r in rows),
        'tables_shown': sum(r['support_tables'] for r in rows), 'source_notes': sum(len(r['new_cell_notes']) for r in rows),
        'movement_cues': sum(r['signals'] for r in rows), 'image_anchors': sum(len(r['ocr']) for r in rows),
        'median_estimated_input': statistics.median(r['estimated_first_input_tokens'] for r in rows) if rows else 0,
        'max_estimated_input': max((r['estimated_first_input_tokens'] for r in rows), default=0), 'provider_attempts': len(calls)}))
    return int(bool(calls))


if __name__ == '__main__':
    raise SystemExit(main())
