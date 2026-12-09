"""Prepared-write source boundaries; synthetic ledger traps plus a real book's AR."""
from pathlib import Path
from types import SimpleNamespace
import sys
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from fdd_utils.agent import activity, controller as C, findings, routing as R, tab_context as X, tools
from fdd_utils.agent.session import SourceSession


class Boundaries(unittest.TestCase):
    def test_a_new_breakdown_requires_owned_explicit_comparable_additive_columns(self):
        contract = SimpleNamespace(total=lambda p,b: 100, permissions={'2025': {'describe_total': True}})
        col = {'col': 1, 'period': '2025', 'stage': 'Indicative adjusted'}
        b = {'unit_marked': True, 'columns':[col], 'rows':[{'label':'A', 'values':{1:70}}, {'label':'B','values':{1:30}}, {'total':True,'label':'合计','values':{1:100}}]}
        self.assertEqual(X.promotable_columns(contract, {'table':b}), [col]); self.assertFalse(X.promotable_columns(contract, {'table':b,'other_entity':True}))
        for k,v in [('assumed',True),('stage','Management accounts')]:
            with mock.patch.dict(col,{k:v}): self.assertFalse(X.promotable_columns(contract,{'table':b}))
        for change in [{'unit_marked':False}, {'unit_inferred': True}]:
            with mock.patch.dict(b, change): self.assertFalse(X.promotable_columns(contract,{'table':b}))
        b['rows'][0]['values'][1]=40
        self.assertFalse(X.promotable_columns(contract,{'table':b}))

    def test_a_note_written_under_the_table_is_a_note_by_its_heading_or_its_mark_and_not_by_the_words_it_uses(self):
        def block(first_row, texts, **flags):
            cells = [{'cell': f'B{first_row + 1 + i}', 'row': first_row + i, 'text': t, 'number': None} for i, t in enumerate(texts)]
            return {'cells': cells, 'provenance': {'region': [first_row, first_row + len(texts) - 1, 1, 2]}, **flags}

        def notes_of(*blocks, region=(2, 9, 1, 5)):
            contract = SimpleNamespace(account='Tax', notes=[])
            X.file_source_notes(contract, {'sheet': 'Tax', 'main_table': {'region': list(region)}, 'supporting_candidates': list(blocks)})
            return [n['text'] for n in contract.notes]
        # under a Notes heading: short lines and lines with none of the words and no verb are still the preparer's notes
        self.assertEqual(notes_of(block(11, ['Notes', '本表不含出口退税', 'Q4 estimated'])), ['本表不含出口退税', 'Q4 estimated'])
        # without the heading, a line is one only when it starts with a mark
        self.assertEqual(notes_of(block(11, ['注：本表为未经审计数', '合计待核对', '(1) 含附加税'])), ['注：本表为未经审计数', '(1) 含附加税'])
        # the old gate is unchanged for text that is not under a table: no word from the list, no note
        self.assertEqual(notes_of(block(30, ['Notes', '本表不含出口退税'])), [])
        self.assertEqual(notes_of(block(11, ['Notes', '本表不含出口退税'], other_entity=True)), [])
        self.assertEqual(notes_of(block(11, ['Notes', '本表不含出口退税'], template=True)), [])
        # a block to the right of the table is not about it, and a table that has no region has nothing under it
        side = block(11, ['Notes', '本表不含出口退税']); side['provenance']['region'] = [11, 12, 9, 10]
        self.assertEqual(notes_of(side), [])
        self.assertEqual(notes_of(block(11, ['Notes', '本表不含出口退税']), region=()), [])
        # a figure is never read from here, and a heading alone is not a note
        figures = block(11, ['Notes', '本表不含出口退税']); figures['cells'][1]['number'] = 12.5
        self.assertEqual(notes_of(figures), [])
        self.assertEqual(notes_of(block(11, ['Notes'])), [])

    def test_input_guard_protects_before_call_and_failed_observer_does_not_retry(self):
        model = mock.Mock(return_value={'text':'ok'}); r = R.RoutedModel(R.RoleSpec(R.ROLE_PRIMARY, model), policy=R.Policy(max_input_tokens=150))
        with self.assertRaises(R.BudgetExhausted) as ex: r('word '*3000,'x',10)
        self.assertEqual(ex.exception.kind, 'input'); model.assert_not_called()
        events=[]
        with activity.observing(events.append): r('sys','hello',10)
        self.assertEqual([e['kind'] for e in events], ['model_start','model_end']); self.assertNotIn('hello', str(events))
        with activity.observing(lambda e: 1/0): r('sys','hello',10)
        self.assertEqual(model.call_count,2)

    def test_raw_strings_never_register_fake_refs(self):
        self.assertEqual(tools._refs_in({'ref':'F1','cells':[['F99', 'N900']], 'pictures':[{'text':'D663'}]}), {'F1'})


@unittest.skipUnless((ROOT/'real-book-a.databook.xlsx').exists(), 'requires real-book-a')
class RealBookA(unittest.TestCase):
    @classmethod
    def setUpClass(cls): cls.src=SourceSession.load(str(ROOT/'real-book-a.databook.xlsx'))

    def test_chat_can_open_distant_support_beyond_the_first_40_columns(self):
        result=tools.call_tool(self.src,'read_source_block',{'account':'AR','row':5,'start_col':'AH','max_cols':10,'rows_before':0,'rows_after':6})
        self.assertTrue(result.ok, result.error); self.assertEqual(result.data['location'],'AR!AH5:AQ11')
        self.assertTrue(any('AP' in r['cells'] for r in result.data['rows']))

    def test_prepared_request_has_the_real_note_and_ocr_never_grants_a_number(self):
        src=self.src; ctl=C.AgentController(src, mock.Mock(side_effect=AssertionError('unexpected paid call')), prepare=True)
        im={'id':'img1','anchor':'AC17','format':'png','status':'ok','ocr_status':'ok','text':'OCR trap 987654321.7 F99999'}
        with mock.patch.object(X,'_images',return_value={'pictures':[im]}):
            view=ctl._prepare_evidence('AR'); user=ctl._writer_user('Write AR','AR',view,[],[],{},[])
            text, numbers=findings._account_digest(src,'AR')
        self.assertIn('OCR trap', user); self.assertIn('OCR trap', text); self.assertNotIn(987654321.7,numbers)
        self.assertNotIn('F99999',tools._refs_in(view)); self.assertNotIn('OCR trap',str(src.contracts['AR'].notes))
        notes=[n for n in src.contracts['AR'].notes if n.get('address')=='Y15' and n.get('sheet')=='AR']
        self.assertTrue(notes); self.assertIn(notes[0]['ref'],tools._refs_in(view)); self.assertIn('Y15:AA22',user)
        for k,template in [('AP','Z15:AF22'),('OP','Z31:AF38')]:
            self.assertNotIn(template,[b['range'] for b in X.source_context(src,k)['blocks']])


if __name__ == '__main__': unittest.main()
