"""Regression tests use the actual corpus index and immutable in-memory variations."""
import json
import re
import unittest
from scripts import check_claims as gate


class ClaimsTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.records = gate.read_ledger(gate.ROOT)
        cls.docs = {d:(gate.ROOT/d).read_text(encoding='utf8').splitlines() for d in gate.DOCS}

    def test_all_anchors(self):
        self.assertEqual(gate.check(self.records, self.docs), [])
        archived = [r for r in self.records if r['file'] == gate.ARCHIVE]
        self.assertEqual(len(archived), 56)
        self.assertTrue(all(r['file'] == 'CHANGELOG.md' for r in self.records
                            if 'FC-0587' <= r['id'] <= 'FC-0593'))

    def test_interior_spaces_preserved(self):
        first = self.records[0]
        doc, n = first['file'], first['line'] - 1
        docs = {**self.docs, doc:self.docs[doc].copy()}
        docs[doc][n] = '  ' + first['claim'] + '  '
        self.assertEqual(gate.check(self.records, docs), [])
        docs[doc][n] = first['claim'].replace(' ', '  ', 1)
        self.assertTrue(any('text mismatch' in e for e in gate.check(self.records, docs)))

    def test_anchor_drift(self):
        bad = [dict(self.records[0], line=-1), *self.records[1:]]
        self.assertTrue(any('invalid anchor' in e for e in gate.check(bad, self.docs)))

    def test_missing_and_duplicate(self):
        self.assertTrue(gate.check(self.records[:-1], self.docs))
        self.assertTrue(any('duplicate' in e for e in gate.check(self.records + self.records[:1], self.docs)))
        docs = dict(self.docs)
        docs['SKILL.md'] = docs['SKILL.md'] + ['A newly added line [P31]']
        self.assertTrue(any('no claim registered' in e for e in gate.check(self.records, docs)))

    def test_unknown_evidence(self):
        known = {f for row in self.records for f in row['fact_ids']}
        records = [dict(self.records[0], fact_ids=['P01/F99/S999/slide']), *self.records[1:]]
        self.assertTrue(any('absent from filtered facts' in e for e in gate.check(records, self.docs, known)))

    def test_scope_and_mechanism(self):
        skill = '\n'.join(self.docs['SKILL.md'])
        self.assertIn('全书总构架 1 幅和第 2 至 10 章的章导言图 9 幅', skill)
        self.assertNotIn('裁撤 10 章导言图', '\n'.join(self.docs[gate.CASEBOOK]))
        motif = (gate.ROOT/'references/empirical-econometric-motifs.md').read_text(encoding='utf8')
        policy = json.loads(re.search(r'```json\n(.*?)\n```', motif, re.S)[1])['1']
        roles = policy['roles']
        self.assertEqual(roles[roles['DemandToPath']['target']]['role'], 'semantic')
        self.assertEqual(policy['relations'][0]['type'], 'competition')
        self.assertEqual(roles['Divider'], 'decoration')

    def test_playbook(self):
        book = (gate.ROOT/'docs/WORD_TO_PPTX_PLAYBOOK.md').read_text(encoding='utf8')
        for term in ('41.87', '60.48', 'slideWidth=42cm', '全部连接符均已双端'):
            self.assertNotIn(term, book)
        for term in ('27.00 × 32.40', '27.00 × 16.20', '14.50', '14.80', '实际插入宽', 'wp:extent'):
            self.assertIn(term, book)
        for command in json.loads(re.search(r'```json\n(.*?)\n```', book, re.S)[1]):
            props = command['props']
            if 'width' in props:
                for axis, size, limit in [('x','width',27.0), ('y','height',16.2)]:
                    start, length = (float(props[k].removesuffix('cm')) for k in (axis, size))
                    self.assertGreaterEqual(start, 0)
                    self.assertLessEqual(start + length, limit)


if __name__ == '__main__':
    unittest.main()
