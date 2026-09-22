"""Regression coverage for design planning completeness, not visual quality."""
import json
import tempfile
import unittest
from pathlib import Path
from _common import ROOT
from design_plan_audit import audit

class DesignPlanTests(unittest.TestCase):
    def setUp(self):
        self.plan = json.loads((Path(ROOT) / 'assets/visual-planning/cohesive-deck.example.json').read_text(encoding='utf-8'))
        self.page = self.plan['pages'][0]

    def test_planning_allows_pending_asset_with_warning(self):
        result = audit(self.plan)
        self.assertFalse(result['errors'])
        self.assertTrue(result['warnings'])

    def test_ready_rejects_pending_asset(self):
        self.assertTrue(audit(self.plan, ready=True)['errors'])

    def test_unknown_motion_group(self):
        self.page['motion'][0]['group'] = 'missing'
        self.assertTrue(audit(self.plan)['errors'])

    def test_ungrouped_object(self):
        self.page['objects'].append('orphan')
        self.assertTrue(audit(self.plan)['errors'])

    def test_ready_asset_must_exist(self):
        self.page['assets'][0].update(status='ready', path='nonexistent.png')
        with tempfile.TemporaryDirectory() as temp:
            self.assertTrue(audit(self.plan, base=Path(temp), ready=True)['errors'])

    def test_ready_relative_asset(self):
        self.page['assets'][0].update(status='ready', path='evidence.txt')
        with tempfile.TemporaryDirectory() as temp:
            (Path(temp) / 'evidence.txt').write_text('Evidence fixture', encoding='utf-8')
            self.assertFalse(audit(self.plan, base=Path(temp), ready=True)['errors'])

    def test_malformed_collections_return_errors(self):
        self.page.update(objects=None, groups='bad', assets=7, motion={})
        self.assertTrue(audit(self.plan)['errors'])

    def test_nonfinite_motion_duration_rejected(self):
        self.page['motion'][0]['duration_ms'] = float('nan')
        self.assertTrue(audit(self.plan)['errors'])

if __name__ == '__main__':
    unittest.main()
