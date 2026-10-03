import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
import event_reports


class ReportTests(unittest.TestCase):
    def test_report_preserves_final_picks_and_survives_rollover(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            research = root / 'output/research-ai-result/event-ufc-test.json'
            research.parent.mkdir(parents=True)
            research.write_text(json.dumps({'fights': [{'fight': 'Alpha vs Beta', 'aiResult': {'researchAngles': [{'title': 'Alpha wins'}]}}]}))
            rows = {'events': [{'event_id': 'ufc-test', 'event_name': 'UFC Test', 'event_date': '2026-10-03'}], 'fights': [{'event_id': 'ufc-test', 'fight_id': 'fight-1', 'fighter_a': 'Alpha', 'fighter_b': 'Beta'}], 'fight_results': [{'fight_id': 'fight-1', 'is_completed': 'yes', 'winner': 'Alpha'}]}
            with patch.object(event_reports, 'ROOT', root), patch.object(event_reports, 'REPORT_DIR', root / 'reports'), patch.object(event_reports, 'workbook_rows', side_effect=lambda sheet: rows[sheet]):
                event_reports.refresh_reports()
                report = root / 'reports/ufc-test.json'
                first = json.loads(report.read_text())
                research.write_text(json.dumps({'fights': []}))
                event_reports.refresh_reports()
                self.assertEqual(json.loads(report.read_text()), first)
                rows['events'] = []
                event_reports.refresh_reports()
                self.assertTrue(report.exists())
