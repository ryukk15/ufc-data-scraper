import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import runner_state as state
import script_runner_server as runner


class RunnerTests(unittest.TestCase):
    def test_pipeline_lock_prevents_overlapping_updates(self):
        with tempfile.TemporaryDirectory() as directory, patch.object(state, 'LOG_DIR', Path(directory)):
            first = state.acquire_lock()
            self.assertIsNotNone(first)
            self.assertIsNone(state.acquire_lock())
            first.close()
            second = state.acquire_lock()
            self.assertIsNotNone(second)
            second.close()

    def test_readiness_does_not_count_unpublished_or_other_event_notes(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            research = root / 'output/research-ai-result'
            research.mkdir(parents=True)
            event = {'event_id': 'next', 'event_name': 'UFC next', 'event_date': '2026-10-03'}
            fight = {'event_id': 'next', 'fighter_a': 'Alpha One', 'fighter_b': 'Beta Two'}
            payload = {'eventId': 'old', 'publishedAt': 'now', 'fights': [{'fight': 'Alpha One vs Beta Two', 'status': 'processed', 'aiResult': {'topLean': {'pick': 'Alpha'}}}]}
            file = research / 'one.json'
            with patch.object(state, 'ROOT', root), patch.object(state, 'current_events', return_value=[event]), patch.object(state, 'workbook_rows', return_value=[fight]):
                file.write_text(json.dumps(payload))
                self.assertEqual(state.event_readiness()[0]['researchStatus'], 'missing')
                payload['eventId'] = 'next'
                payload.pop('publishedAt')
                file.write_text(json.dumps(payload))
                self.assertEqual(state.event_readiness()[0]['researchStatus'], 'missing')
                payload['publishedAt'] = 'now'
                file.write_text(json.dumps(payload))
                self.assertEqual(state.event_readiness()[0]['researchStatus'], 'complete')

    def test_failed_process_is_persisted_and_lock_is_released(self):
        with tempfile.TemporaryDirectory() as directory, patch.object(state, 'LOG_DIR', Path(directory)), patch.object(runner, 'LOG_DIR', Path(directory)), patch.object(runner, 'run_command', side_effect=RuntimeError('offline')):
            lock = state.acquire_lock()
            job = {'jobId': '123456abcdef', 'script': 'card_data_update'}
            runner.execute_job(job, '', lock)
            saved = json.loads((Path(directory) / '123456abcdef.json').read_text())
            self.assertEqual(saved['status'], 'failed')
            self.assertIn('offline', saved['error'])
            next_lock = state.acquire_lock()
            self.assertIsNotNone(next_lock)
            next_lock.close()


if __name__ == '__main__':
    unittest.main()
