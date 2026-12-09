import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch
from mail_archive import import_archive, matches, validate_template


class ArchiveTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.archive = self.root / 'archive'
        self.sources = self.archive / 'sources'
        self.sources.mkdir(parents=True)
        self.settings = {'enabled': True, 'archive_root': str(self.archive), 'subject_contains': ['1С', 'ProcureAI'], 'allowed_senders': []}

    def record(self, identity='1', content=b'fake excel', subject='1С — ProcureAI', date='2026-12-01T10:00:00+00:00'):
        path = self.sources / f'{identity}.xlsx'
        path.write_bytes(content)
        return {'id': identity, 'date': date, 'subject': subject, 'sender': 'IT <it@example.com>',
                'attachments': [{'name': 'report.xlsx', 'path': str(path)}]}

    def catalog(self, records):
        (self.archive / 'catalog.json').write_text(json.dumps(records), encoding='utf-8')

    def test_import_provenance_and_idempotency(self):
        record = self.record()
        self.catalog([record])
        original = (self.sources / '1.xlsx').read_bytes()
        result = import_archive(self.settings, self.root, Mock())
        self.assertEqual(len(result['imported']), 1)
        inbox = self.root / 'telegram_data/inbox'
        target = next(inbox.glob('*.xlsx'))
        self.assertEqual(target.read_bytes(), original)
        meta = json.loads(target.with_suffix('.json').read_text(encoding='utf-8'))
        self.assertEqual(meta['source'], 'mail_archive')
        self.assertEqual(meta['sha256'], hashlib.sha256(original).hexdigest())
        self.assertEqual(import_archive(self.settings, self.root, Mock())['imported'], [])
        self.assertEqual((self.sources / '1.xlsx').read_bytes(), original)

    def test_latest_message_only_and_identical_content_deduplicated(self):
        old = self.record('old', b'old', date='2026-11-30T10:00:00+00:00')
        new = self.record('new', b'new')
        self.catalog([new, old])
        result = import_archive(self.settings, self.root, Mock())
        self.assertEqual(result['imported'][0]['message_id'], 'new')
        forwarded = self.record('forwarded', b'new', date='2026-12-02T10:00:00+00:00')
        self.catalog([new, old, forwarded])
        self.assertEqual(import_archive(self.settings, self.root, Mock())['duplicates'], 1)

    def test_filters_path_boundary_and_bad_format(self):
        self.assertTrue(matches({'subject': 'Re: 1C - ProcureAI'}, self.settings))
        self.assertFalse(matches({'subject': 'Invoice'}, self.settings))
        settings = dict(self.settings, allowed_senders=['approved@example.com'])
        self.assertFalse(matches({'subject': '1С ProcureAI', 'sender': 'other@example.com'}, settings))
        record = self.record()
        outside = self.root / 'outside.xlsx'
        outside.write_bytes(b'file')
        record['attachments'][0]['path'] = str(outside)
        self.catalog([record])
        validator = Mock()
        self.assertEqual(len(import_archive(self.settings, self.root, validator)['rejected']), 1)
        validator.assert_not_called()

    def test_invalid_report_is_retryable(self):
        self.catalog([self.record()])
        result = import_archive(self.settings, self.root, Mock(side_effect=ValueError('bad format')))
        self.assertEqual(len(result['rejected']), 1)
        self.assertEqual(len(import_archive(self.settings, self.root, Mock())['imported']), 1)

    def test_month_only_report_cannot_replace_history(self):
        workbook = Mock()
        parsed = [({'X': {}}, ['December'], {'X': 1}, {'X': 1}, []),
                  ({'X': {}}, ['November', 'December'], {'X': 1}, {'X': 1}, [])]
        with patch('bot_analysis.identify', return_value='template'), patch('bot_analysis.latest_inputs', return_value={'template': Path('old.xlsx')}), patch('openpyxl.load_workbook', return_value=workbook), patch('analysis_core.parse_template', side_effect=parsed):
            with self.assertRaisesRegex(ValueError, 'історичних'):
                validate_template(Path('new.xlsx'), self.root)


if __name__ == '__main__':
    unittest.main()
