import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import Mock, patch
import telegram_bot as bot


class InboxTests(unittest.TestCase):
    def test_excel_format(self):
        content = io.BytesIO()
        with zipfile.ZipFile(content, 'w') as archive:
            archive.writestr('[Content_Types].xml', '')
            archive.writestr('xl/workbook.xml', '')
        self.assertTrue(bot.valid_excel('price.xlsx', content.getvalue()))
        self.assertFalse(bot.valid_excel('price.xlsx', b'not excel'))
        self.assertFalse(bot.valid_excel('price.exe', content.getvalue()))

    def test_other_user_and_group_are_ignored(self):
        api = Mock()
        for chat_type, user_id in [('private', 2), ('group', 1)]:
            bot.handle_message(api, dict(chat=dict(id=1, type=chat_type),
                                        **{'from': {'id': user_id}}, document={'file_id': 'x'}), 1)
        self.assertFalse(api.mock_calls)

    def test_authorized_file_saved_without_using_supplied_path(self):
        api = Mock()
        api.download.return_value = bytes.fromhex('D0CF11E0A1B11AE1')
        with tempfile.TemporaryDirectory() as folder, patch.object(bot, 'ROOT', Path(folder)):
            bot.handle_message(api, {'chat': {'id': 1, 'type': 'private'},
                                    'from': {'id': 1}, 'message_id': 9,
                                    'document': {'file_id': 'x', 'file_name': '../../price.xls'}}, 1)
            self.assertTrue((Path(folder) / 'telegram_data/inbox/1_9.xls').exists())
            api.send.assert_called_once()

    def test_oversized_file_is_not_downloaded(self):
        api = Mock()
        bot.handle_message(api, {'chat': {'id': 1, 'type': 'private'}, 'from': {'id': 1},
                                'document': {'file_name': 'p.xlsx', 'file_size': bot.MAX_BYTES + 1}}, 1)
        api.download.assert_not_called()

    def test_analyze_sends_generated_report(self):
        api = Mock()
        paths = {'template': Path(__file__), 'iherb': Path(__file__)}
        data = {'supplier_summary': {'iHerb': {'sku_count': 1, 'quantity': 3, 'order_value': 100}}}
        with patch('mail_archive.import_archive', return_value={'imported': [], 'rejected': []}), patch('bot_analysis.latest_inputs', return_value=paths), patch('bot_analysis.calculate', return_value=(b'report', data, [])) as calculate:
            bot.handle_message(api, {'chat': {'id': 1, 'type': 'private'}, 'from': {'id': 1}, 'text': '/analyze'}, 1)
        calculate.assert_called_once_with(paths['template'], paths['iherb'])
        api.send_document.assert_called_once_with(1, b'report')

    def test_bad_mail_report_blocks_stale_analysis(self):
        api = Mock()
        with patch('mail_archive.import_archive', return_value={'imported': [], 'rejected': [{'name': 'new.xlsx', 'reason': 'invalid'}]}), patch('bot_analysis.calculate') as calculate:
            bot.handle_message(api, {'chat': {'id': 1, 'type': 'private'}, 'from': {'id': 1}, 'text': '/analyze'}, 1)
        calculate.assert_not_called()
        api.send_document.assert_not_called()


if __name__ == '__main__':
    unittest.main()
