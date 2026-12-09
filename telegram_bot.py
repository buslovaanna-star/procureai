"""Local Telegram Excel inbox. Run with --setup on first launch."""
import argparse
import os
import io
import json
import secrets
import re
import time
import urllib.request
import zipfile
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CONFIG = ROOT / 'telegram_data' / 'config.json'
MAX_BYTES = 20 * 1024 * 1024
EXPECTED_USERNAME = 'biotus_procureai_bot'
BUTTON_COMMANDS = {'📂 Перевірити джерела': '/status', '📊 Розрахувати': '/analyze',
                   '⚙️ Параметри розрахунку': '/settings'}
MAIN_KEYBOARD = {
    'keyboard': [[{'text': '📂 Перевірити джерела'}, {'text': '📊 Розрахувати'}],
                 [{'text': '⚙️ Параметри розрахунку'}]],
    'resize_keyboard': True,
    'is_persistent': True,
    'one_time_keyboard': False,
    'input_field_placeholder': 'Оберіть дію або надішліть Excel',
}


class Telegram:
    def __init__(self, token):
        self.token = token

    def call(self, method, **data):
        request = urllib.request.Request(
            f'https://api.telegram.org/bot{self.token}/{method}',
            data=json.dumps(data).encode(), headers={'Content-Type': 'application/json'})
        with urllib.request.urlopen(request, timeout=45) as response:
            payload = json.load(response)
        if not payload.get('ok'):
            raise RuntimeError('Telegram API rejected request')
        return payload['result']

    def send(self, chat_id, text, reply_markup=None):
        return self.call('sendMessage', chat_id=chat_id, text=text,
                         reply_markup=MAIN_KEYBOARD if reply_markup is None else reply_markup)

    def send_document(self, chat_id, content):
        boundary = 'ProcureAI' + secrets.token_hex(16)
        filename = 'ProcureAI_' + datetime.now().strftime('%Y%m%d_%H%M%S') + '.xlsx'
        body = (f'--{boundary}\r\nContent-Disposition: form-data; name="chat_id"\r\n\r\n{chat_id}\r\n'
                f'--{boundary}\r\nContent-Disposition: form-data; name="document"; filename="{filename}"\r\n'
                'Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n').encode()
        body += content + f'\r\n--{boundary}--\r\n'.encode()
        request = urllib.request.Request(f'https://api.telegram.org/bot{self.token}/sendDocument',
                    data=body, headers={'Content-Type': f'multipart/form-data; boundary={boundary}'})
        with urllib.request.urlopen(request, timeout=90) as response:
            if not json.load(response).get('ok'):
                raise RuntimeError('Document delivery failed')

    def download(self, file_id):
        info = self.call('getFile', file_id=file_id)
        if info.get('file_size', 0) > MAX_BYTES:
            raise ValueError('File too large')
        with urllib.request.urlopen(
                f'https://api.telegram.org/file/bot{self.token}/{info["file_path"]}', timeout=45) as response:
            content = response.read(MAX_BYTES + 1)
        if len(content) > MAX_BYTES:
            raise ValueError('File too large')
        return content


def prompt_token():
    import tkinter as tk
    from tkinter import ttk

    window = tk.Tk()
    window.title('ProcureAI — підключення Telegram')
    window.geometry('570x250')
    window.resizable(False, False)
    window.attributes('-topmost', True)
    value = tk.StringVar()
    status = tk.StringVar(value='Скопіюйте токен із BotFather та натисніть «Вставити».')
    result = []
    ttk.Label(window, text='Токен для @biotus_procureai_bot', font=('Segoe UI', 12)).pack(pady=(18, 10))
    entry = ttk.Entry(window, textvariable=value, show='*', width=68)
    entry.pack(padx=18, pady=5)

    def changed(*_):
        status.set(f'Введено символів: {len(value.get())}')

    value.trace_add('write', changed)

    def paste():
        try:
            value.set(window.clipboard_get().strip())
        except tk.TclError:
            status.set('Буфер порожній. Спочатку скопіюйте токен із BotFather.')

    def submit():
        token = value.get().strip()
        if not re.fullmatch(r'\d+:[A-Za-z0-9_-]{20,}', token):
            status.set('Перевірте токен: потрібен повний рядок із двокрапкою, без зайвого тексту.')
            return
        result.append(token)
        window.destroy()

    buttons = ttk.Frame(window)
    buttons.pack(pady=12)
    ttk.Button(buttons, text='Вставити', command=paste).pack(side='left', padx=8)
    ttk.Button(buttons, text='Підключити', command=submit).pack(side='left', padx=8)
    ttk.Label(window, textvariable=status, wraplength=530).pack(padx=18)
    window.bind('<Return>', lambda _: submit())
    entry.focus_set()
    window.mainloop()
    if not result:
        raise ValueError('Token entry cancelled')
    return result[0]


def setup():
    token = prompt_token()
    api = Telegram(token)
    identity = api.call('getMe')
    if identity.get('username', '').lower() != EXPECTED_USERNAME:
        raise ValueError('Token belongs to a different bot')
    if api.call('getWebhookInfo').get('url'):
        raise ValueError('Bot already has a webhook; existing connection left unchanged')
    code = secrets.token_hex(8)
    print(f'Open https://t.me/{EXPECTED_USERNAME} and send this exact command:')
    print(f'/start {code}')
    print('Waiting up to 10 minutes for your command...')
    offset = 0
    deadline = time.monotonic() + 600
    while time.monotonic() < deadline:
        for update in api.call('getUpdates', offset=offset, timeout=30, allowed_updates=['message']):
            offset = update['update_id'] + 1
            msg = update.get('message', {})
            if (msg.get('chat', {}).get('type') == 'private'
                    and msg.get('text', '').strip() == f'/start {code}'
                    and not msg.get('from', {}).get('is_bot', False)):
                config = dict(token=token, owner_id=msg['from']['id'], offset=offset)
                save_config(config)
                api.send(msg['chat']['id'], 'Підключено! Надішліть прайс iHerb і шаблон 1С у .xlsx. '
                         '/status — файли; /settings — параметри; /analyze — розрахувати замовлення.')
                return config
    raise ValueError('Pairing timed out; restart setup')


def save_config(config):
    CONFIG.parent.mkdir(parents=True, exist_ok=True)
    temporary = CONFIG.with_suffix('.tmp')
    temporary.write_text(json.dumps(config), encoding='utf-8')
    temporary.replace(CONFIG)


def valid_excel(name, content):
    suffix = Path(name).suffix.lower()
    if suffix == '.xls':
        return content.startswith(bytes.fromhex('D0CF11E0A1B11AE1'))
    if suffix != '.xlsx':
        return False
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            return {'[Content_Types].xml', 'xl/workbook.xml'}.issubset(archive.namelist())
    except zipfile.BadZipFile:
        return False


def handle_message(api, msg, owner_id):
    if (msg.get('chat', {}).get('type') != 'private'
            or msg.get('from', {}).get('id') != owner_id):
        return  # No file access or replies for other accounts.
    chat_id = msg['chat']['id']
    from bot_parameters import handle_parameters
    if handle_parameters(api, msg, ROOT):
        return
    text = msg.get('text', '').strip()
    command = BUTTON_COMMANDS.get(text, text.split('@')[0].split(' ')[0])
    if command in ('/start', '/help'):
        api.send(chat_id, 'Надішліть прайс iHerb і шаблон із 1С у .xlsx (до 20 МБ). '
                 '/status — використані файли; /settings — параметри; '
                 '/mail — імпорт звітів 1С із поштового архіву; '
                 'Додатково надсилайте файл акцій iHerb для пріоритету та промокодів. '
                 '/analyze — Excel із замовленнями iHerb, ДСН і Atletikvit. Усі ціни звіту — USD. '
                 'Параметри можна змінити кнопкою «⚙️ Параметри розрахунку».')
        return
    if command in ('/mail', '/status', '/analyze'):
        from mail_archive import import_archive
        try:
            imported = import_archive()
        except Exception:
            api.send(chat_id, 'Не вдалося прочитати поштовий архів. Перевірте його оновлення та mail_archive_settings.json.')
            return
        if command == '/mail':
            api.send(chat_id, f"Поштовий архів: листів за темою 1С — ProcureAI: {imported['matched_messages']}. "
                     f"Нових файлів імпортовано: {len(imported['imported'])}; повторів пропущено: {imported['duplicates']}.\n"
                     'Архів оновлюється наявним поштовим асистентом. /status — поточні джерела, /analyze — розрахунок.')
        if imported['rejected']:
            for entry in imported['rejected'][:5]:
                api.send(chat_id, f"Не імпортовано {entry['name']}: {entry['reason']}")
            if command == '/analyze':
                api.send(chat_id, 'Розрахунок зупинено: перевірте новий звіт. Старий шаблон не використано замість нього.')
                return
        if command == '/mail':
            return
        from bot_analysis import latest_inputs, calculate
        paths = latest_inputs(ROOT / 'telegram_data' / 'inbox')
        if not {'template', 'iherb'}.issubset(paths):
            api.send(chat_id, 'Потрібні обидва файли .xlsx: прайс із вкладкою iHerb та шаблон '
                     'із вкладками продажів, наявності й залишків.')
            return
        source_lines = []
        for role, path in paths.items():
            metadata = path.with_suffix('.json')
            file_info = json.loads(metadata.read_text(encoding='utf-8')) if metadata.exists() else {}
            name = file_info.get('name', path.name)
            label = 'Шаблон 1С' if role == 'template' else 'Прайс iHerb'
            if role == 'promotions':
                label = 'Акції iHerb'
            if file_info.get('source') == 'mail_archive':
                label += ' (із пошти)'
            source_lines.append(f'{label}: {name}; отримано {datetime.fromtimestamp(path.stat().st_mtime):%d.%m.%Y %H:%M}')
        api.send(chat_id, '\n'.join(source_lines))
        if command == '/status':
            return
        api.send(chat_id, 'Оновлюю прайси ДСН та Atletikvit. Порівнюю доступні пропозиції у гривнях. Зачекайте…')
        try:
            if paths.get('promotions'):
                content, data, warnings = calculate(paths['template'], paths['iherb'], promotions_file=paths['promotions'])
            else:
                content, data, warnings = calculate(paths['template'], paths['iherb'])
        except ValueError as error:
            api.send(chat_id, str(error))
            return
        except Exception:
            api.send(chat_id, 'Не вдалося обробити книги. Перевірте формат і заповнення шаблону.')
            return
        api.send_document(chat_id, content)
        from analysis_core import supplier_currency_view
        summaries = []
        for name, info in data['supplier_summary'].items():
            lines, currency = supplier_currency_view(name, data.get('supplier_orders', {}).get(name, []), data.get('exchange_rate'))
            amount = sum(row['order_value'] for row in lines) if lines else info['order_value']
            summaries.append(f"{name}: {info['sku_count']} SKU, {info['quantity']} шт., {amount:.2f} {currency}")
        unallocated = sum(line['unallocated_qty'] for line in data.get('unallocated', []))
        api.send(chat_id, 'Готово:\n' + '\n'.join(summaries) +
                 (f"\nКурс НБУ: {data['exchange_rate']} грн/USD, {data.get('exchange_rate_date', '')}." if 'exchange_rate' in data else '') +
                 f'\nНерозподілено: {unallocated:g} шт. — дивіться відповідний аркуш.\n' +
                 'Це рекомендація до замовлення, а не підтвердження наявності у постачальника.' +
                 ('\nУвага:\n' + '\n'.join(warnings) if warnings else ''))
        return
    doc = msg.get('document')
    if not doc:
        api.send(chat_id, 'Очікую Excel-файл. Прикріпіть його як документ.')
        return
    name = doc.get('file_name', '')
    if Path(name).suffix.lower() not in ('.xlsx', '.xls') or doc.get('file_size', 0) > MAX_BYTES:
        api.send(chat_id, 'Потрібен Excel .xlsx або .xls розміром до 20 МБ.')
        return
    content = api.download(doc['file_id'])
    if not valid_excel(name, content):
        api.send(chat_id, 'Файл не розпізнано як Excel. Збережіть книгу у форматі .xlsx та надішліть знову.')
        return
    inbox = ROOT / 'telegram_data' / 'inbox'
    inbox.mkdir(parents=True, exist_ok=True)
    destination = inbox / f'{chat_id}_{msg["message_id"]}{Path(name).suffix.lower()}'
    destination.write_bytes(content)
    destination.with_suffix('.json').write_text(json.dumps({'name': name}, ensure_ascii=False), encoding='utf-8')
    api.send(chat_id, f'Excel отримано: {name}\nФайл збережено. '
             'Надішліть актуальний прайс, файл акцій (за наявності) та шаблон 1С. '
             '/status — перевірити джерела, /analyze — розрахувати.')


def main():
    # Windows releases this lock even after a crash; a leftover file is harmless.
    import msvcrt
    lock_path = ROOT / 'telegram_data' / 'bot.lock'
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    instance_lock = lock_path.open('a+b')
    instance_lock.seek(0)
    if not instance_lock.read(1):
        instance_lock.write(b'0')
        instance_lock.flush()
    instance_lock.seek(0)
    try:
        msvcrt.locking(instance_lock.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        instance_lock.close()
        print('Bot is already running in another window or in the background.')
        return
    (ROOT / 'telegram_data' / 'bot.pid').write_text(str(os.getpid()), encoding='ascii')
    parser = argparse.ArgumentParser()
    parser.add_argument('--setup', action='store_true')
    args = parser.parse_args()
    if args.setup and CONFIG.exists():
        print('Already configured. Run without --setup.')
        return
    config = setup() if args.setup or not CONFIG.exists() else json.loads(CONFIG.read_text(encoding='utf-8'))
    api = Telegram(config['token'])
    if api.call('getWebhookInfo').get('url'):
        raise ValueError('Webhook already configured')
    print('Bot is running. Keep this window open. Ctrl+C stops the bot.')
    next_mail_check = 0
    while True:
        if time.monotonic() >= next_mail_check:
            try:
                from mail_archive import import_archive
                mail_result = import_archive()
                if mail_result['imported']:
                    print(f"Mail archive: imported {len(mail_result['imported'])} new report(s).")
                if mail_result['rejected']:
                    print('Mail archive: some reports need checking. Use /mail for details.')
            except Exception:
                print('Mail archive unavailable. Telegram file upload remains available.')
            next_mail_check = time.monotonic() + 60
        try:
            updates = api.call('getUpdates', offset=config['offset'], timeout=30, allowed_updates=['message'])
            for update in updates:
                try:
                    handle_message(api, update.get('message', {}), config['owner_id'])
                except Exception:
                    # Do not log request URLs: they contain the bot token.
                    print('Could not process a message. Please resend the file.')
                config['offset'] = update['update_id'] + 1
                save_config(config)
        except Exception:
            print('Telegram connection failed. Retrying in 5 seconds.')
            time.sleep(5)


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('Stopped.')
    except Exception:
        print('Could not start. Check token, bot username, network and existing bot connections.')
        raise SystemExit(1)
