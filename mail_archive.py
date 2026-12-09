"""Read-only bridge from the existing mail archive to the ProcureAI inbox."""
import hashlib
import json
import os
from datetime import datetime
from email.utils import parseaddr
from pathlib import Path

ROOT = Path(__file__).resolve().parent
MAX_BYTES = 20 * 1024 * 1024


def write_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix('.tmp')
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    temp.replace(path)


def normalise(text):
    return ' '.join(str(text).casefold().replace('1с', '1c').split())


def matches(message, settings):
    markers = settings.get('subject_contains', [])
    if not markers or not all(normalise(marker) in normalise(message.get('subject', '')) for marker in markers):
        return False
    senders = {s.casefold() for s in settings.get('allowed_senders', [])}
    return not senders or parseaddr(message.get('sender', ''))[1].casefold() in senders


def validate_template(path, inbox):
    import openpyxl
    from analysis_core import parse_template
    from bot_analysis import identify, latest_inputs
    if identify(path) != 'template':
        raise ValueError('Невідомий формат звіту 1С; потрібна адаптація за прикладом вивантаження.')
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sales, months, stock, avail, errors = parse_template(wb)
    finally:
        wb.close()
    if errors or not all((sales, months, stock, avail)):
        raise ValueError('Шаблон не містить усіх даних продажів, залишків та наявності.')
    baseline = latest_inputs(inbox).get('template')
    if baseline:
        wb = openpyxl.load_workbook(baseline, read_only=True, data_only=True)
        try:
            _, old_months, _, _, _ = parse_template(wb)
        finally:
            wb.close()
        if not set(old_months).issubset(months):
            raise ValueError('У звіті бракує історичних місяців. Місячний імпорт потребує окремої адаптації; попередні дані збережено.')


def import_archive(settings=None, root=ROOT, validator=None):
    settings = settings or json.loads((root / 'mail_archive_settings.json').read_text(encoding='utf-8'))
    result = dict(imported=[], rejected=[], duplicates=0, matched_messages=0)
    if not settings.get('enabled'):
        result['disabled'] = True
        return result
    archive = Path(settings['archive_root']).resolve()
    catalog = archive / 'catalog.json'
    if not catalog.is_file():
        raise ValueError('Не знайдено каталог поштового архіву. Спочатку оновіть архів пошти.')
    records = json.loads(catalog.read_text(encoding='utf-8-sig'))
    if not isinstance(records, list):
        raise ValueError('Некоректний каталог поштового архіву.')
    inbox = root / 'telegram_data' / 'inbox'
    state_path = root / 'telegram_data' / 'mail_import_state.json'
    state = json.loads(state_path.read_text(encoding='utf-8')) if state_path.exists() else {'processed': {}, 'digests': []}
    validator = validator or validate_template
    matching = [m for m in records if matches(m, settings) and any(
        Path(a.get('name', '')).suffix.lower() in ('.xlsx', '.xls') for a in m.get('attachments', []))]
    result['matched_messages'] = len(matching)
    # A report is a complete snapshot. Never activate older messages after a newer one.
    def message_time(message):
        try:
            stamp = datetime.fromisoformat(message['date'])
            return stamp.timestamp() if stamp.tzinfo else float('inf')
        except (ValueError, KeyError):
            return float('inf')
    for message in sorted(matching, key=message_time, reverse=True)[:1]:
        for attachment in message.get('attachments', []):
            name = attachment.get('name', '')
            if Path(name).suffix.lower() not in ('.xlsx', '.xls'):
                continue
            key = hashlib.sha256((str(message.get('id', '')) + '\0' + name + '\0' + attachment.get('path', '')).encode()).hexdigest()
            if key in state['processed']:
                continue
            try:
                source = Path(attachment.get('path', '')).resolve()
                if not source.is_relative_to(archive / 'sources') or not source.is_file():
                    raise ValueError('Вкладення відсутнє або розташоване поза каталогом sources.')
                if source.suffix.lower() != '.xlsx':
                    raise ValueError('Для розрахунку потрібен .xlsx. Збережіть звіт у цьому форматі.')
                if source.stat().st_size > MAX_BYTES:
                    raise ValueError('Вкладення перевищує 20 МБ.')
                received = datetime.fromisoformat(message['date'])
                if received.tzinfo is None:
                    raise ValueError('У листі немає коректної дати з часовим поясом.')
                content = source.read_bytes()
                digest = hashlib.sha256(content).hexdigest()
                if digest in state['digests']:
                    result['duplicates'] += 1
                    state['processed'][key] = {'status': 'duplicate', 'name': name}
                    write_json(state_path, state)
                    continue
                validator(source, inbox)
                inbox.mkdir(parents=True, exist_ok=True)
                target = inbox / f'mail_{key}.xlsx'
                temporary = target.with_suffix('.tmp')
                temporary.write_bytes(content)
                temporary.replace(target)
                os.utime(target, (received.timestamp(), received.timestamp()))
                metadata = dict(name=name, source='mail_archive', message_id=message['id'],
                                subject=message.get('subject', ''), sender=message.get('sender', ''),
                                received_at=message['date'], sha256=digest)
                write_json(target.with_suffix('.json'), metadata)
                state['digests'].append(digest)
                state['processed'][key] = {'status': 'imported', 'name': name}
                result['imported'].append(metadata)
            except (ValueError, OSError, KeyError) as error:
                # Missing/incomplete files may appear after the next mail sync: retry later.
                result['rejected'].append({'name': name, 'reason': str(error)})
            except Exception:
                result['rejected'].append({'name': name, 'reason': 'Не вдалося прочитати Excel-вкладення.'})
            write_json(state_path, state)
    return result


if __name__ == '__main__':
    print(json.dumps(import_archive(), ensure_ascii=True, indent=2))
