"""Owner-only parameter editor. Values are validated and saved atomically."""
import json
import math
from pathlib import Path

# key: (button label, minimum, maximum, integer)
SPECS = {
    'mg_min': ('Мінімальна маржа, %', 0, 99, False),
    'safety': ('Дні страхового запасу', 0, 365, True),
    'lead': ('Термін доставки, дні', 1, 180, True),
    'safety60': ('Дні запасу при знижці 1', 0, 365, True),
    'safety90': ('Дні запасу при знижці 2', 0, 365, True),
    'disc_thr': ('Поріг знижки 1, %', 0, 98, False),
    'disc_thr2': ('Поріг знижки 2, %', 1, 99, False),
    'mg_a': ('Маржа для A-класу, %', 0, 99, False),
    'a_mult': ('Множник запасу A-класу', 1, 2, False),
    'min_months': ('Мінімум місяців продажів', 1, 36, True),
    'min_qty': ('Мінімум продано, шт.', 1, 10000, True),
    'low_avail': ('Поріг низької наявності, %', 0, 100, False),
    'avail_alpha': ('Вплив наявності, α', 0, 1.5, False),
    'lambda_val': ('Часове зважування, λ', 0, 1, False),
}
SETTINGS_BUTTON = '⚙️ Параметри розрахунку'
BACK = '↩️ До головного меню'


def atomic_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix('.tmp')
    temp.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    temp.replace(path)


def update_parameter(path, key, text):
    if key not in SPECS:
        raise ValueError('Невідомий параметр.')
    label, minimum, maximum, integer = SPECS[key]
    try:
        value = float(text.strip().replace(',', '.'))
    except (ValueError, AttributeError):
        raise ValueError('Надішліть лише число, наприклад 30 або 0,7.') from None
    if not math.isfinite(value) or not minimum <= value <= maximum or (integer and not value.is_integer()):
        raise ValueError(f'Допустиме значення: {minimum}–{maximum}' + (' (ціле число).' if integer else '.'))
    value = int(value) if integer else value
    params = json.loads(path.read_text(encoding='utf-8'))
    old = params[key]
    params[key] = value
    if key == 'safety':
        params['safety60'] = max(params['safety60'], value)
        params['safety90'] = max(params['safety90'], params['safety60'])
    elif key == 'safety60':
        params['safety90'] = max(params['safety90'], value)
    if params['mg_a'] < params['mg_min']:
        raise ValueError('Маржа A-класу має бути не меншою за мінімальну маржу. Спочатку змініть відповідний поріг.')
    if not params['disc_thr2'] > params['disc_thr']:
        raise ValueError('Поріг знижки 2 має бути більшим за поріг знижки 1.')
    if not params['safety90'] >= params['safety60'] >= params['safety']:
        raise ValueError('Запас при знижці 2 ≥ запас при знижці 1 ≥ звичайний запас. Спочатку змініть потрібний рівень запасу.')
    atomic_json(path, params)
    return old, value


def show_settings(api, chat_id, root, prefix=''):
    params = json.loads((root / 'bot_settings.json').read_text(encoding='utf-8'))
    text = prefix + 'Параметри наступного розрахунку:\n\n' + '\n'.join(
        f'{spec[0]}: {params[key]:g}' for key, spec in SPECS.items())
    text += '\n\nОберіть параметр кнопкою, потім надішліть нове число. Маржа — історична; запас при знижці замінює звичайний. Збільшення звичайного запасу також підвищує менші рівні запасу при знижках.'
    buttons = [{'text': spec[0]} for spec in SPECS.values()]
    keyboard = [buttons[i:i+2] for i in range(0, len(buttons), 2)] + [[{'text': BACK}]]
    api.send(chat_id, text, reply_markup={'keyboard': keyboard, 'resize_keyboard': True, 'is_persistent': True})


def handle_parameters(api, msg, root):
    """Called only after authorization. Return True if the editor handled the message."""
    text = msg.get('text', '').strip()
    chat_id = msg['chat']['id']
    state_file = root / 'telegram_data' / 'parameter_edit.json'
    state = json.loads(state_file.read_text(encoding='utf-8')) if state_file.exists() else {}
    owner = str(msg['from']['id'])
    labels = {spec[0]: key for key, spec in SPECS.items()}
    if text in (SETTINGS_BUTTON, '/settings', '/cancel', BACK):
        state.pop(owner, None)
        atomic_json(state_file, state)
        if text == BACK:
            api.send(chat_id, 'Головне меню: перевірте джерела або запустіть розрахунок.')
        else:
            show_settings(api, chat_id, root)
        return True
    if text in labels:
        key = labels[text]
        state[owner] = key
        atomic_json(state_file, state)
        params = json.loads((root / 'bot_settings.json').read_text(encoding='utf-8'))
        label, minimum, maximum, integer = SPECS[key]
        api.send(chat_id, f'{label}: зараз {params[key]:g}.\nНадішліть нове число від {minimum} до {maximum}. '
                 '/cancel — скасувати.', reply_markup={'keyboard': [[{'text': '/cancel'}, {'text': BACK}]], 'resize_keyboard': True})
        return True
    if owner not in state:
        return False
    if not text or text.startswith('/') or text in ('📂 Перевірити джерела', '📊 Розрахувати'):
        state.pop(owner, None)
        atomic_json(state_file, state)
        return False
    key = state[owner]
    try:
        old, new = update_parameter(root / 'bot_settings.json', key, text)
    except ValueError as error:
        api.send(chat_id, str(error) + '\nСпробуйте ще раз або /cancel.',
                 reply_markup={'keyboard': [[{'text': '/cancel'}, {'text': BACK}]], 'resize_keyboard': True})
        return True
    state.pop(owner, None)
    atomic_json(state_file, state)
    show_settings(api, chat_id, root, f'Збережено: {SPECS[key][0]} {old:g} → {new:g}.\n\n')
    return True
