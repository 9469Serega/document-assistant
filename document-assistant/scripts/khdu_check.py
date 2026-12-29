"""KHDU (Kherson State University) DOCX checks. Python 3.9+, stdlib only, no writes."""
from pathlib import Path
from xml.etree import ElementTree as ET
import argparse
import json
import re
import sys
import zipfile
import zlib

from compare import W, attr, compare, read

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
MODES = ('bachelor', 'master', 'coursework')
# Українська абетка без Ґ, Є, І, Ї, Й, О, Ч, Ь.
LETTERS = 'АБВГДЕЖЗИКЛМНПРСТУФХЦШЩЮЯ'
LATIN = str.maketrans('ABCEHIKMOPTX', 'АВСЕНІКМОРТХ')

# Норми положення №953-Д зі змінами №552-Д. На курсову вони не поширюються.
QUALIFICATION = {
    'font': 'Times New Roman', 'font_size_pt': 14, 'line_spacing': 1.5,
    'margins_mm': {'left': 40, 'right': 15, 'top': 20, 'bottom': 20},
}
MINIMUMS = {'bachelor': 20, 'master': 40}
OVERLAY_KEYS = {'font', 'font_size_pt', 'line_spacing', 'margins_mm', 'min_references',
                'min_main_text_pages', 'required_sections', 'required_intro_items'}
SIDES = {'left': 'ліве', 'right': 'праве', 'top': 'верхнє', 'bottom': 'нижнє'}

SECTIONS = {
    'Зміст': ('ЗМІСТ', 'CONTENTS'),
    'Вступ': ('ВСТУП', 'INTRODUCTION'),
    'Висновки': ('ВИСНОВКИ', 'ЗАГАЛЬНІ ВИСНОВКИ', 'CONCLUSIONS', 'CONCLUSION'),
    'Список джерел': ('СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ', 'СПИСОК ВИКОРИСТАНОЇ ЛІТЕРАТУРИ',
                      'СПИСОК ЛІТЕРАТУРИ', 'ПЕРЕЛІК ВИКОРИСТАНИХ ДЖЕРЕЛ', 'REFERENCES'),
}
INTRO = [
    ('актуальність теми', ('АКТУАЛЬН',)),
    ('мета і завдання', (r'\bМЕТ(?:А|У|ОЮ|И)\b', 'ЗАВДАН')),
    ('об’єкт дослідження', (r"ОБ'?ЄКТ\w* (?:\w+ )?ДОСЛІДЖЕН",)),
    ('предмет дослідження', (r'ПРЕДМЕТ\w* (?:\w+ )?ДОСЛІДЖЕН',)),
    ('методи дослідження', (r'МЕТОД\w*',)),
    ('практичне значення', (r'ПРАКТИЧН\w* (?:ЗНАЧЕН|ЦІННІСТ)',)),
]
INTRO_MASTER = [
    ('зв’язок із науковими програмами, планами, темами', (r"ЗВ'?ЯЗ\w+", r'ПРОГРАМ|ПЛАН|ТЕМАМИ')),
    ('апробація', ('АПРОБАЦІ',)),
    ('публікації', ('ПУБЛІКАЦІ',)),
]


def norm(text):
    text = re.sub('[’ʼ`‘]', "'", text.upper())
    return re.sub(r'\s+', ' ', text).strip(' .:;')


def raw_text(p):
    out = []
    for n in p.iter():
        if n.tag == W+'t':
            out.append(n.text or '')
        elif n.tag == W+'tab' and not n.attrib:
            out.append('\t')
    return ''.join(out).strip()


def field_codes(root):
    return ' '.join([n.text or '' for n in root.iter(W+'instrText')]
                    + [attr(n, 'instr') or '' for n in root.iter(W+'fldSimple')]).upper()


def load(path):
    """Абзаци без рядків змісту, рисунки, таблиці й колонтитули."""
    with zipfile.ZipFile(path) as z:
        doc = ET.fromstring(z.read('word/document.xml'))
        styles = (ET.fromstring(z.read('word/styles.xml'))
                  if 'word/styles.xml' in z.namelist() else ET.Element('styles'))
        parts = {kind: [ET.fromstring(z.read(n)) for n in z.namelist()
                        if re.fullmatch(rf'word/{kind}\d+\.xml', n)]
                 for kind in ('header', 'footer')}
    body = doc.find(W+'body')
    skipped = {id(p) for block in body.iter(W+'sdt') if re.search(r'\bTOC\b', field_codes(block))
               for p in block.iter(W+'p') if norm(raw_text(p)) not in SECTIONS['Зміст']}
    items, depth = [], 0
    for p in body.iter(W+'p'):
        text = raw_text(p)
        in_toc = depth > 0 or bool(re.search(r'\bTOC\b', field_codes(p)))
        if in_toc:
            for f in p.iter(W+'fldChar'):
                kind = attr(f, 'fldCharType')
                depth = depth+1 if kind == 'begin' else max(0, depth-1) if kind == 'end' else depth
        if in_toc or id(p) in skipped or re.search(r'(?:\t|\.{3,})\s*\d+$', text):
            continue
        items.append((p, text))
    return {'items': items, 'styles': {attr(s, 'styleId'): s for s in styles.findall(W+'style')},
            'tables': [{id(p) for p in t.iter(W+'p')} for t in body.iter(W+'tbl')], **parts}


def alignment(p, styles):
    node = p.find(W+'pPr/'+W+'jc')
    sid = attr(p.find(W+'pPr/'+W+'pStyle'))
    seen = set()
    while node is None and sid in styles and sid not in seen:
        seen.add(sid)
        node = styles[sid].find(W+'pPr/'+W+'jc')
        sid = attr(styles[sid].find(W+'basedOn'))
    return attr(node) or 'left'


def citations(text):
    """Номери з [1], [2, 5], [3–6], [7, с. 12; 9]. Інтервали з нулем не враховуються."""
    found = set()
    for group in re.findall(r'\[([^\[\]]{1,120})\]', text):
        numbers = set()
        for piece in group.split(';'):
            piece = re.split(r',?\s*(?:с|c|p|pp|арк|рис|табл|розд|т)\.\s*\S', piece, flags=re.I)[0]
            for value in piece.split(','):
                m = re.fullmatch(r'\s*(\d{1,4})(?:\s*[-–—]\s*(\d{1,4}))?\s*', value)
                if not m:
                    numbers = None
                    break
                a, b = int(m[1]), int(m[2] or m[1])
                numbers.update(range(a, b+1) if a <= b <= a+200 else (a, b))
            if numbers is None:
                break
        if numbers and 0 not in numbers:
            found |= numbers
    return found


def sequence_errors(numbers):
    """Номери вигляду 2.4 мають іти підряд у межах розділу або додатка."""
    errors, last = [], {}
    for value in numbers:
        m = re.fullmatch(r'([А-ЯҐЄІЇ]|\d+)\.(\d+)', value)
        if not m:
            errors.append(f'{value} — потрібен номер «розділ.порядковий»')
            continue
        expected = last.get(m[1], 0)+1
        if int(m[2]) != expected:
            errors.append(f'{value} — очікувався номер {m[1]}.{expected}')
        last[m[1]] = int(m[2])
    return errors


def shorten(values, limit=6):
    values = [str(v) for v in values]
    return ', '.join(values[:limit]) + (f' та ще {len(values)-limit}' if len(values) > limit else '')


def validate_overlay(overlay):
    overlay = overlay or {}
    if not isinstance(overlay, dict) or not isinstance(overlay.get('overrides', {}), dict):
        raise ValueError('Overlay та overrides мають бути JSON-об’єктами.')
    values = overlay.get('overrides', {})
    unknown = set(values)-OVERLAY_KEYS
    if unknown:
        raise ValueError('Невідомі поля overlay: '+', '.join(sorted(unknown)))
    number = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    for key in ('font_size_pt', 'line_spacing', 'min_references', 'min_main_text_pages'):
        if key in values and not number(values[key]):
            raise ValueError(f'{key} має бути числом.')
    if 'font' in values and not isinstance(values['font'], str):
        raise ValueError('font має бути рядком.')
    margins = values.get('margins_mm', {})
    if not isinstance(margins, dict) or set(margins)-set(SIDES) or not all(map(number, margins.values())):
        raise ValueError('margins_mm приймає числа для left, right, top, bottom.')
    for key in ('required_sections', 'required_intro_items'):
        rows = values.get(key, [])
        if not isinstance(rows, list) or not all(isinstance(x, str) and x.strip() for x in rows):
            raise ValueError(f'{key} має бути списком рядків.')
    return overlay, values


def check_doc(path, mode, overlay=None):
    if mode not in MODES:
        raise ValueError('Режим має бути bachelor, master або coursework.')
    overlay, custom = validate_overlay(overlay)
    parsed = read(path)  # перевіряє ліміти архіву та DTD до подальшого читання
    data = load(path)
    items = data['items']
    texts = [t for _, t in items]
    keys = [norm(t) for t in texts]
    thesis = mode != 'coursework'
    strict = 'fail' if thesis else 'review'
    checks = []

    def add(name, status, detail):
        checks.append({'check': name, 'status': status, 'detail': detail})

    def verdict(name, errors, ok, status='fail'):
        add(name, status if errors else 'pass', shorten(errors) if errors else ok)

    def locate(names, start=0):
        return next((i for i in range(start, len(keys)) if keys[i] in names), None)

    add('Режим', 'pass', f'Кваліфікаційна робота ({mode}), положення №953-Д зі змінами №552-Д від 30.09.2026.'
        if thesis else 'Курсова, положення №405-Д. Норми кваліфікаційних робіт не застосовано.')
    if custom:
        named = bool(str(overlay.get('source') or '').strip())
        add('Профіль кафедри', 'pass' if named else 'review',
            f"{overlay.get('department_name') or 'Без назви'}. "
            + (f"Джерело: {overlay['source']}." if named else 'Вкажіть джерело вимог у полі source.'))

    # Структура
    at = {name: locate(names) for name, names in SECTIONS.items()}
    toc, intro, concl, refs = (at[k] for k in SECTIONS)
    title = norm(' '.join(texts[:toc if toc is not None else intro if intro is not None else 15]))
    fields = {
        'університет': 'ХЕРСОНСЬК.{1,4} ДЕРЖАВН.{1,4} УНІВЕРСИТЕТ|KHERSON STATE UNIVERSITY',
        'вид роботи': 'КВАЛІФІКАЦІЙН.{1,3} (?:РОБОТ|ПРОЄКТ)' if thesis else 'КУРСОВ.{1,3} (?:РОБОТ|ПРОЄКТ)',
        'автор': 'ЗДОБУВАЧ|СТУДЕНТ|ВИКОНА|АВТОР', 'керівник': 'КЕРІВНИК'}
    absent = [k for k, pattern in fields.items() if not re.search(pattern, title)]
    add('Титульний аркуш', 'review' if absent else 'pass',
        ('Не розпізнано: '+', '.join(absent)+'. ' if absent else 'Основні реквізити розпізнано. ')
        + 'Макет звірте з актуальним зразком кафедри.')
    for name, i in at.items():
        add(name, 'pass' if i is not None else strict, 'Знайдено.' if i is not None else
            'Заголовок не знайдено.'+('' if thesis else ' Звірте з методичкою кафедри.'))
    order = [i for i in at.values() if i is not None]
    if order != sorted(order):
        add('Порядок частин', strict, 'Очікується: зміст, вступ, висновки, список джерел.')
    if thesis:
        styled = [texts[i] for i in order if texts[i].strip() != texts[i].strip().upper()
                  or texts[i].rstrip().endswith('.')]
        verdict('Заголовки структурних частин', [f'«{t}» — великими літерами, без крапки' for t in styled],
                'Великі літери, без крапки.', 'review')
    verdict('Незаповнені поля', parsed['markers'], 'Маркерів заповнення не знайдено.')

    # Вступ
    if intro is not None:
        end = next((i for i in range(intro+1, len(keys))
                    if re.match(r'РОЗДІЛ\s+\d+\b|1\.?\s+\D', keys[i]) or i in (concl, refs)), len(keys))
        body = norm(' '.join(texts[intro+1:end]))
        if thesis:
            for name, patterns in INTRO+(INTRO_MASTER if mode == 'master' else []):
                ok = all(re.search(p, body) for p in patterns)
                add('Вступ: '+name, 'pass' if ok else 'fail',
                    'Знайдено.' if ok else 'Не розпізнано у тексті вступу.')
        if mode == 'master' and 'НОВИЗН' not in body:
            add('Вступ: наукова новизна', 'review', 'Не знайдено. Подають за наявності.')
        for name in custom.get('required_intro_items', []):
            ok = norm(name) in body
            add('Вимога кафедри до вступу: '+name, 'pass' if ok else 'fail', 'Знайдено.' if ok else 'Не знайдено.')
    for name in custom.get('required_sections', []):
        ok = any(k == norm(name) or k.startswith(norm(name)+'.') for k in keys)
        add('Вимога кафедри: '+name, 'pass' if ok else 'fail', 'Знайдено.' if ok else 'Заголовок не знайдено.')

    # Джерела та посилання
    appendix_at = [i for i, k in enumerate(keys)
                   if (refs is None or i > refs) and re.match(r'ДОДАТОК\s+[А-ЯҐЄІЇA-Z]\b', k)]
    appendices = locate(('ДОДАТКИ', 'APPENDICES'), (refs or 0)+1)
    stop = min([i for i in [appendices, *appendix_at] if i is not None], default=len(items))
    sources = []
    if refs is not None:
        rows = [(p, t) for p, t in items[refs+1:stop] if t]
        typed = [t for _, t in rows if re.match(r'\[?\d+[.)\]]\s*\S', t)]
        auto = [t for p, t in rows if p.find(W+'pPr/'+W+'numPr') is not None]
        sources = typed if len(typed) >= len(auto) and typed else auto or [t for _, t in rows]
    minimum = custom.get('min_references', MINIMUMS.get(mode))
    if minimum is None:
        add('Кількість джерел', 'review', f'Розпізнано {len(sources)}. Мінімум звірте з методичкою кафедри.')
    else:
        add('Кількість джерел', 'pass' if len(sources) >= minimum else 'fail',
            f'Розпізнано {len(sources)}, потрібно щонайменше {minimum}.')
    first = intro if intro is not None else (toc or 0)
    main = texts[first:refs if refs is not None else stop]
    cited = set().union(*map(citations, main)) if main else set()
    if not cited:
        add('Числові посилання', 'review', 'Посилань [n] не знайдено. Перевірте обраний стиль цитування.')
    elif not sources:
        add('Числові посилання', 'review', 'Список джерел не розпізнано, номери не звірено.')
    else:
        outside = sorted(n for n in cited if n > len(sources))
        verdict('Числові посилання', [f'[{n}] — у списку лише {len(sources)}' for n in outside],
                'Усі номери є у списку джерел.')
        unused = [n for n in range(1, len(sources)+1) if n not in cited]
        if unused:
            add('Джерела без посилань', 'review', 'Не знайдено посилань на № '+shorten(unused, 12)+'.')

    # Сторінка
    margins = {**(QUALIFICATION['margins_mm'] if thesis else {}), **custom.get('margins_mm', {})}
    if not parsed['sections']:
        add('Формат сторінки', 'unknown', 'Параметри секцій недоступні.')
    for i, s in enumerate(parsed['sections'], 1):
        size = (s.get('ширина, мм'), s.get('висота, мм'))
        if None in size:
            add(f'Формат секції {i}', 'unknown', 'Розмір аркуша не вказано.')
        elif thesis:
            a4 = all(abs(x-y) <= 1 for x, y in zip(sorted(size), (210, 297)))
            add(f'Формат секції {i}', 'pass' if a4 else 'fail', 'A4.' if a4 else f'{size[0]}×{size[1]} мм замість A4.')
        landscape = None not in size and size[0] > size[1]
        wrong = []
        for side, want in margins.items():
            real = s.get(SIDES[side]+' поле, мм')
            if real is None or abs(real-want) > 0.5:
                wrong.append(f'{SIDES[side]} {real} мм, потрібно {want} мм')
        if margins:
            verdict(f'Поля секції {i}', wrong, 'Відповідають вимогам.', 'review' if landscape else 'fail')

    # Основний текст
    wanted = {**({k: QUALIFICATION[k] for k in ('font', 'font_size_pt', 'line_spacing')} if thesis else {}),
              **{k: custom[k] for k in ('font', 'font_size_pt', 'line_spacing') if k in custom}}
    bounds = {name: i for name, i in parsed['heads']}
    start = next((bounds[n] for n in SECTIONS['Вступ'] if n in bounds), 0)
    finish = next((bounds[n] for n in SECTIONS['Список джерел'] if n in bounds), float('inf'))
    rows = [(i, f) for i, role, f in parsed['rows'] if role == 'текст' and start < i < finish
            and not re.match(r'(?:Таблиця|Рисунок|Рис\.|Продовження табл)', parsed['coords'][i])]
    for key, prop, label in (('font', 'шрифт', 'Шрифт'), ('font_size_pt', 'кегль, пт', 'Кегль'),
                             ('line_spacing', 'міжрядковий інтервал', 'Міжрядковий інтервал')):
        if key not in wanted:
            continue
        want, bad, blind = wanted[key], [], 0
        for i, f in rows:
            values = f.get(prop)
            if not values:
                blind += 1
                continue
            wrong = [v for v in values if (v.casefold() != want.casefold() if isinstance(v, str) and
                     isinstance(want, str) else isinstance(v, str) or abs(v-want) > 0.02)]
            if wrong:
                bad.append(f'¶{i} «{parsed["coords"][i][:30]}» — {shorten(sorted(map(str, wrong)))}')
        if bad:
            add(label, 'fail', f'Потрібно {want}. '+shorten(bad, 4))
        elif blind or not rows:
            add(label, 'unknown', f'Не визначено для {blind} абзаців.' if rows else 'Основний текст не розпізнано.')
        else:
            add(label, 'pass', f'{want}.')

    # Номери сторінок
    if thesis:
        pages = {kind: [p for root in data[kind] for p in root.iter(W+'p')
                        if re.search(r'\bPAGE\b', field_codes(p))] for kind in ('header', 'footer')}
        if pages['header']:
            right = all(alignment(p, data['styles']) in ('right', 'end') for p in pages['header'])
            add('Номер сторінки', 'pass' if right else 'review', 'Верхній колонтитул, праворуч.' if right else
                'Номер у верхньому колонтитулі, але вирівнювання праворуч не підтверджено.')
        else:
            add('Номер сторінки', 'fail', 'Потрібен угорі праворуч, '
                + ('зараз унизу сторінки.' if pages['footer'] else 'поле PAGE не знайдено.'))
        clean_title = bool(parsed['sections']) and parsed['sections'][0]['окремий колонтитул першої сторінки']
        add('Номер на титулі', 'pass' if clean_title else 'review',
            'Для першої сторінки задано окремий колонтитул.' if clean_title else
            'Окремий колонтитул першої сторінки не задано. Переконайтеся, що номер на титулі не друкується.')

    # Таблиці, рисунки, формули
    work = items[first:]
    whole = '\n'.join(t for _, t in work)
    captions = {}
    for label, word, short in (('Таблиці', 'Таблиця', r'табл(?:иц\w*|\.)'), ('Рисунки', r'(?:Рисунок|Рис\.)', r'рис(?:ун\w*|\.)')):
        found = [m for _, t in work if (m := re.match(
            rf'{word}\s*((?:[А-ЯҐЄІЇ]\.\s?)?\d+(?:\.\d+)*)\s*(?:[–—\-.:]|$)', t))]
        numbers = [m[1].replace(' ', '') for m in found]
        captions[label] = len(numbers)
        if not numbers:
            continue
        verdict(f'{label}: нумерація', sequence_errors(numbers), f'{len(numbers)} підписів, номери послідовні.', strict)
        lonely = [n for n in numbers if len(re.findall(rf'\b{short}\s*{re.escape(n)}(?![\d.]*\d)', whole, re.I)) < 2]
        if lonely:
            add(f'{label}: згадки в тексті', 'review', 'Не знайдено посилань на '+shorten(lonely)+'.')
        if label == 'Рисунки' and any(m[0].startswith('Рис.') for m in found):
            add('Рисунки: підпис', strict, 'У підписі пишуть «Рисунок» повністю.')
    inside = {id(p) for p, _ in work}
    objects = {'Таблиці': sum(bool(t & inside) for t in data['tables']),
               'Рисунки': sum(1 for p, _ in work for tag in ('inline', 'anchor') for _ in p.iter(WP+tag))}
    for label, count in objects.items():
        if count > captions[label]:
            add(f'{label}: підписи', 'review', f'Об’єктів {count}, розпізнаних підписів {captions[label]}.')
    formulas = [m[1] for p, t in work if p.find('.//'+M+'oMath') is not None
                and (m := re.search(r'\(((?:[А-ЯҐЄІЇ]\.)?\d+(?:\.\d+)*)\)[\s.,;]*$', t))]
    if formulas:
        verdict('Формули: нумерація', sequence_errors(formulas), f'{len(formulas)} номерів, послідовні.', strict)

    # Додатки
    letters = []
    for i in appendix_at:
        letter = re.match(r'ДОДАТОК\s+(\S)', keys[i])[1].translate(LATIN)
        if not letters or letters[-1] != letter:
            letters.append(letter)
    if letters:
        expected = list(LETTERS[:len(letters)])
        add('Літери додатків', 'pass' if letters == expected else strict, shorten(letters, 25)
            + ('.' if letters == expected else ' — очікується '+shorten(expected, 25)+'.'))
        text = '\n'.join(main).translate(LATIN)
        silent = [x for x in letters if not re.search(rf'дод(?:ат\w*|\.)\s*{x}\b', text, re.I)]
        if silent:
            add('Додатки: згадки в тексті', 'review', 'Не знайдено посилань на додатки '+shorten(silent, 25)+'.')

    pages = custom.get('min_main_text_pages', MINIMUMS.get(mode))
    add('Обсяг', 'review', (f'Потрібно не менше {pages} сторінок основного тексту без джерел і додатків. '
        if pages is not None else 'Мінімум сторінок звірте з методичкою кафедри. ')
        + 'Порахуйте у Word.')
    add('Візуальна перевірка', 'review', 'Перегляньте у Word номери у змісті, початок частин з нової сторінки, '
        'розміщення таблиць і рисунків, бібліографічні описи.')

    pick = lambda status: [f"{c['check']}: {c['detail']}" for c in checks if c['status'] == status]
    issues, warnings = pick('fail'), pick('unknown')
    return {'file': Path(path).name, 'mode': mode,
            'status': 'є розбіжності' if issues else 'недостатньо даних' if warnings else
                      'автоматичних розбіжностей не виявлено, потрібне ручне звіряння',
            'issues': issues, 'warnings': warnings, 'manual_review': pick('review'),
            'notes': list(dict.fromkeys(parsed['notes'])), 'checks': checks}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('mode', choices=MODES)
    cli.add_argument('work', type=Path)
    cli.add_argument('--overlay', type=Path, help='JSON з вимогами кафедри')
    cli.add_argument('--template', type=Path, help='повний DOCX-зразок кафедри')
    args = cli.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    try:
        overlay = json.loads(args.overlay.read_text(encoding='utf-8-sig')) if args.overlay else None
        report = check_doc(args.work, args.mode, overlay)
        if args.template:
            report['template_comparison'] = compare(read(args.template), read(args.work))
    except (OSError, zipfile.BadZipFile, ET.ParseError, KeyError, ValueError, AttributeError,
            RuntimeError, OverflowError, zlib.error, EOFError) as e:
        cli.error(f'Не вдалося виконати перевірку. {e}')
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
