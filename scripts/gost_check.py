#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""gost_check.py — точный аудит .docx по ГОСТ 7.32-2017 (РБ) и профилю МТЭК.

Только стандартная библиотека Python (zipfile + ElementTree).
Использование:
  python3 gost_check.py "Курсовая.docx" [--profile auto|mtek-kp|mtek-kr|gost] [--json]
"""

import argparse
import json
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

try:
    import lint_style as _lint_style
except ImportError:
    _lint_dir = str(Path(__file__).resolve().parent)
    if _lint_dir not in sys.path:
        sys.path.insert(0, _lint_dir)
    try:
        import lint_style as _lint_style
    except ImportError:
        _lint_style = None

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
TW = 567.0  # twips per cm

PROFILES = {
    'mtek-kp': {
        'label': 'МТЭК (Курсовой проект, рамки ГОСТ 2.104-2006)',
        'left_cm': (2.8, 3.15), 'right_cm': (0.95, 1.3), 'top_cm': (1.4, 1.7), 'bottom_cm': (2.55, 3.05),
        'font': 'Times New Roman', 'size_pt': 14,
        'first_line_tw': 851, 'first_line_cm': 1.5,
        'line_spacing': 'single', 'justify': True, 'headings_bold': False,
        'require_frames': True, 'require_appendix': True,
    },
    'mtek-kr': {
        'label': 'МТЭК (Курсовая работа, без рамки)',
        'left_cm': (2.8, 3.15), 'right_cm': (0.9, 1.2), 'top_cm': (1.8, 2.2), 'bottom_cm': (1.8, 2.2),
        'font': 'Times New Roman', 'size_pt': 14,
        'first_line_tw': 851, 'first_line_cm': 1.5,
        'line_spacing': 'single', 'justify': True, 'headings_bold': False,
        'require_frames': False, 'require_appendix': False,
    },
    'gost': {
        'label': 'ГОСТ 7.32-2017 (РБ)',
        'left_cm': (2.8, 3.15), 'right_cm': (1.4, 1.65), 'top_cm': (1.8, 2.2), 'bottom_cm': (1.8, 2.2),
        'font': 'Times New Roman', 'size_pt': 14,
        'first_line_tw': 709, 'first_line_cm': 1.25,
        'line_spacing': '1.5', 'justify': True, 'headings_bold': True,
        'require_frames': False, 'require_appendix': False,
    },
}

SKIP_BODY_PREFIXES = (
    'Рисунок', 'Таблица', 'Продолжение таблицы', 'СОДЕРЖАНИЕ',
    'ВВЕДЕНИЕ', 'ЗАКЛЮЧЕНИЕ', 'СПИСОК', 'ПРИЛОЖЕНИЕ', 'ОБОЗНАЧЕНИЯ',
    'ПЕРЕЧЕНЬ', '– ', '− ', '- ',
)
FIRST_PERSON_RE = re.compile(
    r'\b(мы|я|наш|наша|наше|наши|нашего|нашей|мной|мною|рассмотрим|определим|получим|установили|выяснили|разработали|создали)\b',
    re.IGNORECASE,
)
LATIN_UNQUOTED_TOKEN_RE = re.compile(r'[A-Za-z][A-Za-z0-9_.:/+<>-]*')


def qn(tag: str) -> str:
    return W + tag


def text_of(el) -> str:
    return ''.join(t.text or '' for t in el.iter(W + 't')).strip()


def tval(el, tag: str):
    if el is None:
        return None
    e = el.find(qn(tag))
    return e.get(W + 'val') if e is not None else None


def parse_styles(styles_xml: bytes) -> dict:
    """Извлекает docDefaults и карту стилей по styleId."""
    root = ET.fromstring(styles_xml)
    dd = root.find(qn('docDefaults'))
    d_rpr = d_ppr = None
    if dd is not None:
        rprd = dd.find(qn('rPrDefault'))
        d_rpr = rprd.find(qn('rPr')) if rprd is not None else None
        pprd = dd.find(qn('pPrDefault'))
        d_ppr = pprd.find(qn('pPr')) if pprd is not None else None

    def extract_rpr(rpr):
        if rpr is None:
            return {}
        out = {}
        rf = rpr.find(qn('rFonts'))
        if rf is not None:
            out['font'] = rf.get(W + 'ascii') or rf.get(W + 'hAnsi')
        sz = rpr.find(qn('sz'))
        if sz is not None and sz.get(W + 'val'):
            out['size'] = int(sz.get(W + 'val')) / 2.0
        b = rpr.find(qn('b'))
        if b is not None:
            out['bold'] = b.get(W + 'val') not in ('0', 'false')
        c = rpr.find(qn('color'))
        if c is not None:
            out['color'] = c.get(W + 'val')
        u = rpr.find(qn('u'))
        if u is not None:
            out['u'] = u.get(W + 'val')
        return out

    def extract_ppr(ppr):
        if ppr is None:
            return {}
        out = {}
        jc = ppr.find(qn('jc'))
        if jc is not None:
            out['jc'] = jc.get(W + 'val')
        sp = ppr.find(qn('spacing'))
        if sp is not None:
            out['line'] = sp.get(W + 'line')
        ind = ppr.find(qn('ind'))
        if ind is not None and ind.get(W + 'firstLine') is not None:
            out['firstLine'] = int(ind.get(W + 'firstLine'))
        if ppr.find(qn('keepNext')) is not None:
            out['keepNext'] = True
        if ppr.find(qn('pageBreakBefore')) is not None:
            out['pageBreakBefore'] = True
        return out

    defaults = {'rpr': extract_rpr(d_rpr), 'ppr': extract_ppr(d_ppr)}
    by_id = {}
    normal_id = None
    for s in root.findall(qn('style')):
        sid = s.get(qn('styleId'))
        if not sid:
            continue
        if s.get(qn('default')) == '1' and s.get(qn('type')) == 'paragraph':
            normal_id = sid
        bo = s.find(qn('basedOn'))
        by_id[sid] = {
            'basedOn': bo.get(W + 'val') if bo is not None else None,
            'rpr': extract_rpr(s.find(qn('rPr'))),
            'ppr': extract_ppr(s.find(qn('pPr'))),
            'name': tval(s, 'name') or sid,
        }
    return {'defaults': defaults, 'by_id': by_id, 'normal_id': normal_id or 'Normal'}


def resolve_style_props(styles_info: dict, style_id: str | None) -> tuple[dict, dict]:
    """Разрешает наследуемые pPr и rPr стиля."""
    rpr = dict(styles_info['defaults']['rpr'])
    ppr = dict(styles_info['defaults']['ppr'])
    chain = []
    cur = style_id or styles_info['normal_id']
    seen = set()
    while cur and cur in styles_info['by_id'] and cur not in seen:
        seen.add(cur)
        chain.append(styles_info['by_id'][cur])
        cur = styles_info['by_id'][cur]['basedOn']
    for item in reversed(chain):
        rpr.update(item['rpr'])
        ppr.update(item['ppr'])
    return ppr, rpr


def effective_para_props(p, styles_info: dict) -> tuple[dict, dict]:
    """Возвращает эффективные (pPr, rPr) абзаца с учётом стиля и первого непустого run."""
    ppr_el = p.find(qn('pPr'))
    sid = tval(ppr_el, 'pStyle') if ppr_el is not None else None
    ep, er = resolve_style_props(styles_info, sid)
    if ppr_el is not None:
        jc = ppr_el.find(qn('jc'))
        if jc is not None:
            ep['jc'] = jc.get(W + 'val')
        sp = ppr_el.find(qn('spacing'))
        if sp is not None and sp.get(W + 'line') is not None:
            ep['line'] = sp.get(W + 'line')
        ind = ppr_el.find(qn('ind'))
        if ind is not None and ind.get(W + 'firstLine') is not None:
            ep['firstLine'] = int(ind.get(W + 'firstLine'))
        if ppr_el.find(qn('keepNext')) is not None:
            ep['keepNext'] = True
        if ppr_el.find(qn('pageBreakBefore')) is not None:
            ep['pageBreakBefore'] = True
        pr_rpr = ppr_el.find(qn('rPr'))
        if pr_rpr is not None:
            b = pr_rpr.find(qn('b'))
            if b is not None:
                er['bold'] = b.get(W + 'val') not in ('0', 'false')

    for r in p.iter(W + 'r'):
        rpr_el = r.find(qn('rPr'))
        if rpr_el is None:
            continue
        rf = rpr_el.find(qn('rFonts'))
        if rf is not None and (rf.get(W + 'ascii') or rf.get(W + 'hAnsi')):
            er['font'] = rf.get(W + 'ascii') or rf.get(W + 'hAnsi')
        sz = rpr_el.find(qn('sz'))
        if sz is not None and sz.get(W + 'val'):
            er['size'] = int(sz.get(W + 'val')) / 2.0
        b = rpr_el.find(qn('b'))
        if b is not None:
            er['bold'] = b.get(W + 'val') not in ('0', 'false')
        c = rpr_el.find(qn('color'))
        if c is not None and c.get(W + 'val'):
            er['color'] = c.get(W + 'val')
        u = rpr_el.find(qn('u'))
        if u is not None and u.get(W + 'val'):
            er['u'] = u.get(W + 'val')
        if ''.join(t.text or '' for t in r.iter(W + 't')).strip():
            break
    return ep, er


def is_toc_para(p) -> bool:
    """Определяет, является ли абзац строкой оглавления (TOC1..9 или PAGEREF)."""
    ppr = p.find(qn('pPr'))
    sid = tval(ppr, 'pStyle') or ''
    if sid.upper().startswith('TOC'):
        return True
    instr = ''.join(x.text or '' for x in p.iter(W + 'instrText'))
    if 'PAGEREF' in instr or 'TOC ' in instr:
        return True
    raw = ''.join(t.text or '' for t in p.iter(W + 't'))
    return '\t' in raw and bool(re.search(r'\t(?:\d+|—|-)\s*$', raw))


def detect_profile(body, footers_text: str) -> str:
    head_txt = ' '.join(text_of(p) for p in body.findall(W + 'p')[:50]).upper()
    has_stamps = ('ИЗМ' in footers_text and 'ЛИСТ' in footers_text) or ('МТЭК' in footers_text)
    if has_stamps or ('МОЛОДЕЧНЕНСКИЙ' in head_txt and ('ПОЯСНИТЕЛЬНАЯ ЗАПИСКА' in head_txt or 'КП.' in head_txt)):
        return 'mtek-kp'
    if 'МОЛОДЕЧНЕНСКИЙ' in head_txt or 'КР.' in head_txt:
        return 'mtek-kr'
    return 'gost'


def audit(path: str, profile_arg: str = 'auto') -> tuple[str, list]:
    z = zipfile.ZipFile(path)
    root = ET.fromstring(z.read('word/document.xml'))
    styles_info = parse_styles(z.read('word/styles.xml'))
    body = root.find(W + 'body')
    children = list(body)
    paras = [el for el in children if el.tag == W + 'p']

    footers_raw = {
        n: z.read(n).decode('utf-8', 'replace')
        for n in sorted(z.namelist())
        if n.startswith('word/footer') and n.endswith('.xml')
    }
    footers_upper = ' '.join(footers_raw.values()).upper()

    profile_key = detect_profile(body, footers_upper) if profile_arg == 'auto' else profile_arg
    prof = PROFILES[profile_key]

    report = []

    def check(clause: str, name: str, ok: bool, detail: str, warn: bool = False):
        report.append({
            'clause': clause,
            'name': name,
            'status': 'OK' if ok else ('WARN' if warn else 'FAIL'),
            'detail': detail,
        })

    # Границы документа: титул | содержание | основная часть | приложения
    toc_idx = None
    intro_idx = None
    app_idx = len(paras)
    for i, p in enumerate(paras):
        if is_toc_para(p):
            continue
        tu = text_of(p).upper()
        if toc_idx is None and tu.startswith('СОДЕРЖАНИЕ'):
            toc_idx = i
        if intro_idx is None and (tu.startswith('ВВЕДЕНИЕ') or re.match(r'^1\s+\S', tu)):
            intro_idx = i
        if app_idx == len(paras) and re.match(r'^ПРИЛОЖЕНИЕ\s+[А-ЯA-Z0-9](?:\s|$)', tu):
            app_idx = i

    title_end = toc_idx if toc_idx is not None else (intro_idx or 0)
    body_start = intro_idx if intro_idx is not None else title_end
    main_paras = paras[body_start:app_idx]

    # --- 1. Секции, формат А4, поля, нумерация страниц ---
    sects = list(root.iter(W + 'sectPr'))
    if not sects:
        check('6.1.1', 'Параметры страницы (sectPr)', False, 'sectPr не найден')
    else:
        main_sect = sects[-1]
        pgSz = main_sect.find(qn('pgSz'))
        w = int(pgSz.get(W + 'w')) if pgSz is not None else None
        h = int(pgSz.get(W + 'h')) if pgSz is not None else None
        check('6.1.1', 'Формат A4', (w, h) in ((11906, 16838), (11910, 16840)),
              f'pgSz {w}x{h} twips')

        pgMar = main_sect.find(qn('pgMar'))
        if pgMar is not None:
            margins_cm = {}
            for tag, name, key in (
                ('left', 'Поле левое', 'left_cm'),
                ('right', 'Поле правое', 'right_cm'),
                ('top', 'Поле верхнее', 'top_cm'),
                ('bottom', 'Поле нижнее', 'bottom_cm'),
            ):
                got = int(pgMar.get(W + tag)) / TW
                margins_cm[tag] = got
                lo, hi = prof[key]
                check('6.1.1', name, lo <= got <= hi, f'{got:.2f} см (норма {lo:.1f}–{hi:.1f} см)')
            if profile_key == 'mtek-kp':
                # Рамка ГОСТ 2.104 (слева 2.2 см, сверху 0.66 см, справа 0.5 см, верх штампа Формы 2а снизу 2.24 см) + зазор >= 0.5 см
                clearance_ok = (
                    margins_cm.get('left', 0) >= 2.7
                    and margins_cm.get('right', 0) >= 1.0
                    and margins_cm.get('top', 0) >= 1.2
                    and margins_cm.get('bottom', 0) >= 2.74
                )
                check('ГОСТ 2.104', 'Зазор от текста до рамки/штампа ≥ 5 мм', clearance_ok,
                      f'Л:{margins_cm.get("left", 0)-2.20:.2f} П:{margins_cm.get("right", 0)-0.50:.2f} '
                      f'В:{margins_cm.get("top", 0)-0.66:.2f} Н(до штампа):{margins_cm.get("bottom", 0)-2.24:.2f} см')

        title_sect = sects[0]
        has_title_pg = title_sect.find(qn('titlePg')) is not None
        check('6.3.2', 'Титул без номера страницы (titlePg)', has_title_pg,
              'w:titlePg ' + ('включён' if has_title_pg else 'отсутствует'))
        if len(sects) >= 2:
            pg_num = sects[1].find(qn('pgNumType'))
            st_num = int(pg_num.get(W + 'start', '1')) if pg_num is not None and pg_num.get(W + 'start') else 1
            check('6.3.1', 'Старт нумерации после титула', st_num >= 2,
                  f'start={st_num} (допустимо 2 или 3 при вложенном задании)')
        else:
            check('6.3.1', 'Отдельная секция для титула', False, 'всего 1 sectPr; нужен разрыв секции после титула', warn=True)

    # --- 2. Титульный лист (для МТЭК) ---
    title_txt = '\n'.join(text_of(p) for p in paras[:title_end])
    title_up = title_txt.upper()
    if profile_key.startswith('mtek'):
        check('Титул', 'Наименование колледжа (Белкоопсоюз)',
              'МОЛОДЕЧНЕНСКИЙ' in title_up and 'БЕЛКООПСОЮЗ' in title_up,
              'найдено' if 'МОЛОДЕЧНЕНСКИЙ' in title_up else 'не найдено УО «МТЭК» Белкоопсоюза')
        check('Титул', 'Нет лишней строки «МИНИСТЕРСТВО ОБРАЗОВАНИЯ»',
              'МИНИСТЕРСТВО ОБРАЗОВАНИЯ' not in title_up,
              'строка отсутствует' if 'МИНИСТЕРСТВО ОБРАЗОВАНИЯ' not in title_up else 'убрать «МИНИСТЕРСТВО ОБРАЗОВАНИЯ»', warn=True)
        has_code = bool(re.search(r'\b(КП|КР|ДП)\.\S+', title_txt))
        check('Титул', 'Код документа (КП./КР.)', has_code,
              'найден' if has_code else 'код не найден на титульном листе', warn=True)
        if profile_key == 'mtek-kp':
            check('Титул', 'Надпись «ПОЯСНИТЕЛЬНАЯ ЗАПИСКА»', 'ПОЯСНИТЕЛЬНАЯ ЗАПИСКА' in title_up,
                  'есть' if 'ПОЯСНИТЕЛЬНАЯ ЗАПИСКА' in title_up else 'не найдена')

    # --- 3. Рамки и нумерация страниц ---
    if prof['require_frames']:
        has_form2 = any('РАЗРАБ' in f.upper() and 'ЛИСТОВ' in f.upper() for f in footers_raw.values())
        has_form2a = any('ИЗМ' in f.upper() and 'ЛИСТ' in f.upper() and 'PAGE' in f for f in footers_raw.values())
        check('ГОСТ 2.104', 'Рамка и основная надпись Форма 2 (СОДЕРЖАНИЕ)', has_form2,
              'найдена в футере' if has_form2 else 'не найдена Форма 2')
        check('ГОСТ 2.104', 'Рамка и основная надпись Форма 2а + поле PAGE', has_form2a,
              'найдена в футере' if has_form2a else 'не найдена Форма 2а / PAGE')
        stray_64 = any(re.search(r'<w:t>64</w:t>', f) for f in footers_raw.values())
        if stray_64:
            check('ГОСТ 2.104', 'Чистота штампов (нет мусора)', False, 'найден лишний текст <w:t>64</w:t> в footer.xml', warn=True)
        has_placeholders = any(ph in ' '.join(footers_raw.values()) for ph in ('И.О.Фамилия', '0000000', '«Название»'))
        if has_placeholders:
            check('ГОСТ 2.104', 'Заполнение штампа', False, 'в штампе остались шаблонные заглушки', warn=True)
    else:
        has_page_field = any('PAGE' in f for f in footers_raw.values())
        check('6.3.1', 'Поле PAGE в футере', has_page_field, f'футеров: {len(footers_raw)}')
        check('6.3.1', 'Номер страницы по центру', any('w:val="center"' in f for f in footers_raw.values()),
              'центрирован' if any('w:val="center"' in f for f in footers_raw.values()) else 'не центрирован', warn=True)

    # --- 4. Шрифт, кегль, интервал, отступ, выравнивание, подчёркивания, переносы ---
    fc, sc = Counter(), Counter()
    bad_line = bad_first = bad_jc = bad_color = underlined = first_person = straight_quotes = latin_unquoted = n_body = 0
    in_formula_where = False
    math_vars = {'D_next', 'D_last', 'D_cur', 'Delta', 'T', 'H', 'v(i)', 'v(i-1)', 'y(i)', 'y(i-1)', 'v_max', 'g', 'x', 'y', 'i', 'N'}

    def count_unquoted_latin(raw_text: str) -> int:
        # Убираем всё внутри «...» и '...' (одиночные символы вроде '^'), а также URL
        cleaned = re.sub(r'«[^»]*»', ' ', raw_text)
        cleaned = re.sub(r'https?://\S+', ' ', cleaned)
        cnt = 0
        for m_u in LATIN_UNQUOTED_TOKEN_RE.finditer(cleaned):
            tok = m_u.group(0).rstrip('.,;:!?)')
            if not tok or tok in math_vars:
                continue
            # Пропускаем одиночные переменные формул в тексте рядом с '=' / '<' / '>'
            if len(tok) == 1 and re.search(rf'(?:^|\s){re.escape(tok)}\s*[=<>+-]', raw_text):
                continue
            cnt += 1
        return cnt

    # Проверяем текст разделов до Списка источников + таблицы основной части
    lib_idx_early = app_idx
    for i, p in enumerate(paras):
        if not is_toc_para(p) and text_of(p).upper().startswith('СПИСОК ИСПОЛЬЗОВАННЫХ'):
            lib_idx_early = i
            break

    in_where_scan = False
    for p in paras[body_start:lib_idx_early]:
        txt = text_of(p)
        if not txt or is_toc_para(p):
            continue
        if txt.startswith('где '):
            in_where_scan = not txt.endswith('.')
            continue
        if in_where_scan:
            if txt.endswith('.'):
                in_where_scan = False
            continue
        latin_unquoted += count_unquoted_latin(txt)

    for p in main_paras:
        txt = text_of(p)
        if not txt:
            continue
        ep, er = effective_para_props(p, styles_info)
        # Проверка подчёркиваний и цвета во всех параграфах основной части
        if er.get('u') not in (None, 'none'):
            underlined += 1
        col = (er.get('color') or '000000').upper()
        if col not in ('000000', 'AUTO'):
            bad_color += 1

        # Экспликация формулы («где ...» и продолжения расшифровки до конца списка на «.»)
        if txt.startswith('где '):
            in_formula_where = not txt.endswith('.')
            continue
        if in_formula_where:
            if txt.endswith('.'):
                in_formula_where = False
            continue

        if len(txt) < 60 or txt.startswith(SKIP_BODY_PREFIXES) or (re.match(r'^\d+(?:\.\d+)*\s+\S', txt) and len(txt) < 110):
            continue
        ppr_el = p.find(qn('pPr'))
        sid = tval(ppr_el, 'pStyle') or ''
        if sid.upper().startswith('TOC'):
            continue
        has_num_pr = ppr_el is not None and ppr_el.find(qn('numPr')) is not None

        n_body += 1
        fc[er.get('font')] += 1
        sc[er.get('size')] += 1

        line = ep.get('line')
        if prof['line_spacing'] == 'single':
            if line not in (None, '240'):
                bad_line += 1
        else:
            if line != '360':
                bad_line += 1

        fl = ep.get('firstLine')
        if not has_num_pr and (fl is None or abs(fl - prof['first_line_tw']) > 25):
            bad_first += 1

        if prof['justify'] and ep.get('jc') != 'both':
            bad_jc += 1

        if '"' in txt:
            straight_quotes += 1
        if FIRST_PERSON_RE.search(txt):
            first_person += 1

    fname = fc.most_common(1)[0][0] if fc else styles_info['defaults']['rpr'].get('font')
    fsize = sc.most_common(1)[0][0] if sc else styles_info['defaults']['rpr'].get('size')
    n_body_safe = max(n_body, 1)

    check('6.1.1', 'Шрифт основного текста', (fname or '').lower() == prof['font'].lower(),
          f'{fname} (ожидается {prof["font"]})')
    check('6.1.1', 'Кегль основного текста', fsize is not None and fsize >= 12 and (not profile_key.startswith('mtek') or abs(fsize - 14) < 0.1),
          f'{fsize} пт (норма {prof["size_pt"]} пт)')
    check('6.1.1', 'Межстрочный интервал', bad_line == 0,
          f'отклонений: {bad_line} из {n_body_safe} ({prof["line_spacing"]})')
    check('6.1.1', f'Абзацный отступ {prof["first_line_cm"]} см', bad_first == 0,
          f'отклонений: {bad_first} из {n_body_safe}')
    check('6.1.1', 'Выравнивание по ширине', bad_jc == 0,
          f'не по ширине: {bad_jc} из {n_body_safe}')
    check('3.1 МТЭК', 'Запрет подчёркивания и цветного текста', underlined == 0 and bad_color == 0,
          f'подчёркнутых: {underlined}, цветных: {bad_color}', warn=(underlined == 0))
    check('3.2.1 МТЭК', 'Кавычки «ёлочки» (нет прямых "...")', straight_quotes == 0,
          f'абзацев с прямыми кавычками: {straight_quotes}', warn=True)
    check('3.2.1 МТЭК', 'Английские слова и аббревиатуры в кавычках «...»', latin_unquoted == 0,
          f'незакавыченной латиницы в тексте/таблицах: {latin_unquoted}')
    check('3.2.1 МТЭК', 'Изложение от 3-го лица (безлично)', first_person == 0,
          f'абзацев с 1-м лицом/обращением: {first_person}', warn=True)

    # Автопереносы в settings.xml
    if 'word/settings.xml' in z.namelist():
        sxml = ET.fromstring(z.read('word/settings.xml'))
        ah = sxml.find(qn('autoHyphenation'))
        ah_on = ah is not None and ah.get(W + 'val') not in ('0', 'false')
        check('3.2.1 МТЭК', 'Автоматический перенос слов отключён', not ah_on,
              'выключен' if not ah_on else 'autoHyphenation включён — отключить', warn=True)

    # --- 5. Структурные элементы и заголовки ---
    required_elems = ['СОДЕРЖАНИЕ', 'ВВЕДЕНИЕ', 'ЗАКЛЮЧЕНИЕ', 'СПИСОК']
    if prof['require_appendix']:
        required_elems.append('ПРИЛОЖЕНИЕ')

    for name in required_elems:
        if name == 'ПРИЛОЖЕНИЕ':
            matches = [(i, p) for i, p in enumerate(paras)
                       if not is_toc_para(p) and re.match(r'^ПРИЛОЖЕНИЕ\s+[А-ЯA-Z0-9](?:\s|$)', text_of(p).upper())]
        else:
            matches = [(i, p) for i, p in enumerate(paras) if not is_toc_para(p) and text_of(p).upper().startswith(name)]
        if not matches:
            check('4', f'Структурный элемент «{name}»', False, 'не найден')
            continue
        idx, p = matches[0]
        ep, _ = effective_para_props(p, styles_info)
        check('6.2.1', f'«{name}» по центру', ep.get('jc') == 'center', f'выравнивание: {ep.get("jc")}')
        # Новая страница: на самом абзаце, на предыдущем абзаце, или смена секции
        prev_p = paras[idx - 1] if idx > 0 else None
        prev_has_sect = prev_p is not None and prev_p.find('.//' + W + 'sectPr') is not None
        prev_has_br = prev_p is not None and any(b.get(W + 'type') == 'page' for b in prev_p.iter(W + 'br'))
        # Также проверим до 2 непустых/пустых абзацев назад на случай пустого абзаца с разрывом
        near_br = any(
            any(b.get(W + 'type') == 'page' for b in paras[k].iter(W + 'br')) or paras[k].find('.//' + W + 'sectPr') is not None
            for k in range(max(0, idx - 2), idx + 1)
        )
        brk = bool(ep.get('pageBreakBefore')) or prev_has_sect or prev_has_br or near_br
        check('6.2.1', f'«{name}» с новой страницы', brk,
              'разрыв найден' if brk else 'нет разрыва страницы перед элементом', warn=True)

    # Заголовки разделов и подразделов
    sec_cnt = sub_cnt = dot_headings = bad_hd_indent = bad_hd_bold = no_keep_next = orphan_body = 0
    for idx, p in enumerate(main_paras):
        txt = text_of(p)
        m = re.match(r'^(\d+(?:\.\d+){0,2})\s+(.+)$', txt)
        if not m or len(txt) > 120 or txt.endswith(';'):
            continue
        num = m.group(1)
        is_sec = '.' not in num
        if is_sec:
            sec_cnt += 1
            # Проверка: если сразу дальше идёт подраздел, нет ли постороннего текста до подраздела
            for k in range(idx + 1, min(len(main_paras), idx + 8)):
                nt = text_of(main_paras[k])
                if not nt:
                    continue
                if re.match(rf'^{re.escape(num)}\.1\s+', nt):
                    break
                if any(re.match(rf'^{re.escape(num)}\.\d+\s+', text_of(main_paras[j])) for j in range(k + 1, min(len(main_paras), k + 15))):
                    orphan_body += 1
                break
        else:
            sub_cnt += 1
        if txt.rstrip().endswith('.'):
            dot_headings += 1
        ep, er = effective_para_props(p, styles_info)
        fl = ep.get('firstLine')
        if fl is None or abs(fl - prof['first_line_tw']) > 25:
            bad_hd_indent += 1
        if bool(er.get('bold')) != prof['headings_bold']:
            bad_hd_bold += 1
        if not ep.get('keepNext'):
            no_keep_next += 1

    check('6.4.1', 'Разделы и подразделы', sec_cnt > 0,
          f'разделов: {sec_cnt}, подразделов: {sub_cnt}')
    check('6.2.3', 'Заголовки без точки в конце', dot_headings == 0,
          f'с точкой: {dot_headings}')
    check('6.2.3', 'Отступ у заголовков', bad_hd_indent == 0,
          f'неверный отступ: {bad_hd_indent}', warn=True)
    check('6.2.3', f'Начертание заголовков ({"полужирный" if prof["headings_bold"] else "обычное"})',
          bad_hd_bold == 0, f'отклонений: {bad_hd_bold}', warn=True)
    check('3.2.2 МТЭК', 'Защита от висячих заголовков (keepNext)', no_keep_next == 0,
          f'без keepNext: {no_keep_next}', warn=True)
    if orphan_body:
        check('3.2.2 МТЭК', 'Нет текста перед первым подразделом', False,
              f'найден текст до подраздела X.1 в {orphan_body} разделе(ах)', warn=True)

    # --- 6. Оглавление (TOC) ---
    docxml_str = z.read('word/document.xml').decode('utf-8', 'replace')
    has_toc = 'TOC \\' in docxml_str or 'TOC ' in docxml_str
    check('6.13', 'Автособираемое СОДЕРЖАНИЕ (поле TOC)', has_toc,
          'поле TOC найдено' if has_toc else 'поле TOC не найдено', warn=True)

    # --- 7. Таблицы, рисунки, ссылки на источники ---
    main_txt = ' '.join(text_of(p) for p in main_paras)
    tbl_caps = re.findall(r'(?:Таблица|Продолжение таблицы)\s+(\d+(?:\.\d+|[А-Я]\.\d+)?)\s*[–—-]?', main_txt)
    fig_caps = re.findall(r'Рисунок\s+(\d+(?:\.\d+|[А-Я]\.\d+)?)\s*[–—-]', main_txt)

    # Считаем таблицы только в основной части (до приложений, исключая невидимые таблицы формул)
    main_tbls = []
    passed_start = False
    for el in children:
        if el.tag == W + 'p':
            tu = text_of(el).upper()
            if body_start < len(paras) and el is paras[body_start]:
                passed_start = True
            if app_idx < len(paras) and el is paras[app_idx]:
                break
        elif el.tag == W + 'tbl' and passed_start:
            # Исключаем таблицы формул (1x3 без границ или вида ['', formula, '(N.M)'])
            bdr = el.find(qn('tblPr') + '/' + qn('tblBorders'))
            if bdr is not None and any(x.get(W + 'val') == 'none' for x in bdr):
                continue
            trs = el.findall(qn('tr'))
            if len(trs) == 1:
                tcs = trs[0].findall(qn('tc'))
                if len(tcs) == 3 and not text_of(tcs[0]) and re.match(r'^\(\d+(?:\.\d+|[А-Я]\.\d+)?\)$', text_of(tcs[2])):
                    continue
            main_tbls.append(el)

    check('6.6.3', 'Подписи таблиц', len(main_tbls) == 0 or len(tbl_caps) >= len(main_tbls),
          f'таблиц: {len(main_tbls)}, подписей/продолжений: {len(tbl_caps)}', warn=True)

    bad_num_col = small_rows = 0
    tbl_unquoted_latin = 0
    for tbl in main_tbls:
        trs = tbl.findall(qn('tr'))
        if trs:
            first_row_txt = ' '.join(text_of(tc) for tc in trs[0].findall(qn('tc'))).lower()
            if re.search(r'(№\s*п/?п|номер по порядку)', first_row_txt):
                bad_num_col += 1
        for tr in trs:
            for tc in tr.findall(qn('tc')):
                tbl_unquoted_latin += count_unquoted_latin(text_of(tc))
            trh = tr.find(qn('trPr') + '/' + qn('trHeight'))
            if trh is not None and trh.get(W + 'val') and int(trh.get(W + 'val')) < 440:
                small_rows += 1
    if main_tbls:
        check('3.2.6 МТЭК', 'В таблицах нет запрещённой графы «№ п/п»', bad_num_col == 0,
              f'таблиц с № п/п: {bad_num_col}', warn=True)
        check('3.2.6 МТЭК', 'Высота строк таблиц ≥ 8 мм', small_rows == 0,
              f'строк < 8 мм: {small_rows}' if small_rows else 'в норме', warn=True)
        check('3.2.6 МТЭК', 'Английские слова и методы в таблицах в кавычках «...»', tbl_unquoted_latin == 0,
              f'незакавыченной латиницы в таблицах: {tbl_unquoted_latin}')

    check('6.5.7', 'Подписи рисунков', len(fig_caps) > 0 or len(main_tbls) == 0,
          f'подписей «Рисунок N –»: {len(fig_caps)}', warn=True)

    # --- 8. Источники и ссылки [N] (только ДО приложений!) ---
    lib_start = app_idx
    for i, p in enumerate(paras):
        if not is_toc_para(p) and text_of(p).upper().startswith('СПИСОК ИСПОЛЬЗОВАННЫХ'):
            lib_start = i
            break
    src_count = 0
    for p in paras[lib_start + 1:app_idx]:
        txt = text_of(p)
        if not txt:
            continue
        ppr = p.find(qn('pPr'))
        if (ppr is not None and ppr.find(qn('numPr')) is not None) or re.match(r'^\d+\.\s+\S', txt):
            src_count += 1
    check('6.16', 'Список использованных источников', src_count > 0,
          f'записей: {src_count}', warn=True)

    body_before_lib = ' '.join(text_of(p) for p in paras[body_start:lib_start])
    refs = re.findall(r'\[(\d+(?:[-–,]\s*\d+)*)\]', body_before_lib)
    check('3.2.9 МТЭК', 'Ссылки [N] в основном тексте', len(refs) > 0,
          f'ссылок в тексте: {len(refs)} (по методичке МТЭК обязательны; у части руководителей допускается без них)', warn=True)

    # --- 9. Приложения ---
    colored_code = 0
    code_sizes = Counter()
    for i in range(app_idx, len(paras)):
        p = paras[i]
        t = text_of(p)
        m = re.match(r'^ПРИЛОЖЕНИЕ\s+([А-ЯA-Z])(?:\s|$)', t)
        if m:
            letter = m.group(1)
            check('6.17.4', f'Буква приложения «{letter}»', letter not in 'ЁЗЙОЧЪЫЬ', t[:40])
        elif i > app_idx + 2 and t:
            _, code_er = effective_para_props(p, styles_info)
            if code_er.get('size'):
                code_sizes[code_er['size']] += 1
            for r in p.iter(W + 'r'):
                c = r.find(qn('rPr') + '/' + qn('color'))
                if c is not None and (c.get(W + 'val') or '').upper() not in ('000000', 'AUTO', ''):
                    colored_code += 1
                    break
    if app_idx < len(paras):
        check('3.2.7 МТЭК', 'Листинг кода строго чёрным цветом', colored_code == 0,
              f'строк с цветной подсветкой: {colored_code}', warn=True)
        if code_sizes:
            main_csz = code_sizes.most_common(1)[0][0]
            check('3.2.7 МТЭК', 'Кегль листинга (14 пт, для большого кода 12 пт)',
                  main_csz >= 12, f'основной кегль: {main_csz} пт (рекомендуется 14 пт или 12 пт для большого кода)',
                  warn=True)

    # Проверка длинных ИИ-тире '—' (U+2014) по телу, таблицам и источникам
    em_dash_cnt = (
        sum(text_of(p).count('\u2014') for p in paras[body_start:app_idx] if not is_toc_para(p))
        + sum(text_of(tc).count('\u2014') for tbl in main_tbls for tc in tbl.iter(W + 'tc'))
    )
    check('3.2.1 МТЭК', 'Отсутствие длинных ИИ-тире «—» (U+2014)', em_dash_cnt == 0,
          f'длинных тире «—» (U+2014): {em_dash_cnt}' + (' (заменить на «–» или перестроить фразу)' if em_dash_cnt else ''))

    # --- 10. Гигиена кодировки и естественность стиля (humanizer-ru) ---
    if _lint_style is not None and getattr(_lint_style, 'RULES_PATH', None) and Path(_lint_style.RULES_PATH).exists():
        rules = _lint_style.load_rules(_lint_style.RULES_PATH)

        # Техническая чистота по всему тексту (омоглифы, невидимые символы, мусор чата)
        hygiene_parts = []
        for p in paras[body_start:app_idx]:
            t = text_of(p)
            if t and not is_toc_para(p):
                hygiene_parts.append(t)
        for tbl in main_tbls:
            for tc in tbl.iter(W + 'tc'):
                t = text_of(tc)
                if t:
                    hygiene_parts.append(t)
        h_rep = _lint_style.lint('\n'.join(hygiene_parts), rules)
        mixed_cnt = int(h_rep['metrics']['mixed_script']['value'] or 0)
        inv_cnt = int(h_rep['metrics']['invisible']['value'] or 0)
        paste_hits = [h for h in h_rep['hits'] if h.get('sign') == 0]
        hygiene_ok = (mixed_cnt == 0 and inv_cnt == 0 and not paste_hits)
        if hygiene_ok:
            hygiene_detail = 'смешанных скриптов, невидимых символов и следов чата не найдено'
        else:
            probs = []
            if mixed_cnt:
                ex = ', '.join(f'«{e["text"]}»' for e in h_rep['metrics']['mixed_script'].get('examples', [])[:3])
                probs.append(f'кириллица+латиница: {mixed_cnt}' + (f' ({ex})' if ex else ''))
            if inv_cnt:
                probs.append(f'невидимых символов: {inv_cnt}')
            if paste_hits:
                probs.append('мусор вставки/чата: ' + ', '.join(h['name'] for h in paste_hits[:2]))
            hygiene_detail = '; '.join(probs)
        check('3.2.1 МТЭК', 'Чистота кодировки (нет букв-двойников и невидимых символов)',
              hygiene_ok, hygiene_detail, warn=True)

        # Оценка ИИ-клише и ритма на прозе от Введения до Заключения/Списка источников
        prose_chunks = []
        in_where_style = False
        for p in paras[body_start:lib_idx_early]:
            txt = text_of(p)
            if not txt or is_toc_para(p):
                continue
            if txt.startswith('где '):
                in_where_style = not txt.endswith('.')
                continue
            if in_where_style:
                if txt.endswith('.'):
                    in_where_style = False
                continue
            if txt.startswith(SKIP_BODY_PREFIXES) or (re.match(r'^\d+(?:\.\d+)*\s+\S', txt) and len(txt) < 110):
                continue
            prose_chunks.append(txt)

        if prose_chunks:
            s_rep = _lint_style.lint('\n\n'.join(prose_chunks), rules)
            hard_hits = [h for h in s_rep['hits'] if not h.get('soft') and h.get('sign') != 0]
            soft_hits = [h for h in s_rep['hits'] if h.get('soft')]
            over_metrics = [
                mt['name']
                for k in ('nominal_chain', 'nom_to_verb', 'sentence_cv', 'paragraph_cv', 'same_opener_share')
                if (mt := s_rep['metrics'].get(k)) and mt.get('over')
            ]
            style_ok = (not hard_hits and s_rep['score'] <= 2.5 and not over_metrics)
            notes = []
            if hard_hits:
                notes.append('ИИ-штампы: ' + ', '.join(
                    f'{h["name"]} ({h["count"]})' for h in hard_hits[:4]
                ))
            if soft_hits:
                notes.append('мягкие/канцелярит: ' + ', '.join(
                    f'{h["name"]} ({h["count"]})' for h in soft_hits[:3]
                ))
            if over_metrics:
                notes.append('метрики: ' + ', '.join(over_metrics[:3]))
            style_detail = f"балл {s_rep['score']:.1f} ({s_rep['level']}; слов: {s_rep['words']})"
            if notes:
                style_detail += ' — ' + '; '.join(notes)
            check('3.2.1 МТЭК', 'Живой академический стиль (humanizer-ru)',
                  style_ok, style_detail, warn=True)

    return profile_key, report


def main():
    ap = argparse.ArgumentParser(description='Аудит .docx по ГОСТ 7.32-2017 (РБ) и профилю МТЭК')
    ap.add_argument('path', help='Путь к .docx файлу')
    ap.add_argument('--profile', default='auto', choices=['auto', 'mtek-kp', 'mtek-kr', 'gost'])
    ap.add_argument('--json', action='store_true')
    a = ap.parse_args()
    try:
        prof_key, report = audit(a.path, a.profile)
    except Exception as e:
        print(f'Ошибка чтения {a.path}: {e}', file=sys.stderr)
        sys.exit(2)

    if a.json:
        print(json.dumps({'profile': prof_key, 'checks': report}, ensure_ascii=False, indent=1))
        return

    print(f'Профиль: {PROFILES[prof_key]["label"]}\n')
    for r in report:
        mark = {'OK': '[ OK ]', 'FAIL': '[FAIL]', 'WARN': '[WARN]'}[r['status']]
        print(f"{mark} {r['clause']:10s} {r['name']}: {r['detail']}")
    ok = sum(1 for r in report if r['status'] == 'OK')
    fails = sum(1 for r in report if r['status'] == 'FAIL')
    warns = sum(1 for r in report if r['status'] == 'WARN')
    print(f'\nИтого: {ok} OK, {fails} FAIL, {warns} WARN')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
