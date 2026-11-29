#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fix_mtek_docx.py — автоисправление оформления существующего .docx под профиль МТЭК / ГОСТ 7.32-2017.

Использование:
  python3 fix_mtek_docx.py "Работа.docx" --profile mtek-kp --out "Работа_fixed.docx"
  python3 fix_mtek_docx.py "Работа.docx" --apply-frames --doc-code "КП.504061202.0000000.ПЗ-26" --author "И.О.Фамилия" --supervisor "И.О.Фамилия" --topic-stamp "Программное средство «Название»"
"""

import argparse
import io
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path

import docx
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt, RGBColor
from lxml import etree

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from mtek_common import (  # noqa: E402
    PROFILES,
    R_NS,
    W,
    configure_styles_xml,
    load_kp_template_footers,
    make_field_runs,
    mm_to_twips,
    normalize_quotes_ru,
    update_kp_stamps,
    update_settings_xml,
)

STRUCTURAL_RE = re.compile(
    r'^(СОДЕРЖАНИЕ|ВВЕДЕНИЕ|ЗАКЛЮЧЕНИЕ|ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ|ПЕРЕЧЕНЬ УСЛОВНЫХ ОБОЗНАЧЕНИЙ.*|СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ|ПРИЛОЖЕНИЕ\s+[А-ЯA-Z0-9]+)\.?$',
    re.IGNORECASE,
)
APP_KIND_RE = re.compile(r'^\((обязательное|справочное|рекомендуемое)\)\.?$', re.IGNORECASE)
HEADING_NUM_RE = re.compile(r'^(\d+(?:\.\d+){0,2})\s+(.+)$')
FIG_CAP_RE = re.compile(r'^(Рисунок\s+\d+(?:\.\d+|[А-Я]\.\d+)?\s*[–—-])\s*(.+)$')
TBL_CAP_RE = re.compile(r'^((?:Таблица|Продолжение таблицы)\s+\d+(?:\.\d+|[А-Я]\.\d+)?(?:\s*[–—-])?)\s*(.*)$')


def _p_text(p_el) -> str:
    return ''.join(t.text or '' for t in p_el.iter(W + 't')).strip()


def _get_or_add(parent, qtag: str):
    el = parent.find(qtag)
    return el if el is not None else etree.SubElement(parent, qtag)


def _set_p_props(p_el, jc=None, first_line=None, left=None, line_tw=None,
                 keep_next=None, keep_lines=None, page_break_before=None):
    ppr = p_el.find(W + 'pPr')
    if ppr is None:
        ppr = etree.Element(W + 'pPr')
        p_el.insert(0, ppr)

    if jc is not None:
        _get_or_add(ppr, W + 'jc').set(W + 'val', jc)

    if first_line is not None or left is not None:
        ind = _get_or_add(ppr, W + 'ind')
        if first_line is not None:
            ind.set(W + 'firstLine', str(first_line))
        if left is not None:
            ind.set(W + 'left', str(left))

    if line_tw is not None:
        sp = _get_or_add(ppr, W + 'spacing')
        sp.set(W + 'before', '0')
        sp.set(W + 'after', '0')
        sp.set(W + 'line', str(line_tw))
        sp.set(W + 'lineRule', 'auto')

    if keep_next:
        _get_or_add(ppr, W + 'keepNext')
    if keep_lines:
        _get_or_add(ppr, W + 'keepLines')
    if page_break_before:
        _get_or_add(ppr, W + 'pageBreakBefore')
    _get_or_add(ppr, W + 'widowControl')
    _get_or_add(ppr, W + 'suppressAutoHyphens')


def _clean_runs(p_el, font='Times New Roman', size_half=28, bold=False, force_size=False):
    for r in p_el.iter(W + 'r'):
        rpr = r.find(W + 'rPr')
        if rpr is None:
            rpr = etree.Element(W + 'rPr')
            r.insert(0, rpr)
        rf = _get_or_add(rpr, W + 'rFonts')
        for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
            rf.set(W + a, font)
        c = _get_or_add(rpr, W + 'color')
        c.set(W + 'val', '000000')
        for attr in list(c.attrib):
            if attr != W + 'val':
                del c.attrib[attr]
        u = rpr.find(W + 'u')
        if u is not None:
            u.set(W + 'val', 'none')
        if bold is not None:
            for btag in ('b', 'bCs'):
                _get_or_add(rpr, W + btag).set(W + 'val', '1' if bold else '0')
        if force_size:
            for stag in ('sz', 'szCs'):
                _get_or_add(rpr, W + stag).set(W + 'val', str(size_half))


def _strip_trailing_dot(p_el):
    ts = list(p_el.iter(W + 't'))
    for t in reversed(ts):
        if t.text and t.text.strip():
            t.text = re.sub(r'\.\s*$', '', t.text)
            break


def _normalize_p_quotes(p_el):
    # Не трогаем поля (TOC / PAGE / HYPERLINK instrText)
    if p_el.find('.//' + W + 'instrText') is not None:
        return
    for t in p_el.iter(W + 't'):
        if t.text and '"' in t.text:
            t.text = normalize_quotes_ru(t.text)


def _fix_table(tbl_el, font='Times New Roman'):
    tblPr = tbl_el.find(W + 'tblPr')
    if tblPr is None:
        tblPr = etree.Element(W + 'tblPr')
        tbl_el.insert(0, tblPr)
    borders = tblPr.find(W + 'tblBorders')
    if borders is None:
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '</w:tblBorders>'
        )
        tblPr.append(borders)
    trs = tbl_el.findall(W + 'tr')
    for r_i, tr in enumerate(trs):
        trPr = _get_or_add(tr, W + 'trPr')
        _get_or_add(trPr, W + 'cantSplit')
        if r_i == 0:
            _get_or_add(trPr, W + 'tblHeader')
        trh = trPr.find(W + 'trHeight')
        if trh is None:
            trh = etree.SubElement(trPr, W + 'trHeight')
            trh.set(W + 'val', '454')
            trh.set(W + 'hRule', 'atLeast')
        else:
            cur = int(trh.get(W + 'val', '0') or '0')
            if cur < 454:
                trh.set(W + 'val', '454')
        for tc in tr.findall(W + 'tc'):
            for p in tc.findall(W + 'p'):
                _clean_runs(p, font=font, bold=None, force_size=False)
                _set_p_props(p, first_line=0, line_tw='240')


def _ensure_two_sections(doc, prof: dict, start_page: int):
    """Гарантирует наличие отдельной секции титульного листа и секции основного текста."""
    if len(doc.sections) == 1:
        # Ищем первый абзац СОДЕРЖАНИЕ или ВВЕДЕНИЕ, чтобы вставить разрыв секции перед ним
        target_p = None
        for p in doc.paragraphs:
            txt = p.text.strip().upper()
            if txt.startswith('СОДЕРЖАНИЕ') or txt.startswith('ВВЕДЕНИЕ'):
                target_p = p
                break
        if target_p is not None:
            # Вставляем sectPr в предыдущий абзац (конец титула)
            idx = list(doc.element.body).index(target_p._p)
            if idx > 0:
                prev_el = doc.element.body[idx - 1]
                if prev_el.tag == W + 'p':
                    ppr = prev_el.find(qn('w:pPr'))
                    if ppr is None:
                        ppr = OxmlElement('w:pPr')
                        prev_el.insert(0, ppr)
                    if ppr.find(qn('w:sectPr')) is None:
                        ppr.append(OxmlElement('w:sectPr'))

    for i, sec in enumerate(doc.sections):
        sec.page_width = Mm(210)
        sec.page_height = Mm(297)
        sec.left_margin = Mm(prof['left_mm'])
        sec.right_margin = Mm(prof['right_mm'])
        sec.top_margin = Mm(prof['top_mm'])
        sec.bottom_margin = Mm(prof['title_bottom_mm'] if (i == 0 and 'title_bottom_mm' in prof) else prof['bottom_mm'])
        sec.header_distance = Mm(5 if i == 0 else 10)
        sec.footer_distance = Mm(10)
        sec.different_first_page_header_footer = True
        if i > 0:
            sec.footer.is_linked_to_previous = False
            sec.first_page_footer.is_linked_to_previous = False
            pg = sec._sectPr.find(qn('w:pgNumType'))
            if pg is None:
                pg = OxmlElement('w:pgNumType')
                sec._sectPr.append(pg)
            pg.set(qn('w:start'), str(start_page))
        # Гарантируем создание footer parts
        _ = sec.footer.paragraphs[0]
        _ = sec.first_page_footer.paragraphs[0]
        if i > 0 and not prof['frames']:
            for ftr in (sec.first_page_footer, sec.footer):
                fp = ftr.paragraphs[0]
                fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                fp.paragraph_format.first_line_indent = Cm(0)
                rpr = parse_xml(
                    f'<w:rPr {nsdecls("w")}><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>'
                )
                make_field_runs(fp._p, 'PAGE', str(start_page), rpr)


def _extract_title_metadata(children, limit_idx: int) -> dict:
    """Извлекает код, тему, автора и руководителя с титульного листа."""
    meta = {}
    for el in children[:limit_idx]:
        if el.tag != W + 'p':
            continue
        t = _p_text(el)
        if not t:
            continue
        if re.match(r'^(КП|КР|ДП)\.\S+', t):
            meta['doc_code'] = t
        elif 'Руководитель' in t:
            m = re.search(r'Руководитель[:\s\t]+(.+)$', t)
            if m:
                meta['supervisor'] = m.group(1).strip()
        elif 'Разработчик' in t:
            m = re.search(r'Разработчик[:\s\t]+(.+)$', t)
            if m:
                meta['author'] = m.group(1).strip()
        elif '«' in t and 'МОЛОДЕЧНЕНСК' not in t.upper() and 'УЧРЕЖДЕНИЕ' not in t.upper() and 'УЧЕБНЫЙ ПРЕДМЕТ' not in t.upper():
            meta.setdefault('topic_stamp', t[:1].upper() + t[1:].lower() if t.isupper() else t)
    return meta


def fix_docx(
    in_path: str,
    out_path: str,
    profile_key: str = 'mtek-kp',
    apply_frames: bool | None = None,
    doc_code: str | None = None,
    author_short: str | None = None,
    supervisor_short: str | None = None,
    topic_stamp: str | None = None,
    start_page: int = 2,
    total_pages: int | None = None,
):
    prof = PROFILES[profile_key]
    doc = docx.Document(in_path)
    _ensure_two_sections(doc, prof, start_page)

    body = doc.element.body
    children = list(body)

    # Определяем границы: титул (до СОДЕРЖАНИЕ/ВВЕДЕНИЕ) и приложения (после ПРИЛОЖЕНИЕ)
    toc_idx = None
    content_start_idx = None
    app_start_idx = len(children)
    for i, el in enumerate(children):
        if el.tag != W + 'p':
            continue
        if el.find('.//' + W + 'instrText') is not None and 'PAGEREF' in ''.join(x.text or '' for x in el.iter(W + 'instrText')):
            continue
        t = _p_text(el).upper()
        if toc_idx is None and t.startswith('СОДЕРЖАНИЕ'):
            toc_idx = i
        if content_start_idx is None and (t.startswith('ВВЕДЕНИЕ') or re.match(r'^1\s+\S', t)):
            content_start_idx = i
        if re.match(r'^ПРИЛОЖЕНИЕ\s+[А-ЯA-Z0-9]+', t):
            app_start_idx = min(app_start_idx, i)

    if content_start_idx is None:
        content_start_idx = toc_idx if toc_idx is not None else 0

    in_toc = False
    in_listing = False
    for i, el in enumerate(children):
        if el.tag == W + 'tbl':
            _fix_table(el, font=prof['font'])
            continue
        if el.tag != W + 'p':
            continue

        txt = _p_text(el)
        if not txt:
            continue

        # Пропускаем блоки внутри поля TOC
        if el.find('.//' + W + 'instrText') is not None and 'TOC' in ''.join(x.text or '' for x in el.iter(W + 'instrText')):
            in_toc = True
            _clean_runs(el, font=prof['font'], size_half=int(prof['size_pt'] * 2), bold=False, force_size=True)
            continue

        # Титульный лист
        if i < (toc_idx if toc_idx is not None else content_start_idx):
            _clean_runs(el, font=prof['font'], size_half=28, bold=False, force_size=True)
            if not ('Руководитель' in txt or 'Разработчик' in txt or '\t' in txt):
                _set_p_props(el, jc='center', first_line=0, line_tw='240')
            else:
                _set_p_props(el, first_line=0, line_tw='240')
            continue

        # Структурные заголовки
        if STRUCTURAL_RE.match(txt):
            in_toc = txt.upper().startswith('СОДЕРЖАНИЕ')
            if i >= app_start_idx:
                in_listing = False
            _strip_trailing_dot(el)
            has_near_br = any(
                children[k].tag == W + 'p' and (
                    any(b.get(W + 'type') == 'page' for b in children[k].iter(W + 'br'))
                    or children[k].find('.//' + W + 'sectPr') is not None
                )
                for k in range(max(0, i - 2), i + 1)
            )
            need_pb = (not in_toc) and (not has_near_br)
            _set_p_props(el, jc='center', first_line=0, left=0, line_tw=prof['line_tw'],
                         keep_next=True, page_break_before=need_pb)
            _clean_runs(el, font=prof['font'], size_half=28, bold=prof['headings_bold'] if not in_toc else False, force_size=True)
            continue

        # Внутри оглавления (обычные строки TOC)
        ppr = el.find(W + 'pPr')
        st_el = ppr.find(W + 'pStyle') if ppr is not None else None
        st_val = st_el.get(W + 'val', '') if st_el is not None else ''
        if in_toc and (st_val.startswith('TOC') or el.find('.//' + W + 'fldChar') is not None or '\t' in txt):
            _clean_runs(el, font=prof['font'], size_half=28, bold=False, force_size=True)
            if el.find('.//' + W + 'fldChar') is not None and any(fc.get(W + 'fldCharType') == 'end' for fc in el.iter(W + 'fldChar')):
                in_toc = False
            continue
        in_toc = False

        # Приложения: подзаголовок степени обязательности и название
        if i >= app_start_idx:
            if APP_KIND_RE.match(txt) or (i - app_start_idx <= 3 and len(txt) < 80 and not txt.endswith(';')):
                _strip_trailing_dot(el)
                _set_p_props(el, jc='center', first_line=0, left=0, line_tw='240', keep_next=True)
                _clean_runs(el, font=prof['font'], size_half=28, bold=False, force_size=True)
                in_listing = True
                continue
            if in_listing:
                # Листинг программы: TNR 11-12 пт, чёрный, слева, без отступа, одинарный
                _set_p_props(el, jc='left', first_line=0, left=0, line_tw='240')
                _clean_runs(el, font=prof['font'], size_half=22, bold=False, force_size=False)
                continue

        # Подписи рисунков и таблиц
        if FIG_CAP_RE.match(txt):
            _strip_trailing_dot(el)
            _normalize_p_quotes(el)
            _set_p_props(el, jc='center', first_line=0, left=0, line_tw='240')
            _clean_runs(el, font=prof['font'], size_half=28, bold=False, force_size=True)
            continue
        if TBL_CAP_RE.match(txt):
            _strip_trailing_dot(el)
            _normalize_p_quotes(el)
            _set_p_props(el, jc='left', first_line=0, left=0, line_tw='240', keep_next=True)
            _clean_runs(el, font=prof['font'], size_half=28, bold=False, force_size=True)
            continue

        # Заголовки разделов / подразделов / пунктов (начинаются с цифры и пробела, не слишком длинные, не заканчиваются ; )
        m_hd = HEADING_NUM_RE.match(txt)
        if m_hd and len(txt) < 120 and not txt.endswith(';'):
            _strip_trailing_dot(el)
            _normalize_p_quotes(el)
            is_top = '.' not in m_hd.group(1)
            has_near_br = any(
                children[k].tag == W + 'p' and any(b.get(W + 'type') == 'page' for b in children[k].iter(W + 'br'))
                for k in range(max(0, i - 2), i + 1)
            ) if is_top else True
            _set_p_props(el, jc='left', first_line=prof['first_line_tw'], left=0,
                         line_tw=prof['line_tw'], keep_next=True, keep_lines=True,
                         page_break_before=(is_top and not has_near_br))
            _clean_runs(el, font=prof['font'], size_half=28, bold=prof['headings_bold'], force_size=True)
            continue

        # Обычный текст и перечисления
        has_img = el.find('.//' + W + 'drawing') is not None or el.find('.//' + W + 'pict') is not None
        if has_img and len(txt) < 5:
            _set_p_props(el, jc='center', first_line=0, keep_next=True)
            continue

        _normalize_p_quotes(el)
        _set_p_props(el, jc='both', first_line=prof['first_line_tw'], left=0, line_tw=prof['line_tw'])
        _clean_runs(el, font=prof['font'], size_half=28, bold=False, force_size=True)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    # Проверяем, есть ли уже штампы ГОСТ 2.104-2006 в исходном документе
    has_existing_stamps = False
    with zipfile.ZipFile(in_path) as zin_orig:
        for fn in zin_orig.namelist():
            if 'footer' in fn:
                ftxt = zin_orig.read(fn).decode('utf-8', 'replace')
                if 'Изм' in ftxt and 'Лист' in ftxt:
                    has_existing_stamps = True
                    break

    want_frames = prof['frames'] if apply_frames is None else apply_frames
    explicit_stamp_args = any(x is not None for x in (doc_code, author_short, supervisor_short, topic_stamp, total_pages))
    replace_footers = want_frames and (not has_existing_stamps or apply_frames or explicit_stamp_args)

    f1 = f2 = f3 = None
    if replace_footers:
        title_end = toc_idx if toc_idx is not None else content_start_idx
        meta = _extract_title_metadata(children, title_end)
        f1_raw, f2, f3_raw = load_kp_template_footers()
        f1, f3 = update_kp_stamps(
            f1_raw, f3_raw,
            doc_code=doc_code or meta.get('doc_code') or 'КП.504061202.0000000.ПЗ-26',
            author_short=author_short or meta.get('author') or 'И.О.Фамилия',
            supervisor_short=supervisor_short or meta.get('supervisor') or 'И.О.Фамилия',
            topic_stamp=topic_stamp or meta.get('topic_stamp') or 'Программное средство',
            start_page=start_page,
            total_pages=total_pages,
        )

    with zipfile.ZipFile(buf, 'r') as zin, zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        repl = {'word/styles.xml': configure_styles_xml(zin.read('word/styles.xml'), profile_key)}
        if 'word/settings.xml' in zin.namelist():
            repl['word/settings.xml'] = update_settings_xml(zin.read('word/settings.xml'))
        if replace_footers:
            rels = etree.fromstring(zin.read('word/_rels/document.xml.rels'))
            rmap = {r.get('Id'): r.get('Target') for r in rels}
            dxml = etree.fromstring(zin.read('word/document.xml'))
            sects = list(dxml.iter(W + 'sectPr'))
            fmap = {}
            for si, s in enumerate(sects):
                for fr in s.findall(W + 'footerReference'):
                    fmap[(si, fr.get(W + 'type'))] = 'word/' + rmap[fr.get(R_NS + 'id')]
            if (0, 'default') in fmap:
                repl[fmap[(0, 'default')]] = f1
            if (0, 'first') in fmap:
                repl[fmap[(0, 'first')]] = f2
            if (1, 'first') in fmap:
                repl[fmap[(1, 'first')]] = f3
            if (1, 'default') in fmap:
                repl[fmap[(1, 'default')]] = f1
        for item in zin.infolist():
            zout.writestr(item, repl.get(item.filename, zin.read(item.filename)))
    print(f'Исправленный документ сохранён: {out_path}')


def main():
    ap = argparse.ArgumentParser(description='Автоисправление .docx под профиль МТЭК / ГОСТ 7.32-2017')
    ap.add_argument('path', help='Входной .docx')
    ap.add_argument('--out', help='Выходной .docx (по умолчанию <имя>_fixed.docx)')
    ap.add_argument('--in-place', action='store_true', help='Перезаписать исходный файл (с бэкапом .bak)')
    ap.add_argument('--profile', default='mtek-kp', choices=list(PROFILES.keys()))
    ap.add_argument('--apply-frames', action='store_true', default=None, help='Принудительно наложить рамки и штампы МТЭК')
    ap.add_argument('--doc-code', help='Обозначение документа для штампа')
    ap.add_argument('--author', help='Разработчик (И.О.Фамилия) для штампа')
    ap.add_argument('--supervisor', help='Руководитель (И.О.Фамилия) для штампа')
    ap.add_argument('--topic-stamp', help='Название темы для основной надписи Форма 2')
    ap.add_argument('--start-page', type=int, default=2, help='Начальный номер страницы после титула (2 или 3)')
    ap.add_argument('--total-pages', type=int, default=None, help='Явное число листов в Форме 2 (если не задано — NUMPAGES)')
    a = ap.parse_args()

    in_p = Path(a.path)
    if a.in_place:
        shutil.copy2(in_p, str(in_p) + '.bak')
        out_p = str(in_p)
    else:
        out_p = a.out or str(in_p.with_name(f'{in_p.stem}_fixed{in_p.suffix}'))

    fix_docx(
        str(in_p), out_p,
        profile_key=a.profile,
        apply_frames=a.apply_frames,
        doc_code=a.doc_code,
        author_short=a.author,
        supervisor_short=a.supervisor,
        topic_stamp=a.topic_stamp,
        start_page=a.start_page,
        total_pages=a.total_pages,
    )


if __name__ == '__main__':
    main()
