#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_mtek_docx.py — генератор курсовых проектов и работ (.docx) по профилю МТЭК / ГОСТ 7.32-2017.

Использование:
  python3 build_mtek_docx.py --spec work.json --out "ПЗ_Курсовая.docx"
  python3 build_mtek_docx.py --init-spec work.json
  python3 build_mtek_docx.py --skeleton --profile mtek-kp --title "ПРОГРАММНОЕ СРЕДСТВО «ПРИМЕР»" --out "Шаблон.docx"
"""

import argparse
import io
import json
import os
import sys
import zipfile
from pathlib import Path

import docx
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt, RGBColor, Twips
from lxml import etree

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from mtek_common import (  # noqa: E402
    PROFILES,
    R_NS,
    W,
    XML_SPACE,
    add_mtek_numbering,
    configure_styles_xml,
    load_kp_template_footers,
    make_field_runs,
    normalize_quotes_ru,
    strip_ai_em_dashes,
    update_kp_stamps,
    update_settings_xml,
)


def _set_run_font(run, font_name='Times New Roman', size_pt=14, bold=False, italic=False):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.underline = False
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.insert(0, rfonts)
    for attr in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rfonts.set(qn(attr), font_name)


def _add_p(doc, text='', style=None, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=1.5,
           left_cm=0.0, size_pt=14, bold=False, keep_next=False, page_break=False,
           normalize_quotes=True, line_spacing: float | None = None):
    p = doc.add_paragraph(style=style)
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(first_line_cm)
    pf.left_indent = Cm(left_cm)
    pf.right_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    pf.keep_with_next = keep_next
    pf.widow_control = True
    if page_break:
        pf.page_break_before = True
    if text:
        clean_text = normalize_quotes_ru(text) if normalize_quotes else text
        if normalize_quotes:
            clean_text = strip_ai_em_dashes(clean_text)
        r = p.add_run(clean_text)
        _set_run_font(r, size_pt=size_pt, bold=bold)
    return p


def _attach_num_pr(p, num_id: int, ilvl: int = 0):
    ppr = p._p.get_or_add_pPr()
    old = ppr.find(qn('w:numPr'))
    if old is not None:
        ppr.remove(old)
    np = OxmlElement('w:numPr')
    il = OxmlElement('w:ilvl')
    il.set(qn('w:val'), str(ilvl))
    ni = OxmlElement('w:numId')
    ni.set(qn('w:val'), str(num_id))
    np.append(il)
    np.append(ni)
    ppr.append(np)


def _add_blank(doc, count=1, line_spacing: float | None = 1.0, keep_next: bool = False):
    for _ in range(count):
        _add_p(doc, '', align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0,
               keep_next=keep_next, line_spacing=line_spacing)


def _add_tc_field(p, title: str, level: int = 1):
    """Добавляет скрытое поле TC для корректного отображения в автооглавлении (TOC \\f)."""
    r1 = p.add_run()
    fld1 = OxmlElement('w:fldChar')
    fld1.set(qn('w:fldCharType'), 'begin')
    r1._r.append(fld1)

    r2 = p.add_run()
    it = OxmlElement('w:instrText')
    it.set(XML_SPACE, 'preserve')
    safe_title = title.replace('"', '\\"')
    it.text = f' TC "{safe_title}" \\l {level} '
    r2._r.append(it)

    r3 = p.add_run()
    fld3 = OxmlElement('w:fldChar')
    fld3.set(qn('w:fldCharType'), 'end')
    r3._r.append(fld3)


def _add_structural_heading(doc, text: str, toc_title: str | None = None, page_break: bool = True, bold: bool = False):
    p = _add_p(
        doc, text.upper(), style='Heading 1',
        align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0,
        bold=bold, keep_next=True, page_break=page_break, normalize_quotes=False,
    )
    if toc_title and toc_title != text.upper():
        # Сбрасываем outlineLvl у этого абзаца, если хотим, чтобы в TOC попал именно TC-текст
        ppr = p._p.get_or_add_pPr()
        ol = OxmlElement('w:outlineLvl')
        ol.set(qn('w:val'), '9')
        ppr.append(ol)
        _add_tc_field(p, toc_title, 1)
    return p


def _set_pstyle_id(p, style_id: str):
    ppr = p._p.get_or_add_pPr()
    old = ppr.find(qn('w:pStyle'))
    if old is not None:
        ppr.remove(old)
    ps = OxmlElement('w:pStyle')
    ps.set(qn('w:val'), style_id)
    ppr.insert(0, ps)


def _add_toc_block(doc, spec: dict, prof: dict):
    """Вставляет заголовок СОДЕРЖАНИЕ и настоящее поле TOC с отточием и предварительными строками."""
    _add_p(
        doc, 'СОДЕРЖАНИЕ', align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0, bold=False, keep_next=True, normalize_quotes=False,
    )
    _add_blank(doc, 1)

    # Предварительные записи содержания (показываются сразу; при F9 / updateToc обновляются реальными страницами)
    toc_entries = []
    if spec.get('introduction') is not None:
        toc_entries.append((1, 'Введение'))
    if spec.get('abbreviations'):
        toc_entries.append((1, 'Обозначения и сокращения'))
    for sec in spec.get('sections', []):
        toc_entries.append((1, sec['title'].rstrip('.')))
        for sub in sec.get('subsections', []):
            toc_entries.append((2, sub['title'].rstrip('.')))
            for sub3 in sub.get('subsubsections', []):
                toc_entries.append((3, sub3['title'].rstrip('.')))
    if spec.get('conclusion') is not None:
        toc_entries.append((1, 'Заключение'))
    if spec.get('sources') is not None:
        toc_entries.append((1, 'Список использованных источников'))
    for app in spec.get('appendices', []):
        toc_entries.append((1, f"Приложение {app['letter']}. {app['title'].rstrip('.')}"))

    p_first = doc.add_paragraph()
    _set_pstyle_id(p_first, 'TOC1')
    p_first.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_first.paragraph_format.first_line_indent = Cm(0)
    p_first.paragraph_format.tab_stops.add_tab_stop(
        Pt(prof['toc_tab_tw'] / 20.0), WD_TAB_ALIGNMENT.RIGHT, docx.enum.text.WD_TAB_LEADER.DOTS
    )
    # Начало поля TOC
    r_b = p_first.add_run()
    fc_b = OxmlElement('w:fldChar')
    fc_b.set(qn('w:fldCharType'), 'begin')
    r_b._r.append(fc_b)
    r_i = p_first.add_run()
    it = OxmlElement('w:instrText')
    it.set(XML_SPACE, 'preserve')
    it.text = ' TOC \\o "1-3" \\f \\h \\z \\u '
    r_i._r.append(it)
    r_s = p_first.add_run()
    fc_s = OxmlElement('w:fldChar')
    fc_s.set(qn('w:fldCharType'), 'separate')
    r_s._r.append(fc_s)

    if not toc_entries:
        toc_entries = [(1, 'Введение'), (1, '1 Постановка задачи'), (1, 'Заключение')]

    for idx, (lvl, title) in enumerate(toc_entries):
        if idx == 0:
            p = p_first
        else:
            p = doc.add_paragraph()
            _set_pstyle_id(p, f'TOC{lvl}')
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(prof['first_line_cm'] * (lvl - 1))
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.tab_stops.add_tab_stop(
            Pt(prof['toc_tab_tw'] / 20.0), WD_TAB_ALIGNMENT.RIGHT, docx.enum.text.WD_TAB_LEADER.DOTS
        )
        r = p.add_run(f'{title}\t—')
        _set_run_font(r, size_pt=prof['size_pt'])

    r_e = p.add_run()
    fc_e = OxmlElement('w:fldChar')
    fc_e.set(qn('w:fldCharType'), 'end')
    r_e._r.append(fc_e)


def _configure_section(sec, prof: dict, is_title: bool = False, start_page: int = 2):
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.left_margin = Mm(prof['left_mm'])
    sec.right_margin = Mm(prof['right_mm'])
    sec.top_margin = Mm(prof['top_mm'])
    sec.bottom_margin = Mm(prof['title_bottom_mm'] if (is_title and 'title_bottom_mm' in prof) else prof['bottom_mm'])
    sec.header_distance = Mm(5 if is_title else 10)
    sec.footer_distance = Mm(10)
    sec.different_first_page_header_footer = True
    sec.footer.is_linked_to_previous = False
    sec.first_page_footer.is_linked_to_previous = False
    sec.footer.paragraphs[0].text = ''
    sec.first_page_footer.paragraphs[0].text = ''

    if not is_title:
        pg = OxmlElement('w:pgNumType')
        pg.set(qn('w:start'), str(start_page))
        sec._sectPr.append(pg)
        if not prof['frames']:
            for ftr in (sec.first_page_footer, sec.footer):
                fp = ftr.paragraphs[0]
                fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                fp.paragraph_format.first_line_indent = Cm(0)
                rpr = parse_xml(
                    f'<w:rPr {nsdecls("w")}><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>'
                )
                make_field_runs(fp._p, 'PAGE', str(start_page), rpr)


def _add_title_page(doc, spec: dict, profile_key: str):
    is_kp = (profile_key == 'mtek-kp')
    is_kr = (profile_key == 'mtek-kr')

    def _tp(txt='', align=WD_ALIGN_PARAGRAPH.CENTER):
        return _add_p(doc, txt, align=align, first_line_cm=0, normalize_quotes=False, line_spacing=1.0)

    if is_kp or is_kr:
        _tp('УЧРЕЖДЕНИЕ ОБРАЗОВАНИЯ')
        _tp('«МОЛОДЕЧНЕНСКИЙ ТОРГОВО-ЭКОНОМИЧЕСКИЙ КОЛЛЕДЖ»')
        _tp('БЕЛКООПСОЮЗА')
    else:
        org = spec.get('org_header', 'МИНИСТЕРСТВО ОБРАЗОВАНИЯ РЕСПУБЛИКИ БЕЛАРУСЬ')
        for line in org.split('\n'):
            _tp(line.strip())

    _add_blank(doc, 10)
    _tp(spec.get('title', 'ПРОГРАММНОЕ СРЕДСТВО «НАЗВАНИЕ»').upper())
    _add_blank(doc, 1)
    if is_kp:
        _tp(spec.get('work_type', 'ПОЯСНИТЕЛЬНАЯ ЗАПИСКА'))
    elif not is_kr:
        _tp(spec.get('work_type', 'КУРСОВАЯ РАБОТА'))

    subj = spec.get('subject', '')
    if subj:
        _tp(f'Учебный предмет «{subj}»')
    _add_blank(doc, 1)
    if spec.get('doc_code'):
        _tp(spec['doc_code'])

    _add_blank(doc, 10)
    for role, val in (('Руководитель', spec.get('supervisor', 'И.О.Фамилия')),
                      ('Разработчик', spec.get('author', 'И.О.Фамилия'))):
        p = _tp('', align=WD_ALIGN_PARAGRAPH.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Mm(110), WD_TAB_ALIGNMENT.LEFT)
        r = p.add_run(f'{role}\t{val}')
        _set_run_font(r, size_pt=14)
        _add_blank(doc, 1)

    _add_blank(doc, 7)
    city = spec.get('city', 'Молодечно')
    year = spec.get('year', '2026')
    _tp(f'{city} {year}')


def _set_table_borders(tbl):
    tblPr = tbl._tbl.tblPr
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
    old = tblPr.find(qn('w:tblBorders'))
    if old is not None:
        tblPr.remove(old)
    tblPr.append(borders)


def _build_table_chunk(doc, headers: list, rows_chunk: list, fsize: int, keep_together: bool = False):
    """Создаёт одну таблицу Word с границами 0.5 pt, повтором шапки и высотой строк >= 8 мм."""
    ncols = len(headers) if headers else (len(rows_chunk[0]) if rows_chunk else 1)
    nrows = (1 if headers else 0) + len(rows_chunk)
    tbl = doc.add_table(rows=nrows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl.autofit = True
    _set_table_borders(tbl)

    all_rows = ([headers] if headers else []) + rows_chunk
    for r_i, row_data in enumerate(all_rows):
        tr = tbl.rows[r_i]
        trPr = tr._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:cantSplit'))
        if r_i == 0 and headers:
            trPr.append(OxmlElement('w:tblHeader'))
        tr_h = OxmlElement('w:trHeight')
        tr_h.set(qn('w:val'), '454')  # 8 мм минимум по МТЭК п. 3.2.6
        tr_h.set(qn('w:hRule'), 'atLeast')
        trPr.append(tr_h)
        keep_row = keep_together and (r_i < len(all_rows) - 1)
        for c_i, val in enumerate(row_data):
            cell = tr.cells[c_i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = cell.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if (r_i == 0 and headers) else WD_ALIGN_PARAGRAPH.LEFT
            cp.paragraph_format.first_line_indent = Cm(0)
            cp.paragraph_format.space_before = Pt(0)
            cp.paragraph_format.space_after = Pt(0)
            cp.paragraph_format.line_spacing = 1.0
            cp.paragraph_format.keep_with_next = keep_row or (r_i == 0 and bool(headers) and len(all_rows) > 1)
            run = cp.add_run(strip_ai_em_dashes(normalize_quotes_ru(str(val))))
            _set_run_font(run, size_pt=fsize, bold=False)
    return tbl


def _render_blocks(doc, blocks: list, prof: dict, base_dir: Path, num_state: dict | None = None):
    fl = prof['first_line_cm']
    for blk in blocks:
        btype = blk.get('type', 'p')
        if btype == 'p':
            _add_p(doc, blk['text'], align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fl)

        elif btype == 'bullets':
            items = blk.get('items', [])
            for idx, item in enumerate(items):
                txt = strip_ai_em_dashes(item.rstrip(' ;.'))
                suffix = '.' if idx == len(items) - 1 else ';'
                p_li = _add_p(doc, f'{txt}{suffix}', align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=0)
                p_li.paragraph_format.left_indent = Twips(1560)
                p_li.paragraph_format.first_line_indent = Twips(-426)
                _attach_num_pr(p_li, 90)

        elif btype == 'numbered':
            items = blk.get('items', [])
            if num_state is not None:
                nid = num_state['next_num_id']
                num_state['next_num_id'] += 1
                num_state['body_num_ids'].append(nid)
            else:
                nid = 92
            for idx, item in enumerate(items):
                txt = strip_ai_em_dashes(item.rstrip(' ;.'))
                suffix = '.' if idx == len(items) - 1 else ';'
                p_li = _add_p(doc, f'{txt}{suffix}', align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=0)
                p_li.paragraph_format.left_indent = Twips(1560)
                p_li.paragraph_format.first_line_indent = Twips(-426)
                _attach_num_pr(p_li, nid)

        elif btype == 'letters':
            letters = 'абвгдежзиклмнпрстуфхцчшщэюя'
            items = blk.get('items', [])
            for idx, item in enumerate(items):
                ch = letters[idx] if idx < len(letters) else str(idx + 1)
                if isinstance(item, dict):
                    subitems = item.get('subitems', [])
                    txt = item['text'].rstrip(' ;.:') + (':' if subitems else ('.' if idx == len(items) - 1 else ';'))
                    _add_p(doc, f'{ch}) {txt}', align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fl)
                    for sidx, sub in enumerate(subitems):
                        is_last = (idx == len(items) - 1 and sidx == len(subitems) - 1)
                        ssuf = '.' if is_last else ';'
                        _add_p(doc, f'{sidx + 1}) {sub.rstrip(" ;.")}{ssuf}',
                               align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fl, left_cm=0.75)
                else:
                    suffix = '.' if idx == len(items) - 1 else ';'
                    _add_p(doc, f'{ch}) {item.rstrip(" ;.")}{suffix}', align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fl)

        elif btype == 'table':
            table_pb = bool(blk.get('page_break', False))
            if not table_pb:
                _add_blank(doc, 1)
            cap = f"Таблица {blk['number']} – {normalize_quotes_ru(blk['caption'].rstrip('.'))}"
            _add_p(doc, cap, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0,
                   keep_next=True, page_break=table_pb, normalize_quotes=False)
            headers = blk.get('headers', [])
            rows = blk.get('rows', [])
            fsize = blk.get('font_size', 12)
            keep_together = bool(blk.get('keep_together', False))
            split_after = blk.get('split_after')

            if split_after:
                cuts = [split_after] if isinstance(split_after, int) else list(split_after)
                chunks = []
                prev = 0
                for c in cuts:
                    if prev < c <= len(rows):
                        chunks.append(rows[prev:c])
                        prev = c
                if prev < len(rows):
                    chunks.append(rows[prev:])
                for ch_i, chunk in enumerate(chunks):
                    if ch_i > 0:
                        cont_cap = f"Продолжение таблицы {blk['number']}"
                        _add_p(doc, cont_cap, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0,
                               keep_next=True, page_break=True, normalize_quotes=False)
                    _build_table_chunk(doc, headers, chunk, fsize, keep_together=True)
            else:
                _build_table_chunk(doc, headers, rows, fsize, keep_together=keep_together)
            _add_blank(doc, 1)

        elif btype == 'figure':
            _add_blank(doc, 1)
            p_img = _add_p(doc, '', align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0, keep_next=True)
            img_path = Path(blk['path'])
            if not img_path.is_absolute():
                img_path = base_dir / img_path
            if img_path.exists():
                run = p_img.add_run()
                run.add_picture(str(img_path), width=Cm(blk.get('width_cm', 14.0)))
            else:
                r = p_img.add_run(f'[Изображение не найдено: {img_path}]')
                _set_run_font(r, size_pt=12)
            cap = f"Рисунок {blk['number']} – {normalize_quotes_ru(blk['caption'].rstrip('.'))}"
            _add_p(doc, cap, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0, normalize_quotes=False)
            _add_blank(doc, 1)

        elif btype == 'formula':
            _add_blank(doc, 1)
            # Таблица 1x3 без границ обеспечивает идеальное центрирование формулы и номер справа (N.M)
            tbl = doc.add_table(rows=1, cols=3)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tblPr = tbl._tbl.tblPr
            no_borders = parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
                '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
                '</w:tblBorders>'
            )
            tblPr.append(no_borders)
            tbl.autofit = False
            widths = (Cm(1.5), Cm(13.8), Cm(1.7))
            row = tbl.rows[0]
            for c_i, w_cm in enumerate(widths):
                row.cells[c_i].width = w_cm
                row.cells[c_i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p_mid = row.cells[1].paragraphs[0]
            p_mid.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_mid.paragraph_format.first_line_indent = Cm(0)
            p_mid.paragraph_format.space_before = Pt(0)
            p_mid.paragraph_format.space_after = Pt(0)
            r_mid = p_mid.add_run(blk.get('text', blk.get('tex', '')))
            _set_run_font(r_mid, size_pt=14, italic=True)
            if blk.get('where'):
                r_comma = p_mid.add_run(',')
                _set_run_font(r_comma, size_pt=14)

            p_num = row.cells[2].paragraphs[0]
            p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_num.paragraph_format.first_line_indent = Cm(0)
            p_num.paragraph_format.space_before = Pt(0)
            p_num.paragraph_format.space_after = Pt(0)
            if blk.get('number'):
                r_num = p_num.add_run(f"({blk['number']})")
                _set_run_font(r_num, size_pt=14)

            _add_blank(doc, 1)
            where = blk.get('where', [])
            if where:
                for w_i, (sym, desc) in enumerate(where):
                    prefix = 'где ' if w_i == 0 else ''
                    suf = '.' if w_i == len(where) - 1 else ';'
                    p_w = _add_p(doc, '', align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)
                    if prefix:
                        r0 = p_w.add_run(prefix)
                        _set_run_font(r0, size_pt=14)
                    r_sym = p_w.add_run(sym)
                    _set_run_font(r_sym, size_pt=14, italic=True)
                    r_d = p_w.add_run(f' – {strip_ai_em_dashes(normalize_quotes_ru(desc.rstrip(" ;.")))}{suf}')
                    _set_run_font(r_d, size_pt=14)


def _read_code_file(path: Path) -> str:
    for enc in ('utf-8', 'cp1251', 'latin-1'):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding='utf-8', errors='replace')


def build_from_spec(spec: dict, out_path: str, base_dir: Path | None = None):
    profile_key = spec.get('profile', 'mtek-kp')
    if profile_key not in PROFILES:
        raise ValueError(f'Неизвестный профиль: {profile_key}')
    prof = PROFILES[profile_key]
    base_dir = base_dir or Path.cwd()
    start_page = int(spec.get('start_page', 2))

    doc = docx.Document()
    # Инициализируем word/numbering.xml в пакете python-docx для настоящих списков
    _tmp_num_p = doc.add_paragraph('', style='List Bullet')
    _tmp_num_p._element.getparent().remove(_tmp_num_p._element)
    num_state = {'body_num_ids': [], 'next_num_id': 92}

    _configure_section(doc.sections[0], prof, is_title=True, start_page=1)
    _add_title_page(doc, spec, profile_key)

    sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section(sec1, prof, is_title=False, start_page=start_page)

    _add_toc_block(doc, spec, prof)

    # Введение
    if spec.get('introduction') is not None:
        _add_structural_heading(doc, 'ВВЕДЕНИЕ', toc_title='Введение', page_break=True, bold=prof['headings_bold'])
        _add_blank(doc, 2, keep_next=True)
        _render_blocks(doc, spec['introduction'], prof, base_dir, num_state)

    # Основная часть
    for sec in spec.get('sections', []):
        _add_p(doc, sec['title'].rstrip('.'), style='Heading 1',
               align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=prof['first_line_cm'],
               bold=prof['headings_bold'], keep_next=True, page_break=True)
        has_subs = bool(sec.get('subsections'))
        if sec.get('blocks'):
            _add_blank(doc, 2, keep_next=True)
            _render_blocks(doc, sec['blocks'], prof, base_dir, num_state)
        elif has_subs:
            _add_blank(doc, 1, keep_next=True)

        for s_idx, sub in enumerate(sec.get('subsections', [])):
            sub_pb = bool(sub.get('page_break', False))
            if s_idx > 0 and not sub_pb:
                _add_blank(doc, 2)
            _add_p(doc, sub['title'].rstrip('.'), style='Heading 2',
                   align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=prof['first_line_cm'],
                   bold=prof['headings_bold'], keep_next=True, page_break=sub_pb)
            _add_blank(doc, 2, keep_next=True)
            _render_blocks(doc, sub.get('blocks', []), prof, base_dir, num_state)
            for sub3 in sub.get('subsubsections', []):
                _add_blank(doc, 1)
                _add_p(doc, sub3['title'].rstrip('.'), style='Heading 3',
                       align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=prof['first_line_cm'],
                       bold=prof['headings_bold'], keep_next=True, page_break=bool(sub3.get('page_break', False)))
                _add_blank(doc, 1, keep_next=True)
                _render_blocks(doc, sub3.get('blocks', []), prof, base_dir, num_state)

    # Обозначения и сокращения (по МТЭК с. 13/18 — перед списком источников, если заданы)
    if spec.get('abbreviations'):
        _add_structural_heading(doc, 'ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ', toc_title='Обозначения и сокращения',
                                page_break=True, bold=prof['headings_bold'])
        _add_blank(doc, 2, keep_next=True)
        _add_p(doc, 'В настоящей пояснительной записке применяются следующие термины, обозначения и сокращения:',
               align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=prof['first_line_cm'])
        _add_blank(doc, 1)
        for item in spec['abbreviations']:
            _add_p(doc, f"{item['term']} – {item['desc']}",
                   align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)

    # Заключение
    if spec.get('conclusion') is not None:
        _add_structural_heading(doc, 'ЗАКЛЮЧЕНИЕ', toc_title='Заключение',
                                page_break=True, bold=prof['headings_bold'])
        _add_blank(doc, 2, keep_next=True)
        _render_blocks(doc, spec['conclusion'], prof, base_dir, num_state)

    # Список использованных источников
    if spec.get('sources') is not None:
        _add_structural_heading(doc, 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ',
                                toc_title='Список использованных источников',
                                page_break=True, bold=prof['headings_bold'])
        _add_blank(doc, 2, keep_next=True)
        for src_text in spec['sources']:
            p_src = _add_p(doc, strip_ai_em_dashes(src_text),
                           align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=prof['first_line_cm'],
                           normalize_quotes=False)
            _attach_num_pr(p_src, 91)

    # Приложения
    for app in spec.get('appendices', []):
        letter = app['letter']
        kind = app.get('kind', 'обязательное')
        app_title = app['title'].rstrip('.')
        p_app = _add_p(doc, f'ПРИЛОЖЕНИЕ {letter}', style='Heading 1',
                       align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0,
                       bold=prof['headings_bold'], keep_next=True, page_break=True,
                       normalize_quotes=False, line_spacing=1.0)
        ppr = p_app._p.get_or_add_pPr()
        ol = OxmlElement('w:outlineLvl')
        ol.set(qn('w:val'), '9')
        ppr.append(ol)
        _add_tc_field(p_app, f'Приложение {letter}. {app_title}', 1)

        _add_p(doc, f'({kind})', align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0,
               keep_next=True, normalize_quotes=False, line_spacing=1.0)
        _add_p(doc, app_title, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0,
               keep_next=True, normalize_quotes=False, line_spacing=1.0)
        _add_blank(doc, 2)

        for blk in app.get('blocks', []):
            btype = blk.get('type', 'code')
            if btype in ('code', 'code_file'):
                fsize = blk.get('font_size', 14)
                if blk.get('label'):
                    _add_p(doc, blk['label'], align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0,
                           size_pt=fsize, keep_next=True,
                           normalize_quotes=False, line_spacing=1.0)
                    _add_blank(doc, 1)
                if btype == 'code_file':
                    fpath = Path(blk['path'])
                    if not fpath.is_absolute():
                        fpath = base_dir / fpath
                    code_txt = _read_code_file(fpath) if fpath.exists() else f'// Файл не найден: {fpath}'
                else:
                    code_txt = blk.get('text', '')
                for line in code_txt.splitlines():
                    _add_p(doc, line, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0,
                           size_pt=fsize, normalize_quotes=False, line_spacing=1.0)
                _add_blank(doc, 1)
            else:
                _render_blocks(doc, [blk], prof, base_dir, num_state)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    # Постобработка OOXML: стили, отключение переносов, штампы ГОСТ 2.104-2006 (если mtek-kp)
    f1 = f2 = f3 = None
    if prof['frames']:
        f1_raw, f2, f3_raw = load_kp_template_footers()
        topic_stamp = spec.get('title_stamp') or spec.get('title', 'Программное средство')
        f1, f3 = update_kp_stamps(
            f1_raw, f3_raw,
            doc_code=spec.get('doc_code', 'КП.504061202.0000000.ПЗ-26'),
            author_short=spec.get('author', 'И.О.Фамилия'),
            supervisor_short=spec.get('supervisor', 'И.О.Фамилия'),
            topic_stamp=topic_stamp,
            start_page=start_page,
            total_pages=spec.get('total_pages'),
        )

    out_dir = os.path.dirname(os.path.abspath(out_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    with zipfile.ZipFile(buf, 'r') as zin, zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        repl = {'word/styles.xml': configure_styles_xml(zin.read('word/styles.xml'), profile_key)}
        if 'word/settings.xml' in zin.namelist():
            repl['word/settings.xml'] = update_settings_xml(zin.read('word/settings.xml'))
        if 'word/numbering.xml' in zin.namelist():
            repl['word/numbering.xml'] = add_mtek_numbering(
                zin.read('word/numbering.xml'), body_num_ids=num_state['body_num_ids']
            )
        if prof['frames']:
            rels = etree.fromstring(zin.read('word/_rels/document.xml.rels'))
            rmap = {r.get('Id'): r.get('Target') for r in rels}
            dxml = etree.fromstring(zin.read('word/document.xml'))
            sects = list(dxml.iter(W + 'sectPr'))
            fmap = {}
            for si, s in enumerate(sects):
                for fr in s.findall(W + 'footerReference'):
                    fmap[(si, fr.get(W + 'type'))] = 'word/' + rmap[fr.get(R_NS + 'id')]
            repl[fmap[(0, 'default')]] = f1
            repl[fmap[(0, 'first')]] = f2
            repl[fmap[(1, 'first')]] = f3
            repl[fmap[(1, 'default')]] = f1
        for item in zin.infolist():
            zout.writestr(item, repl.get(item.filename, zin.read(item.filename)))

    print(f'Создан документ ({prof["label"]}): {out_path}')


SAMPLE_SPEC = {
    'profile': 'mtek-kp',
    'title': 'ПРОГРАММНОЕ СРЕДСТВО «ПЛАНИРОВЩИК ЗАДАЧ»',
    'title_stamp': 'Программное средство «Планировщик задач»',
    'subject': 'Основы алгоритмизации и программирования',
    'doc_code': 'КП.504061202.0000000.ПЗ-26',
    'author': 'И.О.Фамилия',
    'supervisor': 'И.О.Фамилия',
    'city': 'Молодечно',
    'year': '2026',
    'start_page': 2,
    'introduction': [
        {'type': 'p', 'text': 'Актуальность темы курсового проекта обусловлена необходимостью автоматизации учета и планирования рабочих задач.'},
        {'type': 'p', 'text': 'Для достижения поставленной цели необходимо решить следующие задачи:'},
        {'type': 'bullets', 'items': [
            'проанализировать предметную область и входные данные',
            'спроектировать пользовательский интерфейс и алгоритм решения задачи',
            'реализовать и протестировать программное средство',
        ]},
    ],
    'sections': [
        {
            'title': '1 Постановка задачи',
            'subsections': [
                {
                    'title': '1.1 Описание предметной области',
                    'blocks': [
                        {'type': 'p', 'text': 'В данном подразделе приводится описание предметной области [1].'},
                    ],
                },
            ],
        },
    ],
    'conclusion': [
        {'type': 'p', 'text': 'В результате выполнения курсового проекта все поставленные задачи выполнены в полном объеме.'},
    ],
    'sources': [
        'ГОСТ 7.32–2017. СИБИД. Отчет о научно-исследовательской работе. Структура и правила оформления. – Минск : БелГИСС, 2019. – IV, 27 с.',
    ],
    'appendices': [
        {
            'letter': 'А',
            'kind': 'обязательное',
            'title': 'Листинг программы',
            'blocks': [
                {'type': 'code', 'label': 'main.py', 'text': '# Точка входа программы\ndef main():\n    pass', 'font_size': 14},
            ],
        },
    ],
}


def _add_assignment_line(doc, label: str, value: str = '', italic_val: bool = True,
                         underline_val: bool = True, blank_line: str = '_' * 44, size_pt: int = 12):
    p = _add_p(doc, '', align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, size_pt=size_pt, line_spacing=1.15)
    r_lbl = p.add_run(label)
    _set_run_font(r_lbl, size_pt=size_pt)
    if value:
        r_val = p.add_run(value)
        _set_run_font(r_val, size_pt=size_pt, italic=italic_val)
        r_val.font.underline = underline_val
    else:
        r_val = p.add_run(blank_line)
        _set_run_font(r_val, size_pt=size_pt)
    return p


def build_assignment_docx(spec: dict, out_path: str):
    """Создаёт двусторонний бланк задания МТЭК (без заполнения ФИО, если они не указаны явно)."""
    profile_key = spec.get('profile', 'mtek-kp')
    is_kr = (profile_key == 'mtek-kr')
    kind_gen = 'курсовой работе' if is_kr else 'курсовому проекту'
    kind_rod = 'курсовой работы' if is_kr else 'курсового проекта'

    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.left_margin = Mm(25)
    sec.right_margin = Mm(15)
    sec.top_margin = Mm(15)
    sec.bottom_margin = Mm(15)

    def _cp(txt='', align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=12, bold=False, italic=False, left_cm=0.0):
        p = _add_p(doc, txt, align=align, first_line_cm=0, left_cm=left_cm,
                   size_pt=size_pt, bold=bold, normalize_quotes=False, line_spacing=1.1)
        if italic and p.runs:
            p.runs[0].font.italic = True
        return p

    # --- Лицевая сторона ---
    _cp('УЧРЕЖДЕНИЕ ОБРАЗОВАНИЯ', size_pt=12)
    _cp('«МОЛОДЕЧНЕНСКИЙ ТОРГОВО-ЭКОНОМИЧЕСКИЙ КОЛЛЕДЖ»', size_pt=12)
    _cp('БЕЛКООПСОЮЗА', size_pt=12)
    _add_blank(doc, 1)

    _cp('УТВЕРЖДАЮ', align=WD_ALIGN_PARAGRAPH.LEFT, left_cm=9.5, size_pt=12)
    _cp('Председатель цикловой комиссии', align=WD_ALIGN_PARAGRAPH.LEFT, left_cm=9.5, size_pt=12)
    chair = spec.get('commission_chair', '')
    _cp(f'__________________ {chair or "_____________"}', align=WD_ALIGN_PARAGRAPH.LEFT, left_cm=9.5, size_pt=12)
    _cp('«___» _____________ 20___ г.', align=WD_ALIGN_PARAGRAPH.LEFT, left_cm=9.5, size_pt=12)
    _add_blank(doc, 1)

    _cp('ЗАДАНИЕ', size_pt=14, bold=True)
    _cp(f'по {kind_gen}', size_pt=12, bold=True)
    _add_blank(doc, 1)

    _add_assignment_line(doc, 'Обучающемуся ', spec.get('student_full_name', ''),
                         italic_val=False, underline_val=bool(spec.get('student_full_name')), blank_line='_' * 46)
    _cp('(фамилия, собственное имя, отчество (если таковое имеется))', size_pt=9)

    p_grp = _add_p(doc, '', align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, line_spacing=1.15)
    for chunk, ul in (
        ('курса ', False), (spec.get('course', '____'), True),
        ('   учебной группы ', False), (spec.get('group', '___________'), True),
    ):
        r = p_grp.add_run(chunk)
        _set_run_font(r, size_pt=12)
        if ul and chunk.strip('_'):
            r.font.underline = True

    _add_assignment_line(doc, 'по учебному предмету ', spec.get('subject', ''), blank_line='_' * 40)
    _add_assignment_line(doc, f'Тема {kind_rod} ', spec.get('assignment_topic', ''), blank_line='_' * 38)
    _add_blank(doc, 1)

    _cp('Исходные данные', align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=12)
    init_data = spec.get(
        'initial_data',
        'Разработать приложение согласно выданной теме. Провести отладку и тестирование программного продукта. Оформить пояснительную записку.'
        if not is_kr else '',
    )
    if init_data:
        p_id = _add_p(doc, '', align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, line_spacing=1.15)
        r_id = p_id.add_run(init_data)
        _set_run_font(r_id, size_pt=12, italic=True)
        r_id.font.underline = True
    else:
        _cp('_' * 68, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=12)
        _cp('_' * 68, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=12)

    _add_blank(doc, 1)
    _cp(f'Содержание {kind_rod}. Пояснительная записка', align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=12, bold=True)

    default_rows = [
        ('Введение. 1 Постановка задачи; 1.1 Описание предметной области; 1.2 Входные и выходные данные; 1.3 Требования к программе;', ''),
        ('2 Проектирование задачи; 2.1 Выбор и обоснование средств разработки; 2.2 Проектирование интерфейса пользователя; 2.3 Алгоритм решения задачи;', ''),
        ('3 Программная реализация; 3.1 Описание разработанных форм и компонентов; 3.2 Описание разработанных методов;', ''),
        ('4 Тестирование и испытание программы;', ''),
        ('5 Описание применения программы; 5.1 Требования к аппаратно-программному обеспечению; 5.2 Руководство пользователя;', ''),
        ('Заключение; Список использованных источников; Приложение А. Листинг программы.', ''),
    ] if not is_kr else [
        ('Введение; Раздел 1 Теоретические основы;', ''),
        ('Раздел 2 Анализ и оценка;', ''),
        ('Раздел 3 Направления совершенствования;', ''),
        ('Заключение; Список использованных источников.', ''),
    ]
    rows_data = spec.get('assignment_schedule') or default_rows
    tbl = doc.add_table(rows=1 + len(rows_data), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    _set_table_borders(tbl)
    col_w = (Cm(13.2), Cm(3.8))

    hdrs = ('Содержание разделов', 'Срок выполнения')
    for ci, htxt in enumerate(hdrs):
        cell = tbl.rows[0].cells[ci]
        cell.width = col_w[ci]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci == 1 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt)
        _set_run_font(r, size_pt=11, italic=True)

    for ri, row_item in enumerate(rows_data, start=1):
        txt, dt = (row_item[0], row_item[1]) if isinstance(row_item, (list, tuple)) else (row_item.get('text', ''), row_item.get('term', ''))
        for ci, val in enumerate((txt, dt)):
            cell = tbl.rows[ri].cells[ci]
            cell.width = col_w[ci]
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci == 1 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            _set_run_font(r, size_pt=11, italic=True)

    # --- Оборотная сторона ---
    doc.add_page_break()
    _cp(f'Графическая (практическая) часть {kind_rod}', align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=12, bold=True)
    gpart = spec.get('graphic_part', 'Лист 1 – Блок-схема' if not is_kr else '')
    _add_assignment_line(doc, '', gpart, italic_val=False, underline_val=bool(gpart), blank_line='Лист 1 – ' + '_' * 45)
    _add_blank(doc, 1)

    _add_assignment_line(doc, 'Дата выдачи ', spec.get('issue_date', ''), italic_val=False,
                         underline_val=bool(spec.get('issue_date')), blank_line='«___» _____________ 20___ г.')
    _add_assignment_line(doc, 'Срок сдачи  ', spec.get('due_date', ''), italic_val=False,
                         underline_val=bool(spec.get('due_date')), blank_line='«___» _____________ 20___ г.')
    _add_blank(doc, 2)

    sign_tbl = doc.add_table(rows=4, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    no_bdr = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    sign_tbl._tbl.tblPr.append(no_bdr)
    s_widths = (Cm(6.0), Cm(5.5), Cm(5.5))
    sign_rows = [
        (f'Руководитель {kind_rod}', '_' * 22, '_' * 22),
        ('', '(подпись)', '(инициалы, фамилия)'),
        ('Подпись обучающегося', '_' * 22, '_' * 22),
        ('', '(подпись)', '(инициалы, фамилия)'),
    ]
    for ri, srow in enumerate(sign_rows):
        is_sub = (ri % 2 == 1)
        for ci, val in enumerate(srow):
            cell = sign_tbl.rows[ri].cells[ci]
            cell.width = s_widths[ci]
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci > 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            _set_run_font(r, size_pt=9 if is_sub else 12)

    out_dir = os.path.dirname(os.path.abspath(out_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    doc.save(out_path)
    print(f'Создан бланк задания: {out_path}')


def main():
    ap = argparse.ArgumentParser(description='Сборка курсового проекта/работы (.docx) по профилю МТЭК или ГОСТ 7.32-2017')
    ap.add_argument('--spec', help='Путь к JSON-спецификации работы')
    ap.add_argument('--out', help='Путь к выходному .docx')
    ap.add_argument('--assignment-out', help='Дополнительно или отдельно собрать двусторонний бланк задания (.docx)')
    ap.add_argument('--init-spec', help='Записать пример JSON-спецификации и выйти')
    ap.add_argument('--skeleton', action='store_true', help='Создать каркасный документ из CLI-параметров')
    ap.add_argument('--profile', default='mtek-kp', choices=list(PROFILES.keys()))
    ap.add_argument('--title', default='ПРОГРАММНОЕ СРЕДСТВО «НАЗВАНИЕ»')
    ap.add_argument('--subject', default='Основы алгоритмизации и программирования')
    ap.add_argument('--doc-code', default='КП.504061202.0000000.ПЗ-26')
    ap.add_argument('--author', default='И.О.Фамилия')
    ap.add_argument('--supervisor', default='И.О.Фамилия')
    ap.add_argument('--year', default='2026')
    a = ap.parse_args()

    if a.init_spec:
        with open(a.init_spec, 'w', encoding='utf-8') as f:
            json.dump(SAMPLE_SPEC, f, ensure_ascii=False, indent=2)
        print(f'Записан пример спецификации: {a.init_spec}')
        return

    if a.skeleton:
        if not a.out and not a.assignment_out:
            ap.error('Для --skeleton нужен --out или --assignment-out')
        spec = dict(SAMPLE_SPEC)
        spec.update({
            'profile': a.profile,
            'title': a.title,
            'title_stamp': a.title.capitalize() if a.title.isupper() else a.title,
            'subject': a.subject,
            'doc_code': a.doc_code,
            'author': a.author,
            'supervisor': a.supervisor,
            'year': a.year,
        })
        if a.out:
            build_from_spec(spec, a.out)
        if a.assignment_out:
            build_assignment_docx({'profile': a.profile, 'subject': a.subject}, a.assignment_out)
        return

    if a.assignment_out and not a.spec:
        build_assignment_docx({'profile': a.profile}, a.assignment_out)
        return

    if not a.spec or (not a.out and not a.assignment_out):
        ap.error('Укажите --spec и --out (или --assignment-out / --init-spec / --skeleton)')
    spec_path = Path(a.spec).resolve()
    with open(spec_path, 'r', encoding='utf-8') as f:
        spec = json.load(f)
    if a.out:
        build_from_spec(spec, a.out, base_dir=spec_path.parent)
    if a.assignment_out:
        build_assignment_docx(spec, a.assignment_out)


if __name__ == '__main__':
    main()
