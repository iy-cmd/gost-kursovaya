#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Общие константы, стили и OOXML-утилиты для курсовых по ГОСТ РБ и профилю МТЭК."""

import io
import os
import re
import zipfile
from pathlib import Path

from lxml import etree

SKILL_ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = SKILL_ROOT / 'assets'

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

TW_PER_CM = 567.0
TW_PER_MM = 56.7

PROFILES = {
    'mtek-kp': {
        'label': 'МТЭК (Курсовой проект, рамка ГОСТ 2.104-2006)',
        'left_mm': 30, 'right_mm': 11, 'top_mm': 15, 'bottom_mm': 28,
        'title_bottom_mm': 20,
        'first_line_cm': 1.5, 'first_line_tw': 851,
        'line_tw': '240', 'line_mult': 1.0,
        'font': 'Times New Roman', 'size_pt': 14,
        'headings_bold': False, 'frames': True, 'page_num': 'stamp',
        'toc_tab_tw': 9638,
    },
    'mtek-kr': {
        'label': 'МТЭК (Курсовая работа, без рамки)',
        'left_mm': 30, 'right_mm': 10, 'top_mm': 20, 'bottom_mm': 20,
        'first_line_cm': 1.5, 'first_line_tw': 851,
        'line_tw': '240', 'line_mult': 1.0,
        'font': 'Times New Roman', 'size_pt': 14,
        'headings_bold': False, 'frames': False, 'page_num': 'bottom-center',
        'toc_tab_tw': 9638,
    },
    'gost': {
        'label': 'ГОСТ 7.32-2017 (РБ, базовый)',
        'left_mm': 30, 'right_mm': 15, 'top_mm': 20, 'bottom_mm': 20,
        'first_line_cm': 1.25, 'first_line_tw': 709,
        'line_tw': '360', 'line_mult': 1.5,
        'font': 'Times New Roman', 'size_pt': 14,
        'headings_bold': True, 'frames': False, 'page_num': 'bottom-center',
        'toc_tab_tw': 9355,
    },
}


def mm_to_twips(mm: float) -> int:
    """Переводит миллиметры в твипы (1 мм ≈ 56.7 twips)."""
    return int(round(mm * TW_PER_MM))


def make_field_runs(p, instr_text: str, cached_text: str = '', rpr_template=None):
    """Заменяет содержимое абзаца на корректное Word-поле (begin / instrText / separate / end)."""
    for child in list(p):
        if child.tag != W + 'pPr':
            p.remove(child)

    def mk_run():
        r = etree.SubElement(p, W + 'r')
        if rpr_template is not None:
            r.append(etree.fromstring(etree.tostring(rpr_template)))
        return r

    r_b = mk_run()
    etree.SubElement(r_b, W + 'fldChar').set(W + 'fldCharType', 'begin')

    r_i = mk_run()
    it = etree.SubElement(r_i, W + 'instrText')
    it.set(XML_SPACE, 'preserve')
    it.text = f' {instr_text.strip()} '

    r_s = mk_run()
    etree.SubElement(r_s, W + 'fldChar').set(W + 'fldCharType', 'separate')

    r_t = mk_run()
    etree.SubElement(r_t, W + 't').text = str(cached_text)

    r_e = mk_run()
    etree.SubElement(r_e, W + 'fldChar').set(W + 'fldCharType', 'end')


def _pick_stamp_sz(text: str, thresholds: tuple[tuple[int, int], ...], default_sz: int) -> int:
    n = len(text or '')
    for limit, sz in thresholds:
        if n <= limit:
            return sz
    return default_sz


def _set_cell_text(tc, text: str, sz_half: int | None = None):
    ps = tc.findall(W + 'p')
    for extra_p in ps[1:]:
        tc.remove(extra_p)
    if not ps:
        return
    p = ps[0]
    for pe in list(p.findall(W + 'proofErr')):
        p.remove(pe)
    rs = p.findall(W + 'r')
    for r in rs[1:]:
        p.remove(r)
    if rs:
        t = rs[0].find(W + 't')
        if t is None:
            t = etree.SubElement(rs[0], W + 't')
        t.text = text
        if sz_half is not None:
            rpr = rs[0].find(W + 'rPr')
            if rpr is None:
                rpr = etree.Element(W + 'rPr')
                rs[0].insert(0, rpr)
            for tag in ('sz', 'szCs'):
                el = rpr.find(W + tag)
                if el is None:
                    el = etree.SubElement(rpr, W + tag)
                el.set(W + 'val', str(sz_half))


def update_kp_stamps(
    f1_bytes: bytes,
    f3_bytes: bytes,
    doc_code: str,
    author_short: str,
    supervisor_short: str,
    topic_stamp: str,
    start_page: int = 2,
    total_pages: int | None = None,
) -> tuple[bytes, bytes]:
    """Обновляет текстовые поля основной надписи Форма 2 (f3) и Форма 2а (f1)."""
    r1 = etree.fromstring(f1_bytes)
    for p in list(r1.iter(W + 'p')):
        if ''.join(t.text or '' for t in p.iter(W + 't')).strip() == '64':
            p.getparent().remove(p)
    tcs1 = list(r1.iter(W + 'tc'))
    code_sz_1 = _pick_stamp_sz(doc_code, ((26, 22), (32, 18)), 16)
    for idx in (5, 26):
        if idx < len(tcs1):
            _set_cell_text(tcs1[idx], doc_code, code_sz_1)
    for idx in (13, 34):
        if idx < len(tcs1):
            p = tcs1[idx].find(W + 'p')
            if p is not None:
                rpr = p.find(W + 'r/' + W + 'rPr')
                make_field_runs(p, 'PAGE', str(start_page + 1), rpr)

    r3 = etree.fromstring(f3_bytes)
    tcs3 = list(r3.iter(W + 'tc'))
    code_sz_3 = _pick_stamp_sz(doc_code, ((26, 24), (32, 20)), 16)
    auth_sz = _pick_stamp_sz(author_short, ((11, 18), (15, 16), (20, 14)), 12)
    sup_sz = _pick_stamp_sz(supervisor_short, ((11, 18), (15, 16), (20, 14)), 12)
    topic_sz = _pick_stamp_sz(topic_stamp, ((36, 22), (55, 18), (80, 16)), 14)

    for idx in (7, 61):
        if idx < len(tcs3):
            _set_cell_text(tcs3[idx], doc_code, code_sz_3)
    for idx in (21, 75):
        if idx < len(tcs3):
            _set_cell_text(tcs3[idx], author_short, auth_sz)
    for idx in (24, 78):
        if idx < len(tcs3):
            _set_cell_text(tcs3[idx], topic_stamp, topic_sz)
    for idx in (29, 83):
        if idx < len(tcs3):
            _set_cell_text(tcs3[idx], supervisor_short, sup_sz)
    for idx in (36, 90):
        if idx < len(tcs3):
            tc = tcs3[idx]
            for extra_p in tc.findall(W + 'p')[1:]:
                tc.remove(extra_p)
            p = tc.find(W + 'p')
            if p is not None:
                rpr = p.find(W + 'r/' + W + 'rPr')
                make_field_runs(p, 'PAGE', str(start_page), rpr)
    for idx in (37, 91):
        if idx < len(tcs3):
            tc = tcs3[idx]
            for extra_p in tc.findall(W + 'p')[1:]:
                tc.remove(extra_p)
            p = tc.find(W + 'p')
            if p is not None:
                if total_pages is not None:
                    _set_cell_text(tc, str(total_pages), 18)
                else:
                    rpr = p.find(W + 'r/' + W + 'rPr')
                    make_field_runs(p, 'NUMPAGES', str(start_page), rpr)

    return (
        etree.tostring(r1, xml_declaration=True, encoding='UTF-8', standalone=True),
        etree.tostring(r3, xml_declaration=True, encoding='UTF-8', standalone=True),
    )


def load_kp_template_footers() -> tuple[bytes, bytes, bytes]:
    """Читает эталонные footer1 (Форма 2а), footer2 (рамка титула), footer3 (Форма 2) из assets."""
    tpl = ASSETS_DIR / 'mtek-kp-template.docx'
    if not tpl.exists():
        raise FileNotFoundError(f'Не найден шаблон КП: {tpl}')
    with zipfile.ZipFile(tpl) as z:
        rels = etree.fromstring(z.read('word/_rels/document.xml.rels'))
        rmap = {r.get('Id'): r.get('Target') for r in rels}
        dxml = etree.fromstring(z.read('word/document.xml'))
        sects = list(dxml.iter(W + 'sectPr'))
        fmap = {}
        for si, s in enumerate(sects):
            for fr in s.findall(W + 'footerReference'):
                fmap[(si, fr.get(W + 'type'))] = 'word/' + rmap[fr.get(R_NS + 'id')]
        f1 = z.read(fmap[(1, 'default')])
        f2 = z.read(fmap[(0, 'first')])
        f3 = z.read(fmap[(1, 'first')])
    return f1, f2, f3


def configure_styles_xml(styles_bytes: bytes, profile_key: str = 'mtek-kp') -> bytes:
    """Приводит word/styles.xml (docDefaults, Normal, Heading 1..3, TOC 1..3, Hyperlink, штампы) к профилю."""
    prof = PROFILES[profile_key]
    root = etree.fromstring(styles_bytes)

    dd = root.find(W + 'docDefaults')
    if dd is None:
        dd = etree.Element(W + 'docDefaults')
        root.insert(0, dd)
    rprd = dd.find(W + 'rPrDefault')
    if rprd is None:
        rprd = etree.SubElement(dd, W + 'rPrDefault')
    rpr = rprd.find(W + 'rPr')
    if rpr is None:
        rpr = etree.SubElement(rprd, W + 'rPr')
    for tag in ('rFonts', 'sz', 'szCs', 'color', 'lang'):
        old = rpr.find(W + tag)
        if old is not None:
            rpr.remove(old)
    rf = etree.SubElement(rpr, W + 'rFonts')
    for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        rf.set(W + a, prof['font'])
    etree.SubElement(rpr, W + 'color').set(W + 'val', '000000')
    sz_half = str(int(prof['size_pt'] * 2))
    etree.SubElement(rpr, W + 'sz').set(W + 'val', sz_half)
    etree.SubElement(rpr, W + 'szCs').set(W + 'val', sz_half)
    lg = etree.SubElement(rpr, W + 'lang')
    lg.set(W + 'val', 'ru-RU')
    lg.set(W + 'eastAsia', 'ru-RU')

    pprd = dd.find(W + 'pPrDefault')
    if pprd is None:
        pprd = etree.SubElement(dd, W + 'pPrDefault')
    ppr = pprd.find(W + 'pPr')
    if ppr is None:
        ppr = etree.SubElement(pprd, W + 'pPr')
    sp = ppr.find(W + 'spacing')
    if sp is None:
        sp = etree.SubElement(ppr, W + 'spacing')
    sp.attrib.clear()
    sp.set(W + 'before', '0')
    sp.set(W + 'after', '0')
    sp.set(W + 'line', prof['line_tw'])
    sp.set(W + 'lineRule', 'auto')

    def ensure_style(style_id: str, name: str, stype: str = 'paragraph', based_on: str | None = None, custom: bool = False):
        for s in root.findall(W + 'style'):
            if s.get(W + 'styleId') == style_id or (
                s.find(W + 'name') is not None and s.find(W + 'name').get(W + 'val', '').lower() == name.lower() and s.get(W + 'type') == stype
            ):
                return s
        s = etree.SubElement(root, W + 'style')
        s.set(W + 'type', stype)
        s.set(W + 'styleId', style_id)
        if custom:
            s.set(W + 'customStyle', '1')
        etree.SubElement(s, W + 'name').set(W + 'val', name)
        if based_on:
            etree.SubElement(s, W + 'basedOn').set(W + 'val', based_on)
        return s

    def set_rpr(s, font=prof['font'], size_pt=prof['size_pt'], bold=False, italic=False):
        sr = s.find(W + 'rPr')
        if sr is None:
            sr = etree.SubElement(s, W + 'rPr')
        for tag in ('rFonts', 'b', 'bCs', 'i', 'iCs', 'color', 'sz', 'szCs', 'u'):
            old = sr.find(W + tag)
            if old is not None:
                sr.remove(old)
        r_f = etree.SubElement(sr, W + 'rFonts')
        for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
            r_f.set(W + a, font)
        etree.SubElement(sr, W + 'b').set(W + 'val', '1' if bold else '0')
        etree.SubElement(sr, W + 'bCs').set(W + 'val', '1' if bold else '0')
        etree.SubElement(sr, W + 'i').set(W + 'val', '1' if italic else '0')
        etree.SubElement(sr, W + 'color').set(W + 'val', '000000')
        etree.SubElement(sr, W + 'sz').set(W + 'val', str(int(size_pt * 2)))
        etree.SubElement(sr, W + 'szCs').set(W + 'val', str(int(size_pt * 2)))
        etree.SubElement(sr, W + 'u').set(W + 'val', 'none')

    def set_ppr(s, jc='both', first_line=prof['first_line_tw'], left=0, line=prof['line_tw'],
                keep_next=False, keep_lines=False, outline=None, tabs=None):
        sp_pr = s.find(W + 'pPr')
        if sp_pr is None:
            sp_pr = etree.SubElement(s, W + 'pPr')
        for tag in ('jc', 'ind', 'spacing', 'keepNext', 'keepLines', 'outlineLvl', 'tabs', 'suppressAutoHyphens'):
            old = sp_pr.find(W + tag)
            if old is not None:
                sp_pr.remove(old)
        if keep_next:
            etree.SubElement(sp_pr, W + 'keepNext')
        if keep_lines:
            etree.SubElement(sp_pr, W + 'keepLines')
        etree.SubElement(sp_pr, W + 'suppressAutoHyphens')
        if tabs:
            tb = etree.SubElement(sp_pr, W + 'tabs')
            for pos, val, leader in tabs:
                t = etree.SubElement(tb, W + 'tab')
                t.set(W + 'val', val)
                t.set(W + 'pos', str(pos))
                if leader:
                    t.set(W + 'leader', leader)
        spc = etree.SubElement(sp_pr, W + 'spacing')
        spc.set(W + 'before', '0')
        spc.set(W + 'after', '0')
        spc.set(W + 'line', str(line))
        spc.set(W + 'lineRule', 'auto')
        ind = etree.SubElement(sp_pr, W + 'ind')
        ind.set(W + 'left', str(left))
        ind.set(W + 'right', '0')
        ind.set(W + 'firstLine', str(first_line))
        etree.SubElement(sp_pr, W + 'jc').set(W + 'val', jc)
        if outline is not None:
            etree.SubElement(sp_pr, W + 'outlineLvl').set(W + 'val', str(outline))

    norm = ensure_style('Normal', 'Normal')
    set_ppr(norm, jc='both', first_line=prof['first_line_tw'], left=0, line=prof['line_tw'])
    set_rpr(norm, bold=False)

    for lvl, sid, name in ((0, 'Heading1', 'heading 1'), (1, 'Heading2', 'heading 2'), (2, 'Heading3', 'heading 3')):
        hs = ensure_style(sid, name, based_on='Normal')
        set_ppr(hs, jc='left', first_line=prof['first_line_tw'], left=0, line=prof['line_tw'],
                keep_next=True, keep_lines=True, outline=lvl)
        set_rpr(hs, bold=prof['headings_bold'])

    tab_pos = prof['toc_tab_tw']
    fl = prof['first_line_tw']
    for lvl, left_tw in ((1, 0), (2, fl), (3, fl * 2)):
        ts = ensure_style(f'TOC{lvl}', f'toc {lvl}', based_on='Normal')
        set_ppr(ts, jc='left', first_line=0, left=left_tw, line='240', tabs=[(tab_pos, 'right', 'dot')])
        set_rpr(ts, bold=False)

    for sid, nm in (('Hyperlink', 'Hyperlink'), ('FollowedHyperlink', 'FollowedHyperlink')):
        hl = ensure_style(sid, nm, stype='character')
        set_rpr(hl, bold=False)

    ft = ensure_style('Footer', 'footer', based_on='Normal')
    set_ppr(ft, jc='center', first_line=0, left=0, line='240')
    set_rpr(ft, bold=False)

    if prof['frames']:
        af9 = ensure_style('af9', 'Чертежный', custom=True)
        set_ppr(af9, jc='center', first_line=0, left=0, line='240')
        set_rpr(af9, font='Arial', size_pt=9, bold=False, italic=True)
        afa = ensure_style('afa', 'Листинг программы', custom=True)
        set_ppr(afa, jc='left', first_line=0, left=0, line='240')
        set_rpr(afa, font='Times New Roman', size_pt=14, bold=False)
        aff4 = ensure_style('aff4', 'footer_mtek', custom=True)
        set_ppr(aff4, jc='center', first_line=0, left=0, line='240')
        set_rpr(aff4, font='Times New Roman', size_pt=10, bold=False)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def update_settings_xml(settings_bytes: bytes) -> bytes:
    """Отключает автоматический перенос слов и включает обновление полей при открытии."""
    root = etree.fromstring(settings_bytes)
    ah = root.find(W + 'autoHyphenation')
    if ah is None:
        ah = etree.SubElement(root, W + 'autoHyphenation')
    ah.set(W + 'val', '0')
    uf = root.find(W + 'updateFields')
    if uf is None:
        uf = etree.SubElement(root, W + 'updateFields')
    uf.set(W + 'val', 'true')
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def normalize_quotes_ru(text: str) -> str:
    """Заменяет прямые кавычки "..." в русском тексте на «...»."""
    if '"' not in text:
        return text
    # Не трогаем строки, похожие на код или XML/HTML
    if re.search(r'[{}<>]|def\s+|class\s+|import\s+|SELECT\s+|#include', text):
        return text
    out = []
    opened = False
    for i, ch in enumerate(text):
        if ch != '"':
            out.append(ch)
            continue
        prev = text[i - 1] if i > 0 else ' '
        nxt = text[i + 1] if i + 1 < len(text) else ' '
        if not opened or prev in ' ([{«\t\n':
            out.append('«')
            opened = True
        elif nxt in ' .,;:!?)]}»\t\n' or i == len(text) - 1:
            out.append('»')
            opened = False
        else:
            out.append('»' if opened else '«')
            opened = not opened
    return ''.join(out)


def strip_ai_em_dashes(text: str) -> str:
    """Заменяет длинное ИИ-тире '—' (U+2014) на короткое тире '–' (U+2013)."""
    if '\u2014' not in text:
        return text
    return text.replace('\u2014', '\u2013')


def add_mtek_numbering(numbering_bytes: bytes, body_num_ids: list[int] | None = None) -> bytes:
    """Добавляет в word/numbering.xml настоящие Word-списки МТЭК (маркированный '–', нумерованный и источники)."""
    root = etree.fromstring(numbering_bytes)

    def _mk_abs(abs_id: int, nsid_hex: str, num_fmt: str, lvl_text: str,
                left_tw: int, hanging_tw: int | None = None,
                first_line_tw: int | None = None, tab_tw: int = 1560) -> etree._Element:
        abs_el = etree.Element(W + 'abstractNum')
        abs_el.set(W + 'abstractNumId', str(abs_id))
        etree.SubElement(abs_el, W + 'nsid').set(W + 'val', nsid_hex)
        etree.SubElement(abs_el, W + 'multiLevelType').set(W + 'val', 'singleLevel')
        lvl = etree.SubElement(abs_el, W + 'lvl')
        lvl.set(W + 'ilvl', '0')
        etree.SubElement(lvl, W + 'start').set(W + 'val', '1')
        etree.SubElement(lvl, W + 'numFmt').set(W + 'val', num_fmt)
        etree.SubElement(lvl, W + 'lvlText').set(W + 'val', lvl_text)
        etree.SubElement(lvl, W + 'lvlJc').set(W + 'val', 'left')
        ppr = etree.SubElement(lvl, W + 'pPr')
        tabs = etree.SubElement(ppr, W + 'tabs')
        t = etree.SubElement(tabs, W + 'tab')
        t.set(W + 'val', 'num')
        t.set(W + 'pos', str(tab_tw))
        ind = etree.SubElement(ppr, W + 'ind')
        ind.set(W + 'left', str(left_tw))
        if hanging_tw is not None:
            ind.set(W + 'hanging', str(hanging_tw))
        elif first_line_tw is not None:
            ind.set(W + 'firstLine', str(first_line_tw))
        rpr = etree.SubElement(lvl, W + 'rPr')
        rf = etree.SubElement(rpr, W + 'rFonts')
        rf.set(W + 'ascii', 'Times New Roman')
        rf.set(W + 'hAnsi', 'Times New Roman')
        rf.set(W + 'cs', 'Times New Roman')
        etree.SubElement(rpr, W + 'color').set(W + 'val', '000000')
        etree.SubElement(rpr, W + 'sz').set(W + 'val', '28')
        etree.SubElement(rpr, W + 'szCs').set(W + 'val', '28')
        return abs_el

    # Удалим возможные дубликаты наших ID при повторной обработке
    reserved_abs = {'90', '91', '92'}
    reserved_nums = {'90', '91'} | {str(nid) for nid in (body_num_ids or [])}
    for el in list(root):
        if el.tag == W + 'abstractNum' and el.get(W + 'abstractNumId') in reserved_abs:
            root.remove(el)
        elif el.tag == W + 'num' and el.get(W + 'numId') in reserved_nums:
            root.remove(el)

    abs_nodes = [
        # 90: маркированный список '–' с маркером на 2,0 см и текстом на 2,75 см
        _mk_abs(90, '4D544501', 'bullet', '\u2013', left_tw=1560, hanging_tw=426, tab_tw=1560),
        # 91: нумерованный список источников (1. на 1,5 см, перенос строки от 0 см)
        _mk_abs(91, '4D544502', 'decimal', '%1.', left_tw=0, first_line_tw=851, tab_tw=1247),
        # 92: нумерованный список в теле (1. на 2,0 см, текст на 2,75 см)
        _mk_abs(92, '4D544503', 'decimal', '%1.', left_tw=1560, hanging_tw=426, tab_tw=1560),
    ]

    # Вставляем abstractNum перед первым <w:num> по схеме OOXML
    first_num = root.find(W + 'num')
    if first_num is not None:
        idx = list(root).index(first_num)
        for off, ab in enumerate(abs_nodes):
            root.insert(idx + off, ab)
    else:
        for ab in abs_nodes:
            root.append(ab)

    def _mk_num(num_id: int, abs_id: int, restart: bool = False):
        num = etree.SubElement(root, W + 'num')
        num.set(W + 'numId', str(num_id))
        etree.SubElement(num, W + 'abstractNumId').set(W + 'val', str(abs_id))
        if restart:
            ov = etree.SubElement(num, W + 'lvlOverride')
            ov.set(W + 'ilvl', '0')
            etree.SubElement(ov, W + 'startOverride').set(W + 'val', '1')

    _mk_num(90, 90, restart=False)
    _mk_num(91, 91, restart=True)
    for nid in (body_num_ids or []):
        _mk_num(nid, 92, restart=True)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
