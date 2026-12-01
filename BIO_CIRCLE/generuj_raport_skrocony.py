#!/usr/bin/env python3
"""Raport skrócony audytu greenwashingu dla bio-circle.com.pl.

Skład jak build_short_report() w MOWI/generuj_raporty_mowi_com.py
oraz generuj_raport_skrocony.py / wzory/WZOR_raport_skrocony.docx.
Nie używa ReportDoc. Treść: INSTRUKCJA_GENEROWANIA_RAPORTOW.md.
Stan witryny: 26 listopada 2026 r.
"""

import sys
from io import BytesIO
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import docx
from PIL import Image
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

from generuj_raport_skrocony import (
    BLUE,
    CYAN_SOFT,
    DANGER,
    DARK,
    MUTED,
    NAVY,
    PAGE_W,
    WARNING,
    WHITE,
    _borders,
    _cant_split,
    _cell_p,
    _clear_paragraph,
    _field,
    _lock,
    _mar,
    _nil_cell_borders,
    _nil_table_borders,
    _no_snap,
    _p_border_bottom,
    _row_height,
    _run,
    _shd,
    _widow,
)
from sklad_raportu import VERDICT_RED, default_logo

OUT = Path(__file__).resolve().parent / "Raport_Skrocony_Audytu_Greenwashingu_Bio_Circle.docx"
SHOT = Path(__file__).resolve().parent / "zrodla" / "zrzut_nature_boost_eco_100.png"
AUDIT_DATE = "26 listopada 2026 r."
COMPANY = "BIO-CIRCLE"

FINDINGS = [
    (
        "01",
        "„100% składników jest biodegradowalnych.”",
        "UZNK art. 16 ust. 1 pkt 2 i ust. 2. Dla konsumenta: UPNPR art. 5 ust. 1.",
        "WYSOKIE",
        "Liczba 100% stoi naprzeciw wpisu „Brak danych.” w sekcji 12.2 karty charakterystyki.",
    ),
    (
        "02",
        "„Nie zawiera żadnych szkodliwych substancji.”",
        "UZNK art. 16 ust. 1 pkt 2 i ust. 2. Dla konsumenta: UPNPR art. 5 ust. 1 i ust. 2 pkt 2.",
        "WYSOKIE",
        "Brak piktogramu i brak na liście kandydackiej są podane jako brak wszelkich substancji szkodliwych.",
    ),
    (
        "03",
        "„Nasz aktualny certyfikat ISO 14001.”",
        "UZNK art. 16 ust. 1 pkt 2 i ust. 2. Dla konsumenta: UPNPR art. 5 ust. 1.",
        "WYSOKIE",
        "Link nazwany aktualnym prowadzi do pliku z 2017 r. i w dniu audytu nie działał. Ważny certyfikat wymienia GmbH, nie spółkę polską.",
    ),
]


def screenshot_stream():
    """Kadr karty produktu: skutki EU Ecolabel i opis „BIODEGRADOWALNY”, bez dalszej harmonijki."""
    image = Image.open(SHOT).convert("RGB")
    width, height = image.size
    bottom = min(height, 580)
    right = max(1, width - 18)
    crop = image.crop((0, 0, right, bottom))
    stream = BytesIO()
    crop.save(stream, format="PNG", optimize=True)
    stream.seek(0)
    return stream


def build():
    doc = docx.Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = DARK
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), "Arial")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(2.55)
    section.bottom_margin = Cm(1.95)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.header_distance = Cm(0.42)
    section.footer_distance = Cm(0.45)

    grid = section._sectPr.find(qn("w:docGrid"))
    if grid is None:
        grid = OxmlElement("w:docGrid")
        section._sectPr.append(grid)
    grid.set(qn("w:type"), "default")
    grid.set(qn("w:linePitch"), "360")

    settings = doc.settings.element
    for el in settings.findall(".//" + qn("w:compatSetting")):
        if el.get(qn("w:name")) == "compatibilityMode":
            el.set(qn("w:val"), "15")
    theme_lang = settings.find(qn("w:themeFontLang"))
    if theme_lang is not None:
        theme_lang.set(qn("w:val"), "pl-PL")
    compat = settings.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        settings.append(compat)
    compat.append(OxmlElement("w:doNotUseHTMLParagraphAutoSpacing"))

    props = doc.core_properties
    props.author = "ESG Institute"
    props.category = "Audyt greenwashingu"
    props.subject = "Raport skrócony audytu ryzyk greenwashingu — Bio-Circle Surface Technology Sp. z o.o."
    props.title = "Raport skrócony audytu ryzyk greenwashingu — BIO-CIRCLE"
    props.comments = "ESG Institute · esginstitute.eu · raport skrócony · 26 listopada 2026 r."

    def para(
        text,
        size=10.5,
        bold=False,
        italic=False,
        color=DARK,
        before=0,
        after=8,
        align="left",
        keep_next=False,
        keep_lines=False,
        page_break=False,
        first=0,
        lang="pl-PL",
        tracking=None,
        space=1.15,
    ):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.line_spacing = space
        if first:
            fmt.first_line_indent = Cm(first)
        if align == "justify":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif align == "center":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == "right":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _widow(paragraph, keep_next, keep_lines, page_break)
        _run(paragraph.add_run(text), size, bold, italic, color, lang=lang, tracking=tracking)
        return paragraph

    def rich(parts, size=10.5, before=0, after=8, keep_next=False, keep_lines=False, space=1.15):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.line_spacing = space
        _widow(paragraph, keep_next, keep_lines, False)
        for text, bold, italic, color, lang in parts:
            _run(paragraph.add_run(text), size, bold, italic, color, lang=lang)
        return paragraph

    def body(text, size=10.5, color=DARK, before=2, after=8, keep_next=False, keep_lines=True, first=0.75, lang="pl-PL"):
        return para(
            text,
            size=size,
            color=color,
            before=before,
            after=after,
            align="justify",
            keep_next=keep_next,
            keep_lines=keep_lines,
            first=first,
            lang=lang,
        )

    def start_page():
        paragraph = doc.add_paragraph()
        _clear_paragraph(paragraph)
        _widow(paragraph, page_break=True)
        spacing = paragraph._p.get_or_add_pPr().find(qn("w:spacing"))
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")
        spacing.set(qn("w:line"), "40")
        spacing.set(qn("w:lineRule"), "exact")
        return paragraph

    def heading(number, title, new_page=False):
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0 if new_page else 16)
        fmt.space_after = Pt(8)
        fmt.line_spacing = 1.05
        _widow(paragraph, keep_next=True, keep_lines=True, page_break=new_page)
        _run(paragraph.add_run(number + ".  " + title), 14, True, False, NAVY)
        _p_border_bottom(paragraph, "D5DDE3", "12", "8")
        return paragraph

    def label(text):
        return para(text, size=9, bold=True, color=BLUE, before=12, after=5, keep_next=True, keep_lines=True, tracking=32)

    def band(fill, left_color, paragraphs, gap_after=8):
        table = doc.add_table(rows=1, cols=2)
        _lock(table, [0.18, PAGE_W - 0.18])
        _nil_table_borders(table)
        rail, body_cell = table.rows[0].cells
        _shd(rail, left_color)
        _shd(body_cell, fill)
        _mar(rail, 0, 0, 0, 0)
        _mar(body_cell, 100, 100, 160, 150)
        _borders(rail, left_color, "2", "2", left_color)
        _borders(body_cell, fill, "2", "2", fill)
        _clear_paragraph(rail.paragraphs[0])
        first = True
        for text, size, bold, italic, color, lang in paragraphs:
            if first:
                p = body_cell.paragraphs[0]
                _clear_paragraph(p)
                first = False
            else:
                p = body_cell.add_paragraph()
                _no_snap(p)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (bold or italic) else WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.widow_control = True
            _run(p.add_run(text), size, bold, italic, color, lang=lang)
        if body_cell.paragraphs:
            body_cell.paragraphs[-1].paragraph_format.space_after = Pt(0)
        _cant_split(table.rows[0])
        gap = doc.add_paragraph()
        _clear_paragraph(gap)
        gap.paragraph_format.space_after = Pt(gap_after)

    logo_path = default_logo()
    if logo_path is None or not logo_path.exists():
        for candidate in (ROOT / "MOWI" / "esg_logo_white.png", ROOT / "ESG" / "esg_logo_white.png"):
            if candidate.exists():
                logo_path = candidate
                break
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    _clear_paragraph(hp)
    htable = header.add_table(2, 2, Cm(PAGE_W))
    _lock(htable, [8.4, PAGE_W - 8.4])
    _nil_table_borders(htable)
    left, right = htable.rows[0].cells
    for cell in (left, right):
        _shd(cell, "08181F")
        _mar(cell, 80, 70, 140, 140)
        _nil_cell_borders(cell)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    lp = _cell_p(left)
    if logo_path and logo_path.exists():
        lp.add_run().add_picture(str(logo_path), width=Cm(4.15))
    else:
        _run(lp.add_run("ESG INSTITUTE"), 11, True, False, WHITE)
    rp = _cell_p(right)
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _run(rp.add_run("Raport skrócony"), 8, True, False, CYAN_SOFT)
    rp2 = right.add_paragraph()
    _clear_paragraph(rp2)
    rp2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _run(rp2.add_run(COMPANY), 8, True, False, WHITE)
    _run(rp2.add_run("   ·   esginstitute.eu"), 8, False, False, CYAN_SOFT)

    stripe_a, stripe_b = htable.rows[1].cells
    stripe_a.merge(stripe_b)
    stripe = htable.rows[1].cells[0]
    _shd(stripe, "2F8DBC")
    _mar(stripe, 0, 0, 0, 0)
    _nil_cell_borders(stripe)
    _clear_paragraph(stripe.paragraphs[0])
    _row_height(htable.rows[1], 70, "exact")

    hp_el = hp._p
    if hp_el.getparent() is not None and not hp_el.xpath(".//w:drawing"):
        hp_el.getparent().remove(hp_el)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    _clear_paragraph(fp)
    fp.paragraph_format.space_before = Pt(4)
    p_pr = fp._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:pos"), str(int(round(PAGE_W / 2.54 * 1440))))
    tabs.append(tab)
    p_pr.append(tabs)
    p_bdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), "12")
    top.set(qn("w:space"), "8")
    top.set(qn("w:color"), "D5DDE3")
    p_bdr.append(top)
    p_pr.append(p_bdr)
    _run(
        fp.add_run("ESG Institute Sp. z o.o.   ·   esginstitute.eu   ·   raport skrócony   ·   " + COMPANY),
        8,
        False,
        False,
        MUTED,
    )
    _run(fp.add_run("\t"), 8, False, False, MUTED)
    _field(fp, "PAGE")
    _run(fp.add_run("  /  "), 8, False, False, MUTED)
    _field(fp, "NUMPAGES")

    para(
        "ESG INSTITUTE   ·   RAPORT AUDYTU REGULACYJNEGO I ŚRODOWISKOWEGO",
        size=8.5,
        bold=True,
        color=BLUE,
        before=4,
        after=4,
        keep_next=True,
        keep_lines=True,
        tracking=18,
    )
    para(
        "Audyt Ryzyk Greenwashingu: BIO-CIRCLE",
        size=20,
        bold=True,
        color=NAVY,
        before=0,
        after=8,
        keep_next=True,
        keep_lines=True,
        space=1.05,
    )
    para(
        "Raport skrócony. Weryfikacja publicznej witryny https://bio-circle.com.pl/ (strona główna, Making Green Work, Ochrona środowiska i jakość, karta Nature Boost Eco 100), stan na 26 listopada 2026 r. "
        "Werdykt opiera się na ustawie o zwalczaniu nieuczciwej konkurencji oraz, gdy stronę czyta konsument, na ustawie o przeciwdziałaniu nieuczciwym praktykom rynkowym. "
        "Czarna lista dyrektywy (UE) 2024/825 (EmpCo) wchodzi w życie w Polsce 27 września 2027 r.",
        size=10.5,
        italic=True,
        color=MUTED,
        before=2,
        after=10,
        space=1.2,
    )

    frame = doc.add_table(rows=1, cols=1)
    _lock(frame, [PAGE_W])
    _nil_table_borders(frame)
    fcell = frame.cell(0, 0)
    _shd(fcell, "FFFFFF")
    _mar(fcell, 60, 40, 70, 70)
    _borders(fcell, "E4E8EC", "6")
    fpict = _cell_p(fcell)
    fpict.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fpict.add_run().add_picture(screenshot_stream(), width=Cm(PAGE_W - 0.7))
    cap = fcell.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap.paragraph_format.space_before = Pt(4)
    cap.paragraph_format.space_after = Pt(0)
    cap.paragraph_format.line_spacing = 1.05
    _run(
        cap.add_run(
            "Fragment karty Nature Boost Eco 100 na https://bio-circle.com.pl/ z 26 listopada 2026 r. "
            "Pod zdaniem o EU Ecolabel strona wypisuje skutki znaku, w tym „produkt pierwszego wyboru”, "
            "a w opisie nazywa środek biodegradowalnym."
        ),
        8,
        False,
        True,
        MUTED,
    )
    after_frame = doc.add_paragraph()
    _clear_paragraph(after_frame)
    after_frame.paragraph_format.space_after = Pt(10)

    meta = [
        (
            "Badany podmiot",
            "Bio-Circle Surface Technology Sp. z o.o., ul. Połomińska 16, 40-585 Katowice (NIP 634-16-94-946, KRS 0000070801). "
            "Producentem Nature Boost Eco 100 według karty charakterystyki jest Bio-Circle Surface Technology GmbH, Berensweg 200, 33334 Gütersloh. "
            "Spółka polska jest w tej karcie dystrybutorem.",
        ),
        (
            "Przedmiot audytu",
            "Witryna https://bio-circle.com.pl/ (stan na 26.11.2026 r.): strona główna, Making Green Work, Ochrona środowiska i jakość, "
            "karta Nature Boost Eco 100 oraz aktualność z 14 marca 2025 r. Zestawienie z kartą charakterystyki Nature Boost Eco 100 z 7 lipca 2024 r. "
            "(wersja PL 1.0.1) i z certyfikatem ISO 14001:2015 nr 10551516 opublikowanym na bio-circle.de.",
        ),
        (
            "Sektor działalności",
            "Chemiczne środki czyszczące i urządzenia do czyszczenia części, w tym dla przemysłu, warsztatu i biura. "
            "Karta charakterystyki wskazuje zastosowanie przemysłowe. Sklep na stronie jest publiczny.",
        ),
        (
            "Reżim prawny",
            "Prawo obowiązujące: ustawa o zwalczaniu nieuczciwej konkurencji, t.j. Dz.U. z 2026 r. poz. 85, art. 16 ust. 1 pkt 2 i ust. 2; "
            "ustawa o przeciwdziałaniu nieuczciwym praktykom rynkowym, t.j. Dz.U. z 2023 r. poz. 845, art. 5, gdy czytelnikiem jest konsument. "
            "Ustawa z 4 września 2026 r. (Dz.U. z 2026 r. poz. 1353) wchodzi w życie 27 września 2027 r. "
            "W dniu audytu czarna lista EmpCo nie jest prawem polskim.",
        ),
        ("Data audytu", AUDIT_DATE),
        ("Werdykt operacyjny", VERDICT_RED),
    ]
    meta_table = doc.add_table(rows=len(meta), cols=2)
    _lock(meta_table, [3.9, PAGE_W - 3.9])
    _nil_table_borders(meta_table)
    for i, (field, value) in enumerate(meta):
        ck, cv = meta_table.rows[i].cells
        last = i == len(meta) - 1
        _shd(ck, "F4F7F8")
        _shd(cv, "FFFFFF")
        _mar(ck, 60, 60, 120, 80)
        _mar(cv, 60, 60, 120, 120)
        _borders(ck, "E4E8EC", "4")
        _borders(cv, "E4E8EC", "4")
        ck.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        pk, pv = _cell_p(ck), _cell_p(cv)
        pk.paragraph_format.space_after = Pt(0)
        pv.paragraph_format.space_after = Pt(0)
        pv.paragraph_format.line_spacing = 1.12
        pv.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _run(pk.add_run(field), 8, True, False, NAVY)
        _run(pv.add_run(value), 8.5, last, False, DANGER if last else DARK)
        _cant_split(meta_table.rows[i])

    start_page()
    band(
        "FDF2F4",
        "BE123C",
        [
            ("Werdykt. " + VERDICT_RED + ".", 12, True, False, NAVY, "pl-PL"),
            (
                "Karta Nature Boost Eco 100 podaje, że 100% składników jest biodegradowalnych i że środek nie zawiera żadnych szkodliwych substancji. "
                "Karta charakterystyki z 7 lipca 2024 r. w sekcji 12.2 przy zdolności do rozkładu wpisuje „Brak danych.”, a w sekcji 11 podaje, że mieszanina jako całość nie została przebadana. "
                "Art. 16 ust. 1 pkt 2 i ust. 2 ustawy o zwalczaniu nieuczciwej konkurencji obejmują reklamę, która wprowadza klienta w błąd co do składu i może wpłynąć na decyzję o nabyciu.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
            (
                "To samo zdanie na stronie publicznej może czytać konsument. Wtedy podstawą jest art. 5 ust. 1 ustawy o przeciwdziałaniu nieuczciwym praktykom rynkowym. "
                "Przy praktyce naruszającej prawo już obowiązujące wchodzi kara Prezesa UOKiK do 10% obrotu. "
                "Ustawa wdrażająca dyrektywę (UE) 2024/825 wchodzi w życie 27 września 2027 r. Do tej daty ogólne hasła „ekologiczny”, „przyjazny dla środowiska” i „Making Green Work” są przyszłym standardem, nie stwierdzonym naruszeniem krajowej czarnej listy.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
        ],
        gap_after=6,
    )

    heading("1", "Analiza wstępna")
    body(
        "Bio-Circle Surface Technology Sp. z o.o. w Katowicach prowadzi polską witrynę grupy Bio-Circle i sprzedaje chemię techniczną oraz urządzenia do czyszczenia części. "
        "Producentem Nature Boost Eco 100 jest według karty charakterystyki niemiecka spółka GmbH w Gütersloh. Spółka polska jest w tej karcie dystrybutorem. "
        "Narracja witryny opiera się na haśle „Making Green Work” i na karcie Nature Boost Eco 100, która łączy słowa „ekologiczny” i „biodegradowalny” z liczbą 100% oraz ze zdaniem o braku wszelkich szkodliwych substancji."
    )
    body(
        "Na witrynie są cztery twierdzenia, które spełniają przesłanki prawa już obowiązującego. Trzy z nich, o ryzyku wysokim, rozstrzygają werdykt i wchodzą do tego raportu skróconego. "
        "Czwarte, o udziale energii bez roku i zakładu, zostaje w raporcie pełnym. Hasła ogólne bez liczby nie są osobnym przypadkiem. Od 27 września 2027 r. będą wymagały zawężenia albo numeru licencji EU Ecolabel w tym samym miejscu."
    )

    heading("2", "Ustalenia")
    headers = ["ID", "Analizowane twierdzenie", "Podstawa prawna", "Ryzyko", "Istota"]
    col_w = [1.0, 4.35, 3.85, 2.85, 4.95]
    sum_table = doc.add_table(rows=1 + len(FINDINGS), cols=5)
    _lock(sum_table, col_w)
    _nil_table_borders(sum_table)
    for c_idx, head in enumerate(headers):
        cell = sum_table.rows[0].cells[c_idx]
        _shd(cell, "08181F")
        _mar(cell, 70, 70, 70, 70)
        _borders(cell, "08181F", "4", "4", "08181F")
        p = _cell_p(cell)
        if c_idx in (0, 3):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p.add_run(head), 8, True, False, WHITE)
    for r_idx, row in enumerate(FINDINGS):
        bg = "FFFFFF" if r_idx % 2 == 0 else "F7F9FC"
        for c_idx, val in enumerate(row):
            cell = sum_table.rows[r_idx + 1].cells[c_idx]
            _shd(cell, bg)
            _mar(cell, 70, 70, 70, 70)
            _borders(cell, "E4E8EC", "4")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = _cell_p(cell)
            p.paragraph_format.line_spacing = 1.12
            if c_idx in (0, 3):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if c_idx == 0:
                _run(p.add_run(val), 8.5, True, False, NAVY)
            elif c_idx == 3:
                _run(p.add_run(val), 8, True, False, WARNING)
            else:
                _run(p.add_run(val), 8, False, False, DARK)
        _cant_split(sum_table.rows[r_idx + 1])
    _cant_split(sum_table.rows[0])
    sum_table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))

    para(
        "Zestawienie prezentuje 3 kluczowe ryzyka spośród 4 zidentyfikowanych na witrynie bio-circle.com.pl (stan na 26 listopada 2026 r.).",
        size=10,
        italic=True,
        color=MUTED,
        before=10,
        after=2,
    )

    heading("3", "Szczegóły przypadków", new_page=True)
    para(
        "Przypadek 01.  Sto procent składników biodegradowalnych",
        size=13,
        bold=True,
        color=NAVY,
        before=10,
        after=4,
        keep_next=True,
        keep_lines=True,
        space=1.08,
    )
    rich(
        [
            ("Ryzyko: ", False, False, MUTED, "pl-PL"),
            ("wysokie.", True, False, WARNING, "pl-PL"),
        ],
        size=10.5,
        before=0,
        after=6,
        keep_next=True,
        keep_lines=True,
    )
    body(
        "Podstawa prawna: ustawa o zwalczaniu nieuczciwej konkurencji, t.j. Dz.U. z 2026 r. poz. 85, art. 16 ust. 1 pkt 2 i ust. 2. "
        "Gdy stronę czyta konsument: ustawa o przeciwdziałaniu nieuczciwym praktykom rynkowym, t.j. Dz.U. z 2023 r. poz. 845, art. 5 ust. 1. "
        "Przyszły standard EmpCo od 27 września 2027 r., jeszcze nie naruszenie krajowej czarnej listy: ogólne „ekologiczny” i „biodegradowalny” bez numeru licencji EU Ecolabel w tym samym zdaniu.",
        size=9.5,
        before=0,
        after=6,
        first=0,
        keep_lines=True,
    )

    label("Cytat źródłowy")
    for quote in (
        "Karta Nature Boost Eco 100, opis: „100% składników jest biodegradowalnych!”",
        "Aktualność z 14 marca 2025 r.: „Składniki są w 100% biodegradowalne, nie pozostają więc w środowisku jako szkodliwe i trwałe substancje.”",
        "Karta charakterystyki, 7 lipca 2024 r., sekcja 12.2: „Trwałość i zdolność do rozkładu. Brak danych.”",
    ):
        band("F4F7FB", "2F8DBC", [(quote, 10, False, True, DARK, "pl-PL")], gap_after=5)

    label("Ocena prawna")
    body(
        "Czytelnik karty Nature Boost Eco 100 odnosi wrażenie, że każdy składnik tego środka rozkłada się biologicznie i nie zostaje w środowisku jako substancja szkodliwa albo trwała. "
        "Zdanie podaje udział 100%. Nie podaje metody, czasu ani tego, czy w liczniku jest woda i składnik nieorganiczny."
    )
    body(
        "Karta charakterystyki z 7 lipca 2024 r. w sekcji o trwałości i zdolności do rozkładu wpisuje brak danych. "
        "Ta sama karta w sekcji 6.2 każe nie dopuścić produktu do wód powierzchniowych, kanalizacji i gruntu. "
        "Reklama, która podaje skład inaczej niż dokument bezpieczeństwa tego samego środka, może zmienić wybór środka czyszczącego."
    )
    body(
        "Od 27 września 2027 r. samo słowo „biodegradowalny” i „ekologiczny”, bez numeru licencji EU Ecolabel w tym samym miejscu, wejdzie dodatkowo w przyszły standard ogólnego hasła środowiskowego. "
        "Liczba 100% jest już dziś osobnym zdaniem o składzie."
    )

    naprawa = para(
        "Kierunek naprawy",
        size=14,
        bold=True,
        color=NAVY,
        before=0,
        after=8,
        keep_next=True,
        keep_lines=True,
        page_break=True,
        space=1.05,
    )
    _p_border_bottom(naprawa, "D5DDE3", "12", "8")
    body(
        "Zdjąć „100% składników jest biodegradowalnych” z karty produktu, z aktualności z 14 marca 2025 r. i z materiałów, które to zdanie powtarzają. "
        "Nie publikować skutku „nie pozostają w środowisku”, dopóki karta charakterystyki w sekcji 12.2 nie poda metody, czasu i zakresu. "
        "Znak EU Ecolabel na fotografii butelki zostaje przy numerze licencji wpisanym obok znaku.",
        before=4,
        after=8,
    )
    label("Dozwolone sformułowanie")
    band(
        "E8F0FA",
        "3A61B3",
        [
            (
                "Nature Boost Eco 100, art. A020912, jest środkiem myjącym na bazie wody do zastosowań przemysłowych. "
                "Karta charakterystyki z 7 lipca 2024 r. w sekcji 12.2 nie podaje danych o trwałości i zdolności do rozkładu.",
                10,
                False,
                True,
                DARK,
                "pl-PL",
            )
        ],
        gap_after=4,
    )

    pozostale = para(
        "Pozostałe przypadki",
        size=14,
        bold=True,
        color=NAVY,
        before=0,
        after=10,
        keep_next=True,
        keep_lines=True,
        page_break=True,
        space=1.05,
    )
    _p_border_bottom(pozostale, "D5DDE3", "12", "8")
    band(
        "F7F9FC",
        "08181F",
        [
            ("02     Brak wszelkich substancji szkodliwych", 11, True, False, NAVY, "pl-PL"),
            ("Ryzyko: wysokie.", 10, True, False, WARNING, "pl-PL"),
            (
                "Karta Nature Boost Eco 100 i strona Making Green Work biorą brak piktogramu CLP oraz brak na liście kandydackiej ECHA za brak wszelkich substancji szkodliwych. "
                "Karta charakterystyki z 7 lipca 2024 r. podaje, że mieszanina jako całość nie została przebadana.",
                10,
                False,
                False,
                DARK,
                "pl-PL",
            ),
        ],
        gap_after=8,
    )
    band(
        "F7F9FC",
        "08181F",
        [
            ("03     Aktualny certyfikat ISO 14001", 11, True, False, NAVY, "pl-PL"),
            ("Ryzyko: wysokie.", 10, True, False, WARNING, "pl-PL"),
            (
                "Link nazwany aktualnym certyfikatem prowadzi do pliku ISO14001_Certificate_2017_EN.pdf i w dniu audytu nie działał. "
                "Certyfikat ważny w dniu audytu wymienia Bio-Circle Surface Technology GmbH w Gütersloh, nie spółkę polską.",
                10,
                False,
                False,
                DARK,
                "pl-PL",
            ),
        ],
        gap_after=8,
    )
    band(
        "F4F7FB",
        "3A61B3",
        [
            ("Reszta po zakupie pełnej wersji.", 11, True, False, NAVY, "pl-PL"),
            (
                "Pełna analiza przypadku o udziale energii („większość” i „duża część” bez roku, zakładu i metody), rozdział o ryzykach prawnych i finansowych "
                "oraz czterostopniowy harmonogram działań naprawczych przed 27 września 2027 r. dostępne są w pełnym raporcie audytu ESG Institute.",
                10.5,
                False,
                False,
                DARK,
                "pl-PL",
            ),
        ],
        gap_after=0,
    )

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT))
    return OUT


if __name__ == "__main__":
    print(build())
