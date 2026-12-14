# Файл: src/title_engine.py
"""
Генератор титульных листов с жестким соблюдением сетки ГОСТ и защитой от съезжания верстки.
"""

from typing import Optional
from docx import Document
from docx.shared import Pt, Mm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from src.schema import DocProfile, TitleDefaults


def create_title_page(doc: Document, profile: DocProfile, data: TitleDefaults):
    """
    Генерирует первую страницу (титульный лист) в первом разделе документа.
    """
    # Настраиваем первый раздел (титульный)
    sec_title = doc.sections[0]
    sec_title.page_width = Mm(210)
    sec_title.page_height = Mm(297)
    sec_title.left_margin = Mm(profile.page.margins.left_mm)
    sec_title.right_margin = Mm(profile.page.margins.right_mm)
    sec_title.top_margin = Mm(profile.page.margins.top_mm)
    sec_title.bottom_margin = Mm(profile.page.margins.bottom_mm)

    # Отключаем колонтитулы на титульнике
    sec_title.different_first_page_header_footer = True
    sec_title.header.is_linked_to_previous = False
    sec_title.footer.is_linked_to_previous = False
    for p in sec_title.header.paragraphs:
        p.text = ""
    for p in sec_title.footer.paragraphs:
        p.text = ""
    # Проверяем тип шаблона титульного листа
    tpl = getattr(profile.title_page, "template", "college") if hasattr(profile, "title_page") else "college"
    if tpl == "kbgu_referat":
        is_en = getattr(getattr(profile, "title_page", None), "lang", "ru") == "en"

        def _add_tline(text: str, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt: float = 14.0, bold: bool = False,
                       before_pt: float = 0.0, after_pt: float = 0.0, line_sp: float = 1.15):
            p = doc.add_paragraph()
            p.alignment = align
            p.paragraph_format.first_line_indent = Mm(0)
            p.paragraph_format.space_before = Pt(before_pt)
            p.paragraph_format.space_after = Pt(after_pt)
            p.paragraph_format.line_spacing = line_sp
            r = p.add_run(text)
            r.font.name = profile.body.font_family
            r.font.size = Pt(size_pt)
            r.font.bold = bold
            return p

        if data.ministry:
            _add_tline(data.ministry, size_pt=12.0, bold=True, after_pt=4.0)
        _add_tline(data.institution, size_pt=12.0, bold=True, after_pt=12.0)
        if data.faculty:
            _add_tline(data.faculty, size_pt=14.0, bold=False, after_pt=14.0)
        if data.department:
            _add_tline(data.department, size_pt=14.0, bold=False, after_pt=24.0)

        if data.discipline:
            disc_str = data.discipline.strip()
            if is_en:
                disc_text = disc_str if disc_str.lower().startswith("discipline:") else f'Discipline: "{disc_str}"'
            else:
                disc_text = disc_str if disc_str.lower().startswith("дисциплина:") else f"Дисциплина: «{disc_str}»"
            _add_tline(disc_text, size_pt=14.0, bold=False, before_pt=12.0, after_pt=8.0)

        _add_tline(data.work_type.upper(), size_pt=14.0, bold=True, before_pt=2.0, after_pt=8.0)
        theme_text = f'Topic: "{data.theme}"' if is_en else f"Тема: «{data.theme}»"
        _add_tline(theme_text, size_pt=14.0, bold=False, before_pt=2.0, after_pt=96.0 if is_en else 120.0)

        author_prefix = "Prepared by:" if is_en else "Работу выполнил:"
        _add_tline(f"{author_prefix} {data.student_name}", align=WD_ALIGN_PARAGRAPH.RIGHT,
                   size_pt=14.0, bold=False, after_pt=4.0, line_sp=1.3)
        if data.student_group:
            _add_tline(data.student_group.strip(), align=WD_ALIGN_PARAGRAPH.RIGHT,
                       size_pt=14.0, bold=False, after_pt=4.0, line_sp=1.3)
        default_sup = "Lecturer" if is_en else "Преподаватель"
        sup_title = (data.supervisor_title or default_sup).strip().rstrip(":")
        sup_cap = sup_title[0].upper() + sup_title[1:] if sup_title else default_sup
        _add_tline(f"{sup_cap}: {data.supervisor_name}", align=WD_ALIGN_PARAGRAPH.RIGHT,
                   size_pt=14.0, bold=False, after_pt=56.0 if is_en else 64.0, line_sp=1.3)

        bottom_text = str(data.city) if str(data.year) in str(data.city) else f"{data.city} {data.year}."
        _add_tline(bottom_text, size_pt=14.0, bold=False, before_pt=12.0, after_pt=0.0)

        sec_main = doc.add_section()
        sec_main.page_width = Mm(210)
        sec_main.page_height = Mm(297)
        sec_main.left_margin = Mm(profile.page.margins.left_mm)
        sec_main.right_margin = Mm(profile.page.margins.right_mm)
        sec_main.top_margin = Mm(profile.page.margins.top_mm)
        sec_main.bottom_margin = Mm(profile.page.margins.bottom_mm)

        if profile.page.page_numbering.enabled:
            setup_page_numbering(sec_main, profile, hide_first_page=False)

        return sec_main

    if tpl in ("cdt_methodological", "cdt_metallurg"):
        # 1. Шапка: учреждение дополнительного образования
        p_inst1 = doc.add_paragraph()
        p_inst1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_inst1.paragraph_format.space_before = Pt(0)
        p_inst1.paragraph_format.space_after = Pt(1)
        p_inst1.paragraph_format.line_spacing = 1.0
        r_inst1 = p_inst1.add_run("Муниципальное бюджетное образовательное учреждение дополнительного образования")
        r_inst1.font.name = profile.body.font_family
        r_inst1.font.size = Pt(12)

        inst_title = data.organization or data.institution or "Центр детского творчества"
        p_inst2 = doc.add_paragraph()
        p_inst2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_inst2.paragraph_format.space_before = Pt(0)
        p_inst2.paragraph_format.space_after = Pt(20)
        p_inst2.paragraph_format.line_spacing = 1.0
        r_inst2 = p_inst2.add_run(inst_title)
        r_inst2.font.name = profile.body.font_family
        r_inst2.font.size = Pt(12)

        # 2. Мероприятие / Семинар / Конкурс
        if data.event_name:
            for ev_line in data.event_name.strip().split("\n"):
                p_ev = doc.add_paragraph()
                p_ev.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_ev.paragraph_format.space_before = Pt(1)
                p_ev.paragraph_format.space_after = Pt(1)
                p_ev.paragraph_format.line_spacing = 1.15
                r_ev = p_ev.add_run(ev_line.strip())
                r_ev.font.name = profile.body.font_family
                r_ev.font.size = Pt(12)

        if data.nomination:
            p_nom = doc.add_paragraph()
            p_nom.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_nom.paragraph_format.space_before = Pt(2)
            p_nom.paragraph_format.space_after = Pt(20)
            p_nom.paragraph_format.line_spacing = 1.15
            r_nom = p_nom.add_run(data.nomination)
            r_nom.font.name = profile.body.font_family
            r_nom.font.size = Pt(12)
        else:
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_before = Pt(14)
            p_space.paragraph_format.space_after = Pt(0)

        # 3. Тема (ЗАГЛАВНЫМИ, жирным, 14pt)
        p_theme = doc.add_paragraph()
        p_theme.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_theme.paragraph_format.space_before = Pt(20)
        p_theme.paragraph_format.space_after = Pt(24)
        p_theme.paragraph_format.line_spacing = 1.15
        r_th = p_theme.add_run(data.theme.upper())
        r_th.font.name = profile.body.font_family
        r_th.font.size = Pt(14)
        r_th.font.bold = True

        # 4. Вид методической разработки и категория
        p_type = doc.add_paragraph()
        p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_type.paragraph_format.space_before = Pt(4)
        p_type.paragraph_format.space_after = Pt(2)
        p_type.paragraph_format.line_spacing = 1.15
        r_t = p_type.add_run(f"Вид методической разработки: {data.work_type}")
        r_t.font.name = profile.body.font_family
        r_t.font.size = Pt(12)

        if data.category_students:
            p_cat = doc.add_paragraph()
            p_cat.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cat.paragraph_format.space_before = Pt(0)
            p_cat.paragraph_format.space_after = Pt(24)
            p_cat.paragraph_format.line_spacing = 1.15
            r_cat = p_cat.add_run(f"Категория обучающихся: {data.category_students}")
            r_cat.font.name = profile.body.font_family
            r_cat.font.size = Pt(12)

        # 5. Авторы-составители
        p_auth_head = doc.add_paragraph()
        p_auth_head.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_auth_head.paragraph_format.space_before = Pt(20)
        p_auth_head.paragraph_format.space_after = Pt(2)
        p_auth_head.paragraph_format.line_spacing = 1.15
        has_co = bool(data.co_authors)
        r_ah = p_auth_head.add_run("Авторы-составители:" if has_co else "Автор-составитель:")
        r_ah.font.name = profile.body.font_family
        r_ah.font.size = Pt(12)

        p_author = doc.add_paragraph()
        p_author.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_author.paragraph_format.space_before = Pt(0)
        p_author.paragraph_format.space_after = Pt(2)
        p_author.paragraph_format.line_spacing = 1.15
        author_name = data.student_name if (data.student_name and data.student_name != "Иванов И. И.") else (data.supervisor_name or "Педагог")
        author_title = data.author_title or "педагог дополнительного образования"
        r_a = p_author.add_run(f"{author_name}, {author_title}")
        r_a.font.name = profile.body.font_family
        r_a.font.size = Pt(12)

        if data.co_authors:
            for co in data.co_authors.strip().split("\n"):
                p_co = doc.add_paragraph()
                p_co.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_co.paragraph_format.space_before = Pt(0)
                p_co.paragraph_format.space_after = Pt(2)
                p_co.paragraph_format.line_spacing = 1.15
                r_co = p_co.add_run(co.strip())
                r_co.font.name = profile.body.font_family
                r_co.font.size = Pt(12)

        # 6. Город и год внизу
        p_bottom = doc.add_paragraph()
        p_bottom.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_bottom.paragraph_format.space_before = Pt(40)
        p_bottom.paragraph_format.space_after = Pt(0)
        r_bottom = p_bottom.add_run(f"{data.city}, {data.year}")
        r_bottom.font.name = profile.body.font_family
        r_bottom.font.size = Pt(12)

        sec_main = doc.add_section()
        sec_main.page_width = Mm(210)
        sec_main.page_height = Mm(297)
        sec_main.left_margin = Mm(profile.page.margins.left_mm)
        sec_main.right_margin = Mm(profile.page.margins.right_mm)
        sec_main.top_margin = Mm(profile.page.margins.top_mm)
        sec_main.bottom_margin = Mm(profile.page.margins.bottom_mm)

        if profile.page.page_numbering.enabled:
            setup_page_numbering(sec_main, profile, hide_first_page=False)

        return sec_main

    elif tpl == "pedagogical" or data.author_title:
        # 1. Шапка: Учредитель / Министерство (если указано)
        if data.ministry:
            p_min = doc.add_paragraph()
            p_min.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_min.paragraph_format.space_before = Pt(0)
            p_min.paragraph_format.space_after = Pt(2)
            p_min.paragraph_format.line_spacing = 1.15
            run_min = p_min.add_run(data.ministry)
            run_min.font.name = profile.body.font_family
            run_min.font.size = Pt(11)

        # 2. Образовательная организация
        p_inst = doc.add_paragraph()
        p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_inst.paragraph_format.space_before = Pt(2)
        p_inst.paragraph_format.space_after = Pt(4)
        p_inst.paragraph_format.line_spacing = 1.15
        inst_title = data.organization or data.institution
        run_inst = p_inst.add_run(inst_title)
        run_inst.font.name = profile.body.font_family
        run_inst.font.size = Pt(12)
        run_inst.font.bold = True

        # 3. Отделение / Кружок / Объединение (если есть)
        if data.department:
            p_dep = doc.add_paragraph()
            p_dep.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_dep.paragraph_format.space_before = Pt(0)
            p_dep.paragraph_format.space_after = Pt(20)
            p_dep.paragraph_format.line_spacing = 1.15
            run_dep = p_dep.add_run(data.department)
            run_dep.font.name = profile.body.font_family
            run_dep.font.size = Pt(11)

        # 4. Тип работы
        p_type = doc.add_paragraph()
        p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_type.paragraph_format.space_before = Pt(36)
        p_type.paragraph_format.space_after = Pt(12)
        run_type = p_type.add_run(data.work_type.upper())
        run_type.font.name = profile.body.font_family
        run_type.font.size = Pt(16)
        run_type.font.bold = True

        # 5. Тема
        p_theme = doc.add_paragraph()
        p_theme.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_theme.paragraph_format.space_before = Pt(12)
        p_theme.paragraph_format.space_after = Pt(36)
        run_theme = p_theme.add_run(f"«{data.theme}»")
        run_theme.font.name = profile.body.font_family
        run_theme.font.size = Pt(14)
        run_theme.font.bold = True

        # 6. Блок автора (справа)
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.RIGHT
        tbl.autofit = False
        col_widths = [Mm(45), Mm(75)]
        for row in tbl.rows:
            for idx, width in enumerate(col_widths):
                row.cells[idx].width = width
                tcPr = row.cells[idx]._tc.get_or_add_tcPr()
                tcBorders = parse_xml(r'''
                    <w:tcBorders %s>
                        <w:top w:val="none"/>
                        <w:left w:val="none"/>
                        <w:bottom w:val="none"/>
                        <w:right w:val="none"/>
                    </w:tcBorders>
                ''' % nsdecls('w'))
                tcPr.append(tcBorders)

        cell_00 = tbl.cell(0, 0)
        p_00 = cell_00.paragraphs[0]
        p_00.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r0 = p_00.add_run("Подготовил(а):")
        r0.font.name = profile.body.font_family
        r0.font.size = Pt(12)

        cell_01 = tbl.cell(0, 1)
        p_01 = cell_01.paragraphs[0]
        p_01.alignment = WD_ALIGN_PARAGRAPH.LEFT
        author_pos = data.author_title or "педагог дополнительного образования"
        author_name = data.student_name if (data.student_name and data.student_name != "Иванов И. И.") else (data.supervisor_name or "Педагог")
        r1 = p_01.add_run(f"{author_pos}\n{author_name}")
        r1.font.name = profile.body.font_family
        r1.font.size = Pt(12)
        r1.font.bold = True

        # 7. Город и год внизу
        p_bottom = doc.add_paragraph()
        p_bottom.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_bottom.paragraph_format.space_before = Pt(48)
        p_bottom.paragraph_format.space_after = Pt(0)
        bottom_text = f"{data.city} - {data.year}" if str(data.year) not in str(data.city) else str(data.city)
        r_bottom = p_bottom.add_run(bottom_text)
        r_bottom.font.name = profile.body.font_family
        r_bottom.font.size = Pt(12)

        sec_main = doc.add_section()
        sec_main.page_width = Mm(210)
        sec_main.page_height = Mm(297)
        sec_main.left_margin = Mm(profile.page.margins.left_mm)
        sec_main.right_margin = Mm(profile.page.margins.right_mm)
        sec_main.top_margin = Mm(profile.page.margins.top_mm)
        sec_main.bottom_margin = Mm(profile.page.margins.bottom_mm)

        if profile.page.page_numbering.enabled:
            setup_page_numbering(sec_main, profile, hide_first_page=False)

        return sec_main

    # 1. Шапка: Министерство
    p_min = doc.add_paragraph()
    p_min.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_min.paragraph_format.space_before = Pt(0)
    p_min.paragraph_format.space_after = Pt(2)
    p_min.paragraph_format.line_spacing = 1.15
    run_min = p_min.add_run(data.ministry)
    run_min.font.name = profile.body.font_family
    run_min.font.size = Pt(11)
    run_min.font.bold = True

    # 2. Учебное заведение
    p_inst = doc.add_paragraph()
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.space_before = Pt(2)
    p_inst.paragraph_format.space_after = Pt(4)
    p_inst.paragraph_format.line_spacing = 1.15
    run_inst = p_inst.add_run(data.institution)
    run_inst.font.name = profile.body.font_family
    run_inst.font.size = Pt(13)
    run_inst.font.bold = True

    # 3. Факультет / Академия
    if data.faculty:
        p_fac = doc.add_paragraph()
        p_fac.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_fac.paragraph_format.space_before = Pt(0)
        p_fac.paragraph_format.space_after = Pt(2)
        p_fac.paragraph_format.line_spacing = 1.15
        run_fac = p_fac.add_run(data.faculty)
        run_fac.font.name = profile.body.font_family
        run_fac.font.size = Pt(12)

    # 3b. Отделение / Кафедра
    if data.department:
        p_dep = doc.add_paragraph()
        p_dep.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_dep.paragraph_format.space_before = Pt(0)
        p_dep.paragraph_format.space_after = Pt(2)
        p_dep.paragraph_format.line_spacing = 1.15
        run_dep = p_dep.add_run(data.department)
        run_dep.font.name = profile.body.font_family
        run_dep.font.size = Pt(12)

    is_en = getattr(getattr(profile, "title_page", None), "lang", "ru") == "en"

    # 4. Специальность
    if data.specialty:
        p_spec = doc.add_paragraph()
        p_spec.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_spec.paragraph_format.space_before = Pt(2)
        p_spec.paragraph_format.space_after = Pt(24)
        spec_str = data.specialty.strip()
        if is_en:
            spec_text = spec_str if spec_str.lower().startswith("specialty") else f"Specialty: {spec_str}"
        else:
            spec_text = spec_str if spec_str.lower().startswith("специальность") else f"Специальность: {spec_str}"
        run_spec = p_spec.add_run(spec_text)
        run_spec.font.name = profile.body.font_family
        run_spec.font.size = Pt(12)
    # 5. Тип работы (КУРСОВОЙ ПРОЕКТ / ДИПЛОМНЫЙ ПРОЕКТ)
    p_type = doc.add_paragraph()
    p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_type.paragraph_format.space_before = Pt(24)
    p_type.paragraph_format.space_after = Pt(6)
    run_type = p_type.add_run(data.work_type.upper())
    run_type.font.name = profile.body.font_family
    run_type.font.size = Pt(16)
    run_type.font.bold = True

    # 6. Дисциплина (если указана)
    if data.discipline:
        p_disc = doc.add_paragraph()
        p_disc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_disc.paragraph_format.space_before = Pt(0)
        p_disc.paragraph_format.space_after = Pt(12)
        disc_str = data.discipline.strip()
        if is_en:
            disc_text = disc_str if disc_str.lower().startswith("in ") else f'in "{disc_str}"'
        elif disc_str.lower().startswith("по "):
            disc_text = disc_str
        elif "мдк" in disc_str.lower():
            disc_text = f"по МДК: «{disc_str}»"
        else:
            disc_text = f"по дисциплине: «{disc_str}»"
        run_disc = p_disc.add_run(disc_text)
        run_disc.font.name = profile.body.font_family
        run_disc.font.size = Pt(13)

    # 7. Тема проекта
    p_theme = doc.add_paragraph()
    p_theme.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_theme.paragraph_format.space_before = Pt(12)
    p_theme.paragraph_format.space_after = Pt(36)
    run_theme_label = p_theme.add_run("Topic: " if is_en else "на тему: ")
    run_theme_label.font.name = profile.body.font_family
    run_theme_label.font.size = Pt(14)
    theme_quoted = f'"{data.theme}"' if is_en else f"«{data.theme}»"
    run_theme = p_theme.add_run(theme_quoted)
    run_theme.font.name = profile.body.font_family
    run_theme.font.size = Pt(14)
    run_theme.font.bold = True

    # 8. Блок подписей (Таблица из 2 колонок без границ, прижатая вправо)
    tbl = doc.add_table(rows=2, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.RIGHT
    tbl.autofit = False

    # Задаем ширину колонок
    col_widths = [Mm(40), Mm(80)]
    for row in tbl.rows:
        for idx, width in enumerate(col_widths):
            row.cells[idx].width = width

    # Убираем все границы у таблицы
    for row in tbl.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            tcBorders = parse_xml(r'''
                <w:tcBorders %s>
                    <w:top w:val="none"/>
                    <w:left w:val="none"/>
                    <w:bottom w:val="none"/>
                    <w:right w:val="none"/>
                </w:tcBorders>
            ''' % nsdecls('w'))
            tcPr.append(tcBorders)

    # Заполняем "Выполнил"
    cell_00 = tbl.cell(0, 0)
    p_00 = cell_00.paragraphs[0]
    p_00.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p_00.add_run("Submitted by:" if is_en else "Выполнил:")
    r.font.name = profile.body.font_family
    r.font.size = Pt(12)

    cell_01 = tbl.cell(0, 1)
    p_01 = cell_01.paragraphs[0]
    p_01.alignment = WD_ALIGN_PARAGRAPH.LEFT
    grp_str = data.student_group.strip()
    if is_en:
        grp_line = grp_str if "student" in grp_str.lower() else f"student, {grp_str}"
    else:
        grp_line = grp_str if grp_str.lower().startswith("студент") else f"студент {grp_str}"
    r = p_01.add_run(f"{grp_line}\n{data.student_name}")
    r.font.name = profile.body.font_family
    r.font.size = Pt(12)
    r.font.bold = True

    # Заполняем "Проверил"
    cell_10 = tbl.cell(1, 0)
    p_10 = cell_10.paragraphs[0]
    p_10.paragraph_format.space_before = Pt(8)
    p_10.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p_10.add_run("Checked by:" if is_en else "Проверил:")
    r.font.name = profile.body.font_family
    r.font.size = Pt(12)

    cell_11 = tbl.cell(1, 1)
    p_11 = cell_11.paragraphs[0]
    p_11.paragraph_format.space_before = Pt(8)
    p_11.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p_11.add_run(f"{data.supervisor_title}\n{data.supervisor_name}")
    r.font.name = profile.body.font_family
    r.font.size = Pt(12)
    r.font.bold = True

    # 9. Город и год внизу
    p_bottom = doc.add_paragraph()
    p_bottom.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bottom.paragraph_format.space_before = Pt(36)
    p_bottom.paragraph_format.space_after = Pt(0)
    if str(data.year) in str(data.city):
        bottom_text = str(data.city)
    else:
        bottom_text = f"{data.city} - {data.year}"
    r_bottom = p_bottom.add_run(bottom_text)
    r_bottom.font.name = profile.body.font_family
    r_bottom.font.size = Pt(12)

    # 10. Добавляем новый раздел (Section 2) для основного контента
    sec_main = doc.add_section()
    sec_main.page_width = Mm(210)
    sec_main.page_height = Mm(297)
    sec_main.left_margin = Mm(profile.page.margins.left_mm)
    sec_main.right_margin = Mm(profile.page.margins.right_mm)
    sec_main.top_margin = Mm(profile.page.margins.top_mm)
    sec_main.bottom_margin = Mm(profile.page.margins.bottom_mm)

    # Настраиваем нумерацию во 2 разделе
    if profile.page.page_numbering.enabled:
        setup_page_numbering(sec_main, profile, hide_first_page=False)

    return sec_main


def _add_page_field_run(p, font_family: str, font_size_pt: float):
    """Вставляет нативное OOXML-поле номера страницы (w:fldChar PAGE)."""
    def _styled_run():
        r = p.add_run()
        r.font.name = font_family
        r.font.size = Pt(font_size_pt)
        return r

    r_begin = _styled_run()
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    r_begin._r.append(fld_begin)

    r_instr = _styled_run()
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = ' PAGE '
    r_instr._r.append(instr)

    r_sep = _styled_run()
    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    r_sep._r.append(fld_sep)

    r_val = _styled_run()
    r_val.text = ''

    r_end = _styled_run()
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    r_end._r.append(fld_end)


def setup_page_numbering(section, profile: DocProfile, hide_first_page: Optional[bool] = None):
    """
    Добавляет нативное поле нумерации страницы (PAGE)
    с учетом позиции (header/footer, right/center/left) и параметров профиля.
    """
    pos = getattr(profile.page.page_numbering, "position", "top_right")
    is_footer = "bottom" in pos

    target_container = section.footer if is_footer else section.header
    target_container.is_linked_to_previous = False

    # Очищаем противоположный колонтитул
    other_container = section.header if is_footer else section.footer
    other_container.is_linked_to_previous = False
    for p_oth in other_container.paragraphs:
        p_oth.text = ""

    p_num = target_container.paragraphs[0]
    p_num.text = ""
    if "center" in pos:
        p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif "left" in pos:
        p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    p_num.paragraph_format.space_before = Pt(0)
    p_num.paragraph_format.space_after = Pt(0)

    # Скрываем номер на первой странице секции только если явно задано (напр. при --no-title)
    start_page = getattr(profile.page.page_numbering, "start_from_page", 1)
    if hide_first_page is None:
        hide_first_page = start_page > 1
    if hide_first_page:
        section.different_first_page_header_footer = True
        first_container = section.first_page_footer if is_footer else section.first_page_header
        for p_f in first_container.paragraphs:
            p_f.text = ""
    else:
        section.different_first_page_header_footer = False

    _add_page_field_run(
        p_num,
        profile.page.page_numbering.font_family,
        profile.page.page_numbering.font_size_pt,
    )
