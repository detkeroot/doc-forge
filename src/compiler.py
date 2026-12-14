# Файл: src/compiler.py
"""
Компилятор Markdown -> DOCX с применением профиля оформления ГОСТ.
"""

import re
import yaml
from pathlib import Path
from typing import Dict, Any, Tuple, Optional, List

from docx import Document
from docx.shared import Pt, Mm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

from src.schema import DocProfile, TitleDefaults, TextStyle
from src.title_engine import create_title_page, setup_page_numbering
from src.toc_engine import create_table_of_contents


def apply_paragraph_style(p, style: TextStyle, doc_profile: DocProfile, is_first_heading: bool = False):
    """
    Применяет точные метрики шрифта и отступов к параграфу docx.
    """
    pf = p.paragraph_format
    pf.line_spacing = style.line_spacing
    pf.space_before = Pt(style.spacing_before_pt)
    pf.space_after = Pt(style.spacing_after_pt)
    
    if style.first_line_indent_cm > 0:
        pf.first_line_indent = Mm(style.first_line_indent_cm * 10)
    else:
        pf.first_line_indent = Mm(0)

    # Выравнивание
    align_map = {
        "JUSTIFY": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "LEFT": WD_ALIGN_PARAGRAPH.LEFT,
        "CENTER": WD_ALIGN_PARAGRAPH.CENTER,
        "RIGHT": WD_ALIGN_PARAGRAPH.RIGHT,
    }
    p.alignment = align_map.get(style.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)

    # Запрет висячих строк и отрыва заголовков
    if style.keep_with_next:
        pf.keep_with_next = True
    pf.widow_control = True
    if style.page_break_before and not is_first_heading:
        pf.page_break_before = True

def parse_frontmatter(md_text: str) -> Tuple[Dict[str, Any], str]:
    """
    Извлекает YAML Frontmatter из начала Markdown файла.
    """
    # Удаляем служебные комментарии в самом начале файла
    md_text = re.sub(r'^(#\s*Файл:.*?\n|<!--.*?-->\n)+', '', md_text.strip(), flags=re.DOTALL)
    
    if md_text.startswith("---"):
        parts = md_text.split("---", 2)
        if len(parts) >= 3:
            try:
                fm_data = yaml.safe_load(parts[1]) or {}
                return fm_data, parts[2].strip()
            except Exception:
                pass
    return {}, md_text.strip()


def add_formatted_runs(p, text: str, base_style: TextStyle, all_caps: bool = False):
    """
    Парсит жирный текст **жирный** и курсив *курсив* внутри строки.
    """
    if all_caps:
        text = text.upper()

    # Токенизатор inline Markdown (**bold**, *italic*)
    pattern = re.compile(r'(\*\*.*?\*\*|\*.*?\*|`.*?`|[^\*`]+)')
    tokens = pattern.findall(text)

    for token in tokens:
        if not token:
            continue
        if token.startswith("**") and token.endswith("**") and len(token) >= 4:
            clean_text = token[2:-2]
            r = p.add_run(clean_text)
            r.font.bold = True
        elif token.startswith("*") and token.endswith("*") and len(token) >= 2:
            clean_text = token[1:-1]
            r = p.add_run(clean_text)
            r.font.italic = True
        elif token.startswith("`") and token.endswith("`") and len(token) >= 2:
            clean_text = token[1:-1]
            r = p.add_run(clean_text)
            r.font.name = "Courier New"
            r.font.size = Pt(base_style.font_size_pt - 1)
            continue
        else:
            r = p.add_run(token)
            if base_style.bold:
                r.font.bold = True
            if base_style.italic:
                r.font.italic = True

        r.font.name = base_style.font_family
        r.font.size = Pt(base_style.font_size_pt)


def set_cell_margins_and_borders(cell, top=100, bottom=100, left=150, right=150, borders: bool = True):
    """
    Устанавливает внутренние отступы (padding) и опциональные тонкие черные границы для ячейки таблицы.
    """
    tcPr = cell._tc.get_or_add_tcPr()
    if borders:
        tcBorders = parse_xml(r'''
            <w:tcBorders %s>
                <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
                <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
                <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            </w:tcBorders>
        ''' % nsdecls('w'))
        tcPr.append(tcBorders)

    tcMar = parse_xml(r'''
        <w:tcMar %s>
            <w:top w:w="%d" w:type="dxa"/>
            <w:bottom w:w="%d" w:type="dxa"/>
            <w:left w:w="%d" w:type="dxa"/>
            <w:right w:w="%d" w:type="dxa"/>
        </w:tcMar>
    ''' % (nsdecls('w'), top, bottom, left, right))
    tcPr.append(tcMar)


def build_document(md_content: str, profile: DocProfile, output_path: Path, base_dir: Optional[Path] = None, no_title: bool = False):
    """
    Главная функция сборки Markdown -> DOCX с применением профиля.
    """
    fm, body_md = parse_frontmatter(md_content)

    # Клонируем профиль для безопасных локальных переопределений из Frontmatter
    profile = profile.model_copy(deep=True)
    if "body" in fm and isinstance(fm["body"], dict):
        for k, v in fm["body"].items():
            if hasattr(profile.body, k):
                setattr(profile.body, k, v)
    if "page" in fm and isinstance(fm["page"], dict):
        if "margins" in fm["page"] and isinstance(fm["page"]["margins"], dict):
            for k, v in fm["page"]["margins"].items():
                if hasattr(profile.page.margins, k):
                    setattr(profile.page.margins, k, v)

    # Обновляем метаданные титульного листа из Frontmatter, если есть
    title_data = profile.title_defaults.model_copy()
    if "title_defaults" in fm and isinstance(fm["title_defaults"], dict):
        for k, v in fm["title_defaults"].items():
            if hasattr(title_data, k):
                setattr(title_data, k, v)
    if "title" in fm:
        if isinstance(fm["title"], dict):
            for k, v in fm["title"].items():
                if hasattr(title_data, k):
                    setattr(title_data, k, v)
        elif isinstance(fm["title"], str):
            title_data.theme = fm["title"]

    field_aliases = {
        "author": "student_name",
        "author_name": "student_name",
        "student": "student_name",
        "group": "student_group",
        "supervisor": "supervisor_name",
        "topic": "theme",
        "event": "event_name",
        "category": "category_students",
    }
    if "template" in fm and hasattr(profile, "title_page"):
        profile.title_page.template = str(fm["template"])
    if ("title_lang" in fm or "lang" in fm) and hasattr(profile, "title_page"):
        profile.title_page.lang = str(fm.get("title_lang", fm.get("lang")))
    for k, v in fm.items():
        target_k = field_aliases.get(k, k)
        if hasattr(title_data, target_k):
            setattr(title_data, target_k, v)

    doc = Document()

    # 1. Генерируем титульный лист (Стр. 1), если не отключен
    if no_title:
        has_title_page = False
    elif "title_page" in fm:
        has_title_page = bool(fm["title_page"])
    elif "no_title" in fm:
        has_title_page = not bool(fm["no_title"])
    else:
        has_title_page = getattr(profile, "title_page", None) is not None and profile.title_page.enabled
    if has_title_page:
        create_title_page(doc, profile, title_data)
    else:
        sec_main = doc.sections[0]
        sec_main.page_width = Mm(210)
        sec_main.page_height = Mm(297)
        sec_main.left_margin = Mm(profile.page.margins.left_mm)
        sec_main.right_margin = Mm(profile.page.margins.right_mm)
        sec_main.top_margin = Mm(profile.page.margins.top_mm)
        sec_main.bottom_margin = Mm(profile.page.margins.bottom_mm)
        enable_num = profile.page.page_numbering.enabled and fm.get("page_numbering", True)
        if enable_num:
            setup_page_numbering(sec_main, profile)
        else:
            sec_main.header.is_linked_to_previous = False
            sec_main.footer.is_linked_to_previous = False
            for p_h in sec_main.header.paragraphs:
                p_h.text = ""
            for p_f in sec_main.footer.paragraphs:
                p_f.text = ""
    # 2. Генерируем оглавление (Стр. 2), если есть
    toc_items = []
    if "toc" in fm and isinstance(fm["toc"], list):
        for item in fm["toc"]:
            toc_items.append((item.get("title", ""), item.get("level", 1), item.get("page", 3)))
        create_table_of_contents(doc, profile, toc_items, toc_title=str(fm.get("toc_title", "СОДЕРЖАНИЕ")))

    # 3. Парсим строки Markdown
    lines = body_md.split("\n")
    i = 0
    table_caption = ""
    first_h1 = True

    while i < len(lines):
        line = lines[i].strip()
        
        # Пропуск пустых строк (защита от лишних w:p)
        if not line or line.startswith("<!--") or line.startswith("# Файл:"):
            i += 1
            continue

        # Разрыв страницы
        if line == "---" or line == "<pagebreak>":
            doc.add_page_break()
            i += 1
            continue
        # Блоки кода и рецептурных прописей (```)
        if line.startswith("```"):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < len(lines) and lines[i].strip().startswith("```"):
                i += 1
            
            for c_line in code_lines:
                p = doc.add_paragraph()
                pf = p.paragraph_format
                pf.line_spacing = 1.15
                pf.space_before = Pt(1)
                pf.space_after = Pt(1)
                pf.left_indent = Mm(15)
                pf.first_line_indent = Mm(0)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                r = p.add_run(c_line)
                r.font.name = "Consolas"
                r.font.size = Pt(11)
                r.font.bold = True
            continue

        # Универсальная обработка заголовков Markdown (1-6 уровней: #, ##, ###, ####, #####, ######)
        h_match = re.match(r'^(#{1,6})\s+(.*)$', line)
        if h_match:
            h_level = len(h_match.group(1))
            heading_text = h_match.group(2).strip()
            p = doc.add_paragraph()
            if h_level == 1:
                style = profile.headings.h1
                apply_paragraph_style(p, style, profile, is_first_heading=first_h1)
                add_formatted_runs(p, heading_text, style, all_caps=style.all_caps)
                first_h1 = False
            elif h_level == 2:
                style = profile.headings.h2
                apply_paragraph_style(p, style, profile)
                add_formatted_runs(p, heading_text, style, all_caps=style.all_caps)
            else:
                # 3, 4, 5, 6 уровни заголовков (h3 стиль)
                style = profile.headings.h3
                apply_paragraph_style(p, style, profile)
                add_formatted_runs(p, heading_text, style, all_caps=style.all_caps)
            i += 1
            continue

        # Подпись таблицы (например: "Таблица 1 — Название")
        if line.startswith("Таблица ") or line.startswith("Table "):
            table_caption = line
            i += 1
            continue
        elif line in ("<!-- borderless -->", "<borderless>"):
            table_caption = line
            i += 1
            continue
        elif line in ("<br>", "<empty>"):
            p_br = doc.add_paragraph()
            p_br.paragraph_format.space_before = Pt(0)
            p_br.paragraph_format.space_after = Pt(0)
            p_br.paragraph_format.line_spacing = 1.0
            p_br.paragraph_format.first_line_indent = Mm(0)
            i += 1
            continue

        # Начало таблицы Markdown (| a | b |)
        if line.startswith("|") and line.endswith("|"):
            table_rows = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                row_raw = lines[i].strip()
                # Пропускаем разделитель |---|---|
                if not re.match(r'^\|[\s\:\-\|]+\|$', row_raw):
                    cells = [c.strip() for c in row_raw[1:-1].split("|")]
                    table_rows.append(cells)
                i += 1

            if table_rows:
                is_borderless = table_caption in ("<!-- borderless -->", "<borderless>")
                # Вставляем подпись таблицы перед таблицей
                if table_caption and not is_borderless:
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    p_cap.paragraph_format.first_line_indent = Mm(profile.body.first_line_indent_cm * 10)
                    p_cap.paragraph_format.space_before = Pt(profile.elements.tables.spacing_before_pt)
                    p_cap.paragraph_format.space_after = Pt(2)
                    p_cap.paragraph_format.line_spacing = 1.15
                    r_cap = p_cap.add_run(table_caption)
                    r_cap.font.name = profile.elements.tables.font_family
                    r_cap.font.size = Pt(profile.elements.tables.font_size_pt)
                table_caption = ""
                # Создаем саму таблицу
                num_rows = len(table_rows)
                num_cols = len(table_rows[0])
                tbl = doc.add_table(rows=num_rows, cols=num_cols)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                tbl.autofit = True

                # Задаем повтор шапки на каждой новой странице (w:tblHeader)
                header_tr = tbl.rows[0]._tr.get_or_add_trPr()
                header_tr.append(parse_xml(r'<w:tblHeader %s/>' % nsdecls('w')))
                header_tr.append(parse_xml(r'<w:cantSplit %s/>' % nsdecls('w')))

                for r_idx, row_data in enumerate(table_rows):
                    trPr = tbl.rows[r_idx]._tr.get_or_add_trPr()
                    trPr.append(parse_xml(r'<w:cantSplit %s/>' % nsdecls('w')))
                    for c_idx, cell_value in enumerate(row_data):
                        if c_idx < num_cols:
                            cell = tbl.cell(r_idx, c_idx)
                            set_cell_margins_and_borders(cell, borders=not is_borderless)
                            p_cell = cell.paragraphs[0]
                            p_cell.paragraph_format.space_before = Pt(2)
                            p_cell.paragraph_format.space_after = Pt(2)
                            p_cell.paragraph_format.line_spacing = profile.elements.tables.line_spacing
                            p_cell.paragraph_format.first_line_indent = Mm(0)
                            
                            if is_borderless:
                                p_cell.alignment = WD_ALIGN_PARAGRAPH.LEFT
                                add_formatted_runs(p_cell, cell_value, profile.body)
                            else:
                                p_cell.alignment = WD_ALIGN_PARAGRAPH.LEFT
                                r_c = p_cell.add_run(cell_value)
                                r_c.font.name = profile.elements.tables.font_family
                                r_c.font.size = Pt(profile.elements.tables.font_size_pt)
                                if r_idx == 0:
                                    r_c.font.bold = True
                                    p_cell.alignment = WD_ALIGN_PARAGRAPH.CENTER
                # Отступ после таблицы
                p_after_tbl = doc.add_paragraph()
                p_after_tbl.paragraph_format.space_before = Pt(0)
                p_after_tbl.paragraph_format.space_after = Pt(profile.elements.tables.spacing_after_pt)
                p_after_tbl.paragraph_format.line_spacing = 1.0
                p_after_tbl.paragraph_format.first_line_indent = Mm(0)
            continue

        # Изображения Markdown: ![Подпись](путь/к/картинке.png)
        img_match = re.match(r'^!\[(.*?)\]\((.*?)\)$', line)
        if img_match:
            caption = img_match.group(1).strip()
            img_rel = img_match.group(2).strip()
            img_path = Path(img_rel)
            if not img_path.is_absolute() and base_dir:
                img_path = (base_dir / img_path).resolve()
            elif not img_path.is_absolute():
                img_path = img_path.resolve()

            if img_path.exists():
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(8)
                p_img.paragraph_format.space_after = Pt(2)
                p_img.paragraph_format.first_line_indent = Mm(0)
                r_img = p_img.add_run()
                r_img.add_picture(str(img_path), width=Mm(155))

                if caption:
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.first_line_indent = Mm(0)
                    p_cap.paragraph_format.space_before = Pt(2)
                    p_cap.paragraph_format.space_after = Pt(8)
                    r_cap = p_cap.add_run(caption)
                    r_cap.font.name = profile.body.font_family
                    r_cap.font.size = Pt(11.0)
                    r_cap.font.italic = False
            i += 1
            continue

        # Маркированные списки (- пункт или * пункт)
        if line.startswith("- ") or line.startswith("* "):
            item_text = line[2:].strip()
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.line_spacing = profile.body.line_spacing
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.first_line_indent = Mm(profile.elements.lists.first_line_indent_cm * 10)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            # Дефис по ГОСТу
            marker = "- " if profile.elements.lists.bullet_style == "dash" else "• "
            r_mark = p.add_run(marker)
            r_mark.font.name = profile.body.font_family
            r_mark.font.size = Pt(profile.body.font_size_pt)

            add_formatted_runs(p, item_text, profile.body)
            i += 1
            continue

        # Нумерованные списки (1. пункт)
        num_match = re.match(r'^(\d+[\.\)])\s+(.+)$', line)
        if num_match:
            num_prefix = num_match.group(1) + " "
            item_text = num_match.group(2).strip()
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.line_spacing = profile.body.line_spacing
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.first_line_indent = Mm(profile.elements.lists.first_line_indent_cm * 10)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            r_num = p.add_run(num_prefix)
            r_num.font.name = profile.body.font_family
            r_num.font.size = Pt(profile.body.font_size_pt)

            add_formatted_runs(p, item_text, profile.body)
            i += 1
            continue
        # Цитаты и выноски (> текст)
        if line.startswith("> "):
            quote_text = line[2:].strip()
            p = doc.add_paragraph()
            q_style = profile.body.model_copy()
            q_style.italic = True
            apply_paragraph_style(p, q_style, profile)
            p.paragraph_format.left_indent = Mm(15)
            p.paragraph_format.first_line_indent = Mm(0)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            add_formatted_runs(p, quote_text, q_style)
            i += 1
            continue


        clean_line = line
        align_override = None
        size_override = None
        m_align = re.match(r'^<(center|right|left)(?::(\d+(?:\.\d+)?))?>(.*?)</\1(?::(?:\d+(?:\.\d+)?))?>$', clean_line, flags=re.DOTALL)
        if m_align:
            tag, sz, content = m_align.group(1), m_align.group(2), m_align.group(3)
            align_map = {
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "left": WD_ALIGN_PARAGRAPH.LEFT
            }
            align_override = align_map.get(tag)
            if sz:
                size_override = float(sz)
            clean_line = content.strip()

        cur_style = profile.body
        if size_override is not None:
            cur_style = cur_style.model_copy()
            cur_style.font_size_pt = size_override
            cur_style.line_spacing = 1.15

        p = doc.add_paragraph()
        apply_paragraph_style(p, cur_style, profile)
        if align_override is not None:
            p.alignment = align_override
            p.paragraph_format.first_line_indent = Mm(0)
            if size_override is not None:
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
        add_formatted_runs(p, clean_line, cur_style)
        i += 1

    # Сохраняем файл
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path
