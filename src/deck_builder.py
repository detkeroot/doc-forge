# Файл: src/deck_builder.py
"""
Движок сборки нативных, 100% редактируемых презентаций PowerPoint (.pptx)
из структурированного Markdown с автоматическим скачиванием и внедрением изображений.

Инварианты:
1. Запрет растрового запекания: все текстовые блоки, карточки, таблицы - нативные объекты PPTX.
2. Автоматическое скачивание изображений из интернета (URL) с кэшированием в .deck_cache/.
3. Формат 16:9 widescreen (13.333 x 7.5 дюймов).
4. Поддержка заметок докладчика (Presenter Notes).
"""

import os
import re
import struct
import urllib.request
import urllib.parse
from dataclasses import dataclass
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn


@dataclass
class DeckTheme:
    """Дизайн-система и цветовая палитра презентации."""
    name: str
    font_title: str = "Segoe UI"
    font_body: str = "Segoe UI"
    bg_color: RGBColor = RGBColor(255, 255, 255)
    header_color: RGBColor = RGBColor(15, 23, 42)       # Slate 900
    accent_color: RGBColor = RGBColor(37, 99, 235)      # Blue 600
    accent_light: RGBColor = RGBColor(224, 242, 254)    # Sky 100
    text_primary: RGBColor = RGBColor(51, 65, 85)       # Slate 700
    text_muted: RGBColor = RGBColor(100, 116, 139)      # Slate 500
    card_bg: RGBColor = RGBColor(248, 250, 252)         # Slate 50
    card_border: RGBColor = RGBColor(226, 232, 240)     # Slate 200
    badge_bg: RGBColor = RGBColor(239, 246, 255)        # Blue 50
    badge_text: RGBColor = RGBColor(29, 78, 216)        # Blue 700
    success_bg: RGBColor = RGBColor(240, 253, 244)      # Green 50
    success_text: RGBColor = RGBColor(21, 128, 61)      # Green 700
    warning_bg: RGBColor = RGBColor(254, 243, 199)      # Amber 100
    warning_text: RGBColor = RGBColor(180, 83, 9)       # Amber 700
    is_editorial: bool = False
    frame_images: bool = True
    is_adhd: bool = False


THEMES: Dict[str, DeckTheme] = {
    "samek_academic": DeckTheme(
        name="samek_academic",
        font_title="Segoe UI",
        font_body="Segoe UI",
        bg_color=RGBColor(255, 255, 255),
        header_color=RGBColor(15, 23, 42),       # #0F172A Deep Navy
        accent_color=RGBColor(37, 99, 235),      # #2563EB Cobalt Blue
        accent_light=RGBColor(224, 242, 254),    # #E0F2FE Sky Blue Light
        text_primary=RGBColor(51, 65, 85),       # #334155 Slate
        text_muted=RGBColor(100, 116, 139),      # #64748B
        card_bg=RGBColor(248, 250, 252),         # #F8FAFC
        card_border=RGBColor(226, 232, 240),     # #E2E8F0
        badge_bg=RGBColor(239, 246, 255),        # #EFF6FF
        badge_text=RGBColor(29, 78, 216),        # #1D4ED8
    ),
    "modern_dark": DeckTheme(
        name="modern_dark",
        font_title="Segoe UI",
        font_body="Segoe UI",
        bg_color=RGBColor(15, 23, 42),           # #0F172A
        header_color=RGBColor(248, 250, 252),    # #F8FAFC
        accent_color=RGBColor(56, 189, 248),     # #38BDF8 Sky Cyan
        accent_light=RGBColor(30, 41, 59),       # #1E293B
        text_primary=RGBColor(226, 232, 240),    # #E2E8F0
        text_muted=RGBColor(148, 163, 184),      # #94A3B8
        card_bg=RGBColor(30, 41, 59),            # #1E293B
        card_border=RGBColor(51, 65, 85),        # #334155
        badge_bg=RGBColor(30, 58, 138),          # #1E3A8A
        badge_text=RGBColor(147, 197, 253),      # #93C5FD
    ),
    "clean_slate": DeckTheme(
        name="clean_slate",
        font_title="Segoe UI",
        font_body="Segoe UI",
        bg_color=RGBColor(255, 255, 255),
        header_color=RGBColor(24, 24, 27),       # Zinc 900
        accent_color=RGBColor(13, 148, 136),     # Teal 600
        accent_light=RGBColor(204, 251, 241),    # Teal 100
        text_primary=RGBColor(63, 63, 70),       # Zinc 700
        text_muted=RGBColor(113, 113, 122),      # Zinc 500
        card_bg=RGBColor(250, 250, 250),         # Zinc 50
        card_border=RGBColor(228, 228, 231),     # Zinc 200
        badge_bg=RGBColor(240, 253, 250),        # Teal 50
        badge_text=RGBColor(15, 118, 110),       # Teal 700
    ),
    "editorial_medical": DeckTheme(
        name="editorial_medical",
        font_title="Georgia",
        font_body="Inter",
        bg_color=RGBColor(246, 242, 234),        # #F6F2EA Теплый кремовый (как мед. журнал)
        header_color=RGBColor(28, 30, 32),       # #1C1E20 Глубокий графит
        accent_color=RGBColor(184, 59, 40),      # #B83B28 Рубиново-терракотовый
        accent_light=RGBColor(242, 224, 214),    # #F2E0D6 Теплый персик
        text_primary=RGBColor(56, 54, 50),       # #383632 Мягкий угольный
        text_muted=RGBColor(115, 108, 98),       # #736C62 Приглушенный серо-бежевый
        card_bg=RGBColor(240, 235, 225),         # #F0EBE1 Мягкая плашка KPI
        card_border=RGBColor(212, 203, 189),     # #D4CBBD Тонкая обводка
        badge_bg=RGBColor(238, 229, 216),        # #EEE5D8
        badge_text=RGBColor(168, 48, 32),        # #A83020
        is_editorial=True,
        frame_images=False,
    ),
    "adhd_medical": DeckTheme(
        name="adhd_medical",
        font_title="Inter",
        font_body="Inter",
        bg_color=RGBColor(16, 18, 26),           # #10121A Глубокий графит
        header_color=RGBColor(255, 255, 255),    # Ослепительно белый заголовок
        accent_color=RGBColor(245, 158, 11),     # #F59E0B Янтарно-золотой
        accent_light=RGBColor(239, 68, 68),      # #EF4444 Неоново-рубиновый
        text_primary=RGBColor(235, 240, 248),    # #EBF0F8 Светлый контрастный
        text_muted=RGBColor(190, 198, 214),      # #BEC6D6 Читаемый серебристый
        card_bg=RGBColor(24, 27, 40),            # #181B28 Темная плашка (идет с прозрачностью 82%)
        card_border=RGBColor(245, 158, 11),      # Яркая золотая рамка
        badge_bg=RGBColor(42, 30, 22),
        badge_text=RGBColor(251, 191, 36),
        is_editorial=True,
        frame_images=False,
        is_adhd=True,
    ),
}


def get_theme(theme_name: Optional[str] = None) -> DeckTheme:
    """Возвращает тему по имени или дефолтную samek_academic."""
    if not theme_name or theme_name not in THEMES:
        return THEMES["samek_academic"]
    return THEMES[theme_name]


# Дефолтная палитра для обратной совместимости
DEFAULT_THEME = THEMES["samek_academic"]
COLOR_BG_WHITE = DEFAULT_THEME.bg_color
COLOR_HEADER_NAVY = DEFAULT_THEME.header_color
COLOR_ACCENT_BLUE = DEFAULT_THEME.accent_color
COLOR_TEXT_PRIMARY = DEFAULT_THEME.text_primary
COLOR_TEXT_MUTED = DEFAULT_THEME.text_muted
COLOR_CARD_BG = DEFAULT_THEME.card_bg
COLOR_CARD_BORDER = DEFAULT_THEME.card_border
COLOR_BADGE_BG = DEFAULT_THEME.badge_bg
COLOR_BADGE_TEXT = DEFAULT_THEME.badge_text
COLOR_SUCCESS_BG = DEFAULT_THEME.success_bg
COLOR_SUCCESS_TEXT = DEFAULT_THEME.success_text


class SlideData:
    def __init__(self):
        self.title: str = ""
        self.subtitle: str = ""
        self.header_tag: str = ""
        self.footer_tag: str = ""
        self.layout: str = "auto"
        self.bullets: List[str] = []
        self.cards: List[Tuple[str, str]] = []  # (Header, Body)
        self.metrics: List[Tuple[str, str]] = []  # (Value, Label)
        self.table_data: Optional[List[List[str]]] = None
        self.image_path: Optional[str] = None
        self.images: List[Tuple[str, str]] = []  # (path, alt)
        self.image_alt: str = ""
        self.bg_image: Optional[str] = None
        self.notes: str = ""
        self.is_title_slide: bool = False
        self.is_final_slide: bool = False


def download_image_if_url(img_source: str, cache_dir: Path, base_dir: Optional[Path] = None) -> Optional[Path]:
    """
    Скачивает изображение по URL или возвращает путь к локальному файлу.
    """
    if not img_source:
        return None

    # Проверяем локальный файл (абсолютный или относительно base_dir)
    local_p = Path(img_source)
    if local_p.is_absolute() and local_p.exists():
        return local_p
    if base_dir and (base_dir / img_source).exists():
        return base_dir / img_source
    if local_p.exists():
        return local_p

    # Проверяем, URL ли это
    if img_source.startswith("http://") or img_source.startswith("https://"):
        cache_dir.mkdir(parents=True, exist_ok=True)
        parsed = urllib.parse.urlparse(img_source)
        file_ext = Path(parsed.path).suffix.lower()
        if not file_ext or file_ext not in [".png", ".jpg", ".jpeg", ".webp"]:
            file_ext = ".jpg"
        
        url_hash = abs(hash(img_source)) % 10000000
        safe_name = f"img_{url_hash}{file_ext}"
        cached_file = cache_dir / safe_name

        if cached_file.exists() and cached_file.stat().st_size > 100:
            return cached_file

        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        }
        try:
            req = urllib.request.Request(img_source, headers=headers)
            with urllib.request.urlopen(req, timeout=12) as response:
                content = response.read()
                if len(content) > 500:
                    cached_file.write_bytes(content)
                    return cached_file
        except Exception as e:
            print(f"[DeckBuilder] Предупреждение: Не удалось скачать изображение '{img_source}': {e}")
            return None

    return None


def get_image_size(file_path: Path) -> Tuple[int, int]:
    """
    Быстрое и надежное определение реального разрешения (width, height)
    файлов PNG и JPEG из бинарного заголовка без сторонних библиотек.
    """
    try:
        with open(file_path, "rb") as f:
            head = f.read(32)
            if head[:8] == b"\x89PNG\r\n\x1a\n":
                w, h = struct.unpack(">LL", head[16:24])
                return int(w), int(h)
            elif head[:2] == b"\xff\xd8":
                f.seek(0)
                b = f.read(2)
                while b:
                    while b[0] != 0xFF:
                        b = f.read(1)
                    while b[0] == 0xFF:
                        b = f.read(1)
                    if 0xC0 <= b[0] <= 0xC3:
                        f.read(3)
                        h, w = struct.unpack(">HH", f.read(4))
                        return int(w), int(h)
                    else:
                        f.read(int(struct.unpack(">H", f.read(2))[0]) - 2)
                    b = f.read(1)
    except Exception:
        pass
    return 1000, 1000


def parse_markdown_to_slides(md_text: str) -> List[SlideData]:
    """
    Парсит структурированный Markdown на отдельные слайды.
    Разделитель слайдов: '---'
    """
    # Удаляем yaml frontmatter если есть
    if md_text.strip().startswith("---"):
        parts = md_text.strip().split("---", 2)
        if len(parts) >= 3:
            md_text = parts[2].strip()

    raw_slides = re.split(r'\n---\s*\n', md_text)
    slides: List[SlideData] = []

    for idx, raw in enumerate(raw_slides):
        raw = raw.strip()
        if not raw:
            continue

        s = SlideData()
        if idx == 0:
            s.is_title_slide = True

        lines = raw.split("\n")
        in_table = False
        table_rows: List[List[str]] = []

        for line in lines:
            line_str = line.strip()
            if not line_str:
                continue

            # Директивы разметки: <!-- layout: 2col --> или <!-- split: 30/70 --> или <!-- tag: КБГУ -->
            layout_match = re.search(r'<!--\s*(?:layout|split):\s*([a-zA-Z0-9_\-\/]+)\s*-->', line_str, re.I)
            if layout_match:
                s.layout = layout_match.group(1).lower()
                continue

            tag_match = re.search(r'<!--\s*tag:\s*(.*?)\s*-->', line_str, re.I)
            if tag_match:
                s.header_tag = tag_match.group(1).strip()
                continue

            bg_match = re.search(r'<!--\s*bg:\s*(.*?)\s*-->', line_str, re.I)
            if bg_match:
                s.bg_image = bg_match.group(1).strip()
                continue

            footer_match = re.search(r'<!--\s*(?:source|footer):\s*(.*?)\s*-->', line_str, re.I)
            if footer_match:
                s.footer_tag = footer_match.group(1).strip()
                continue

            # Заметки спикера
            if line_str.startswith("> 💡") or line_str.startswith("> **Заметки") or line_str.startswith("> Заметки"):
                note_clean = re.sub(r'^>\s*(💡|\*\*Заметки.*?\*\*:?|Заметки:?)\s*', '', line_str)
                s.notes += note_clean + " "
                continue
            if line_str.startswith("<!-- notes:") and line_str.endswith("-->"):
                s.notes += line_str[11:-3].strip() + " "
                continue

            # Изображения: ![alt](url_or_path)
            img_match = re.search(r'!\[(.*?)\]\((.*?)\)', line_str)
            if img_match:
                alt_text = img_match.group(1).strip()
                path_text = img_match.group(2).strip()
                s.images.append((path_text, alt_text))
                if not s.image_path:
                    s.image_alt = alt_text
                    s.image_path = path_text
                continue

            # Таблицы Markdown
            if line_str.startswith("|") and line_str.endswith("|"):
                if re.match(r'^\|[\s\:\-\|]+$', line_str):
                    continue
                cells = [re.sub(r'\*\*(.*?)\*\*', r'\1', c.strip()) for c in line_str.strip("|").split("|")]
                table_rows.append(cells)
                in_table = True
                continue
            elif in_table:
                in_table = False

            # Заголовки слайда
            if line_str.startswith("# "):
                s.title = line_str[2:].strip()
                continue
            elif line_str.startswith("## "):
                s.title = line_str[3:].strip()
                continue
            elif line_str.startswith("### "):
                s.subtitle = line_str[4:].strip()
                continue

            # Карточки: - **Заголовок:** Описание
            card_match = re.match(r'^[-*]\s*\*\*(.*?)\*\*:?\s*(.*)$', line_str)
            if card_match:
                h = card_match.group(1).strip().rstrip(":").strip()
                b = card_match.group(2).strip()
                
                # Строгое определение метрики (KPI):
                # Заголовок должен быть КОРОТКИМ числовым/статистическим токеном (до 16 символов),
                # например: "85%", "100%", "+45%", "-68%", "98.9%", "936 / 1372", "30 мин", "4.5x", "24/7"
                is_metric = False
                h_words = h.split()
                if len(h) <= 16 and len(h_words) <= 3:
                    if re.match(r'^[+-]?\d+(\.\d+)?%?$', h):
                        is_metric = True
                    elif re.match(r'^\d+\s*[/]\s*\d+$', h):
                        is_metric = True
                    elif re.match(r'^[+-]?\d+([.,]\d+)?\s*(мин|сек|ч|час[а-я]*|дн|дней|лет|год[а-я]*|чел|раз|класс[а-я]*|индекс[а-я]*|балл[а-я]*|тыс|млн|%|x|х)\.?$', h, re.I):
                        is_metric = True
                    elif re.match(r'^[+-]?\d+([.,]\d+)?%?$', h):
                        is_metric = True
                    elif len(h_words) > 0 and re.match(r'^[+-]?\d+(\.\d+)?%?$', h_words[0]) and any(w in h.lower() for w in ['балл', '%', 'мин', 'чел', 'x', 'х']):
                        is_metric = True

                if is_metric:
                    s.metrics.append((h, b))
                else:
                    s.cards.append((h, b))
                continue

            # Обычные буллеты: - Текст
            if line_str.startswith("- ") or line_str.startswith("* "):
                bullet_text = line_str[2:].strip()
                s.bullets.append(bullet_text)
                continue

            # Обычный текст
            if not s.title and idx == 0:
                s.title = line_str
            elif not s.subtitle and (s.title and len(s.bullets) == 0 and len(s.cards) == 0):
                s.subtitle = line_str
            else:
                s.bullets.append(line_str)

        if table_rows:
            s.table_data = table_rows

        if "спасибо за внимание" in s.title.lower() or "вопросы" in s.title.lower():
            s.is_final_slide = True

        slides.append(s)

    return slides


def _apply_slide_background(slide, theme: DeckTheme):
    """Заливает реальный фон слайда цветом текущей темы."""
    try:
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = theme.bg_color
    except Exception:
        pass


def _set_shape_alpha(shape, alpha_pct: int):
    """Задает прозрачность заливки фигуры в процентах непрозрачности (например 82 -> 82%)."""
    try:
        spPr = shape._element.spPr
        solidFill = spPr.find(qn("a:solidFill"))
        if solidFill is not None:
            srgbClr = solidFill.find(qn("a:srgbClr"))
            if srgbClr is not None:
                for old_a in srgbClr.findall(qn("a:alpha")):
                    srgbClr.remove(old_a)
                alpha = OxmlElement("a:alpha")
                alpha.set("val", str(int(alpha_pct * 1000)))
                srgbClr.append(alpha)
    except Exception:
        pass


def _apply_slide_bg_image(slide, bg_source: Optional[str], width, height, cache_dir: Path):
    """Вставляет детализированное фоновое изображение на весь слайд (задний план)."""
    if not bg_source:
        return
    bg_path = download_image_if_url(bg_source, cache_dir, base_dir=cache_dir.parent)
    if bg_path:
        try:
            slide.shapes.add_picture(str(bg_path), Inches(0), Inches(0), width, height)
        except Exception as e:
            print(f"[DeckBuilder] Ошибка фонового изображения: {e}")


def _render_editorial_footer(slide, width, height, slide_idx: int, footer_text: str, theme: DeckTheme):
    """Рендерит нижний колонтитул журнального стиля и двузначный номер слайда."""
    line_y = height - Inches(0.55)
    div = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), line_y, width - Inches(1.5), Inches(0.015))
    div.fill.solid()
    div.fill.fore_color.rgb = theme.card_border
    div.line.color.rgb = theme.card_border

    if footer_text:
        ftb = slide.shapes.add_textbox(Inches(0.75), height - Inches(0.49), width - Inches(2.1), Inches(0.36))
        ftf = ftb.text_frame
        ftf.word_wrap = True
        ftf.margin_left = Inches(0)
        ftf.margin_top = Inches(0)
        fp = ftf.paragraphs[0]
        is_source = footer_text.lower().startswith(("источник", "source", "http"))
        fp.text = footer_text if is_source else footer_text.upper()
        fp.font.name = theme.font_body
        fp.font.size = Pt(8.5)
        fp.font.bold = not is_source
        fp.font.italic = is_source
        fp.font.color.rgb = theme.text_muted

    ntb = slide.shapes.add_textbox(width - Inches(1.5), height - Inches(0.48), Inches(0.75), Inches(0.3))
    ntf = ntb.text_frame
    ntf.margin_right = Inches(0)
    ntf.margin_top = Inches(0)
    np_p = ntf.paragraphs[0]
    np_p.text = f"{slide_idx:02d}"
    np_p.font.name = theme.font_body
    np_p.font.size = Pt(9.5)
    np_p.font.bold = True
    np_p.font.color.rgb = theme.text_muted
    np_p.alignment = PP_ALIGN.RIGHT


def build_presentation(
    md_text: str,
    output_path: Path,
    cache_dir: Optional[Path] = None,
    theme_name: str = "samek_academic",
):
    """
    Создает презентацию PowerPoint (.pptx) из Markdown текста.
    Все элементы нативные и 100% редактируемые.
    """
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    effective_cache_dir = cache_dir or (output_path.parent / ".deck_cache")
    slides_data = parse_markdown_to_slides(md_text)

    # Извлекаем метаданные темы, шрифта и колонтитула из frontmatter если есть
    meta = {}
    if md_text.strip().startswith("---"):
        parts = md_text.strip().split("---", 2)
        if len(parts) >= 3:
            fm_text = parts[1].strip()
            for fline in fm_text.splitlines():
                if ":" in fline:
                    fk, fv = fline.split(":", 1)
                    meta[fk.strip().lower()] = fv.strip().strip("'\"")

    chosen_theme = meta.get("theme", theme_name)
    theme = get_theme(chosen_theme)
    if "font" in meta:
        theme.font_title = meta["font"]
        theme.font_body = meta["font"]

    footer_text = meta.get("footer", "")
    if not footer_text and slides_data and theme.is_editorial:
        footer_text = slides_data[0].title[:55]

    default_bgs = []
    if "bg_images" in meta:
        default_bgs = [x.strip() for x in meta["bg_images"].split(",") if x.strip()]
    elif "bg_image" in meta:
        default_bgs = [meta["bg_image"].strip()]

    for idx, s in enumerate(slides_data, 1):
        slide = prs.slides.add_slide(blank_layout)
        _apply_slide_background(slide, theme)

        if s.notes:
            notes_tf = slide.notes_slide.notes_text_frame
            notes_tf.text = s.notes.strip()

        if s.is_title_slide:
            _render_title_slide(slide, s, prs.slide_width, prs.slide_height, theme, cache_dir=effective_cache_dir)
            continue

        bg_src = s.bg_image or (default_bgs[(idx - 2) % len(default_bgs)] if default_bgs else None)
        if bg_src:
            _apply_slide_bg_image(slide, bg_src, prs.slide_width, prs.slide_height, effective_cache_dir)

        if s.is_final_slide:
            _render_final_slide(slide, s, prs.slide_width, prs.slide_height, theme, slide_idx=idx, footer_text=footer_text)
            continue

        _render_content_slide(
            slide, s, prs.slide_width, prs.slide_height, effective_cache_dir, theme,
            slide_idx=idx, footer_text=footer_text,
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    print(f"[DeckBuilder] Презентация успешно сохранена: {output_path} (Слайдов: {len(slides_data)}, Тема: {theme.name})")


def _extract_institution_tag(s: SlideData) -> str:
    """
    Интеллектуальное определение названия учреждения для бейджа титульного слайда.
    Приоритет:
    1. Явный тег s.header_tag (из <!-- tag: ... -->)
    2. Поиск по строкам буллетов титульного слайда (КБГУ, СамГТУ, МГУ, СаМеК, университет, академия, колледж)
    3. Нейтральный академический fallback: "НАУЧНО-ИССЛЕДОВАТЕЛЬСКАЯ РАБОТА"
    """
    if s.header_tag:
        return s.header_tag.strip().upper()

    search_pool = list(s.bullets)
    if s.subtitle:
        search_pool.append(s.subtitle)

    for item in search_pool:
        clean_text = item.strip()
        # Проверка паттерна в кавычках: ФГБОУ ВО «...»
        m_quote = re.search(r'[«"](.*?)[»"]', clean_text)
        if m_quote:
            name = m_quote.group(1).strip()
            if any(k in name.lower() for k in ['университет', 'академи', 'институт', 'колледж', 'техникум', 'школ', 'кбгу', 'самгту']):
                return name.upper()

        # Прямые известные аббревиатуры вузов/ссузов
        m_abbr = re.search(r'\b(КБГУ|СамГТУ|МГУ|СПбГУ|СаМеК|СГЭУ|СамГМУ|СамГУ)\b', clean_text, re.I)
        if m_abbr:
            abbr = m_abbr.group(1).upper()
            if abbr == "КБГУ":
                return "КБГУ ИМ. Х.М. БЕРБЕКОВА"
            return abbr

        # Поиск по ключевым словам типа "университет", "колледж", "академия"
        for kw in ['университет', 'академия', 'колледж', 'институт']:
            if kw in clean_text.lower():
                part = clean_text.split('|')[0].strip()
                part = re.sub(r'^(ФГБОУ\s+ВО|ГБПОУ\s+СО|ФГАОУ\s+ВО)\s*', '', part).strip(' «"»')
                if len(part) <= 65:
                    return part.upper()

    return "НАУЧНО-ИССЛЕДОВАТЕЛЬСКАЯ РАБОТА"


def _render_title_slide(
    slide, s: SlideData, width, height, theme: DeckTheme, cache_dir: Optional[Path] = None
):
    bg_img = None
    if cache_dir is not None:
        if s.images:
            bg_img = download_image_if_url(s.images[0][0], cache_dir, base_dir=cache_dir.parent)
        elif s.image_path:
            bg_img = download_image_if_url(s.image_path, cache_dir, base_dir=cache_dir.parent)

    # Полноэкранный художественный фон (передний и задний план вместе, стиль Фото 4)
    if bg_img and (theme.is_editorial or s.layout in ["cover_bg", "full_bg", "editorial"]):
        slide.shapes.add_picture(str(bg_img), Inches(0), Inches(0), width, height)

        tag_text = _extract_institution_tag(s)
        top_tb = slide.shapes.add_textbox(Inches(0.85), Inches(0.60), Inches(7.2), Inches(0.85))
        ttf = top_tb.text_frame
        ttf.word_wrap = True
        ttf.margin_left = Inches(0)
        p_inst = ttf.paragraphs[0]
        p_inst.text = tag_text
        p_inst.font.name = theme.font_body
        p_inst.font.size = Pt(11)
        p_inst.font.bold = True
        p_inst.font.color.rgb = RGBColor(236, 222, 198)

        if s.bullets:
            p_fac = ttf.add_paragraph()
            p_fac.text = s.bullets[0]
            p_fac.font.name = theme.font_body
            p_fac.font.size = Pt(16.0 if theme.is_adhd else 10.5)
            p_fac.font.color.rgb = RGBColor(210, 196, 174)
            p_fac.space_before = Pt(3)

        # Золотистый разделитель
        gold_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(1.52), Inches(4.2), Inches(0.02))
        gold_line.fill.solid()
        gold_line.fill.fore_color.rgb = RGBColor(218, 172, 102)
        gold_line.line.color.rgb = RGBColor(218, 172, 102)

        # Главный заголовок + подзаголовок слева поверх темной области
        tb = slide.shapes.add_textbox(Inches(0.85), Inches(1.75), Inches(7.4), Inches(2.9))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0)

        p_title = tf.paragraphs[0]
        p_title.text = s.title
        p_title.font.name = theme.font_title
        if theme.is_adhd:
            p_title.font.size = Pt(36 if len(s.title) <= 45 else 32)
        else:
            p_title.font.size = Pt(34 if len(s.title) <= 45 else 29)
        p_title.font.bold = True
        p_title.font.color.rgb = RGBColor(255, 255, 255)
        p_title.space_after = Pt(12)
        p_title.alignment = PP_ALIGN.LEFT

        if s.subtitle:
            p_sub = tf.add_paragraph()
            p_sub.text = s.subtitle
            p_sub.font.name = theme.font_title
            p_sub.font.size = Pt(19.0 if theme.is_adhd else 15)
            p_sub.font.italic = True
            p_sub.font.color.rgb = RGBColor(242, 198, 122)
            p_sub.alignment = PP_ALIGN.LEFT

        # Нижний блок авторов / кафедры / года
        meta_items = s.bullets[1:] if len(s.bullets) > 1 else [f"{h}: {b}" for h, b in s.cards]
        if meta_items:
            mtb = slide.shapes.add_textbox(Inches(0.85), Inches(4.85), Inches(7.3), Inches(2.2))
            mtf = mtb.text_frame
            mtf.word_wrap = True
            mtf.margin_left = Inches(0)
            for idx, item in enumerate(meta_items[:5]):
                mp = mtf.paragraphs[0] if idx == 0 else mtf.add_paragraph()
                mp.text = f"•  {item}"
                mp.font.name = theme.font_body
                mp.font.size = Pt(16.0 if theme.is_adhd else 12)
                mp.font.color.rgb = RGBColor(242, 236, 226)
                mp.space_after = Pt(6)
                mp.alignment = PP_ALIGN.LEFT
        return

    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), width, Inches(0.12))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = theme.accent_color
    top_bar.line.color.rgb = theme.accent_color

    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.7), width - Inches(1.6), height - Inches(1.4)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = theme.card_bg
    card.line.color.rgb = theme.card_border
    card.line.width = Pt(1.5)

    tag_text = _extract_institution_tag(s)
    badge_w = min(width - Inches(2.4), max(Inches(3.2), Inches(len(tag_text) * 0.14 + 0.6)))
    badge_x = (width - badge_w) / 2
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, badge_x, Inches(1.1), badge_w, Inches(0.42))
    badge.fill.solid()
    badge.fill.fore_color.rgb = theme.badge_bg
    badge.line.color.rgb = theme.card_border
    badge.line.width = Pt(1)
    btf = badge.text_frame
    btf.margin_top = Inches(0.04)
    bp = btf.paragraphs[0]
    bp.text = tag_text
    bp.font.name = theme.font_title
    bp.font.size = Pt(11)
    bp.font.bold = True
    bp.font.color.rgb = theme.badge_text
    bp.alignment = PP_ALIGN.CENTER

    tb = slide.shapes.add_textbox(Inches(1.2), Inches(1.8), width - Inches(2.4), Inches(2.8))
    tf = tb.text_frame
    tf.word_wrap = True

    p_title = tf.paragraphs[0]
    p_title.text = s.title
    p_title.font.name = theme.font_title
    p_title.font.size = Pt(30)
    p_title.font.bold = True
    p_title.font.color.rgb = theme.header_color
    p_title.space_after = Pt(14)
    p_title.alignment = PP_ALIGN.CENTER

    if s.subtitle:
        p_sub = tf.add_paragraph()
        p_sub.text = s.subtitle
        p_sub.font.name = theme.font_title
        p_sub.font.size = Pt(17)
        p_sub.font.color.rgb = theme.accent_color
        p_sub.font.bold = True
        p_sub.space_after = Pt(18)
        p_sub.alignment = PP_ALIGN.CENTER

    speaker_items = s.bullets or [f"{h}: {b}" for h, b in s.cards]
    if speaker_items:
        speaker_count = min(len(speaker_items), 4)
        sp_h = Inches(0.35 + speaker_count * 0.25)
        speaker_box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), height - sp_h - Inches(0.9), width - Inches(3.0), sp_h
        )
        speaker_box.fill.solid()
        speaker_box.fill.fore_color.rgb = theme.bg_color
        speaker_box.line.color.rgb = theme.card_border
        speaker_box.line.width = Pt(1)
        stf = speaker_box.text_frame
        stf.word_wrap = True
        stf.margin_top = Inches(0.08)
        for idx, item in enumerate(speaker_items[:speaker_count]):
            sp = stf.paragraphs[0] if idx == 0 else stf.add_paragraph()
            sp.text = item
            sp.font.name = theme.font_body
            sp.font.size = Pt(12)
            sp.font.color.rgb = theme.text_primary
            sp.alignment = PP_ALIGN.CENTER


def _render_final_slide(slide, s: SlideData, width, height, theme: DeckTheme, slide_idx: int = 10, footer_text: str = ""):
    if theme.is_editorial:
        _render_editorial_footer(slide, width, height, slide_idx, s.footer_tag or footer_text, theme)
        tb = slide.shapes.add_textbox(Inches(1.5), Inches(2.0), width - Inches(3.0), height - Inches(4.0))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.text = s.title or "Спасибо за внимание!"
        p1.font.name = theme.font_title
        p1.font.size = Pt(44 if theme.is_adhd else 38)
        p1.font.bold = True
        p1.font.color.rgb = theme.header_color
        p1.alignment = PP_ALIGN.CENTER
        p1.space_after = Pt(14)

        p2 = tf.add_paragraph()
        p2.text = s.subtitle or "Готов ответить на ваши вопросы"
        p2.font.name = theme.font_title
        p2.font.size = Pt(24 if theme.is_adhd else 20)
        p2.font.italic = True
        p2.font.color.rgb = theme.accent_color
        p2.alignment = PP_ALIGN.CENTER
        p2.space_after = Pt(22)

        for b in s.bullets:
            p_b = tf.add_paragraph()
            p_b.text = b
            p_b.font.name = theme.font_body
            p_b.font.size = Pt(18.0 if theme.is_adhd else 14)
            p_b.font.color.rgb = theme.text_primary if theme.is_adhd else theme.text_muted
            p_b.alignment = PP_ALIGN.CENTER
            p_b.space_after = Pt(6)
        return

    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), width, Inches(0.12))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = theme.accent_color
    top_bar.line.color.rgb = theme.accent_color

    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(1.3), width - Inches(3.0), height - Inches(2.6)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = theme.card_bg
    card.line.color.rgb = theme.card_border
    card.line.width = Pt(1.5)

    tb = slide.shapes.add_textbox(Inches(2.0), Inches(1.8), width - Inches(4.0), height - Inches(3.6))
    tf = tb.text_frame
    tf.word_wrap = True

    p1 = tf.paragraphs[0]
    p1.text = s.title or "Спасибо за внимание!"
    p1.font.name = theme.font_title
    p1.font.size = Pt(36)
    p1.font.bold = True
    p1.font.color.rgb = theme.header_color
    p1.alignment = PP_ALIGN.CENTER
    p1.space_after = Pt(16)

    p2 = tf.add_paragraph()
    p2.text = s.subtitle or "Готов ответить на ваши вопросы"
    p2.font.name = theme.font_title
    p2.font.size = Pt(20)
    p2.font.color.rgb = theme.accent_color
    p2.alignment = PP_ALIGN.CENTER
    p2.space_after = Pt(24)

    for b in s.bullets:
        p_b = tf.add_paragraph()
        p_b.text = b
        p_b.font.name = theme.font_body
        p_b.font.size = Pt(15)
        p_b.font.color.rgb = theme.text_muted
        p_b.alignment = PP_ALIGN.CENTER


def _render_content_slide(
    slide,
    s: SlideData,
    width,
    height,
    cache_dir: Path,
    theme: DeckTheme,
    slide_idx: int = 2,
    footer_text: str = "",
):
    valid_images = []
    if s.images:
        for p_img, alt_img in s.images:
            f = download_image_if_url(p_img, cache_dir, base_dir=cache_dir.parent)
            if f:
                valid_images.append((f, alt_img))
    elif s.image_path:
        f = download_image_if_url(s.image_path, cache_dir, base_dir=cache_dir.parent)
        if f:
            valid_images.append((f, s.image_alt))

    # Режим Editorial Medical (как в премиальных мед. презентациях: теплый фон, Serif, без коробок, колонтитулы)
    if theme.is_editorial or s.layout == "editorial":
        _render_editorial_slide(slide, s, valid_images, width, height, slide_idx, footer_text, theme)
        return

    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), width, Inches(0.08))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = theme.accent_color
    top_bar.line.color.rgb = theme.accent_color

    header_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.35), width - Inches(1.6), Inches(1.15))
    htf = header_box.text_frame
    htf.word_wrap = True
    htf.margin_left = Inches(0)
    htf.margin_top = Inches(0)

    if s.header_tag:
        ptag = htf.paragraphs[0]
        ptag.text = s.header_tag.upper()
        ptag.font.name = theme.font_title
        ptag.font.size = Pt(10)
        ptag.font.bold = True
        ptag.font.color.rgb = theme.accent_color
        ptag.space_after = Pt(2)
        hp = htf.add_paragraph()
    else:
        hp = htf.paragraphs[0]

    hp.text = s.title
    hp.font.name = theme.font_title
    hp.font.size = Pt(24)
    hp.font.bold = True
    hp.font.color.rgb = theme.header_color

    if s.subtitle:
        hsub = htf.add_paragraph()
        hsub.text = s.subtitle
        hsub.font.name = theme.font_body
        hsub.font.size = Pt(13)
        hsub.font.color.rgb = theme.accent_color
        hsub.space_before = Pt(3)

    div_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.5), width - Inches(1.6), Inches(0.02))
    div_line.fill.solid()
    div_line.fill.fore_color.rgb = theme.card_border
    div_line.line.color.rgb = theme.card_border

    content_top = Inches(1.65)
    content_height = height - Inches(1.95)

    # 1. Явный layout == "kpi" или метрик >= 2 без картинок
    if s.layout == "kpi" or (s.metrics and len(s.metrics) >= 2 and len(s.cards) == 0 and not valid_images):
        if not s.metrics and s.cards:
            s.metrics = s.cards
            s.cards = []
        _render_kpi_slide(slide, s, Inches(0.8), content_top, width - Inches(1.6), content_height, theme)
        return

    # 2. Изображения (1, 2, 3, 4+ картинок в адаптивной сетке)
    if valid_images:
        is_hero = (s.layout == "hero") or (len(s.cards) == 0 and len(s.bullets) <= 2 and not s.metrics and not s.table_data)
        total_card_chars = sum(len(h) + len(b) for h, b in s.cards)

        # Анализ ориентации и пропорций изображений
        ratios = []
        for img_f, _ in valid_images:
            iw, ih = get_image_size(img_f)
            ratios.append(iw / max(ih, 1))

        all_landscape = all(r >= 1.15 for r in ratios)
        has_wide = any(r >= 1.55 for r in ratios)
        has_portrait = any(r < 1.05 for r in ratios)

        is_explicit_top = s.layout in ["top_visual", "visual_top", "img_top", "top", "cards_bottom", "split_h", "horizontal"]
        is_explicit_side_portrait = s.layout in ["side_portrait", "portrait_right", "vertical_right", "hero_right", "mixed_2img", "split_portrait"]
        is_explicit_split = s.layout in ["split", "columns", "2col", "visual_left", "img_left", "70/30", "30/70", "visual_focus", "visual-focus", "split_30_70", "sidebar"]

        # Проверка раскладки Side Portrait: 2 картинки, одна горизонтальная (>= 1.15), вторая вертикальная/квадратная (<= 1.05)
        # Горизонтальная картинка и карточки текста идут слева (друг над другом), а вертикальная картинка - справа во всю высоту
        use_side_portrait = is_explicit_side_portrait or (
            len(valid_images) == 2
            and not is_explicit_split
            and not is_explicit_top
            and ((ratios[0] >= 1.15 and ratios[1] <= 1.05) or (ratios[1] >= 1.15 and ratios[0] <= 1.05))
        )

        # Адаптивный выбор Top Visual (картинки крупно сверху, карточки снизу):
        # Если картинки горизонтальные и текста немного (<= 2 карточек),
        # горизонтальное размещение сверху дает в 2.5 раза больший размер картинок!
        use_top_visual = is_explicit_top or (
            not is_explicit_split
            and not use_side_portrait
            and len(s.cards) <= 2
            and not s.metrics
            and not s.table_data
            and not has_portrait
            and (all_landscape or (len(valid_images) == 1 and has_wide))
        )

        if is_hero:
            img_y = content_top
            img_h = content_height
            if s.bullets:
                banner_h = Inches(0.7)
                _render_banner_box(slide, s.bullets, Inches(0.8), content_top, width - Inches(1.6), banner_h, theme)
                img_y = content_top + banner_h + Inches(0.15)
                img_h = content_height - banner_h - Inches(0.15)

            hero_w = width - Inches(1.6)
            hero_x = Inches(0.8)
            _render_image_grid(slide, valid_images, hero_x, img_y, hero_w, img_h, theme, layout_hint=s.layout)
            return

        if use_side_portrait and len(valid_images) == 2:
            if ratios[0] >= ratios[1]:
                landscape_img = valid_images[0]
                portrait_img = valid_images[1]
            else:
                landscape_img = valid_images[1]
                portrait_img = valid_images[0]
            _render_side_portrait_slide(slide, s, landscape_img, portrait_img, Inches(0.8), content_top, width - Inches(1.6), content_height, theme, portrait_on_right=True)
            return

        if use_top_visual:
            _render_top_visual_slide(slide, s, valid_images, Inches(0.8), content_top, width - Inches(1.6), content_height, theme)
            return

        is_img_left = s.layout in ["70/30", "split_70_30", "split-70-30", "img_left", "image_left", "visual_left"]
        is_visual_focus = (
            s.layout in ["visual", "visual_focus", "visual-focus", "30/70", "split_30_70", "split-30-70", "focus_img"]
            or (s.layout == "auto" and len(s.cards) <= 2 and not s.metrics and not s.table_data and total_card_chars < 350)
        )

        if is_img_left:
            # Картинки крупно слева (~7.4 дюйма), текст справа в компактной колонке (4.0 дюйма)
            img_x = Inches(0.8)
            img_w = Inches(7.4)
            gap = Inches(0.35)
            text_x = img_x + img_w + gap
            text_w = (width - Inches(0.8)) - text_x
            _render_image_grid(slide, valid_images, img_x, content_top, img_w, content_height, theme, layout_hint=s.layout)
            if s.table_data and len(s.table_data) > 1:
                _render_native_table(slide, s.table_data, text_x, content_top, text_w, content_height, theme)
            else:
                _render_cards_and_bullets(slide, s, text_x, content_top, text_w, content_height, theme)
            return

        if is_visual_focus:
            # Режим Visual-Focus: компактный сайдбар с текстом слева (4.0 дюйма), крупная доминирующая графика справа (~7.4 дюйма)
            text_x = Inches(0.8)
            text_w = Inches(4.0)
            gap = Inches(0.35)
            img_x = text_x + text_w + gap
            img_w = (width - Inches(0.8)) - img_x

            if s.table_data and len(s.table_data) > 1:
                _render_native_table(slide, s.table_data, text_x, content_top, text_w, content_height, theme)
            else:
                _render_cards_and_bullets(slide, s, text_x, content_top, text_w, content_height, theme)

            _render_image_grid(slide, valid_images, img_x, content_top, img_w, content_height, theme, layout_hint=s.layout)
            return

        # Сбалансированный сплит (для более объемных текстов: 3+ карточек или > 350 символов)
        text_w = Inches(5.4)
        gap = Inches(0.35)
        img_x = Inches(0.8) + text_w + gap
        img_w = (width - Inches(0.8)) - img_x
        if s.table_data and len(s.table_data) > 1:
            _render_native_table(slide, s.table_data, Inches(0.8), content_top, text_w, content_height, theme)
        else:
            _render_cards_and_bullets(slide, s, Inches(0.8), content_top, text_w, content_height, theme)

        _render_image_grid(slide, valid_images, img_x, content_top, img_w, content_height, theme, layout_hint=s.layout)
        return

    # 4. Без изображений
    content_width = width - Inches(1.6)
    if s.table_data and len(s.table_data) > 1:
        _render_native_table(slide, s.table_data, Inches(0.8), content_top, content_width, content_height, theme)
    elif s.layout in ["2col", "3col"] or (len(s.cards) in [2, 3, 4] and not s.metrics and s.layout != "1col"):
        cols = 3 if (s.layout == "3col" or len(s.cards) == 3) else 2
        _render_multi_column_cards(slide, s, Inches(0.8), content_top, content_width, content_height, theme, cols=cols)
    else:
        _render_cards_and_bullets(slide, s, Inches(0.8), content_top, content_width, content_height, theme)


def _render_kpi_slide(slide, s: SlideData, left, top, width, height, theme: DeckTheme):
    items = [(v.rstrip(":").strip(), l.rstrip(":").strip()) for v, l in s.metrics]
    count = len(items)
    if count == 0:
        return

    extra_items = list(s.bullets) + [f"{h}: {b}" if b else h for h, b in s.cards]

    gap = Inches(0.3)
    card_w = (width - gap * (count - 1)) / count
    if extra_items:
        card_h = min(height * 0.55, Inches(2.5))
        card_y = top + Inches(0.05)
    else:
        card_h = min(height, Inches(3.2))
        card_y = top + (height - card_h) / 3

    for idx, (val, lbl) in enumerate(items):
        cx = left + idx * (card_w + gap)
        c_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, card_y, card_w, card_h)
        c_shape.fill.solid()
        c_shape.fill.fore_color.rgb = theme.card_bg
        if theme.is_adhd:
            _set_shape_alpha(c_shape, 82)
        c_shape.line.color.rgb = theme.card_border
        c_shape.line.width = Pt(1.5)

        # Верхняя акцентная полоска
        adhd_palette = [theme.accent_color, theme.accent_light, RGBColor(56, 189, 248)]
        stripe_col = adhd_palette[idx % len(adhd_palette)] if theme.is_adhd else theme.accent_color
        bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, card_y, card_w, Inches(0.08))
        bar.fill.solid()
        bar.fill.fore_color.rgb = stripe_col
        bar.line.color.rgb = stripe_col

        ctf = c_shape.text_frame
        ctf.word_wrap = True
        ctf.margin_left = Inches(0.2)
        ctf.margin_right = Inches(0.2)
        ctf.margin_top = Inches(0.3)

        p_val = ctf.paragraphs[0]
        p_val.text = val
        p_val.font.name = theme.font_title
        p_val.font.size = Pt((42 if count <= 2 else 34) if theme.is_adhd else (36 if count <= 2 else 30))
        p_val.font.bold = True
        p_val.font.color.rgb = theme.accent_color
        p_val.alignment = PP_ALIGN.CENTER
        p_val.space_after = Pt(8)

        p_lbl = ctf.add_paragraph()
        p_lbl.text = lbl
        p_lbl.font.name = theme.font_body
        p_lbl.font.size = Pt(16.5 if theme.is_adhd else 13)
        p_lbl.font.bold = True
        p_lbl.font.color.rgb = theme.header_color
        p_lbl.alignment = PP_ALIGN.CENTER

    if extra_items:
        bullet_y = card_y + card_h + Inches(0.2)
        bullet_h = height - (bullet_y - top)
        if bullet_h > Inches(0.6):
            _render_banner_box(slide, extra_items, left, bullet_y, width, bullet_h, theme)


def _render_multi_column_cards(slide, s: SlideData, left, top, width, height, theme: DeckTheme, cols: int = 2):
    cards = s.cards
    if not cards:
        return

    # 4 карточки в 2 колонки -> сетка 2x2
    if len(cards) == 4 and cols == 2:
        gap_x = Inches(0.3)
        gap_y = Inches(0.2)
        card_w = (width - gap_x) / 2
        card_h = (height - gap_y) / 2

        for idx, (header, body) in enumerate(cards):
            r = idx // 2
            c = idx % 2
            cx = left + c * (card_w + gap_x)
            cy = top + r * (card_h + gap_y)

            c_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, card_w, card_h)
            c_shape.fill.solid()
            c_shape.fill.fore_color.rgb = theme.card_bg
            c_shape.line.color.rgb = theme.card_border
            c_shape.line.width = Pt(1)

            ctf = c_shape.text_frame
            ctf.word_wrap = True
            ctf.vertical_anchor = MSO_ANCHOR.TOP
            ctf.margin_left = Inches(0.25)
            ctf.margin_right = Inches(0.25)
            ctf.margin_top = Inches(0.18)

            p_h = ctf.paragraphs[0]
            p_h.text = header.rstrip(":")
            p_h.font.name = theme.font_title
            p_h.font.size = Pt(15)
            p_h.font.bold = True
            p_h.font.color.rgb = theme.accent_color
            p_h.alignment = PP_ALIGN.LEFT
            p_h.space_after = Pt(6)

            if body:
                p_b = ctf.add_paragraph()
                p_b.text = body
                p_b.font.name = theme.font_body
                p_b.font.size = Pt(13)
                p_b.font.color.rgb = theme.text_primary
                p_b.alignment = PP_ALIGN.LEFT
        return

    # 1 ряд карточек
    gap = Inches(0.3)
    card_w = (width - gap * (cols - 1)) / cols

    for idx, (header, body) in enumerate(cards[:cols]):
        cx = left + idx * (card_w + gap)
        c_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, top, card_w, height)
        c_shape.fill.solid()
        c_shape.fill.fore_color.rgb = theme.card_bg
        c_shape.line.color.rgb = theme.card_border
        c_shape.line.width = Pt(1)

        ctf = c_shape.text_frame
        ctf.word_wrap = True
        ctf.vertical_anchor = MSO_ANCHOR.TOP
        ctf.margin_left = Inches(0.3)
        ctf.margin_right = Inches(0.3)
        ctf.margin_top = Inches(0.35)

        p_h = ctf.paragraphs[0]
        p_h.text = header.rstrip(":")
        p_h.font.name = theme.font_title
        p_h.font.size = Pt(16)
        p_h.font.bold = True
        p_h.font.color.rgb = theme.accent_color
        p_h.alignment = PP_ALIGN.LEFT
        p_h.space_after = Pt(8)

        if body:
            p_b = ctf.add_paragraph()
            p_b.text = body
            p_b.font.name = theme.font_body
            p_b.font.size = Pt(13)
            p_b.font.color.rgb = theme.text_primary
            p_b.alignment = PP_ALIGN.LEFT


def _render_banner_box(slide, bullets: List[str], left, top, width, height, theme: DeckTheme):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = theme.card_bg
    if theme.is_adhd:
        _set_shape_alpha(shape, 82)
    shape.line.color.rgb = theme.card_border
    shape.line.width = Pt(1)

    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.3)
    tf.margin_right = Inches(0.3)
    tf.margin_top = Inches(0.12)
    tf.margin_bottom = Inches(0.12)

    for idx, b in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = f"•  {b}" if len(bullets) > 1 else b
        p.font.name = theme.font_body
        p.font.size = Pt(16.0 if theme.is_adhd else 13)
        p.font.bold = False
        p.font.color.rgb = theme.text_primary
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(4)


def _insert_smart_picture(
    slide, img_file: Path, left, top, width, height, theme: DeckTheme, draw_frame: Optional[bool] = None
):
    try:
        pic = slide.shapes.add_picture(str(img_file), left, top)
        orig_w = pic.width
        orig_h = pic.height

        scale_w = width / orig_w
        scale_h = height / orig_h
        scale = min(scale_w, scale_h)

        new_w = int(orig_w * scale)
        new_h = int(orig_h * scale)

        new_left = int(left + (width - new_w) / 2)
        new_top = int(top + (height - new_h) / 2)

        pic.left = new_left
        pic.top = new_top
        pic.width = new_w
        pic.height = new_h

        should_frame = theme.frame_images if draw_frame is None else draw_frame
        if should_frame:
            # Аккуратная тонкая рамка вокруг картинки без лишних полей
            frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, new_left, new_top, new_w, new_h)
            frame.fill.background()
            frame.line.color.rgb = theme.card_border
            frame.line.width = Pt(1)
    except Exception as e:
        print(f"[DeckBuilder] Ошибка вставки картинки: {e}")


def _render_image_grid(
    slide,
    images: List[Tuple[Path, str]],
    left,
    top,
    width,
    height,
    theme: DeckTheme,
    layout_hint: str = "auto",
):
    """
    Универсальный рендеринг галереи изображений (1, 2, 3, 4+ штук)
    с интеллектуальной адаптивной раскладкой (side-by-side, vertical stack, row, 2x2 grid).
    """
    count = len(images)
    if count == 0:
        return

    if count == 1:
        _insert_smart_picture(slide, images[0][0], left, top, width, height, theme)
        return

    if count == 2:
        # При явном указании stacked/vertical или при узкой доступной ширине - вертикальный стек
        is_stacked = layout_hint in ["stacked", "vertical", "v", "col"] or width < Inches(5.0)
        if is_stacked:
            gap = Inches(0.18)
            each_h = (height - gap) / 2
            _insert_smart_picture(slide, images[0][0], left, top, width, each_h, theme)
            _insert_smart_picture(slide, images[1][0], left, top + each_h + gap, width, each_h, theme)
        else:
            # Горизонтальный сплит (side-by-side) - оптимально для visual-focus (2 картинки рядом)
            gap = Inches(0.22)
            each_w = (width - gap) / 2
            _insert_smart_picture(slide, images[0][0], left, top, each_w, height, theme)
            _insert_smart_picture(slide, images[1][0], left + each_w + gap, top, each_w, height, theme)
        return

    if count == 3:
        # Если область широкая и не слишком высокая - 3 в ряд
        is_3col = layout_hint in ["3col", "row", "horizontal"] or (width >= Inches(7.2) and height <= Inches(4.6))
        if is_3col:
            gap = Inches(0.18)
            each_w = (width - gap * 2) / 3
            for idx, (img_f, _) in enumerate(images[:3]):
                _insert_smart_picture(slide, img_f, left + idx * (each_w + gap), top, each_w, height, theme)
        else:
            # 1 сверху покрупнее, 2 снизу
            gap_y = Inches(0.18)
            gap_x = Inches(0.18)
            top_h = (height - gap_y) * 0.54
            bottom_h = height - gap_y - top_h
            _insert_smart_picture(slide, images[0][0], left, top, width, top_h, theme)
            sub_w = (width - gap_x) / 2
            _insert_smart_picture(slide, images[1][0], left, top + top_h + gap_y, sub_w, bottom_h, theme)
            _insert_smart_picture(slide, images[2][0], left + sub_w + gap_x, top + top_h + gap_y, sub_w, bottom_h, theme)
        return

    # 4 и более изображений - аккуратная сетка 2x2
    gap_x = Inches(0.2)
    gap_y = Inches(0.18)
    cell_w = (width - gap_x) / 2
    cell_h = (height - gap_y) / 2
    for idx, (img_f, _) in enumerate(images[:4]):
        r = idx // 2
        c = idx % 2
        cx = left + c * (cell_w + gap_x)
        cy = top + r * (cell_h + gap_y)
        _insert_smart_picture(slide, img_f, cx, cy, cell_w, cell_h, theme)


def _render_top_visual_slide(
    slide,
    s: SlideData,
    valid_images: List[Tuple[Path, str]],
    left,
    top,
    width,
    height,
    theme: DeckTheme,
):
    """
    Адаптивная горизонтальная компоновка 'Top Visual':
    - Крупная графическая доминанта сверху (65-72% полезной площади);
    - Компактный текстовый блок снизу (1-2 карточки в 2 колонки или баннер).
    Идеально для горизонтальных графиков и мазков (aspect ratio >= 1.15).
    """
    total_card_chars = sum(len(h) + len(b) for h, b in s.cards)

    # Динамический расчет высоты под карточки снизу
    if s.cards:
        if total_card_chars > 200:
            cards_h = min(Inches(1.65), height * 0.32)
        else:
            cards_h = min(Inches(1.40), height * 0.28)
        gap_y = Inches(0.18)
        img_h = height - cards_h - gap_y
    elif s.bullets:
        cards_h = min(Inches(0.95), height * 0.22)
        gap_y = Inches(0.15)
        img_h = height - cards_h - gap_y
    elif s.table_data and len(s.table_data) > 1:
        cards_h = min(Inches(0.68 * len(s.table_data)), height * 0.56)
        gap_y = Inches(0.18)
        img_h = height - cards_h - gap_y
    else:
        cards_h = Inches(0)
        gap_y = Inches(0)
        img_h = height

    # 1. Верхний визуальный блок (во всю ширину)
    _render_image_grid(slide, valid_images, left, top, width, img_h, theme, layout_hint="row")

    # 2. Нижний текстовый блок
    if cards_h > 0:
        card_y = top + img_h + gap_y
        if s.cards:
            cols = min(len(s.cards), 3)
            gap_c = Inches(0.25)
            c_w = (width - gap_c * (cols - 1)) / cols

            for idx, (header, body) in enumerate(s.cards[:cols]):
                cx = left + idx * (c_w + gap_c)
                c_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, card_y, c_w, cards_h)
                c_shape.fill.solid()
                c_shape.fill.fore_color.rgb = theme.card_bg
                c_shape.line.color.rgb = theme.card_border
                c_shape.line.width = Pt(1)

                ctf = c_shape.text_frame
                ctf.word_wrap = True
                ctf.vertical_anchor = MSO_ANCHOR.TOP
                ctf.margin_left = Inches(0.22)
                ctf.margin_right = Inches(0.22)
                ctf.margin_top = Inches(0.12)
                ctf.margin_bottom = Inches(0.10)

                p_h = ctf.paragraphs[0]
                p_h.text = header.rstrip(":")
                p_h.font.name = theme.font_title
                p_h.font.size = Pt(13)
                p_h.font.bold = True
                p_h.font.color.rgb = theme.accent_color
                p_h.alignment = PP_ALIGN.LEFT

                if body:
                    p_b = ctf.add_paragraph()
                    p_b.text = body
                    p_b.font.name = theme.font_body
                    p_b.font.size = Pt(11)
                    p_b.font.color.rgb = theme.text_primary
                    p_b.alignment = PP_ALIGN.LEFT
                    p_b.space_before = Pt(2)

        elif s.bullets:
            _render_banner_box(slide, s.bullets, left, card_y, width, cards_h, theme)
        elif s.table_data and len(s.table_data) > 1:
            _render_native_table(slide, s.table_data, left, card_y, width, cards_h, theme)


def _render_side_portrait_slide(
    slide,
    s: SlideData,
    landscape_img: Tuple[Path, str],
    portrait_img: Tuple[Path, str],
    left,
    top,
    width,
    height,
    theme: DeckTheme,
    portrait_on_right: bool = True,
):
    """
    Асимметричная компоновка для смешанной пары (горизонтальная + вертикальная картинка):
    - Вертикальная картинка (фото прибора, пробирки) встает сбоку во всю высоту слайда;
    - Горизонтальная картинка (схема, график) встает сверху и доходит ровно до вертикальной;
    - Текстовые карточки встают снизу рядом (в 2 колонки) и тоже доходят ровно до вертикальной.
    Никаких пустот, максимальный размер обоих визуальных блоков.
    """
    # Доля ширины под вертикальную картинку: 4.4 дюйма (~37% полезной ширины)
    portrait_w = Inches(4.4)
    gap_x = Inches(0.28)
    main_w = width - portrait_w - gap_x

    if portrait_on_right:
        main_x = left
        portrait_x = left + main_w + gap_x
    else:
        portrait_x = left
        main_x = left + portrait_w + gap_x

    # 1. Вертикальная картинка сбоку во всю высоту
    _insert_smart_picture(slide, portrait_img[0], portrait_x, top, portrait_w, height, theme)

    # 2. Левая (основная) часть: горизонтальная картинка сверху + карточки снизу
    total_card_chars = sum(len(h) + len(b) for h, b in s.cards)
    if s.cards:
        if total_card_chars > 200:
            cards_h = min(Inches(1.65), height * 0.32)
        else:
            cards_h = min(Inches(1.40), height * 0.28)
        gap_y = Inches(0.18)
        top_img_h = height - cards_h - gap_y
    elif s.bullets:
        cards_h = min(Inches(0.95), height * 0.22)
        gap_y = Inches(0.15)
        top_img_h = height - cards_h - gap_y
    elif s.table_data and len(s.table_data) > 1:
        cards_h = min(Inches(1.6), height * 0.32)
        gap_y = Inches(0.18)
        top_img_h = height - cards_h - gap_y
    else:
        cards_h = Inches(0)
        gap_y = Inches(0)
        top_img_h = height

    # Верхняя горизонтальная картинка доходит ровно до вертикальной
    _insert_smart_picture(slide, landscape_img[0], main_x, top, main_w, top_img_h, theme)

    # Нижний блок карточек/текста
    if cards_h > 0:
        card_y = top + top_img_h + gap_y
        if s.cards:
            cols = min(len(s.cards), 2)
            gap_c = Inches(0.20)
            c_w = (main_w - gap_c * (cols - 1)) / cols

            for idx, (header, body) in enumerate(s.cards[:cols]):
                cx = main_x + idx * (c_w + gap_c)
                c_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, card_y, c_w, cards_h)
                c_shape.fill.solid()
                c_shape.fill.fore_color.rgb = theme.card_bg
                c_shape.line.color.rgb = theme.card_border
                c_shape.line.width = Pt(1)

                ctf = c_shape.text_frame
                ctf.word_wrap = True
                ctf.vertical_anchor = MSO_ANCHOR.TOP
                ctf.margin_left = Inches(0.20)
                ctf.margin_right = Inches(0.20)
                ctf.margin_top = Inches(0.12)
                ctf.margin_bottom = Inches(0.10)

                p_h = ctf.paragraphs[0]
                p_h.text = header.rstrip(":")
                p_h.font.name = theme.font_title
                p_h.font.size = Pt(13)
                p_h.font.bold = True
                p_h.font.color.rgb = theme.accent_color
                p_h.alignment = PP_ALIGN.LEFT

                if body:
                    p_b = ctf.add_paragraph()
                    p_b.text = body
                    p_b.font.name = theme.font_body
                    p_b.font.size = Pt(11)
                    p_b.font.color.rgb = theme.text_primary
                    p_b.alignment = PP_ALIGN.LEFT
                    p_b.space_before = Pt(2)

        elif s.bullets:
            _render_banner_box(slide, s.bullets, main_x, card_y, main_w, cards_h, theme)
        elif s.table_data and len(s.table_data) > 1:
            _render_native_table(slide, s.table_data, main_x, card_y, main_w, cards_h, theme)


def _render_cards_and_bullets(slide, s: SlideData, left, top, width, height, theme: DeckTheme):
    curr_top = top
    curr_height = height

    if s.metrics:
        # Если колонка узкая (меньше 5.2 дюймов, например в сплит-сайдбаре),
        # переносим метрики в карточки для вертикального стека без сплющивания
        if width <= Inches(5.2):
            for val, lbl in reversed(s.metrics):
                s.cards.insert(0, (val, lbl))
            s.metrics = []
        else:
            badge_count = len(s.metrics)
            col_w = (width - Inches(0.3 * (badge_count - 1))) / badge_count
            badge_h = Inches(1.3)

        for i, (val, lbl) in enumerate(s.metrics):
            bx = left + i * (col_w + Inches(0.3))
            b_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bx, curr_top, col_w, badge_h)
            b_shape.fill.solid()
            b_shape.fill.fore_color.rgb = theme.badge_bg
            b_shape.line.color.rgb = theme.accent_color
            b_shape.line.width = Pt(1.5)

            btf = b_shape.text_frame
            btf.word_wrap = True
            p_val = btf.paragraphs[0]
            p_val.text = val.rstrip(":")
            p_val.font.name = theme.font_title
            p_val.font.size = Pt(26)
            p_val.font.bold = True
            p_val.font.color.rgb = theme.badge_text
            p_val.alignment = PP_ALIGN.CENTER

            p_lbl = btf.add_paragraph()
            p_lbl.text = lbl.rstrip(":")
            p_lbl.font.name = theme.font_body
            p_lbl.font.size = Pt(12)
            p_lbl.font.color.rgb = theme.text_primary
            p_lbl.alignment = PP_ALIGN.CENTER
            p_lbl.space_before = Pt(4)

        curr_top += badge_h + Inches(0.2)
        curr_height -= (badge_h + Inches(0.2))

    if s.cards:
        card_count = len(s.cards)
        gap = Inches(0.18)

        # Вычисляем адаптивную высоту карточек на основе объема текста (Content-Aware Sizing)
        total_text_len = sum(len(h) + len(b) for h, b in s.cards)
        avg_text_len = total_text_len / max(card_count, 1)

        # Оценка необходимой высоты:
        # заголовок (1-2 строки) ~ 0.35 in, тело (~35 символов на строку при 12pt) ~ lines * 0.22 in + отступы 0.26 in
        approx_lines = max(2, int(avg_text_len / 35) + 1)
        needed_h = Inches(0.45 + approx_lines * 0.22)
        
        max_allowed_h = (curr_height - gap * (card_count - 1)) / max(card_count, 1)
        
        if card_count <= 2:
            # Для 1-2 карточек ограничиваем высоту, чтобы не было гигантских пустых коробок
            card_h = min(max_allowed_h, max(Inches(1.25), needed_h))
            # Центрируем карточки по вертикали в доступной высоте
            total_block_h = card_count * card_h + (card_count - 1) * gap
            if total_block_h < curr_height - Inches(0.3):
                start_top = curr_top + (curr_height - total_block_h) / 2
            else:
                start_top = curr_top
        else:
            card_h = max_allowed_h
            start_top = curr_top

        for idx, (header, body) in enumerate(s.cards):
            cy = start_top + idx * (card_h + gap)
            c_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, cy, width, card_h)
            c_shape.fill.solid()
            c_shape.fill.fore_color.rgb = theme.card_bg
            c_shape.line.color.rgb = theme.card_border
            c_shape.line.width = Pt(1)

            ctf = c_shape.text_frame
            ctf.word_wrap = True
            ctf.vertical_anchor = MSO_ANCHOR.TOP
            ctf.margin_left = Inches(0.22)
            ctf.margin_right = Inches(0.22)
            ctf.margin_top = Inches(0.14)
            ctf.margin_bottom = Inches(0.12)

            p_h = ctf.paragraphs[0]
            p_h.text = header.rstrip(":")
            p_h.font.name = theme.font_title
            p_h.font.size = Pt(13.5)
            p_h.font.bold = True
            p_h.font.color.rgb = theme.accent_color
            p_h.alignment = PP_ALIGN.LEFT

            if body:
                p_b = ctf.add_paragraph()
                p_b.text = body
                p_b.font.name = theme.font_body
                p_b.font.size = Pt(11.5)
                p_b.font.color.rgb = theme.text_primary
                p_b.alignment = PP_ALIGN.LEFT
                p_b.space_before = Pt(3)

    elif s.bullets:
        tb = slide.shapes.add_textbox(left, curr_top, width, curr_height)
        tf = tb.text_frame
        tf.word_wrap = True

        for idx, b in enumerate(s.bullets):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.text = f"•  {b}"
            p.font.name = theme.font_body
            p.font.size = Pt(15)
            p.font.color.rgb = theme.text_primary
            p.space_after = Pt(10)


def _render_native_table(slide, table_data: List[List[str]], left, top, width, height, theme: DeckTheme):
    rows = len(table_data)
    cols = max(len(r) for r in table_data)

    row_h = min(Inches(1.05 if theme.is_adhd else 0.75), height / max(rows, 1))
    table_shape = slide.shapes.add_table(rows, cols, left, top, width, row_h * rows)
    table = table_shape.table

    for r_idx, row in enumerate(table_data):
        for c_idx, cell_text in enumerate(row):
            if c_idx < cols:
                cell = table.cell(r_idx, c_idx)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_left = Inches(0.16)
                cell.margin_right = Inches(0.16)
                cell.margin_top = Inches(0.10)
                cell.margin_bottom = Inches(0.10)
                cell.text = cell_text

                if r_idx == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = theme.accent_color if theme.is_editorial else theme.badge_bg
                else:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = theme.bg_color if r_idx % 2 == 1 else theme.card_bg

                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.name = theme.font_title if r_idx == 0 else theme.font_body
                        run.font.size = Pt((17.0 if r_idx == 0 else 16.0) if theme.is_adhd else 12)
                        if r_idx == 0:
                            run.font.bold = True
                            run.font.color.rgb = RGBColor(255, 255, 255) if theme.is_editorial else theme.header_color
                        else:
                            if c_idx == 0:
                                run.font.bold = True
                            run.font.color.rgb = theme.text_primary


def _render_editorial_text_column(slide, s: SlideData, left, top, width, height, theme: DeckTheme):
    """
    Рендерит текстовую колонку журнального стиля (как на Фото 1 - 3):
    - Если есть KPI-метрики: вводный тезис + ряд тонких KPI-бейджей + сноска;
    - Если метрик нет: чистые журнальные буллеты без коробок-рамок.
    """
    curr_y = top
    curr_h = height

    if s.metrics:
        # 1. Если есть карточки, первая идет как крупный вводный абзац над KPI
        if s.cards:
            intro_h = min(Inches(1.15), curr_h * 0.28)
            itb = slide.shapes.add_textbox(left, curr_y, width, intro_h)
            itf = itb.text_frame
            itf.word_wrap = True
            itf.margin_left = Inches(0)
            itf.margin_top = Inches(0)

            h0, b0 = s.cards[0]
            p_intro = itf.paragraphs[0]
            if b0:
                p_intro.text = f"{h0}: {b0}" if h0 else b0
            else:
                p_intro.text = h0
            p_intro.font.name = theme.font_body
            p_intro.font.size = Pt(17.5 if theme.is_adhd else 13)
            p_intro.font.bold = True
            p_intro.font.color.rgb = theme.header_color

            curr_y += intro_h + Inches(0.10)
            curr_h -= (intro_h + Inches(0.10))

        # 2. Ряд из 2-3 KPI-бейджей (тонкие рамки, без тяжелых теней)
        kpi_list = s.metrics[:3]
        count = len(kpi_list)
        kpi_h = min(Inches(1.62 if theme.is_adhd else 1.38), curr_h * 0.48)
        gap_x = Inches(0.18)
        kpi_w = (width - gap_x * (count - 1)) / count

        for idx, (val, lbl) in enumerate(kpi_list):
            kx = left + idx * (kpi_w + gap_x)
            k_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, kx, curr_y, kpi_w, kpi_h)
            k_shape.fill.solid()
            k_shape.fill.fore_color.rgb = theme.card_bg
            if theme.is_adhd:
                _set_shape_alpha(k_shape, 84)
            adhd_palette = [theme.accent_color, theme.accent_light, RGBColor(56, 189, 248)]
            accent_c = adhd_palette[idx % len(adhd_palette)] if theme.is_adhd else theme.accent_color
            k_shape.line.color.rgb = accent_c if theme.is_adhd else theme.card_border
            k_shape.line.width = Pt(1.25 if theme.is_adhd else 1)

            ktf = k_shape.text_frame
            ktf.word_wrap = True
            ktf.vertical_anchor = MSO_ANCHOR.MIDDLE
            ktf.margin_left = Inches(0.10)
            ktf.margin_right = Inches(0.10)
            ktf.margin_top = Inches(0.10)
            ktf.margin_bottom = Inches(0.10)

            pv = ktf.paragraphs[0]
            val_clean = val.rstrip(":")
            pv.text = val_clean
            pv.font.name = theme.font_title
            if theme.is_adhd:
                pv.font.size = Pt(28 if len(val_clean) <= 6 else 22)
            elif len(val_clean) <= 6:
                pv.font.size = Pt(21 if count <= 3 else 18)
            elif len(val_clean) <= 9:
                pv.font.size = Pt(17)
            else:
                pv.font.size = Pt(14)
            pv.font.bold = True
            pv.font.color.rgb = accent_c
            pv.alignment = PP_ALIGN.CENTER

            if lbl:
                pl = ktf.add_paragraph()
                pl.text = lbl.rstrip(":")
                pl.font.name = theme.font_body
                pl.font.size = Pt(16.0 if theme.is_adhd else 9.5)
                pl.font.color.rgb = theme.text_primary if theme.is_adhd else theme.text_muted
                pl.alignment = PP_ALIGN.CENTER
                pl.space_before = Pt(4)

        curr_y += kpi_h + Inches(0.18)
        curr_h -= (kpi_h + Inches(0.18))

        # 3. Оставшиеся карточки или буллеты снизу в виде поясняющей сноски / тезисов
        extra_notes = []
        for h_item, b_item in s.cards[1:]:
            extra_notes.append((h_item, b_item))
        for b in s.bullets:
            extra_notes.append(("", b))

        if extra_notes and curr_h > Inches(0.6):
            ntb = slide.shapes.add_textbox(left, curr_y, width, curr_h)
            ntf = ntb.text_frame
            ntf.word_wrap = True
            ntf.margin_left = Inches(0)
            ntf.margin_top = Inches(0)
            first = True
            for h_i, b_i in extra_notes:
                p = ntf.paragraphs[0] if first else ntf.add_paragraph()
                first = False
                note_sz = 16.0 if theme.is_adhd else 11
                if h_i:
                    r1 = p.add_run()
                    r1.text = f"•  {h_i}: "
                    r1.font.name = theme.font_body
                    r1.font.size = Pt(note_sz)
                    r1.font.bold = True
                    r1.font.color.rgb = theme.header_color
                    r2 = p.add_run()
                    r2.text = b_i
                    r2.font.name = theme.font_body
                    r2.font.size = Pt(note_sz)
                    r2.font.color.rgb = theme.text_primary if theme.is_adhd else theme.text_muted
                else:
                    p.text = b_i
                    p.font.name = theme.font_body
                    p.font.size = Pt(16.0 if theme.is_adhd else 10.5)
                    p.font.color.rgb = theme.text_primary if theme.is_adhd else theme.text_muted
                p.space_after = Pt(6)
        return

    # Для СДВГ-режима: динамичные полупрозрачные плашки-стикеры поверх детализированного фона
    if theme.is_adhd:
        items = list(s.cards) + [("", b) for b in s.bullets]
        if not items:
            return
        cnt = min(len(items), 5)
        gap_y = Inches(0.11 if cnt >= 4 else 0.16)
        box_h = min(Inches(1.62 if cnt <= 3 else 1.32), (curr_h - gap_y * max(cnt - 1, 0)) / max(cnt, 1))
        adhd_palette = [theme.accent_color, theme.accent_light, RGBColor(56, 189, 248), RGBColor(16, 185, 129)]

        for idx, (h_text, b_text) in enumerate(items[:cnt]):
            by = curr_y + idx * (box_h + gap_y)
            c_col = adhd_palette[idx % len(adhd_palette)]

            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, by, width, box_h)
            card.fill.solid()
            card.fill.fore_color.rgb = theme.card_bg
            _set_shape_alpha(card, 82)
            card.line.color.rgb = c_col
            card.line.width = Pt(1.25)

            strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left + Inches(0.04), by + Inches(0.14), Inches(0.06), box_h - Inches(0.28))
            strip.fill.solid()
            strip.fill.fore_color.rgb = c_col
            strip.line.color.rgb = c_col
            try:
                card.adjustments[0] = 0.06
            except Exception:
                pass

            ctf = card.text_frame
            ctf.word_wrap = True
            ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
            ctf.margin_left = Inches(0.22)
            ctf.margin_right = Inches(0.16)
            ctf.margin_top = Inches(0.06 if cnt >= 4 else 0.10)
            ctf.margin_bottom = Inches(0.06 if cnt >= 4 else 0.10)

            h_sz = 18.0 if cnt <= 3 else (17.0 if cnt == 4 else 16.5)
            b_sz = 16.5 if cnt <= 3 else 16.0

            p = ctf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            if h_text:
                p.text = h_text.rstrip(":")
                p.font.name = theme.font_title
                p.font.size = Pt(h_sz)
                p.font.bold = True
                p.font.color.rgb = c_col
                if b_text:
                    pb = ctf.add_paragraph()
                    pb.alignment = PP_ALIGN.LEFT
                    pb.text = b_text
                    pb.font.name = theme.font_body
                    pb.font.size = Pt(b_sz)
                    pb.font.color.rgb = theme.text_primary
                    pb.space_before = Pt(2 if cnt >= 4 else 3)
            else:
                p.text = b_text
                p.font.name = theme.font_body
                p.font.size = Pt(16.5 if cnt <= 3 else 16.0)
                p.font.color.rgb = theme.text_primary
        return

    # Если метрик нет - чистый журнальный список с акцентными точками (как на Фото 2 и 3)
    tb = slide.shapes.add_textbox(left, curr_y, width, curr_h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0)
    tf.margin_top = Inches(0)

    first = True
    for h_text, b_text in s.cards:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        r_dot = p.add_run()
        r_dot.text = "•  "
        r_dot.font.name = theme.font_body
        r_dot.font.size = Pt(14)
        r_dot.font.bold = True
        r_dot.font.color.rgb = theme.accent_color

        r_head = p.add_run()
        r_head.text = h_text.rstrip(":")
        r_head.font.name = theme.font_title
        r_head.font.size = Pt(13.5)
        r_head.font.bold = True
        r_head.font.color.rgb = theme.header_color
        p.space_before = Pt(4 if p == tf.paragraphs[0] else 10)

        if b_text:
            pb = tf.add_paragraph()
            pb.text = b_text
            pb.font.name = theme.font_body
            pb.font.size = Pt(11.5)
            pb.font.color.rgb = theme.text_primary
            pb.space_before = Pt(3)
            pb.space_after = Pt(8)

    for b in s.bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        r_dot = p.add_run()
        r_dot.text = "•  "
        r_dot.font.name = theme.font_body
        r_dot.font.size = Pt(13)
        r_dot.font.bold = True
        r_dot.font.color.rgb = theme.accent_color

        r_body = p.add_run()
        r_body.text = b
        r_body.font.name = theme.font_body
        r_body.font.size = Pt(12)
        r_body.font.color.rgb = theme.text_primary
        p.space_after = Pt(8)


def _render_editorial_bottom_row(slide, s: SlideData, left, top, width, height, theme: DeckTheme, large: bool = False):
    """Рендерит горизонтальный ряд чистых колонок текста (без коробок) с левой акцентной полосой."""
    items = list(s.cards) + [("", b) for b in s.bullets]
    if not items:
        return

    cols = min(len(items), 3)
    gap_x = Inches(0.35)
    col_w = (width - gap_x * (cols - 1)) / cols
    card_h = min(height, Inches(3.85)) if (large and theme.is_adhd) else height
    card_top = top + (height - card_h) / 2 if (large and theme.is_adhd) else top

    for idx, (h_text, b_text) in enumerate(items[:cols]):
        cx = left + idx * (col_w + gap_x)
        adhd_palette = [theme.accent_color, theme.accent_light, RGBColor(56, 189, 248)]
        stripe_col = adhd_palette[idx % len(adhd_palette)] if theme.is_adhd else theme.accent_color

        if theme.is_adhd:
            bg_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, card_top, col_w, card_h)
            bg_box.fill.solid()
            bg_box.fill.fore_color.rgb = theme.card_bg
            _set_shape_alpha(bg_box, 82)
            bg_box.line.color.rgb = stripe_col
            bg_box.line.width = Pt(1.25)
            try:
                bg_box.adjustments[0] = 0.05
            except Exception:
                pass

        # Тонкая вертикальная полоска слева как в журнальной верстке
        s_pad = Inches(0.16 if theme.is_adhd else 0.08)
        accent_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx + Inches(0.05 if theme.is_adhd else 0), card_top + s_pad, Inches(0.05), card_h - s_pad * 2)
        accent_line.fill.solid()
        accent_line.fill.fore_color.rgb = stripe_col
        accent_line.line.color.rgb = stripe_col

        pad_l = Inches(0.24 if theme.is_adhd else 0.14)
        tb = slide.shapes.add_textbox(cx + pad_l, card_top + Inches(0.14 if theme.is_adhd else 0), col_w - pad_l - Inches(0.14), card_h - Inches(0.28 if theme.is_adhd else 0))
        tf = tb.text_frame
        tf.word_wrap = True
        if large and theme.is_adhd:
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0)
        tf.margin_top = Inches(0)

        p = tf.paragraphs[0]
        if h_text:
            p.text = h_text.rstrip(":")
            p.font.name = theme.font_title
            p.font.size = Pt((18.5 if large else 17.5) if theme.is_adhd else (14 if large else 12.5))
            p.font.bold = True
            p.font.color.rgb = theme.header_color
            if b_text:
                pb = tf.add_paragraph()
                pb.text = b_text
                pb.font.name = theme.font_body
                pb.font.size = Pt((17.0 if large else 16.0) if theme.is_adhd else (12 if large else 10.5))
                pb.font.color.rgb = theme.text_primary
                pb.space_before = Pt(3)
        else:
            p.text = b_text
            p.font.name = theme.font_body
            p.font.size = Pt((17.0 if large else 16.0) if theme.is_adhd else (12 if large else 11))
            p.font.color.rgb = theme.text_primary


def _render_editorial_slide(
    slide,
    s: SlideData,
    valid_images: List[Tuple[Path, str]],
    width,
    height,
    slide_idx: int,
    footer_text: str,
    theme: DeckTheme,
):
    """
    Журнальный медицинский макет слайда (Editorial Serif):
    - Заголовок с засечками сгруппирован с текстом (для 1 картинки) или над парой графиков;
    - Сочная графика без грубых рамок, интегрированная в теплый пергаментный фон;
    - Минималистичные KPI-бейджи, чистая типографика, нижний колонтитул с двузначным номером.
    """
    _render_editorial_footer(slide, width, height, slide_idx, s.footer_tag or footer_text, theme)

    margin_x = Inches(0.75)
    top_y = Inches(0.55)
    work_h = height - Inches(1.25)  # ~6.25 дюйма до колонтитула
    work_w = width - margin_x * 2   # ~11.83 дюйма

    if len(valid_images) == 1:
        img_f, _ = valid_images[0]
        iw, ih = get_image_size(img_f)
        ratio = iw / max(ih, 1)

        if ratio >= 1.65 and s.layout not in ["img_left", "img_right", "split"]:
            htb = slide.shapes.add_textbox(margin_x, Inches(0.40), work_w, Inches(1.05))
            htf = htb.text_frame
            htf.word_wrap = True
            htf.margin_left = Inches(0)
            htf.margin_top = Inches(0)
            hp = htf.paragraphs[0]
            hp.text = s.title
            hp.font.name = theme.font_title
            hp.font.size = Pt(28 if theme.is_adhd else 24)
            hp.font.bold = True
            hp.font.color.rgb = theme.header_color
            if s.subtitle:
                sp = htf.add_paragraph()
                sp.text = s.subtitle
                sp.font.name = theme.font_title
                sp.font.size = Pt(16.5 if theme.is_adhd else 12.5)
                sp.font.italic = True
                sp.font.color.rgb = theme.text_muted
                sp.space_before = Pt(2)

            if theme.is_adhd:
                _insert_smart_picture(slide, img_f, margin_x, Inches(1.48), work_w, Inches(3.55), theme, draw_frame=False)
                _render_editorial_bottom_row(slide, s, margin_x, Inches(5.18), work_w, Inches(1.65), theme)
            else:
                _insert_smart_picture(slide, img_f, margin_x, Inches(1.50), work_w, Inches(3.95), theme, draw_frame=False)
                _render_editorial_bottom_row(slide, s, margin_x, Inches(5.60), work_w, Inches(1.20), theme)
            return

        # Чередование стороны 3D-иллюстрации (как на Фото 1, 2 справа и Фото 3 слева)
        img_on_left = s.layout in ["img_left", "left", "visual_left"] or (
            s.layout == "auto" and slide_idx % 2 == 1
        )
        img_w = Inches(5.15 if theme.is_adhd else 5.8)
        gap_x = Inches(0.45)
        text_w = work_w - img_w - gap_x

        if img_on_left:
            img_x = margin_x
            text_x = margin_x + img_w + gap_x
        else:
            text_x = margin_x
            img_x = margin_x + text_w + gap_x

        _insert_smart_picture(slide, img_f, img_x, top_y, img_w, work_h, theme, draw_frame=False)

        htb = slide.shapes.add_textbox(text_x, Inches(0.46 if theme.is_adhd else 0.65), text_w, Inches(1.65))
        htf = htb.text_frame
        htf.word_wrap = True
        htf.margin_left = Inches(0)
        htf.margin_top = Inches(0)

        hp = htf.paragraphs[0]
        hp.text = s.title
        hp.font.name = theme.font_title
        if theme.is_adhd:
            hp.font.size = Pt(26 if len(s.title) <= 28 else 22.5)
        else:
            hp.font.size = Pt(25 if len(s.title) <= 36 else 22)
        hp.font.bold = True
        hp.font.color.rgb = theme.header_color

        if s.subtitle:
            sp = htf.add_paragraph()
            sp.text = s.subtitle
            sp.font.name = theme.font_title
            sp.font.size = Pt(16.5 if theme.is_adhd else 12.5)
            sp.font.italic = True
            sp.font.color.rgb = theme.text_muted
            sp.space_before = Pt(4)

        if theme.is_adhd:
            # Динамический отступ под 1- или 2-строчные заголовок и подзаголовок (исключает наезд карточек)
            title_lines = 2 if len(s.title) > 26 else 1
            sub_lines = (2 if len(s.subtitle) > 40 else 1) if s.subtitle else 0
            header_bottom = 0.50 + title_lines * 0.42 + sub_lines * 0.32 + 0.14
            body_top = Inches(max(1.78, min(2.24, header_bottom)))
            body_h = (top_y + work_h) - body_top
        else:
            body_top = Inches(2.15)
            body_h = work_h - Inches(1.65)
        _render_editorial_text_column(slide, s, text_x, body_top, text_w, body_h, theme)
        return

    if len(valid_images) >= 2:
        htb = slide.shapes.add_textbox(margin_x, Inches(0.45), work_w, Inches(1.00))
        htf = htb.text_frame
        htf.word_wrap = True
        htf.margin_left = Inches(0)
        htf.margin_top = Inches(0)
        hp = htf.paragraphs[0]
        hp.text = s.title
        hp.font.name = theme.font_title
        hp.font.size = Pt(28 if theme.is_adhd else 24)
        hp.font.bold = True
        hp.font.color.rgb = theme.header_color
        if s.subtitle:
            sp = htf.add_paragraph()
            sp.text = s.subtitle
            sp.font.name = theme.font_title
            sp.font.size = Pt(16.5 if theme.is_adhd else 12.5)
            sp.font.italic = True
            sp.font.color.rgb = theme.text_muted
            sp.space_before = Pt(2)

        if theme.is_adhd:
            _render_image_grid(slide, valid_images, margin_x, Inches(1.48), work_w, Inches(3.55), theme, layout_hint="row")
            _render_editorial_bottom_row(slide, s, margin_x, Inches(5.18), work_w, Inches(1.65), theme)
        else:
            _render_image_grid(slide, valid_images, margin_x, Inches(1.50), work_w, Inches(3.95), theme, layout_hint="row")
            _render_editorial_bottom_row(slide, s, margin_x, Inches(5.60), work_w, Inches(1.20), theme)
        return

    # Без картинок (таблица / чистые KPI)
    htb = slide.shapes.add_textbox(margin_x, Inches(0.50), work_w, Inches(1.18))
    htf = htb.text_frame
    htf.word_wrap = True
    htf.margin_left = Inches(0)
    htf.margin_top = Inches(0)
    hp = htf.paragraphs[0]
    hp.text = s.title
    hp.font.name = theme.font_title
    hp.font.size = Pt(30 if theme.is_adhd else 26)
    hp.font.bold = True
    hp.font.color.rgb = theme.header_color
    if s.subtitle:
        sp = htf.add_paragraph()
        sp.text = s.subtitle
        sp.font.name = theme.font_title
        sp.font.size = Pt(17.0 if theme.is_adhd else 13)
        sp.font.italic = True
        sp.font.color.rgb = theme.text_muted
        sp.space_before = Pt(4)

    body_y = Inches(1.80)
    body_h = height - Inches(2.55)
    if s.table_data and len(s.table_data) > 1:
        _render_native_table(slide, s.table_data, margin_x, body_y, work_w, body_h, theme)
    elif s.metrics:
        _render_kpi_slide(slide, s, margin_x, body_y, work_w, body_h, theme)
    else:
        _render_editorial_bottom_row(slide, s, margin_x, body_y, work_w, body_h, theme, large=True)
