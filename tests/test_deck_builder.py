# Файл: tests/test_deck_builder.py
import unittest
from pptx.dml.color import RGBColor
from src.deck_builder import DeckTheme, get_theme, THEMES

class TestDeckBuilderThemes(unittest.TestCase):
    def test_themes_exist(self):
        self.assertIn("samek_academic", THEMES)
        self.assertIn("modern_dark", THEMES)
        self.assertIn("clean_slate", THEMES)

    def test_theme_properties(self):
        theme = get_theme("samek_academic")
        self.assertIsInstance(theme, DeckTheme)
        self.assertNotEqual(theme.font_title, "Times New Roman")
        self.assertIn(theme.font_title, ["Segoe UI", "Aptos", "Calibri", "Arial"])
        self.assertIsInstance(theme.bg_color, RGBColor)
        self.assertIsInstance(theme.header_color, RGBColor)
        self.assertIsInstance(theme.accent_color, RGBColor)

    def test_fallback_theme(self):
        theme = get_theme("non_existent_theme")
        self.assertEqual(theme.name, "samek_academic")


class TestDeckBuilderLayouts(unittest.TestCase):
    def test_layout_directive_parsing(self):
        from src.deck_builder import parse_markdown_to_slides
        md = """
# Титульный слайд
---
<!-- layout: 2col -->
# Слайд с двумя колонками
- **Колонка 1:** Описание 1
- **Колонка 2:** Описание 2
---
<!-- layout: kpi -->
# Ключевые показатели
- **100%:** Привязка аккаунтов
- **936 / 1372:** Студентов к ЕСИА
- **30 мин:** Регламент исправления
"""
        slides = parse_markdown_to_slides(md)
        self.assertEqual(len(slides), 3)
        self.assertEqual(slides[1].layout, "2col")
        self.assertEqual(slides[2].layout, "kpi")
        self.assertEqual(len(slides[2].metrics), 3)

    def test_smart_metrics_detection(self):
        from src.deck_builder import parse_markdown_to_slides
        md = """
# Слайд с метриками
- **85%:** Преодоление страха
- **936 / 1372:** Охват студентов
- **30 мин:** Время реакции
- **22 чел.:** Список должников
"""
        slides = parse_markdown_to_slides(md)
        self.assertEqual(len(slides[0].metrics), 4)

    def test_build_presentation_end_to_end(self):
        import tempfile
        from pathlib import Path
        from pptx import Presentation
        from src.deck_builder import build_presentation

        md = """---
theme: samek_academic
font: Segoe UI
---
# Аналитический доклад
### Анализ показателей
- Докладчик: Иванов И. И.
---
<!-- layout: kpi -->
# Ключевые показатели
- **100%:** Привязка аккаунтов педагогов
- **936 / 1372:** Студентов к ЕСИА
- **30 мин:** Регламент исправления замечаний
---
<!-- layout: 2col -->
# Сравнение зон ответственности
- **Учебная часть:** Контингент и расписание
- **Преподаватели:** Оценки и посещаемость
---
# Спасибо за внимание!
### Вопросы и ответы
"""
        with tempfile.TemporaryDirectory() as tmpdir:
            out_pptx = Path(tmpdir) / "test_deck.pptx"
            build_presentation(md, out_pptx)
            self.assertTrue(out_pptx.exists())
            prs = Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 4)

            # Проверяем шрифты: нигде не должно быть жесткого Times New Roman
            for s in prs.slides:
                for shape in s.shapes:
                    if shape.has_text_frame:
                        for p in shape.text_frame.paragraphs:
                            if p.font.name:
                                self.assertEqual(p.font.name, "Segoe UI")

    def test_adhd_medical_projector_min_font_size(self):
        import tempfile
        from pathlib import Path
        from pptx import Presentation
        from src.deck_builder import build_presentation

        md = """---
theme: adhd_medical
---
# Тестовая СДВГ презентация
### Проекторный стандарт
- Докладчик: Иванов И. И.
---
# Слайд с карточками и KPI
### Проверка >= 16 pt
- **Тезис:** Краткое описание проблемы на проекторе.
- **300x:** ускорение доступа
- **800x:** ускорение верстки
- **Итог:** Дополнительная строка проверки шрифта.
---
# Слайд без картинок в 3 колонки
### Все тексты минимум 16 pt
- **Блок 1:** Текст первого блока для зала.
- **Блок 2:** Текст второго блока для зала.
- **Блок 3:** Текст третьего блока для зала.
---
# Таблица сравнения
### Читаемые ячейки на проекторе
| Метрика | До | После |
| :--- | :--- | :--- |
| Поиск | 10 мин | 1 - 2 с |
---
# Спасибо за внимание!
### Готов ответить на ваши вопросы
- Контакты докладчика
"""
        with tempfile.TemporaryDirectory() as tmpdir:
            out_pptx = Path(tmpdir) / "test_adhd.pptx"
            build_presentation(md, out_pptx)
            prs = Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 5)

            # На контентных слайдах основной текст, карточки и таблицы должны быть >= 16 pt (кроме мелкого колонтитула внизу)
            for s_idx, s in enumerate(list(prs.slides)[1:], 2):
                for shape in s.shapes:
                    is_footer = shape.top >= 6.8 * 914400
                    if shape.has_text_frame and not is_footer:
                        for p in shape.text_frame.paragraphs:
                            if p.font.size is not None:
                                self.assertGreaterEqual(p.font.size.pt, 16.0, f"Слайд {s_idx}: мелкий шрифт {p.font.size.pt}pt в '{p.text}'")
                            for r in p.runs:
                                if r.font.size is not None:
                                    self.assertGreaterEqual(r.font.size.pt, 16.0, f"Слайд {s_idx}: мелкий run {r.font.size.pt}pt в '{r.text}'")
                    if shape.has_table:
                        for row in shape.table.rows:
                            for cell in row.cells:
                                for p in cell.text_frame.paragraphs:
                                    for r in p.runs:
                                        if r.font.size is not None:
                                            self.assertGreaterEqual(r.font.size.pt, 16.0, f"Слайд {s_idx} таблица: мелкий шрифт {r.font.size.pt}pt")


if __name__ == "__main__":
    unittest.main()
