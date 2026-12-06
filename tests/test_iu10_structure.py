import importlib.util
from pathlib import Path
import unittest
import xml.etree.ElementTree as ET

spec = importlib.util.spec_from_file_location(
    "iu10", Path(__file__).parents[1] / "scripts/iu10.py"
)
iu10 = importlib.util.module_from_spec(spec)
spec.loader.exec_module(iu10)


def document(lines):
    root = ET.Element(iu10.W + "document")
    body = ET.SubElement(root, iu10.W + "body")
    for line in lines:
        p = ET.SubElement(body, iu10.W + "p")
        ET.SubElement(ET.SubElement(p, iu10.W + "r"), iu10.W + "t").text = line
    return root


def check(lines):
    messages = []
    iu10.check_structure(document(lines), lambda msg, where="": messages.append(msg))
    return messages


class StructureTests(unittest.TestCase):
    def report(self, main=None):
        return (
            ["ТИТУЛ", "Задание", "АННОТАЦИЯ", "СОДЕРЖАНИЕ", "ВВЕДЕНИЕ"]
            + (main or ["1 Анализ", "Согласно [1].", "2 Разработка"])
            + ["ЗАКЛЮЧЕНИЕ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"]
            + ["%d. Источник" % n for n in range(1, 11)]
        )

    def test_chapter_prefix_does_not_hide_chapters(self):
        messages = check(
            self.report(["ГЛАВА 1. АНАЛИЗ", "Ссылка [1].", "Глава 2. Разработка"])
        )
        self.assertEqual(sum("перед номером" in m for m in messages), 2)
        self.assertFalse(any("двух нумерованных" in m for m in messages))

    def test_complete(self):
        self.assertEqual(check(self.report()), [])

    def test_missing_and_short_sources(self):
        messages = check(
            [
                "ВВЕДЕНИЕ",
                "1 Анализ",
                "2 Разработка",
                "ЗАКЛЮЧЕНИЕ",
                "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
                "Книга",
            ]
        )
        self.assertTrue(any("АННОТАЦИЯ" in m for m in messages))
        self.assertTrue(any("менее 10" in m for m in messages))

    def test_toc_does_not_count(self):
        self.assertTrue(any("ВВЕДЕНИЕ" in m for m in check(["ВВЕДЕНИЕ .... 4"])))

    def test_figure_mention_and_number(self):
        messages = check(
            self.report(
                [
                    "1 Анализ",
                    "На рисунке 1.1 показана схема [1].",
                    "Рисунок 1.1 — Схема",
                    "2 Разработка",
                ]
            )
        )
        self.assertEqual(messages, [])
        messages = check(
            self.report(["1 Анализ", "[1]", "Рисунок 1 — Схема", "2 Разработка"])
        )
        self.assertTrue(any("номер главы" in m for m in messages))
        self.assertTrue(any("упоминание" in m for m in messages))

    def test_task_figure_ignored(self):
        lines = ["Рисунок 9 — Задание"] + self.report()
        self.assertEqual(check(lines), [])


if __name__ == "__main__":
    unittest.main()
