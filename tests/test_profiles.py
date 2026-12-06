"""Run with python3 -B -m unittest discover -s tests from the skill directory."""

import sys
import tempfile
import unittest
import zipfile
import subprocess
from pathlib import Path
from unittest.mock import patch
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from selfcheck import audit, VKR_LIMITS


class Profiles(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.doc = self.folder / "report.docx"

    def check(self, title, mode="auto", pages=6, level=None):
        rows = [
            *title.split("|"),
            "На тему: ВКР и курсовой проект",
            "Введение",
            "Текст о выпускной квалификационной работе и курсовом проекте. " * 3,
        ]
        body = "".join(
            "<w:p><w:r><w:t>" + escape(t) + "</w:t></w:r></w:p>" for t in rows
        )
        body += '<w:tbl><w:tr><w:trPr><w:trHeight w:val="100" w:hRule="exact"/></w:trPr></w:tr></w:tbl>'
        with zipfile.ZipFile(self.doc, "w") as z:
            z.writestr(
                "word/document.xml",
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
                + body
                + "</w:body></w:document>",
            )
        pdf = "".join(str(i + 1) + "\nТекст\f" for i in range(pages)).encode()
        with patch(
            "subprocess.run", return_value=subprocess.CompletedProcess([], 0, pdf)
        ):
            r = audit(self.doc, mode, self.doc.with_suffix(".pdf"), level)
        return r["mode"], "\n".join(r["findings"])

    def test_isolation(self):
        for mode in ["auto", "exe", "nirs", "short", "full"]:
            selected, msg = self.check("К НАУЧНО‑ИССЛЕДОВАТЕЛЬСКОЙ|РАБОТЕ", mode)
            self.assertEqual(selected, mode if mode in ("short", "full") else "nirs")
            for token in [
                "ВКР",
                "Курсов",
                "EXE",

                "ориентира программы",
            ]:
                self.assertNotIn(token, msg)
            self.assertEqual("лимит 5" in msg, mode == "short")
            self.assertNotIn("имя полного отчёта", msg)
            self.assertEqual("ожидается 1.5" in msg, mode == "full")

    def test_levels(self):
        for level, limit in VKR_LIMITS.items():
            for n in [limit - 1, limit, limit + 1]:
                kind, msg = self.check(
                    "Выпускная квалификационная работа", pages=n, level=level
                )
                self.assertEqual(kind, "vkr")
                self.assertEqual("ориентира программы" in msg, n < limit)
                self.assertNotIn("ПКР", msg)
        self.assertNotIn("ориентира программы", self.check("ВКР")[1])
        for title in ["НИРС", "Курсовая работа", "Курсовой проект", "ДЗ"]:
            with self.assertRaises(ValueError):
                self.check(title, level="master")

    def test_course(self):
        for title, mode in [
            ("По курсовой работе", "course"),
            ("К курсовому проекту", "project"),
        ]:
            kind, msg = self.check(title)
            self.assertEqual(kind, mode)
            self.assertIn("фиксированная высота", msg)
            self.assertEqual("проектного решения" in msg, mode == "project")
            self.assertEqual("формулировку цели" in msg, mode == "course")
            for token in ["ВКР", "ПКР", "реферат", "лимит 5"]:
                self.assertNotIn(token, msg)

    def test_safe_fallback(self):
        for title in [
            "Без типа",
            "НИРС|ВКР",
            "Введение|ВКР",
            "Научно-квалификационная работа",
        ]:
            kind, msg = self.check(title)
            self.assertEqual(kind, "general")
            self.assertNotIn("EXE", msg)
        kind, msg = self.check("ВКР", "short")
        self.assertIn("расходится", msg)
        self.assertNotIn("ВКР", msg)

    def test_templates(self):
        for kind in ["nirs", "course", "project", "vkr", "homework"]:
            dest = self.folder / (kind + ".docx")
            cmd = [
                sys.executable,
                str(ROOT / "scripts/title.py"),
                str(dest),
                "--type",
                kind,
                "--topic",
                "А & Б < В",
            ]
            subprocess.run(cmd, check=True, capture_output=True)
            result = audit(dest)
            self.assertEqual(result["mode"], kind)
            self.assertIn("Не заполнено поле титула", result["findings"])
            self.assertNotEqual(subprocess.run(cmd, capture_output=True).returncode, 0)
            with zipfile.ZipFile(dest) as f:
                self.assertIn("А &amp; Б &lt; В", f.read("word/document.xml").decode())


if __name__ == "__main__":
    unittest.main()
