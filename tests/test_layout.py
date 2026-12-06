import sys, zipfile, unittest, tempfile, subprocess
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from selfcheck import audit, W


class Layout(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "report.docx"

    def make(self, full=True, cell_size=24, code="Courier New"):
        right, line, size, part = (
            (850, 360, 28, "footer") if full else (1134, 240, 24, "header")
        )
        ns = f'xmlns:w="{W[1:-1]}"'

        def paragraph(t, sz, spacing, font="Times New Roman", style="Normal"):
            return f'<w:p><w:pPr><w:pStyle w:val="{style}"/><w:spacing w:line="{spacing}"/><w:jc w:val="both"/><w:ind w:firstLine="709"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="{font}"/><w:sz w:val="{sz}"/></w:rPr><w:t>{t}</w:t></w:r></w:p>'

        text = paragraph("НИРС", 28, 360) + paragraph("ВВЕДЕНИЕ", 28, 360)
        text += paragraph(
            "Материалы исследования содержат результаты проведённого эксперимента и описание применяемых методов.",
            size,
            line,
        )
        text += paragraph("print(1)", 28, 360, code, "Code")
        text += (
            "<w:tbl><w:tr><w:tc>"
            + paragraph("Данные", cell_size, 240)
            + "</w:tc></w:tr></w:tbl>"
        )
        text += f'<w:sectPr><w:titlePg/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1701" w:top="1134" w:bottom="1134" w:right="{right}" w:header="709" w:footer="709"/></w:sectPr>'
        with zipfile.ZipFile(self.path, "w") as z:
            z.writestr(
                "word/document.xml",
                f"<w:document {ns}><w:body>{text}</w:body></w:document>",
            )
            z.writestr(
                f"word/{part}1.xml",
                f'<w:ftr {ns}><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:fldSimple w:instr="PAGE"/></w:p></w:ftr>',
            )

    def test_profiles(self):
        for full in [True, False]:
            self.make(full)
            for mode in ["nirs", "short", "full"]:
                result = audit(self.path, mode)
                msg = "\n".join(result["findings"])
                clash = mode != "nirs" and (mode == "full") != full
                for token in ["справа", "Интервал ", "кегль", "PAGE внизу"]:
                    self.assertEqual(token in msg, clash, (mode, full, msg))
                self.assertNotIn("ориентир EXE", msg)

    def test_optional(self):
        self.make()
        r = audit(self.path, "full", exe_checks=True)
        self.assertEqual(r["findings"], audit(self.path, "full")["findings"])
        self.assertTrue(r["exe_advisories"])
        self.assertTrue(
            any(
                "имя полного" in x
                for x in audit(self.path, "full", pkr_package=True)["findings"]
            )
        )
        with self.assertRaises(ValueError):
            audit(self.path, "short", pkr_package=True)

    def test_code_table(self):
        self.make(cell_size=28, code="Arial")
        msg = "\n".join(audit(self.path, "full")["findings"])
        self.assertIn("Courier New", msg)
        self.assertIn("нужно 12 пт", msg)

    def test_pdf(self):
        self.make()
        with patch("subprocess.run") as run:
            for top in [True, False]:
                run.return_value.stdout = (
                    "Title\f" + ("2\nText" if top else "Text\n2") + "\f"
                ).encode()
                msg = "\n".join(audit(self.path, "full", self.path)["findings"])
                self.assertEqual("PDF · номер сверху" in msg, top)

    def test_title(self):
        for version, width in [("short", "1134"), ("full", "850")]:
            path = self.path.with_name(version + ".docx")
            subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts/title.py"),
                    str(path),
                    "--type",
                    "nirs",
                    "--nirs-version",
                    version,
                ],
                check=True,
                capture_output=True,
            )
            with zipfile.ZipFile(path) as z:
                self.assertEqual(
                    ET.fromstring(z.read("word/document.xml"))
                    .find(".//" + W + "pgMar")
                    .get(W + "right"),
                    width,
                )
