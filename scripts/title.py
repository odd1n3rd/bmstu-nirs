#!/usr/bin/env python3
"""Create a standalone Word title page using only the Python standard library."""

import argparse
import re
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape
from xml.etree import ElementTree

KINDS = {
    "nirs": ("РАСЧЕТНО-ПОЯСНИТЕЛЬНАЯ ЗАПИСКА", "К НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ"),
    "vkr": ("ПОЯСНИТЕЛЬНАЯ ЗАПИСКА", "К ВЫПУСКНОЙ КВАЛИФИКАЦИОННОЙ РАБОТЕ"),
    "course": ("ОТЧЕТ", "ПО КУРСОВОЙ РАБОТЕ"),
    "project": ("ПОЯСНИТЕЛЬНАЯ ЗАПИСКА", "К КУРСОВОМУ ПРОЕКТУ"),
    "homework": ("ОТЧЕТ", "ПО ДОМАШНЕМУ ЗАДАНИЮ"),
    "custom": (None, None),
}


def main():
    p = argparse.ArgumentParser(
        description="Заполни титул МГТУ. Пропущенные реквизиты останутся маркерами."
    )
    p.add_argument("output", type=Path)
    p.add_argument("--type", required=True, choices=KINDS)
    for key in (
        "faculty",
        "department",
        "document",
        "kind",
        "discipline",
        "topic",
        "group",
        "student",
        "role",
        "supervisor",
        "year",
    ):
        p.add_argument("--" + key)
    p.add_argument(
        "--nirs-version", choices=("short", "full"), help="Поля титула ПКР или ИУ10"
    )
    a = p.parse_args()
    if a.nirs_version and a.type != "nirs":
        p.error("--nirs-version доступен только с --type nirs")
    if a.output.suffix.lower() != ".docx":
        p.error("Для результата укажи новый DOCX")
    document, kind = KINDS[a.type]
    fields = dict(
        ФАКУЛЬТЕТ=a.faculty,
        КАФЕДРА=a.department,
        ВИД_ДОКУМЕНТА=a.document if a.document is not None else document,
        ТИП_РАБОТЫ=a.kind if a.kind is not None else kind,
        ДИСЦИПЛИНА=a.discipline or "",
        ТЕМА=a.topic,
        ГР=a.group,
        СТУДЕНТ=a.student,
        РОЛЬ=a.role
        or (
            "Проверил"
            if a.type in ("course", "homework")
            else "Руководитель" if a.type != "custom" else None
        ),
        РУКОВОДИТЕЛЬ=a.supervisor,
        ГОД=a.year,
    )
    template = Path(__file__).resolve().parents[1] / "assets" / "bmstu-title.docx"
    try:
        with zipfile.ZipFile(template) as src:
            xml = src.read("word/document.xml").decode()
            if a.type == "nirs":
                xml = xml.replace('w:top="1701"', 'w:top="1134"')
                if a.nirs_version == "full":
                    xml = xml.replace('w:right="1134"', 'w:right="850"')
            if a.topic == "":
                xml = xml.replace("Тема: «{{ТЕМА}}»", "")

            def fill(m):
                value = fields[m[1]]
                return escape(value) if value is not None else m[0]

            xml = re.sub(r"\{\{([А-ЯЁ_]+)\}\}", fill, xml)
            ElementTree.fromstring(xml)
            with zipfile.ZipFile(
                a.output, "x", compression=zipfile.ZIP_DEFLATED
            ) as dest:
                for k in src.namelist():
                    dest.writestr(
                        k, xml.encode() if k == "word/document.xml" else src.read(k)
                    )
    except (OSError, ElementTree.ParseError, zipfile.BadZipFile) as e:
        p.error(str(e))
    print(a.output)
    if "{{" in xml:
        print(
            "Заполни оставшиеся поля:",
            ", ".join(re.findall(r"\{\{([А-ЯЁ_]+)\}\}", xml)),
        )


if __name__ == "__main__":
    main()
