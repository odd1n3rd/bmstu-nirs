#!/usr/bin/env python3
"""Read-only DOCX preflight. Python 3.9+, optional Poppler for supplied PDF."""

import argparse, collections, json, re, subprocess, sys, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def tag(n):
    return W + n


def attr(e, k="val", default=None):
    return e.get(tag(k), default) if e is not None else default


def val(e, key):
    return attr(e.find(tag(key)))


def content(e):
    return "".join(x.text or "" for x in e.iter(tag("t")))


def enabled(e):
    return e is not None and attr(e) not in ("false", "0", "off")


def mm(x):
    return int(x) * 25.4 / 1440


# Title recognition is a local convenience. The Windows UI uses radio buttons.
VKR_LIMITS = {"bachelor": 40, "master": 48, "specialist": 56}
TITLES = {
    "nirs": r"нирс?|научно исследовательск\w* работ\w*(?: студент\w*)?",
    "course": r"курсов\w* работ\w*|курсовая|кур",
    "project": r"курсов\w* проект\w*|куп",
    "vkr": r"вкр|выпускн\w* квалификационн\w* работ\w*|диплом(?:н\w* (?:работ\w*|проект\w*))?|магистерск\w* диссертац\w*",
    "homework": r"домашн\w* задани\w*|дз",
}
MODES = (
    "auto",
    "nirs",
    "short",
    "full",
    "course",
    "project",
    "vkr",
    "homework",
    "general",
    "exe",
)


def title_info(root):
    lines = []
    for p in root.iter(tag("p")):
        s = re.sub(
            r"[^а-яa-z0-9]+", " ", content(p).casefold().replace("ё", "е")
        ).strip()
        if re.match(
            r"^(?:на тему|тема|по теме|студент|выполнил|задание|введение|содержание|аннотация|актуальность|реферат|глава|дисциплина)\b",
            s,
        ):
            break
        if s:
            lines.append(s)
        if (
            len(lines) >= 24
            or any(attr(b, "type") == "page" for b in p.iter(tag("br")))
            or p.find(W + "pPr/" + W + "sectPr") is not None
        ):
            break
    matches = set()
    for i in range(len(lines)):
        for length in range(1, 4):
            row = " ".join(lines[i : i + length])
            for kind, pattern in TITLES.items():
                if re.fullmatch(
                    r"(?:(?:расчетно пояснительная записка|пояснительная записка|отчет) )?(?:(?:к|по|о|об|на) )?(?:"
                    + pattern
                    + r")(?: (?:бакалавра|магистра|специалиста))?",
                    row,
                ):
                    matches.add(kind)
    return sorted(matches)


def structure(kind, text, add):
    # Missing headings are review prompts, not an assertion of local regulations.
    headings = [
        re.sub(r"\s+", " ", s.casefold().replace("ё", "е")).strip(" .:")
        for s in text.splitlines()
    ]
    labels = {"course": "Курсовая работа", "project": "Курсовой проект", "vkr": "ВКР"}
    fields = [
        ("содержание", r"содержание|оглавление"),
        ("введение", "введение"),
        ("заключение", "заключение"),
        (
            "источники",
            r"(?:список|перечень) (?:использованн\w+ )?(?:источников|литературы|источников и литературы)|библиографический список",
        ),
    ]
    if kind == "vkr" and "оглавление" in headings and "содержание" not in headings:
        add(
            "ВКР · программа ищет заголовок «Содержание». Сверить название с методичкой"
        )
    if kind == "vkr":
        fields.append(
            (
                "реферат или аннотация",
                r"(?:реферат|аннотация|abstract|synopsis)(?: \(.*\))?",
            )
        )
    for label, pattern in fields:
        if not any(re.fullmatch(pattern, h) for h in headings):
            add(labels[kind] + " · сверить с заданием, не распознано — " + label)
    if kind == "project" and not re.search(
        r"проектирова|расч[её]т\w* част|конструкторск|проектн\w+ решени|разработк",
        text,
        re.I,
    ):
        add("Курсовой проект · проверить описание проектного решения по заданию")
    if kind == "course" and not re.search(r"\bцел(?:ь|и|ью)\b", text, re.I):
        add("Курсовая работа · проверить формулировку цели")


def audit(path, mode="auto", pdf=None, level=None, pkr_package=False, exe_checks=False):

    found = collections.defaultdict(list)

    def add(msg, where=""):
        if where not in found[msg]:
            found[msg].append(where)

    with zipfile.ZipFile(path) as z:
        if (
            sum(i.file_size for i in z.infolist() if i.filename.endswith(".xml"))
            > 100 * 1024**2
        ):
            raise ValueError("XML больше 100 МиБ")

        def read(name):
            b = z.read(name)
            if b"<!DOCTYPE" in b:
                raise ValueError("DTD не поддерживается")
            return ET.fromstring(b)

        root = read("word/document.xml")
        if mode not in MODES:
            raise ValueError("Неизвестный профиль")
        requested = mode
        detected = title_info(root)
        if mode in ("auto", "exe"):
            mode = detected[0] if len(detected) == 1 else "general"
            if mode == "general":
                add(
                    "Вид работы не определён однозначно. Укажи --mode для профильной проверки"
                )
        nirs = mode in ("nirs", "short", "full")
        pkr = mode == "short"
        full = mode == "full"
        if pkr_package and not full:
            raise ValueError("--pkr-package применяется только в режиме full")
        if exe_checks and not nirs:
            raise ValueError("--exe-checks применяется только к НИРС")
        academic = mode in ("vkr", "course", "project")
        if level and (mode != "vkr" or level not in VKR_LIMITS):
            raise ValueError("--level применяется только к ВКР с известным уровнем")
        if mode != "general" and detected and detected != ["nirs" if nirs else mode]:
            add("Титул расходится с выбранным профилем. Применён только явный профиль")
        if not detected and mode in ("course", "project", "vkr"):
            add("Проверь название вида работы на титуле")
        styles = (
            read("word/styles.xml")
            if "word/styles.xml" in z.namelist()
            else ET.Element("empty")
        )
        for i in z.infolist():
            if (
                academic
                and i.filename.startswith("word/media/")
                and i.file_size > 40 * 1024**2
            ):
                add("EXE · файл изображения больше 40 МиБ", i.filename)
            if academic and i.filename.startswith("word/embeddings/"):
                add("EXE · проверить вложенный объект", i.filename)
        parts = {
            k: read(k)
            for k in z.namelist()
            if re.fullmatch(r"word/(header|footer)\d+\.xml", k)
        }
        even = False
        rels = {}
        if full and "word/_rels/document.xml.rels" in z.namelist():
            import posixpath

            rels = {
                x.get("Id"): posixpath.normpath(
                    posixpath.join("word", x.get("Target", ""))
                ).lstrip("/")
                for x in read("word/_rels/document.xml.rels")
                if x.get("TargetMode") != "External"
            }
        if "word/settings.xml" in z.namelist():
            even = enabled(read("word/settings.xml").find(tag("evenAndOddHeaders")))
            prot = read("word/settings.xml").find(tag("documentProtection"))
            if academic and attr(prot, "enforcement") in ("1", "true", "on"):
                add("EXE · включена защита документа")

    sections = list(root.iter(tag("sectPr")))
    if (nirs or academic) and not sections:
        add("Не удалось определить параметры страницы")
    for n, s in enumerate(sections if nirs or academic else [], 1):
        loc = "секция " + str(n)
        for obj, k, expect in [
            ("pgSz", "w", 210),
            ("pgSz", "h", 297),
            ("pgMar", "gutter", 0),
            ("pgMar", "left", 30),
            ("pgMar", "right", 15 if full else 20),
            ("pgMar", "top", 20),
            ("pgMar", "bottom", 20),
        ]:
            if nirs and k == "gutter":
                continue
            if not nirs and k in ("left", "right", "top", "bottom"):
                continue
            if mode == "nirs" and k == "right":
                continue
            a = attr(s.find(tag(obj)), k, "0" if k == "gutter" else None)
            name = dict(
                w="ширина",
                h="высота",
                gutter="переплёт",
                left="слева",
                right="справа",
                top="сверху",
                bottom="снизу",
            )[k]
            if a is None:
                add("Не задано поле «" + name + "»", loc)
            elif abs(mm(a) - expect) > 0.25:
                add(f"{name} {mm(a):.1f} мм, нужно {expect}", loc)
        if full:
            for k, label in (("header", "верхнего"), ("footer", "нижнего")):
                a = attr(s.find(tag("pgMar")), k)
                if a is None or abs(mm(a) - 12.5) > 0.25:
                    add(
                        f"ИУ10 · расстояние до {label} колонтитула должно быть 12,5 мм",
                        loc,
                    )
        if academic:
            for k in ("header", "footer"):
                a = attr(s.find(tag("pgMar")), k)
                if a and abs(mm(a) - 12.5) > 0.25:
                    add(f"EXE · {k} {mm(a):.1f} мм, ориентир 12,5 мм", loc)

    def page(e):
        ins = (
            " ".join(x.text or "" for x in e.iter(tag("instrText")))
            + " "
            + " ".join(attr(x, "instr", "") for x in e.iter(tag("fldSimple")))
        )
        return bool(re.search(r"\bPAGE\b", ins, re.I))

    if full and rels:
        # A missing reference inherits the preceding section's part.
        linked = {}
        active = set()
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        for index, section in enumerate(sections, 1):
            for kind in ("header", "footer"):
                for ref in section.findall(tag(kind + "Reference")):
                    linked[kind, attr(ref, "type")] = rels.get(ref.get(rid))
            variants = ["default"] + (["even"] if even else [])
            if enabled(section.find(tag("titlePg"))):
                variants.append("first")
            for variant in variants:
                for kind in ("header", "footer"):
                    key = linked.get((kind, variant))
                    if key in parts:
                        active.add(key)
                        if index == 1 and variant == "first" and page(parts[key]):
                            add("ИУ10 · на титуле должен быть скрыт номер", key)
                footer = linked.get(("footer", variant))
                if not (index == 1 and (variant == "first" or len(sections) > 1)):
                    if footer not in parts or not page(parts[footer]):
                        add(
                            "ИУ10 · проверить номер внизу по центру",
                            f"секция {index}, {variant}",
                        )
        if sections:
            parts = {k: parts[k] for k in active}
    nums = [k for k, v in parts.items() if page(v)]
    if full:
        for key, part in parts.items():
            if "header" in key and (
                page(part)
                or content(part).strip()
                or any(
                    part.find(".//" + tag(k)) is not None
                    for k in ("drawing", "pict", "fldSimple", "instrText")
                )
            ):
                add("ИУ10 · верхний колонтитул должен быть пустым", key)
            if "footer" in key and (
                content(part).strip().strip("0123456789").strip()
                or any(
                    part.find(".//" + tag(k)) is not None for k in ("drawing", "pict")
                )
            ):
                add("ИУ10 · внизу допускается только номер страницы", key)
        if not any("footer" in key for key in nums) and not (
            rels and len(sections) == 1
        ):
            add("ИУ10 · нужен номер PAGE внизу по центру")
    if (nirs or academic) and not nums:
        add("Не найдено поле PAGE в колонтитулах")
    if pkr and any("footer" in k for k in nums):
        add("ПКР · PAGE внизу, требуется сверху по центру")
    for k in nums if academic or nirs else []:
        ps = list(parts[k].iter(tag("p")))
        if academic and len(ps) != 1:
            add("EXE · проверить число абзацев колонтитула", k)
        for p in ps:
            if page(p) and attr(p.find(W + "pPr/" + W + "jc")) not in (None, "center"):
                add("Номер не по центру", k)
    if (
        (nirs or academic)
        and sections
        and nums
        and not enabled(sections[0].find(tag("titlePg")))
        and len(sections) == 1
    ):
        add("Проверить скрытие номера на титуле")
    byid = {attr(x, "styleId"): x for x in styles.findall(tag("style"))}
    normal = next(
        (
            k
            for k, v in byid.items()
            if attr(v, "type") == "paragraph" and attr(v, "default") == "1"
        ),
        "Normal",
    )

    def props(kind, ids, direct):
        layers = [styles.find(W + "docDefaults/" + W + kind + "Default/" + W + kind)]
        for sid in ids:
            chain = []
            while sid in byid and sid not in chain:
                chain.append(sid)
                sid = val(byid[sid], "basedOn")
            layers.extend(byid[k].find(tag(kind)) for k in reversed(chain))
        layers.append(direct)
        out = {}
        for layer in layers:
            if layer is None:
                continue
            for x in layer:
                key = x.tag.split("}")[-1]
                out[key] = dict(
                    out.get(key, {}) if key in ("ind", "spacing", "rFonts") else {},
                    **{k.split("}")[-1]: v for k, v in x.attrib.items()},
                )
        return out

    if full:
        for key in nums:
            for para in parts[key].iter(tag("p")):
                if page(para) and para.find(W + "pPr/" + W + "jc") is None:
                    sid = attr(para.find(W + "pPr/" + W + "pStyle")) or normal
                    if props("pPr", [sid], None).get("jc", {}).get("val") != "center":
                        add("ИУ10 · проверить центрирование номера", key)
    paragraphs = list(root.iter(tag("p")))
    cells = {p for c in root.iter(tag("tc")) for p in c.iter(tag("p"))}
    texts = [content(p) for p in paragraphs]
    text = "\n".join(texts)
    for marker in sorted(set(re.findall(r"\{\{([А-ЯЁ_]+)\}\}", text))):
        add("Не заполнено поле титула", marker)
    if not text.strip():
        add("Нет распознаваемого текста")
    if re.search(r"\[(?:Город|Полное наименование|наименование кафедры)", text, re.I):
        add("Не заполнены поля титула")
    start = next(
        (
            j
            for j, t in enumerate(texts)
            if re.match(
                r"^(актуальность[. :]|введение$|аннотация$|реферат$)", t.strip(), re.I
            )
        ),
        -1,
    )
    bodycount = 0
    for i, p in enumerate(paragraphs, 1):
        t = texts[i - 1]
        if not t.strip():
            continue
        loc = f"¶{i} " + t.strip()[:32]
        pp = p.find(tag("pPr"))
        sid = attr(p.find(W + "pPr/" + W + "pStyle")) or normal
        style_name = val(byid[sid], "name") or sid if sid in byid else sid
        if re.search("^(toc |оглавление)", style_name, re.I):
            continue
        prop = props("pPr", [sid], pp)
        table = p in cells
        code = (
            full
            and i > start
            and bool(
                re.search(
                    r"(?:^|[ _-])(?:code|код|листинг|source code|исходный код)(?:$|[ _-])",
                    style_name,
                    re.I,
                )
            )
        )
        data_cell = full and table and start >= 0 and i > start + 1
        # Sample prose, excluding titles, labels, source code, references and lists.
        prose = (
            i > start
            and not code
            and not t.lstrip().startswith(("#", "//"))
            and not table
            and len(t.strip()) >= 75
            and len(re.findall("[А-Яа-яЁё]", t)) >= 38
            and not re.match(r"\s*(?:\d+[.)]|\[\d+\]|[–—•]|Глава\s+\d)", t)
            and "numPr" not in prop
            and not re.search("heading|toc|заголов", sid, re.I)
            and "___" not in t
            and not re.match(r"^(?:таблица|рисунок)\s+\d", t.strip(), re.I)
            and not t.isupper()
            and not (
                t.strip().startswith("«") and prop.get("jc", {}).get("val") == "center"
            )
        )
        if full and re.fullmatch(
            r"АННОТАЦИЯ|СОДЕРЖАНИЕ|ВВЕДЕНИЕ|ЗАКЛЮЧЕНИЕ|СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
            t.strip().rstrip("."),
            re.I,
        ):
            if prop.get("jc", {}).get("val") != "center":
                add("ИУ10 · структурный заголовок должен быть по центру", loc)
            if "numPr" in prop:
                add("ИУ10 · проверить отсутствие нумерации структурного заголовка", loc)
        if prose:
            bodycount += 1
        if (
            ((full or pkr or academic) and prose)
            or data_cell
            or (table and i > start and academic)
        ):
            sp = prop.get("spacing", {})
            target = 240 if table or pkr else 360
            line = int(sp.get("line", 240))
            if sp.get("lineRule", "auto") != "auto" or line != target:
                actual = (
                    str(round(line / 240, 3))
                    if sp.get("lineRule", "auto") == "auto"
                    else f"{line / 20} пт"
                )
                add(f"Интервал {actual}, ожидается {target / 240:g}", loc)
        if prose and (nirs or academic):
            if full:
                spacing = prop.get("spacing", {})
                if any(
                    int(spacing.get(k, 0))
                    for k in ("before", "after", "beforeLines", "afterLines")
                ):
                    add("ИУ10 · убрать интервалы до и после абзаца", loc)
            if academic and (
                t[0].isspace()
                or re.match(
                    r"^\s*\t",
                    "".join(
                        "\t" if x.tag == tag("tab") else x.text or ""
                        for x in p.iter()
                        if x.tag in (tag("tab"), tag("t"))
                    ),
                )
            ):
                add("EXE · пробел или табуляция в начале", loc)
            align = prop.get("jc", {}).get("val", "left")
            if align not in ("both", "center" if not nirs else "both"):
                add("Проверить выравнивание текста по ширине", loc)
            ind = prop.get("ind", {})
            for side, alias in [("left", "start"), ("right", "end")]:
                if full and int(ind.get(alias, ind.get(side, 0))):
                    add("ИУ10 · убрать боковые отступы", loc)
                if academic and int(ind.get(alias, ind.get(side, 0))):
                    add("EXE · ненулевой боковой отступ " + side, loc)
            first = mm(ind.get("firstLine", 0)) - mm(ind.get("hanging", 0))
            if not (
                abs(first) < 0.05
                if align == "center"
                else 12.45 <= first <= (12.55 if nirs else 12.75)
            ):
                add(f"Первая строка {first:.2f} мм, проверить отступ", loc)
        for r in p.iter(tag("r")):
            if not content(r).strip():
                continue
            rp = props(
                "rPr",
                [sid, attr(r.find(W + "rPr/" + W + "rStyle"))],
                r.find(tag("rPr")),
            )

            def rv(k, d=None):
                return rp.get(k, {}).get("val", d)

            if re.search("toc|оглавление", sid, re.I):
                continue
            if any(
                k in rp and rv(k) not in ("false", "0", "off")
                for k in ("vanish", "webHidden")
            ):
                add("Скрытый текст", loc)
            if academic and (int(rv("w", 100)) < 70 or int(rv("w", 100)) > 130):
                add("EXE · масштаб за пределами 70–130%", loc)
            if academic and int(rv("spacing", 0)) < 0:
                add("EXE · уплотнённый текст", loc)
            if academic and rv("color", "auto").lower() not in ("auto", "000000"):
                add("EXE · проверить цвет текста", loc)
            run_style = attr(r.find(W + "rPr/" + W + "rStyle"))
            run_code = code or (
                full
                and bool(
                    re.search(
                        r"code|код|листинг",
                        (
                            (val(byid[run_style], "name") or run_style)
                            if run_style in byid
                            else run_style or ""
                        ),
                        re.I,
                    )
                )
            )
            if (prose and nirs) or data_cell or run_code:
                fonts = rp.get("rFonts", {})
                font = fonts.get("hAnsi") or fonts.get("ascii")
                expected = "Courier New" if run_code else "Times New Roman"
                label = "ИУ10" if full else "ПКР" if pkr else "НИРС"
                if (font or "").casefold() != expected.casefold():
                    add(f"{label} · проверить шрифт, нужен {expected}", loc)
                size = 12 if data_cell or pkr else 14
                if mode != "nirs" and rv("sz") != str(size * 2):
                    actual = str(int(rv("sz")) / 2) if rv("sz") else "не определён"
                    rule = "рекомендовано" if pkr else "нужно"
                    add(f"{label} · кегль {actual}, {rule} {size} пт", loc)
    if full:
        if __package__:
            from .iu10 import check_structure
        else:
            from iu10 import check_structure
        check_structure(root, add)
    if (academic or nirs) and not bodycount:
        add("Не найден основной текст для выборочной проверки")
    for key, label in [
        ("ins", "вставки"),
        ("del", "удаления"),
        ("moveFrom", "перемещения"),
        ("altChunk", "импорт"),
        ("customXml", "пользовательский XML"),
        ("tblpPr", "обтекание таблиц"),
        ("commentRangeStart", "комментарии"),
    ]:
        if key == "tblpPr" and not academic:
            continue
        count = sum(1 for _ in root.iter(tag(key)))
        if count:
            add(f"Проверить {label} ({count})")
    floats = sum(x.tag.endswith("}anchor") for x in root.iter())
    if academic and floats:
        add(f"EXE · плавающие объекты ({floats}), проверить расположение")
    for i, tr in enumerate(root.iter(tag("trHeight")) if academic else [], 1):
        if attr(tr, "hRule") == "exact":
            add("EXE · фиксированная высота строки", str(i))
        if attr(tr, "hRule") != "auto" and mm(attr(tr, default=0)) < 7.98:
            add("EXE · задана высота меньше 8 мм, проверить фактическую", str(i))
    if academic:
        structure(mode, text, add)
    if mode == "short":
        end = text.lower().rsplit("заключение", 1)[-1]
        if not re.search(
            "перспектив|дальнейш|в будущем|планируется|предстоит", end, re.I
        ):
            add("ПКР · проверить перспективы именно в заключении")
        for label, pat in [
            ("задание", r"(?m)^\s*з\s*а\s*д\s*а\s*н\s*и\s*е\b"),
            ("актуальность", "актуальн"),
            ("объект", r"\bобъект\b"),
            ("предмет", r"\bпредмет\b"),
            ("цель", r"\bцель"),
            ("задачи", r"\bзадач"),
            ("заключение", r"(?m)^\s*заключение\s*$"),
            ("имя приложения", r"(?i)приложение[^\n]{0,150}\.docx"),
        ]:
            if not re.search(pat, text, re.I):
                add("ПКР · проверить вручную, не найдено — " + label)
        for h in ["Основное содержание работы", "Основные результаты работы"]:
            if h.lower() not in text.lower():
                add("Образец · нет заголовка «" + h + "»")
        if re.search("Фамилия_|ФИО_|№группы", text, re.I):
            add("ПКР · остался шаблон имени файла")
    if pkr_package and not re.fullmatch(r".+_.+_\d{4}_НИРС\.docx", path.name, re.I):
        add("ПКР · имя полного отчёта не по шаблону")
    pages = None
    if pdf:
        raw = subprocess.run(
            ["pdftotext", "-layout", str(pdf.resolve()), "-"],
            check=True,
            stdout=subprocess.PIPE,
        ).stdout.decode()
        pages = raw.split("\f")
        if pages and not pages[-1].strip():
            pages.pop()
        if not pages:
            raise ValueError("PDF без страниц")
        for i, part in enumerate(pages, 1):
            for claim in re.findall(
                r"(?i)(?:общий\s+объ[её]м|отч[её]т[^.\n]{0,35}содержит)\s*[—–:-]?\s*(\d+)\s+страниц",
                part,
            ):
                if int(claim) != len(pages):
                    add(
                        f"PDF · в тексте {claim} стр., в файле {len(pages)}",
                        f"стр. {i}",
                    )
        if mode == "vkr" and level and len(pages) < VKR_LIMITS[level]:
            add(
                f"ВКР · страниц в PDF меньше ориентира программы {VKR_LIMITS[level]}. Сверить объём основной части с методичкой"
            )
        if mode == "short" and len(pages) > 5:
            add("ПКР · превышен лимит 5 страниц")
        for i, s in enumerate(pages, 1):
            lines = s.strip().splitlines()
            if not lines:
                add("Пустая страница или нет текстового слоя", str(i))
                continue
            number = lambda l: bool(re.fullmatch(r"[–—\s-]*" + str(i) + r"[–—\s-]*", l))
            if (
                (academic or nirs)
                and i == 1
                and (number(lines[0]) or number(lines[-1]))
            ):
                add("Проверить номер на титуле")
            if i > 1 and academic and not (number(lines[0]) or number(lines[-1])):
                add("PDF · номер не распознан вверху или внизу", str(i))
            if i > 1 and full and not number(lines[-1]):
                add(
                    (
                        "ИУ10 · PDF · номер сверху"
                        if number(lines[0])
                        else "ИУ10 · PDF · номер снизу не распознан"
                    ),
                    str(i),
                )
            if i > 1 and pkr and not number(lines[0]):
                add(
                    (
                        "PDF · номер снизу"
                        if number(lines[-1])
                        else "PDF · номер сверху не распознан"
                    ),
                    str(i),
                )
        if mode == "short" and (
            len(pages) < 2
            or not re.search(r"з\s*а\s*д\s*а\s*н\s*и\s*е", pages[1], re.I)
        ):
            add("PDF · на стр. 2 не распознано задание")
    extra = collections.defaultdict(list)
    if exe_checks:
        # Separate advisory output. Never mix EXE heuristics into the faculty verdict.
        for n, sec in enumerate(sections, 1):
            margin = sec.find(tag("pgMar"))
            right = attr(margin, "right")
            if right and abs(mm(right) - 10) > 0.2:
                width = attr(sec.find(tag("pgSz")), "w")
                if width and mm(width) <= 220:
                    extra["НИР · ориентир EXE для правого поля 10 мм"].append(
                        f"секция {n}"
                    )
        if any("header" in key for key in nums):
            extra["НИР · EXE ожидает номер снизу"].append("PAGE")
        for n, tr in enumerate(root.iter(tag("trHeight")), 1):
            if attr(tr, "hRule") == "exact" and mm(attr(tr, default=0)) < 6:
                extra["EXE · точная высота строки меньше 6 мм"].append(str(n))
    return dict(
        exe_advisories=dict(extra),
        file=path.name,
        mode=mode,
        requested=requested,
        detected=detected,
        level=level,
        notes=(
            [
                "ИУ10 · сверь вручную содержание аннотации, выводы, источники, подписи и вёрстку."
            ]
            if full
            else (
                [
                    "Версия НИРС не уточнена. Для краткой укажи --mode short, для полной --mode full."
                ]
                if mode == "nirs"
                else (
                    ["Уровень ВКР не указан, нижний ориентир объёма отключён."]
                    if mode == "vkr" and not level
                    else (
                        ["Для сравнения объёма ВКР передай --pdf."]
                        if mode == "vkr" and not pdf
                        else (
                            ["Только общие технические проверки."]
                            if mode in ("homework", "general")
                            else []
                        )
                    )
                )
            )
        )
        + (
            ["Дополнительные ориентиры EXE для НИР не влияют на код возврата."]
            if exe_checks
            else []
        )
        + (
            ["Устаревший режим exe заменён безопасным автоопределением."]
            if requested == "exe"
            else []
        ),
        pages=len(pages) if pages else None,
        prose=bodycount,
        findings=dict(found),
    )


def main():
    parser = argparse.ArgumentParser(
        description="Предварительная проверка DOCX, без запуска EXE. По умолчанию определяет вид работы по титулу."
    )
    parser.add_argument("docx", type=Path)
    parser.add_argument(
        "--mode",
        choices=MODES,
        default="auto",
        help="nirs — общие правила НИРС, short/full — краткая/полная НИРС, course/project — курсовая работа/проект, vkr — диплом, homework/general — общая проверка",
    )
    parser.add_argument(
        "--pdf", type=Path, help="PDF именно этой версии DOCX, нужен pdftotext"
    )
    parser.add_argument(
        "--level",
        choices=tuple(VKR_LIMITS),
        help="Только для ВКР. Бакалавр, магистр или специалист",
    )
    parser.add_argument(
        "--pkr-package",
        action="store_true",
        help="В full проверить также имя приложения к краткому отчёту ПКР",
    )
    parser.add_argument(
        "--exe-checks",
        action="store_true",
        help="Отдельные подсказки Самоконтроля для НИРС",
    )
    parser.add_argument("--json", action="store_true")
    a = parser.parse_args()
    try:
        r = audit(a.docx, a.mode, a.pdf, a.level, a.pkr_package, a.exe_checks)
    except (
        OSError,
        ValueError,
        KeyError,
        ET.ParseError,
        zipfile.BadZipFile,
        subprocess.CalledProcessError,
        RuntimeError,
    ) as e:
        parser.error(str(e))
    if a.json:
        print(json.dumps(r, ensure_ascii=False, indent=2))
    else:
        print(
            r["file"],
            r["mode"],
            "· страниц:",
            r["pages"] or "не проверено",
            "· абзацев в выборке основного текста:",
            r["prose"],
        )
        print(
            "Выборочная проверка. Сверь замечания с оригиналом, включая титул, списки и таблицы."
        )
        for note in r["notes"]:
            print(note)
        for msg, where in r["findings"].items():
            places = [x for x in where if x]
            print(
                "-",
                msg,
                (
                    ("(" + str(len(places)) + ") " + " / ".join(places[:2]))
                    if places
                    else ""
                ),
            )
        for msg, where in r["exe_advisories"].items():
            print("· Справочно ·", msg, " / ".join(where[:2]))
        if not r["findings"]:
            print("В проверенной части замечаний нет.")
    return int(bool(r["findings"]))


if __name__ == "__main__":
    sys.exit(main())
