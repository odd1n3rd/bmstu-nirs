"""Conservative IU10 full-report structural checks (document.xml only).

These are heuristics, not semantic or GOST bibliography validation.  Automatic
numbering definitions live in numbering.xml and cannot be resolved here.
"""

import re

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _text(el):
    return "".join(t.text or "" for t in el.iter(W + "t")).strip()


def check_structure(root, add):
    """Report structural findings using add(message, where='')."""
    body = root.find(W + "body")
    if body is None:
        body = root
    paragraphs = list(body.findall(W + "p"))
    rows = [(p, _text(p)) for p in paragraphs if _text(p)]

    def toc(p, text):
        style = p.find(W + "pPr/" + W + "pStyle")
        name = style.get(W + "val", "") if style is not None else ""
        return (
            "toc" in name.lower()
            or "содержан" in name.lower()
            or bool(re.search(r"(?:\.{2,}|\t)\s*\d+\s*$", text))
        )

    rows = [(p, t) for p, t in rows if not toc(p, t)]
    names = (
        "АННОТАЦИЯ",
        "СОДЕРЖАНИЕ",
        "ВВЕДЕНИЕ",
        "ЗАКЛЮЧЕНИЕ",
        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    )

    def canonical(t):
        return re.sub(r"\s+", " ", t).upper().rstrip(".")

    # Exact headings avoid matching title/task prose and TOC entries with pages.
    positions = {}
    for i, (p, t) in enumerate(rows):
        c = canonical(t)
        if c in names:
            positions.setdefault(c, i)
            if t.endswith("."):
                add("Точка в конце заголовка структурного элемента.", t)
            if t.rstrip(".") != t.rstrip(".").upper():
                add(
                    "Заголовок структурного элемента должен быть прописными буквами.", t
                )
    for name in names:
        if name not in positions:
            add("Не найден структурный элемент: " + name + ".")
    order = [positions[n] for n in names if n in positions]
    if order != sorted(order):
        add("Нарушен порядок структурных элементов РПЗ.")
    start = positions.get("ВВЕДЕНИЕ")
    end = positions.get("ЗАКЛЮЧЕНИЕ")
    # No reliable main-text boundary: do not classify title or task lines.
    main = (
        rows[start + 1 : end]
        if start is not None and end is not None and start < end
        else []
    )
    chapters = []
    for p, t in main:
        prefix = re.match(
            r"^(?:глава|раздел|подраздел|пункт)\s+(?=\d+(?:\.\d+)*\.?\s+)", t, re.I
        )
        if prefix and len(t) < 150 and not t.endswith("."):
            add("Убрать слово перед номером заголовка раздела", t)
            t = t[prefix.end() :]
        match = re.match(r"^(\d+(?:\.\d+)*)\.?\s+([^\d\s].*)$", t)
        style = p.find(W + "pPr/" + W + "pStyle")
        styled = style is not None and re.search(
            r"heading|заголовок", style.get(W + "val", ""), re.I
        )
        # Short numbered lines only; exclude numbered narrative list sentences.
        if match and (styled or (len(t) < 150 and not t.endswith((".", ";", ":")))):
            if "." not in match.group(1):
                chapters.append(int(match.group(1)))
            if styled and t.endswith("."):
                add("Точка в конце заголовка раздела.", t)
            if re.match(r"^(?:глава|раздел|подраздел|пункт)\s", match.group(2), re.I):
                add(
                    "В заголовке не пишут слова «глава», «раздел», «подраздел», «пункт».",
                    t,
                )
    if start is not None and end is not None and start < end and len(set(chapters)) < 2:
        add(
            "В основной части не обнаружено минимум двух нумерованных разделов, проверь вручную."
        )
    bib = positions.get("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    entries = []
    if bib is not None:
        for p, t in rows[bib + 1 :]:
            if re.match(r"^ПРИЛОЖЕНИ[ЕЯ]\b", t, re.I):
                break
            entries.append((p, t))
        if len(entries) < 10:
            add("В списке источников обнаружено менее 10 записей (подсчёт по абзацам).")
        refs = set()
        for p, t in rows[(start or 0) : bib]:
            for block in re.findall(r"\[([\d\s,;–—-]+)\]", t):
                refs.update(int(x) for x in re.findall(r"\d+", block))
        if not refs and main:
            add("В тексте не обнаружены ссылки на источники в квадратных скобках.")
        if refs and max(refs) > len(entries):
            add(
                "Номер ссылки на источник превышает число записей списка, проверь нумерацию."
            )
    if not main:
        return
    texts = [t for p, t in main]
    for i, t in enumerate(texts):
        m = re.match(r"^(Рисунок|Таблица)\s+(\d+(?:\.\d+)*)\b", t, re.I)
        if m:
            kind, number = m.group(1).lower(), m.group(2)
            if "." not in number:
                add("В номер подписи должен входить номер главы.", t)
            pattern = (
                (
                    r"\bрис(?:унок|унка|унке|унку|унком|\.)"
                    if kind == "рисунок"
                    else r"\bтабл(?:ица|ицы|ице|ицу|ицей|\.)"
                )
                + r"\s*"
                + re.escape(number)
                + r"(?!\d|\.\d)"
            )
            if not any(re.search(pattern, earlier, re.I) for earlier in texts[:i]):
                add(
                    "Не найдено упоминание перед подписью "
                    + kind
                    + " "
                    + number
                    + ", проверь вручную.",
                    t,
                )
    # Only tables physically between introduction and conclusion.
    children = list(body)
    lower, upper = children.index(rows[start][0]), children.index(rows[end][0])
    table_no = 0
    for table in children[lower + 1 : upper]:
        if table.tag != W + "tbl":
            continue
        table_no += 1
        location = f"Таблица по порядку {table_no}"
        trs = table.findall(W + "tr")
        if not trs:
            continue
        cells = trs[0].findall(W + "tc")
        if not cells or not re.search(r"№\s*п\s*/\s*п", _text(cells[0]), re.I):
            add("В первом столбце таблицы не обнаружен заголовок «№ п/п».", location)
            continue
        for row in trs[1:]:
            first = row.find(W + "tc")
            if (
                first is not None
                and _text(first)
                and first.find(".//" + W + "numPr") is None
            ):
                add(
                    "В первом столбце таблицы не обнаружена автоматическая нумерация.",
                    location,
                )
                break
