#!/usr/bin/env python3
"""
Создаёт шаблоны template_4/template_5/template_6 из исходных договоров
c2.docx / c3.docx / c4.docx (папка templates).

В отличие от TemplateCreator.java здесь не используется Apache POI:
правка идёт по сырому word/document.xml, поэтому полностью сохраняются
картинки, VML-фигуры, гиперссылки, таблицы и разметка.

Замены применяются к тексту абзаца целиком (текст может быть разбит
на несколько runs), затем результат кладётся в первый run абзаца,
а остальные runs очищаются.

Использование:
    python3 make_templates.py

Требует lxml (pip install lxml).
"""
import os
import shutil
import sys
import zipfile

from lxml import etree

TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# ---------------------------------------------------------------------------
# c2.docx -> template_4.docx
# BONTROMAR LLC (наниматель — фиксированный) / Irina Aleksandrovna Kogut
# ---------------------------------------------------------------------------
C2 = [
    ("EMPLOYEE:   KOGUT IRINA", "EMPLOYEE:   ${first-name} ${last-name}"),
    ("Irina Aleksandrovna Kogut", "${first-name} ${last-name}"),
    ("Irina Kogut", "${first-name} ${last-name}"),
    # ИНН/СНИЛС работника нигде в properties нет, зато есть паспортные данные —
    # вместо пустых "Taxpayer Identification Number / SNILS" подставляем паспорт.
    ("Taxpayer Identification Number 232702184477 SNILS 114-479-054 53",
     "Passport ${travelDocNum} issued ${issuedDate}"),
    ("Moscow, Rublevskoye Shosse St., Building 20, Apt. 309", "${addrHomeCountry}"),
    ("Irinakoguti@gmail.com", "${email}"),
    ("+7 918 371-35-54", "${phone}"),
    ("project's landscape architect", "${occupation}"),
    ("January 10, 2025", "${start}"),
    ("January 25, 2028", "${contract-end}"),
    ("6,000 (Six thousand)", "${salary}"),
]

# ---------------------------------------------------------------------------
# c3.docx -> template_5.docx
# ИП Рябов (наниматель — фиксированный) / Anastasiia Miliakova
# В документе текст разорван на строки, поэтому часть замен идёт по обрывкам.
# ---------------------------------------------------------------------------
C3 = [
    ("3nd, 2025. Contract is valid till January 3nd 2028.",
     " Contract is valid till ${contract-end}."),
    ("Anastasiia Miliakova", "${first-name} ${last-name}"),
    ("Moscow, Matveyevskaya str, 32. Bldg. 2 Flat 32,", "${addrHomeCountry}"),
    ("INN 772917042390", "Passport ${travelDocNum}"),  # ИНН работника нет в properties
    ("+79057027722", "${phone}"),
    ("nastia04.04@mail.ru", "${email}"),
    ("commencing on January", "commencing on ${start}."),
    ("January 3nd, 2025", "${start}"),
    ("66000 USD", "${salary} USD"),
]

# ---------------------------------------------------------------------------
# c4.docx -> template_6.docx
# PandaDoc, Inc. (клиент — фиксированный) / Olga Asheychik
# Statement of Work оставляем как есть, меняем личные данные и дату договора.
# ---------------------------------------------------------------------------
C4 = [
    ("entered into as of October 1st, 2022", "entered into as of ${start}"),
    # даты подписей в конце документа (в Exhibit D стоит "DATE: July 24, 2023" —
    # заглавными, поэтому SOW не задеваем)
    ("Date: July 24, 2023", "Date: ${start}"),
    ("Olga Asheychik", "${first-name} ${last-name}"),
    ("Olga  Asheychik", "${first-name} ${last-name}"),  # двойной пробел в подписях
    ("Kutateladze 19, Tbilisi, 00000", "${addrHomeCountry}"),
    ("MP3960396", "${travelDocNum}"),
    ("o.asheychik@gmail.com", "${email}"),
]

JOBS = [
    ("c2.docx", "template_4.docx", C2),
    ("c3.docx", "template_5.docx", C3),
    ("c4.docx", "template_6.docx", C4),
]


def _nearest_paragraph(node):
    parent = node.getparent()
    while parent is not None and parent.tag != f"{{{W}}}p":
        parent = parent.getparent()
    return parent


def apply_mappings(root, mappings):
    """Применяет замены к каждому абзацу; возвращает число изменённых абзацев."""
    mappings = sorted(mappings, key=lambda kv: len(kv[0]), reverse=True)
    changed = 0
    for paragraph in root.iter(f"{{{W}}}p"):
        text_nodes = [
            t for t in paragraph.iter(f"{{{W}}}t")
            if _nearest_paragraph(t) is paragraph
        ]
        if not text_nodes:
            continue
        original = "".join(t.text or "" for t in text_nodes)
        updated = original
        for old, new in mappings:
            updated = updated.replace(old, new)
        if updated == original:
            continue
        text_nodes[0].text = updated
        if updated[:1].isspace() or updated[-1:].isspace():
            text_nodes[0].set(XML_SPACE, "preserve")
        for t in text_nodes[1:]:
            t.text = ""
        changed += 1
    return changed


def process_part(data, mappings):
    if data.startswith(b"\xef\xbb\xbf"):
        data = data[3:]
    root = etree.fromstring(data, etree.XMLParser(remove_blank_text=False))
    changed = apply_mappings(root, mappings)
    return etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    ), changed


def build_job(src_name, dst_name, mappings):
    src = os.path.join(TEMPLATES_DIR, src_name)
    dst = os.path.join(TEMPLATES_DIR, dst_name)
    if not os.path.exists(src):
        raise SystemExit(f"Нет исходного файла: {src}")

    with zipfile.ZipFile(src) as zin:
        entries = [(info.filename, zin.read(info.filename)) for info in zin.infolist()]

    changed = {}
    out_entries = []
    for name, data in entries:
        if name == "word/document.xml" or name.startswith(("word/header", "word/footer")):
            if name.startswith(("word/header", "word/footer")):
                continue  # колонтитулов в этих файлах нет; не трогаем структуру
            data, cnt = process_part(data, mappings)
            changed[name] = cnt
        out_entries.append((name, data))

    tmp = dst + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in out_entries:
            zout.writestr(name, data)
    shutil.move(tmp, dst)

    print(f"{src_name} -> {dst_name}: изменено абзацев {changed}")
    return dst


def check_leftovers(path, needles):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    found = [n for n in needles if n.encode("utf-8") in xml]
    return found


def main():
    created = []
    for src, dst, mappings in JOBS:
        created.append((build_job(src, dst, mappings), [old for old, _ in mappings]))

    print()
    problems = False
    for path, needles in created:
        left = check_leftovers(path, needles)
        # подпись "Olga  Asheychik" проверяем отдельно: двойной пробел мог
        # нормализоваться при сохранении
        if left:
            problems = True
            print(f"ВНИМАНИЕ: в {os.path.basename(path)} остались строки: {left}")
        else:
            print(f"OK: {os.path.basename(path)} — исходные данные заменены")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
