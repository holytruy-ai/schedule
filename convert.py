#!/usr/bin/env python3
"""
Конвертер «Изменение расписания» (.doc / .docx) -> schedule.json

Запуск:
  python convert.py --url "https://drive.google.com/uc?export=download&id=ФАЙЛ_ID" -o schedule.json
  python convert.py 8-9.doc -o schedule.json
  python convert.py 8-9.docx -o schedule.json

Нужно: pip install python-docx requests ; для .doc ещё LibreOffice (команда soffice).
"""
import argparse
import datetime as dt
import hashlib
import json
import os
import re
import shlex
import subprocess
import sys
import tempfile

import docx

WEEKDAYS = [
    ("ПОНЕД", "Понедельник"), ("ВТОР", "Вторник"), ("СРЕД", "Среда"),
    ("ЧЕТВ", "Четверг"), ("ПЯТН", "Пятница"), ("СУББ", "Суббота"),
    ("ВОСК", "Воскресенье"),
]


def download(url, dest):
    import requests
    r = requests.get(url, timeout=60, allow_redirects=True)
    r.raise_for_status()
    if b"<html" in r.content[:2000].lower():
        sys.exit("Drive вернул HTML-страницу вместо файла: проверь доступ по ссылке.")
    with open(dest, "wb") as f:
        f.write(r.content)


def to_docx(path):
    if path.lower().endswith(".docx"):
        return path
    outdir = tempfile.mkdtemp()
    cmd = shlex.split(os.environ.get("SOFFICE", "soffice")) + [
        "--headless", "--convert-to", "docx", "--outdir", outdir, path]
    subprocess.run(cmd, check=True, capture_output=True)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(path))[0] + ".docx")
    if not os.path.exists(out):
        sys.exit("Не удалось сконвертировать .doc в .docx")
    return out


def uniq_cells(row):
    """Ячейки строки без дублей от объединённых клеток."""
    res, prev = [], None
    for c in row.cells:
        if c._tc is prev:
            continue
        prev = c._tc
        res.append(c)
    return res


def clean(text):
    return re.sub(r"\s+", " ", text.replace("\u00a0", " ")).strip()


def weekday_name(raw):
    letters = re.sub(r"[^А-ЯЁA-Z]", "", raw.upper())
    for prefix, name in WEEKDAYS:
        if letters.startswith(prefix):
            return name
    return letters.capitalize() or None


def cell_color(cell):
    """Цвет текста (синий/красный и т.п.), если он не чёрный."""
    for p in cell.paragraphs:
        for r in p.runs:
            if r.text.strip() and r.font.color is not None and r.font.color.rgb is not None:
                h = str(r.font.color.rgb).upper()
                if h != "000000":
                    return "#" + h
    return None


START_RE = re.compile(r"^[КK]\s*(\d{1,2})[.:](\d+)\s*$")


def parse_start(text):
    """'К 09.00' -> ('09:00', 'К 09.00'). Если минуты кривые ('09.055') -> (None, raw)."""
    m = START_RE.match(text)
    if not m:
        return False, None
    h, mm = m.group(1), m.group(2)
    if len(mm) == 2:
        return True, f"{int(h):02d}:{mm}"
    return True, None  # опечатка: время не угадываем, показываем raw


ROOM_RE = re.compile(r"^(/?\d{3}(?:/\d{3})?\S*)\s*(.*)$")


def parse_lesson(text, color):
    raw = text
    subject, room, note = text, None, None
    m = re.search(r"\s*(?=/?\d)", text)
    idx = None
    for mm in re.finditer(r"\s*/?\d", text):
        idx = mm.start()
        break
    if idx is not None and idx > 0:
        subject = text[:idx].strip()
        rest = text[idx:].strip()
        rm = ROOM_RE.match(rest)
        if rm:
            room, note = rm.group(1), rm.group(2) or None
        else:
            room = rest
    elif re.search(r"\sзал\s*$", text):
        subject, room = re.sub(r"\sзал\s*$", "", text).strip(), "зал"
    if room is None and re.search(r"\sзал\s*$", subject):
        subject, room = re.sub(r"\sзал\s*$", "", subject).strip(), "зал"
    return {"subject": subject, "room": room, "note": note, "color": color, "raw": raw}


def parse(docx_path):
    d = docx.Document(docx_path)
    table = d.tables[0]
    rows = table.rows

    header = [clean(c.text) for c in uniq_cells(rows[0])]
    # header[0] = пустая (день + номера), дальше классы и «Дата»
    classes = {}
    date_col = None
    for i, h in enumerate(header[1:], start=2):  # индекс в строке данных
        if h.lower() == "дата":
            date_col = i
        elif h:
            classes[i] = re.sub(r"[\s«»\"]", "", h)  # '7 «В»' -> '7В'
    if date_col is None:
        sys.exit("Не нашёл колонку «Дата»")

    # группируем строки по дате
    days = []  # [(date, weekday, [rows])]
    for row in rows[1:]:
        cells = uniq_cells(row)
        if len(cells) <= date_col:
            continue
        date = clean(cells[date_col].text)
        if not re.match(r"^\d{1,2}\.\d{2}$", date):
            continue
        if not days or days[-1][0] != date:
            days.append((date, weekday_name(cells[0].text), []))
        days[-1][2].append(cells)

    out = {c: [] for c in classes.values()}
    for date, wd, group in days:
        for col, cname in classes.items():
            start, start_raw, lessons = None, None, []
            for cells in group:
                cell = cells[col]
                text = clean(cell.text)
                if not text:
                    continue
                is_start, t = parse_start(text)
                if is_start:
                    start, start_raw = t, text
                    continue
                lessons.append(parse_lesson(text, cell_color(cell)))
            for i, l in enumerate(lessons, start=1):
                l["i"] = i  # порядковый номер среди уроков этого дня (не обязательно номер урока!)
            out[cname].append({
                "date": date, "weekday": wd,
                "start": start, "start_raw": start_raw,
                "lessons": lessons,
            })
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file", nargs="?")
    ap.add_argument("--url")
    ap.add_argument("-o", "--out", default="schedule.json")
    a = ap.parse_args()

    src = a.file
    if a.url:
        src = os.path.join(tempfile.mkdtemp(), "source.doc")
        download(a.url, src)
    if not src:
        ap.error("нужен файл или --url")

    with open(src, "rb") as f:
        digest = hashlib.sha256(f.read()).hexdigest()[:16]

    data = parse(to_docx(src))
    result = {
        "generated_at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "source_hash": digest,
        "classes": data,
    }
    with open(a.out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"OK: {a.out} ({len(data)} классов)")


if __name__ == "__main__":
    main()
