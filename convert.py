#!/usr/bin/env python3
"""
Конвертер «Изменение расписания» (.doc / .docx) -> schedule.json

Запуск:
  python convert.py --folder ПАПКА_ID --name "8-9" --url "https://drive.google.com/uc?export=download&id=ФАЙЛ_ID" -o schedule.json
  python convert.py 8-9.doc -o schedule.json
  python convert.py 8-9.docx -o schedule.json

Нужно: pip install python-docx requests ; для .doc ещё LibreOffice (команда soffice).
"""
import argparse
import glob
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


DL = "https://drive.google.com/uc?export=download&id="


def download(url, dest_base):
    """Скачивает файл, определяет .docx/.doc по содержимому, возвращает путь."""
    import requests
    r = requests.get(url, timeout=60, allow_redirects=True)
    r.raise_for_status()
    if b"<html" in r.content[:2000].lower():
        raise RuntimeError("Drive вернул HTML вместо файла (нет доступа по ссылке?)")
    ext = ".docx" if r.content[:2] == b"PK" else ".doc"
    path = dest_base + ext
    with open(path, "wb") as f:
        f.write(r.content)
    return path


def download_id(fid, dest_base):
    """Обычный файл (.doc/.docx) или родной Google-документ — оба вернутся как файл."""
    try:
        return download(DL + fid, dest_base)
    except Exception:
        # Google Docs по uc?export=download отдаёт HTML — экспортируем в .docx
        return download(f"https://docs.google.com/document/d/{fid}/export?format=docx", dest_base)


def school_day(date):
    """'09.12' -> порядковый день учебного года (сентябрь..август), для сравнения дат."""
    try:
        dd, mm = (int(p) for p in date.split("."))
        return dt.date(2003 if mm >= 7 else 2004, mm, dd).toordinal()
    except ValueError:
        return None  # опечатка в таблице, например «00.12»


def fix_dates(days):
    """Чинит опечатки в датах вроде «00.12» по соседним дням и дням недели."""
    idx = {name: i for i, (_, name) in enumerate(WEEKDAYS)}

    def shift(date, n):
        dd, mm = map(int, date.split("."))
        x = dt.date(2003 if mm >= 7 else 2004, mm, dd) + dt.timedelta(days=n)
        return f"{x.day:02d}.{x.month:02d}"

    days = [list(d) for d in days]
    for k, (date, wd, _) in enumerate(days):
        if school_day(date) is not None or wd not in idx:
            continue
        if k > 0 and days[k-1][1] in idx and school_day(days[k-1][0]) is not None:
            n = (idx[wd] - idx[days[k-1][1]]) % 7 or 7
            days[k][0] = shift(days[k-1][0], n)
        elif k + 1 < len(days) and days[k+1][1] in idx and school_day(days[k+1][0]) is not None:
            n = (idx[days[k+1][1]] - idx[wd]) % 7 or 7
            days[k][0] = shift(days[k+1][0], -n)
        if days[k][0] != date:
            print(f"  исправил дату {date} -> {days[k][0]} ({wd})")
    return [tuple(d) for d in days]


def list_folder(folder_id, pattern, depth=2):
    """Файлы публичной папки Drive (и её подпапок, на depth уровней), чьё имя подходит
    под pattern: [(id, имя)]."""
    import html as H
    import requests
    r = requests.get("https://drive.google.com/embeddedfolderview",
                     params={"id": folder_id}, headers={"User-Agent": "Mozilla/5.0"}, timeout=60)
    r.raise_for_status()
    files, subs = [], []
    for block in re.split(r'(?=id="entry-)', r.text)[1:]:
        m = re.match(r'id="entry-([\w-]{15,})"', block)
        t = re.search(r'class="flip-entry-title">([^<]*)<', block)
        if not (m and t):
            continue
        item = (m.group(1), H.unescape(t.group(1)).strip())
        (subs if "/drive/folders/" in block else files).append(item)
    print(f"В папке {folder_id} найдено:", files, "| подпапки:", [t for _, t in subs])
    res = [(i, t) for i, t in files if re.search(pattern, t)]
    if depth > 0:
        for sid, _ in subs:
            try:
                res += list_folder(sid, pattern, depth - 1)
            except Exception as e:  # noqa
                print("  подпапка недоступна:", sid, e)
    return res


def collect_all(cands, workdir, local=(), keep_days=14):
    """Читает ВСЕ подходящие файлы и склеивает дни. Если дата есть в нескольких
    файлах, берётся версия из самого свежего файла. Дни старше keep_days от
    последней даты отбрасываются."""
    files = []
    sources = [(t, f, None) for f, t in cands] + [(os.path.basename(pth), None, pth) for pth in local]
    for title, fid, path in sources:
        try:
            if path is None:
                path = download_id(fid, os.path.join(workdir, fid))
            data = parse(to_docx(path))
            bad = {d["date"] for days in data.values() for d in days if school_day(d["date"]) is None}
            if bad:
                print("  ", title, "битые даты, пропускаю эти дни:", bad)
                data = {c: [d for d in days if d["date"] not in bad] for c, days in data.items()}
            last = max((school_day(d["date"]) for days in data.values() for d in days), default=0)
            print("  ", title, fid, "последняя дата:", dt.date.fromordinal(last).strftime("%d.%m") if last else "нет")
            with open(path, "rb") as f:
                files.append((last, data, hashlib.sha256(f.read()).hexdigest()))
        except Exception as e:  # noqa
            print("  пропускаю", title, fid, "-", e)
            continue
    if not files:
        return None
    files.sort(key=lambda x: x[0])  # старые первыми, свежие перезаписывают
    merged = {}
    for _, data, _ in files:
        for cname, days in data.items():
            box = merged.setdefault(cname, {})
            for d in days:
                box[d["date"]] = d
    newest = files[-1][0]
    out = {c: sorted((d for d in box.values() if school_day(d["date"]) >= newest - keep_days),
                     key=lambda d: school_day(d["date"]))
           for c, box in merged.items()}
    digest = hashlib.sha256("".join(h for *_, h in files).encode()).hexdigest()[:16]
    return out, digest


def to_docx(path):
    if path.lower().endswith(".docx"):
        return path
    outdir = tempfile.mkdtemp()
    cmd = shlex.split(os.environ.get("SOFFICE", "soffice")) + [
        "--headless", "--convert-to", "docx", "--outdir", outdir, path]
    subprocess.run(cmd, check=True, capture_output=True)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(path))[0] + ".docx")
    if not os.path.exists(out):
        raise RuntimeError("Не удалось сконвертировать .doc в .docx")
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
    """Читает все таблицы «Изменение расписания» в файле (на случай, если чт–пт отдельной таблицей)."""
    out, found = {}, False
    for table in docx.Document(docx_path).tables:
        try:
            part = parse_table(table)
        except ValueError:
            continue
        found = True
        for cname, days in part.items():
            box = out.setdefault(cname, [])
            known = {d["date"] for d in box}
            box.extend(d for d in days if d["date"] not in known)
    if not found:
        raise RuntimeError("Не нашёл таблицу с колонкой «Дата»")
    return out


def parse_table(table):
    rows = table.rows
    if not rows:
        raise ValueError("пустая таблица")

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
        raise ValueError("нет колонки «Дата»")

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

    days = fix_dates(days)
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
    ap.add_argument("--url", help="запасная прямая ссылка на файл")
    ap.add_argument("--folder", help="ID публичной папки Drive: искать файл в ней")
    ap.add_argument("--name", default="8-9", help="часть имени файла в папке (регулярка)")
    ap.add_argument("-o", "--out", default="schedule.json")
    a = ap.parse_args()

    workdir = tempfile.mkdtemp()
    src, data, digest = a.file, None, None

    cands = []
    if a.folder:
        try:
            # файлы с 8–9 и с 5–7 классами лежат в одной папке — читаем оба
            pattern = a.name + "|5-7" if a.name == "8-9" else a.name
            cands = list_folder(a.folder, pattern)
        except Exception as e:  # noqa
            print("Папка недоступна:", e)
    # файлы .doc/.docx, лежащие в самом репозитории (в корне или в подпапке, например 8-9.docx и 5-7кл.docx),
    # читаются вместе с папкой Drive; повторы одного файла отбрасываются
    found = glob.glob("*.doc") + glob.glob("*.docx") + glob.glob("*/*.doc") + glob.glob("*/*.docx")
    if a.file:
        found.append(a.file)
    local, seen = [], set()
    for f in sorted(found):
        k = os.path.abspath(f)
        if k not in seen and os.path.exists(f) and not os.path.basename(f).startswith("~$"):
            seen.add(k); local.append(f)
    if local:
        print("Файлы из репозитория:", local)
    if not cands and a.url:  # папка не ответила — основной файл берём по запасной ссылке
        try:
            local.append(download(a.url, os.path.join(workdir, "source")))
        except Exception as e:  # noqa
            print("Запасная ссылка недоступна:", e)
    res = collect_all(cands, workdir, local) if (cands or local) else None
    if res:
        data, digest = res
        print("Склеил файлы")
    else:
        print("Подходящих файлов нет")

    if data is None:
        if a.url:
            src = download(a.url, os.path.join(workdir, "source"))
        if not src:
            sys.exit("Нужен файл, --url или --folder")
        data = parse(to_docx(src))
        with open(src, "rb") as f:
            digest = hashlib.sha256(f.read()).hexdigest()[:16]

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
