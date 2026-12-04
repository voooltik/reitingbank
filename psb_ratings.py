#!/usr/bin/env python3
"""
Парсер оценок ПСБ на banki.ru (только учитываемые отзывы, is_countable=on).

Логика:
  1. Первый запуск: проходит ВСЕ отзывы начиная со стартового месяца (по умолчанию —
     текущий, либо задаёте --start 2026-12), включая старые.
  2. Дальше раз в день добавляет только новые отзывы.
  3. Когда наступает новый месяц, новые отзывы идут в новую строку таблицы, а
     прошлый месяц остаётся как есть и показывает итог: «не хватило N пятёрок до 4.0».
  4. В текущем месяце показывает: «не хватает N пятёрок до 4.0».

После каждого прогона пересобирается Excel-файл psb_ratings.xlsx в папке «Оценки ПСБ» на рабочем столе
(папка создаётся сама; другое место — параметр --out):
  лист «Таблица» — по месяцам, с формулами; жёлтая ячейка B1 — целевая средняя (можно менять,
  значение сохраняется между прогонами), лист «Отзывы» — все оценки списком.
Открывайте файл в Excel или Numbers (быстрый просмотр Quick Look формулы не считает).

Режим для GitHub (сайт + ежедневное обновление): --site --db data/psb_ratings.db --out docs
  кроме Excel кладёт в папку --out файлы status.json и table.csv для страницы docs/index.html.

Дата отзыва — та, что отображается у отзыва (например 02.11.2026 17:37).

Установка:
    pip install playwright openpyxl
    playwright install chromium

Запуск:
    python psb_ratings.py --start 2026-12 --daily      # старт с декабря, потом раз в день в 09:00
    python psb_ratings.py --start 2026-12 --daily --at 21:30
    python psb_ratings.py                              # один прогон
    python psb_ratings.py --rescan                     # пересканировать всё с начала заново
    python psb_ratings.py --show                       # только показать таблицу из базы
    python psb_ratings.py --target 4.0 --headed        # целевая средняя / показать браузер
"""
import argparse
import csv
import json
import math
import random
import re
import sqlite3
import sys
import time
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from html.parser import HTMLParser

BASE = "https://www.banki.ru/services/responses/bank/promsvyazbank/"
DB_PATH = "psb_ratings.db"

DATE_TIME_RE = re.compile(r"(\d{2})\.(\d{2})\.(\d{4})\s+\d{1,2}:\d{2}")
DATE_RE = re.compile(r"(\d{2})\.(\d{2})\.(\d{4})")
AFTER_READ_RE = re.compile(r"Читать полностью\s*(\d{2})\.(\d{2})\.(\d{4})")
RATING_RE = re.compile(r"Оценка:?\s*(\d)\b")

# Возвращает ID отзывов (в порядке на странице) и весь видимый текст страницы.
JS_PAGE = """
() => {
  const ids = [], seen = new Set();
  for (const a of document.querySelectorAll('a[data-gtm-click*="click_responses_response_user_rating"]')) {
    const m = a.href.match(/response\\/(\\d+)/);
    if (m && !seen.has(m[1])) { seen.add(m[1]); ids.push(m[1]); }
  }
  return {ids: ids, text: document.body.innerText};
}
"""


# ---------- разбор и расчёты ----------

def parse_card(text):
    """Возвращает (rating:int, date) или None, если оценки/даты нет."""
    m = RATING_RE.search(text)
    if not m:
        return None
    rating = int(m.group(1))
    if not 1 <= rating <= 5:
        return None
    with_time = DATE_TIME_RE.findall(text)
    after_read = AFTER_READ_RE.search(text)
    if with_time:
        dd, mm, yy = with_time[-1]
    elif after_read:
        dd, mm, yy = after_read.groups()
    else:
        found = DATE_RE.findall(text)
        if not found:
            return None
        dd, mm, yy = found[-1]
    try:
        return rating, date(int(yy), int(mm), int(dd))
    except ValueError:
        return None


def extract_from_html(html_src):
    """Из сырого HTML страницы: ID именно карточек отзывов и весь видимый текст.
    Не берём SEO-ссылки из нижнего блока страницы: они ведут на старые отзывы,
    но не имеют оценки в текущем списке."""
    import html as htmllib

    class ReviewLinksParser(HTMLParser):
        def __init__(self):
            super().__init__(convert_charrefs=True)
            self.ids = []
            self.seen = set()

        def handle_starttag(self, tag, attrs):
            if tag.lower() != "a":
                return
            attrs = dict(attrs)
            marker = attrs.get("data-gtm-click", "")
            if "click_responses_response_user_rating" not in marker:
                return
            href = attrs.get("href", "")
            match = re.search(r"/bank/response/(\d+)", href)
            if match and match.group(1) not in self.seen:
                self.seen.add(match.group(1))
                self.ids.append(match.group(1))

    links_parser = ReviewLinksParser()
    links_parser.feed(html_src)
    ids = links_parser.ids

    body = re.sub(r"(?is)<(script|style|noscript)\b.*?</\1>", " ", html_src)
    body = re.sub(r"(?s)<[^>]+>", "\n", body)
    body = htmllib.unescape(body).replace("\xa0", " ")
    body = re.sub(r"[ \t]*\n[ \t\n]*", "\n", body)
    return {"ids": ids, "text": body}


CARD_RE = re.compile(r"Оценка:\s*(\d)\b", re.I)


def parse_page(text):
    """Режет видимый текст страницы на карточки по «Оценка: N».
    Дата — последняя «дд.мм.гггг чч:мм» внутри карточки. -> [(rating, date)]"""
    marks = list(CARD_RE.finditer(text))
    cards = []
    for i, m in enumerate(marks):
        end = marks[i + 1].start() if i + 1 < len(marks) else len(text)
        seg = text[m.end():end]
        rating = int(m.group(1))
        dts = DATE_TIME_RE.findall(seg)
        if not 1 <= rating <= 5 or not dts:
            continue
        dd, mm, yy = dts[-1]
        try:
            cards.append((rating, date(int(yy), int(mm), int(dd))))
        except ValueError:
            continue
    return cards


def fives_needed(n, s, target=4.0):
    """Минимум пятёрок x, чтобы (s + 5x) / (n + x) >= target."""
    if n == 0 or s / n >= target:
        return 0
    return math.ceil((target * n - s) / (5 - target))


def month_stats(rows, target=4.0):
    """rows: [(date, rating)] -> {'YYYY-MM': {...}}"""
    by_month = defaultdict(lambda: [0, 0, 0, 0, 0])
    for d, r in rows:
        by_month[f"{d.year}-{d.month:02d}"][r - 1] += 1
    result = {}
    for month, counts in by_month.items():
        n = sum(counts)
        s = sum((i + 1) * c for i, c in enumerate(counts))
        result[month] = {"counts": counts, "n": n, "avg": s / n,
                         "need": fives_needed(n, s, target)}
    return result


def status_text(st, is_current):
    if st["need"] == 0:
        return "✓ цель достигнута"
    word = "не хватает" if is_current else "не хватило"
    return f"{word} {st['need']}"


def format_table(stats, target, current_month):
    head = (f"{'Месяц':<9}{'1':>5}{'2':>5}{'3':>5}{'4':>5}{'5':>6}{'Всего':>7}"
            f"{'Средняя':>9}   {f'Пятёрок до {target:g}'}")
    lines = [head, "-" * (len(head) + 8)]
    for month in sorted(stats, reverse=True):
        st = stats[month]
        c = st["counts"]
        lines.append(f"{month:<9}{c[0]:>5}{c[1]:>5}{c[2]:>5}{c[3]:>5}{c[4]:>6}"
                     f"{st['n']:>7}{st['avg']:>9.2f}   "
                     f"{status_text(st, month == current_month)}")
    return "\n".join(lines)


def now_msk():
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Europe/Moscow"))
    except Exception:
        return datetime.now()


def write_site_files(out_dir, stats, target, current_month, stamp):
    """status.json для страницы сайта + table.csv."""
    months = []
    for m in sorted(stats, reverse=True):
        st = stats[m]
        months.append({"month": m, "counts": st["counts"], "n": st["n"],
                       "avg": round(st["avg"], 2), "need": st["need"],
                       "status": status_text(st, m == current_month),
                       "current": m == current_month})
    data = {"updated": f"{stamp} МСК", "target": target, "months": months}
    (out_dir / "status.json").write_text(
        json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    write_csv(stats, current_month, str(out_dir / "table.csv"))


def write_csv(stats, current_month, path="table.csv"):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["month", "1", "2", "3", "4", "5", "total", "avg",
                    "fives_needed", "status"])
        for month in sorted(stats, reverse=True):
            st = stats[month]
            w.writerow([month, *st["counts"], st["n"], f"{st['avg']:.2f}",
                        st["need"], "текущий" if month == current_month else "закрыт"])


# ---------- Excel ----------

XLSX_NAME = "psb_ratings.xlsx"
XLSX_PATH = XLSX_NAME  # старое место (рядом со скриптом) — только для переноса цели B1


def default_out_dir():
    return Path.home() / "Desktop" / "Оценки ПСБ"


def read_xlsx_target(path=XLSX_PATH):
    """Целевая средняя из жёлтой ячейки B1 существующего файла (если файл есть)."""
    try:
        from openpyxl import load_workbook
        v = load_workbook(path)["Таблица"]["B1"].value
        return float(v) if v is not None and 0 < float(v) < 5 else None
    except Exception:
        return None


def write_xlsx(rows_full, months, target, current_month, path=XLSX_PATH):
    """rows_full: [(id, date, rating)]; months: ['2026-12', ...] новые сверху.
    Лист «Отзывы» — данные, лист «Таблица» — формулы поверх него."""
    from openpyxl import Workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    F = "Arial"
    plain = Font(name=F, size=10)
    bold = Font(name=F, size=10, bold=True)
    white_bold = Font(name=F, size=10, bold=True, color="FFFFFF")
    blue = Font(name=F, size=10, bold=True, color="0000FF")
    head_fill = PatternFill("solid", start_color="305496", end_color="305496")
    input_fill = PatternFill("solid", start_color="FFFF00", end_color="FFFF00")
    center = Alignment(horizontal="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "Таблица"
    rv = wb.create_sheet("Отзывы")

    # --- лист «Отзывы»: данные ---
    for c, h in enumerate(["ID отзыва", "Дата", "Оценка", "Месяц"], 1):
        cell = rv.cell(row=1, column=c, value=h)
        cell.font, cell.fill, cell.alignment = white_bold, head_fill, center
    for i, (rid, d, r) in enumerate(rows_full, start=2):
        rv.cell(row=i, column=1, value=rid).font = plain
        dc = rv.cell(row=i, column=2, value=d)
        dc.number_format = "DD.MM.YYYY"
        dc.font = plain
        rv.cell(row=i, column=3, value=r).font = plain
        rv.cell(row=i, column=4, value=f"{d.year}-{d.month:02d}").font = plain
    last_rv = max(len(rows_full) + 1, 2)
    for col, w in zip("ABCD", (14, 13, 9, 10)):
        rv.column_dimensions[col].width = w
    rv.freeze_panes = "A2"
    rv.auto_filter.ref = f"A1:D{last_rv}"

    # --- лист «Таблица» ---
    ws["A1"], ws["B1"] = "Целевая средняя", float(target)
    ws["A2"], ws["B2"] = "Текущий месяц", current_month
    ws["A1"].font = ws["A2"].font = bold
    ws["B1"].font, ws["B1"].fill, ws["B1"].number_format = blue, input_fill, "0.0"
    ws["B2"].font = plain
    ws["B1"].alignment = ws["B2"].alignment = center

    heads = ["Месяц", 1, 2, 3, 4, 5, "Всего", "Средняя", "Пятёрок до цели", "Статус"]
    for c, h in enumerate(heads, 1):
        cell = ws.cell(row=3, column=c, value=h)
        cell.font, cell.fill, cell.alignment = white_bold, head_fill, center

    first = 4
    for i, month in enumerate(months):
        r = first + i
        ws.cell(row=r, column=1, value=month).font = bold
        for c in range(2, 7):  # B..F — сколько оценок 1..5
            col = get_column_letter(c)
            f = (f"=COUNTIFS(Отзывы!$D$2:$D${last_rv},$A{r},"
                 f"Отзывы!$C$2:$C${last_rv},{col}$3)")
            cell = ws.cell(row=r, column=c, value=f)
            cell.font, cell.alignment = plain, center
        ws.cell(row=r, column=7, value=f"=SUM(B{r}:F{r})")
        ws.cell(row=r, column=8, value=f"=IF(G{r}=0,0,SUMPRODUCT($B$3:$F$3,B{r}:F{r})/G{r})")
        ws.cell(row=r, column=9, value=(
            f"=IF(H{r}>=$B$1,0,IFERROR(ROUNDUP(ROUND(($B$1*G{r}-SUMPRODUCT($B$3:$F$3,B{r}:F{r}))"
            f"/(5-$B$1),9),0),\"—\"))"))
        ws.cell(row=r, column=10, value=(
            f'=IF(I{r}=0,"✓ цель достигнута",IF($A{r}=$B$2,"не хватает ","не хватило ")&I{r})'))
        for c in (7, 9):
            ws.cell(row=r, column=c).alignment = center
        ws.cell(row=r, column=8).number_format = "0.00"
        ws.cell(row=r, column=8).alignment = center
        for c in range(7, 11):
            ws.cell(row=r, column=c).font = plain
    last = first + max(len(months), 1) - 1
    rng = f"A{first}:J{last}"
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f"$H{first}>=$B$1"],
        fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f"$H{first}<$B$1"],
        fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")))

    note = last + 2
    ws.cell(row=note, column=1, value=(
        "Жёлтая ячейка B1 — целевая средняя, её можно менять: таблица пересчитается. "
        "Файл пересобирается скриптом при каждом прогоне, значение B1 сохраняется. "
        "Оценки берутся с листа «Отзывы» (дата — отображаемая у отзыва).")).font = Font(
        name=F, size=9, italic=True, color="595959")
    for col, w in zip("ABCDEFGHIJ", (17, 7, 7, 7, 7, 7, 9, 10, 17, 24)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B4"
    wb.save(path)


# ---------- база ----------

def db_connect():
    Path(DB_PATH).parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.execute("""CREATE TABLE IF NOT EXISTS ratings (
        id INTEGER PRIMARY KEY, review_date TEXT NOT NULL, rating INTEGER NOT NULL)""")
    con.execute("CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)")
    return con


def meta_get(con, key):
    r = con.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
    return r[0] if r else None


def meta_set(con, key, value):
    con.execute("INSERT OR REPLACE INTO meta(key, value) VALUES (?,?)", (key, value))
    con.commit()


def month_start(d):
    return date(d.year, d.month, 1)


def parse_start(s):
    if not s:
        return month_start(date.today())
    y, m = s.split("-")
    return date(int(y), int(m), 1)


# ---------- сбор ----------

def fetch_html(page, url, tries=4):
    """Открывает страницу и возвращает HTML. Если страница в момент чтения ещё
    перенаправляется (редирект, проверка браузера), ждёт и пробует снова."""
    last_err = None
    for attempt in range(1, tries + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            try:
                page.wait_for_load_state("networkidle", timeout=20000)
            except Exception:
                pass
            try:
                page.wait_for_selector('a[href*="/bank/response/"]', state="attached", timeout=30000)
            except Exception:
                pass
            time.sleep(2)
            for _ in range(6):
                try:
                    return page.content()
                except Exception as e:
                    if "navigating" in str(e):
                        time.sleep(3)
                        continue
                    raise
            last_err = "страница постоянно перезагружается"
        except Exception as e:
            last_err = str(e).splitlines()[0][:200]
        print(f"  попытка {attempt}/{tries} не удалась: {last_err}")
        time.sleep(5)
    print(f"Страница не загрузилась: {last_err}")
    return None


def scrape(con, cutoff, full, headed=False, debug=False):
    """Идёт от свежих отзывов к старым, пока не дойдёт до cutoff.
    full=False — дополнительно останавливается на странице, где всё уже известно."""
    from playwright.sync_api import sync_playwright

    print(f"{'Полный проход' if full else 'Проверка новых'}: отзывы с {cutoff.isoformat()}")
    known = {r[0] for r in con.execute("SELECT id FROM ratings")}
    last_id, page_no, total_new, seen_any, failed = None, 0, 0, False, False

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not headed)
        ctx = browser.new_context(
            locale="ru-RU",
            user_agent=("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                        "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"))
        page = ctx.new_page()

        while True:
            url = BASE + "?is_countable=on" + (f"&lastId={last_id}" if last_id else "")
            page_no += 1
            html = fetch_html(page, url)
            if html is None:
                failed = True
                break
            data = extract_from_html(html)
            ids, cards = data["ids"], parse_page(data["text"])

            if not cards:
                print(f"Стр. {page_no}: карточки не найдены.")
                if page_no == 1:
                    failed = True
                    m_t = re.search(r"(?is)<title>(.*?)</title>", html)
                    print("Заголовок страницы:", (m_t.group(1).strip() if m_t else "—")[:150])
                    print("Начало текста:", re.sub(r"\s+", " ", data["text"])[:300])
                    low = html.lower()
                    print(f"Размер HTML: {len(html)}; «Оценка:» встречается {html.count('Оценка:')} раз; "
                          f"ссылок на отзывы: {len(ids)}")
                    for kw in ("captcha", "qrator", "robot", "доступ ограничен", "blocked",
                               "cloudflare", "forbidden", "access denied", "недоступ"):
                        if kw in low:
                            print("В странице есть слово:", kw)
                    open("debug.html", "w", encoding="utf-8").write(html)
                    open("debug_text.txt", "w", encoding="utf-8").write(data["text"])
                    print("Сохранил debug.html и debug_text.txt — пришлите начало debug_text.txt.")
                break
            if len(cards) != len(ids):
                print(f"Стр. {page_no}: нашёл {len(cards)} оценок, но {len(ids)} ссылок на отзывы — "
                      "не могу сопоставить.")
                failed = True
                open("debug.html", "w", encoding="utf-8").write(html)
                open("debug_text.txt", "w", encoding="utf-8").write(data["text"])
                print("Сохранил debug.html и debug_text.txt — пришлите начало debug_text.txt.")
                break

            items = [{"id": i} for i in ids]
            parsed = [(int(i), d, r) for i, (r, d) in zip(ids, cards)]
            seen_any = True
            kept = [x for x in parsed if x[1] >= cutoff]

            page_new = 0
            for rid, d, r in kept:
                con.execute("INSERT OR REPLACE INTO ratings(id, review_date, rating) "
                            "VALUES (?,?,?)", (rid, d.isoformat(), r))
                if rid not in known:
                    page_new += 1
                    known.add(rid)
            con.commit()
            total_new += page_new

            dates = [d for _, d, _ in parsed]
            print(f"Стр. {page_no}: карточек {len(items)}, с оценкой {len(parsed)}, "
                  f"новых {page_new}, даты {min(dates) if dates else '-'} … "
                  f"{max(dates) if dates else '-'}")

            if dates and max(dates) < cutoff:
                break  # вся страница старше нужного периода
            if not full and parsed and page_new == 0:
                print("Дошёл до уже известных отзывов — дальше не иду.")
                break

            new_last = items[-1]["id"]
            if new_last == last_id:
                break
            last_id = new_last
            time.sleep(random.uniform(1.5, 3.5))

        browser.close()
    print(f"Новых оценок за прогон: {total_new}")
    return seen_any and not failed


def run_once(args):
    con = db_connect()
    start = parse_start(args.start)

    scrape_ok = True
    if not args.show:
        done_from = meta_get(con, "backfilled_from")
        done_from = date.fromisoformat(done_from) if done_from else None
        if args.rescan or done_from is None or start < done_from:
            # первый запуск (или стартовый месяц сдвинули назад): смотрим и старые отзывы
            ok = scrape_ok = scrape(con, start, full=True, headed=args.headed, debug=args.debug)
            if ok:
                meta_set(con, "backfilled_from",
                         min(start, done_from).isoformat() if done_from and not args.rescan
                         else start.isoformat())
        else:
            # дальше — только новое, начиная с месяца последнего известного отзыва
            last = con.execute("SELECT MAX(review_date) FROM ratings").fetchone()[0]
            cutoff = month_start(date.fromisoformat(last)) if last else start
            scrape_ok = scrape(con, max(cutoff, start), full=False,
                               headed=args.headed, debug=args.debug)

    if args.site and not scrape_ok:
        con.close()
        print("banki.ru не отдал отзывы (блокировка или смена вёрстки) — файлы сайта не обновляю.")
        sys.exit(1)

    rows_full = [(rid, date.fromisoformat(d), r) for rid, d, r in
                 con.execute("SELECT id, review_date, rating FROM ratings WHERE review_date >= ? "
                             "ORDER BY review_date DESC, id DESC", (start.isoformat(),))]
    con.close()
    if not rows_full:
        print("В базе нет оценок за выбранный период.")
        return
    rows = [(d, r) for _, d, r in rows_full]
    today = now_msk()
    current = f"{today.year}-{today.month:02d}"
    out_dir = Path(args.out).expanduser() if args.out else default_out_dir()
    xlsx_path = out_dir / XLSX_NAME
    target = (args.target or read_xlsx_target(xlsx_path)
              or read_xlsx_target(XLSX_PATH) or 4.0)
    stats = month_stats(rows, target)
    text = format_table(stats, target, current)
    stamp = today.strftime("%d.%m.%Y %H:%M")
    if not args.site:
        open("table.txt", "w", encoding="utf-8").write(f"Обновлено: {stamp}\n\n{text}\n")
        write_csv(stats, current)
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        write_xlsx(rows_full, sorted(stats, reverse=True), target, current, str(xlsx_path))
        xlsx_note = f"Excel: {xlsx_path}"
        if args.site:
            write_site_files(out_dir, stats, target, current, stamp)
            xlsx_note += " + status.json, table.csv"
    except ImportError:
        xlsx_note = "Excel не создан: выполните  pip install openpyxl"
    except PermissionError:
        xlsx_note = ("Excel не обновлён: закройте файл, если он открыт, и разрешите Терминалу доступ "
                     "к папке в «Настройки → Конфиденциальность и безопасность → Файлы и папки»")
    print(f"\nОбновлено: {stamp}\n{xlsx_note}\n")
    print(text)


def seconds_until(at):
    hh, mm = map(int, at.split(":"))
    now = datetime.now()
    nxt = now.replace(hour=hh, minute=mm, second=0, microsecond=0)
    if nxt <= now:
        nxt += timedelta(days=1)
    return (nxt - now).total_seconds(), nxt


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--start", help="стартовый месяц ГГГГ-ММ (по умолчанию текущий), напр. 2026-12")
    ap.add_argument("--target", type=float, default=None, help="целевая средняя (по умолчанию берётся из ячейки B1 Excel, иначе 4.0)")
    ap.add_argument("--out", help="папка для Excel-файла (по умолчанию ~/Desktop/Оценки ПСБ)")
    ap.add_argument("--db", default=DB_PATH, help="путь к базе SQLite (по умолчанию psb_ratings.db)")
    ap.add_argument("--site", action="store_true",
                    help="режим сайта/GitHub: пишет status.json и table.csv в --out, при сбое сайта выходит с ошибкой")
    ap.add_argument("--daily", action="store_true", help="работать постоянно, обновляя раз в день")
    ap.add_argument("--at", default="09:00", help="время ежедневного обновления ЧЧ:ММ (с --daily)")
    ap.add_argument("--rescan", action="store_true", help="пересканировать всё с начала заново")
    ap.add_argument("--show", action="store_true", help="только показать таблицу из базы")
    ap.add_argument("--headed", action="store_true", help="показывать окно браузера")
    ap.add_argument("--debug", action="store_true", help="сохранять HTML при пустой странице")
    args = ap.parse_args()
    globals()["DB_PATH"] = args.db

    run_once(args)
    while args.daily:
        wait, nxt = seconds_until(args.at)
        print(f"\nСледующее обновление: {nxt:%d.%m.%Y %H:%M}")
        time.sleep(wait)
        try:
            run_once(args)
        except Exception as e:  # не падаем из-за разового сбоя сети
            print(f"Ошибка прогона: {e}")


if __name__ == "__main__":
    main()
