"""Сборка данных дашборда из Excel и обратно.

    python tools/build_data.py            Excel (data/companies.xlsx) -> data-a.js, data-b.js
    python tools/build_data.py --export   data-a.js, data-b.js -> data/companies.xlsx (шаблон из текущих данных)

Отчёт о проверке пишется в data/report.md и в сводку запуска GitHub Actions.
Если Excel не прошёл проверку (нет нужных колонок, нет ни одной строки с выручкой),
скрипт завершается с ошибкой и не трогает текущие данные дашборда.
"""
import glob
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "data")
XLSX = os.path.join(DATA_DIR, "companies.xlsx")
REPORT = os.path.join(DATA_DIR, "report.md")
JS_A = os.path.join(ROOT, "data-a.js")
JS_B = os.path.join(ROOT, "data-b.js")

# Порядок важен: индексы совпадают со справочниками в ikt-revenue.html
FORMS = ["ООО", "АО", "ЗАО", "АНО", "ПК", ""]
DIRS = ["ИТ-отрасль", "Торговля ИКТ-товарами", "Прочие ИТ-услуги", "Телекоммуникации", "Производство ИКТ"]
STATUSES = ["Действующая организация", "Процесс исключения", "Стадия ликвидации", "Процесс банкротства", "Процесс реорганизации"]
STATUS_KEYS = [("действ", 0), ("исключ", 1), ("ликвид", 2), ("банкрот", 3), ("реорган", 4)]
DIR_KEYS = [("ит-отрасл", 0), ("ит отрасл", 0), ("торгов", 1), ("прочие", 2), ("телеком", 3), ("производ", 4)]
OKVED_DIR = {"62": 0, "63": 0, "46": 1, "95": 2, "58": 2, "61": 3, "26": 4}

FULL_FORMS = [
    (r"^ОБЩЕСТВО\s+С\s+ОГРАНИЧЕННОЙ\s+ОТВЕТСТВЕННОСТЬЮ\s*", "ООО"),
    (r"^ЗАКРЫТОЕ\s+АКЦИОНЕРНОЕ\s+ОБЩЕСТВО\s*", "ЗАО"),
    (r"^(ПУБЛИЧНОЕ\s+|НЕПУБЛИЧНОЕ\s+)?АКЦИОНЕРНОЕ\s+ОБЩЕСТВО\s*", "АО"),
    (r"^АВТОНОМНАЯ\s+НЕКОММЕРЧЕСКАЯ\s+ОРГАНИЗАЦИЯ\s*", "АНО"),
    (r"^ПРОИЗВОДСТВЕННЫЙ\s+КООПЕРАТИВ\s*", "ПК"),
]
SHORT_FORM = re.compile(r"^(ООО|ЗАО|ПАО|АО|АНО|ПК)\s+", re.I)


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower().replace("ё", "е")


def split_form(name):
    n = re.sub(r"\s+", " ", str(name or "")).strip()
    for pat, ab in FULL_FORMS:
        m = re.match(pat, n, re.I)
        if m:
            return ab, n[m.end():].strip()
    m = SHORT_FORM.match(n)
    if m:
        ab = m.group(1).upper()
        return ("АО" if ab == "ПАО" else ab), n[m.end():].strip()
    return "", n


def clean_name(n):
    n = n.replace("«", '"').replace("»", '"').replace("“", '"').replace("”", '"').replace("„", '"')
    n = n.strip()
    if n.startswith('"') and n.endswith('"') and len(n) > 1:
        n = n[1:-1]
    n = re.sub(r'"([^"]*)"', r"«\1»", n).replace('"', "")
    n = re.sub(r"[|~\\\r\n\t]", " ", n)
    return re.sub(r"\s+", " ", n).strip()


def to_number(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("\xa0", "").replace(" ", "").replace(",", ".").strip()
    if s in ("", "-", "—", "–"):
        return None
    try:
        return float(s)
    except ValueError:
        return "bad"


def unit_factor(header):
    """Множитель к тыс. ₽ по заголовку колонки."""
    h = norm(header)
    if "млрд" in h:
        return 1_000_000
    if "млн" in h:
        return 1000
    if "тыс" in h:
        return 1
    if "руб" in h or "₽" in h:
        return 0.001
    return 1  # по умолчанию считаем, что в тыс. ₽


def find_columns(header):
    cols = {}
    rev = []
    for i, h in enumerate(header):
        t = norm(h)
        if not t:
            continue
        if "инн" == t or t.startswith("инн"):
            cols.setdefault("inn", i)
        elif "оквэд" in t or "оквед" in t:
            cols.setdefault("okved", i)
        elif "форма" in t:
            cols.setdefault("form", i)
        elif "направлен" in t:
            cols.setdefault("dir", i)
        elif "статус" in t:
            cols.setdefault("status", i)
        elif "выручк" in t:
            y = re.search(r"(20\d\d)", t)
            if y:
                rev.append((int(y.group(1)), i, h))
        elif any(k in t for k in ("наимен", "назван", "компан", "организац")):
            cols.setdefault("name", i)
    rev.sort()
    return cols, rev


def report(lines, ok):
    os.makedirs(DATA_DIR, exist_ok=True)
    text = "# Отчёт о загрузке данных\n\n" + ("Статус: **данные обновлены**\n\n" if ok else "Статус: **данные не обновлены**\n\n") + "\n".join(lines) + "\n"
    with open(REPORT, "w", encoding="utf-8") as f:
        f.write(text)
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as f:
            f.write(text)
    print(text)


def pick_xlsx():
    files = [f for f in glob.glob(os.path.join(DATA_DIR, "*.xlsx")) if not os.path.basename(f).startswith("~$")]
    if os.path.exists(XLSX):
        return XLSX, None
    if len(files) == 1:
        return files[0], None
    if not files:
        return None, None
    return None, "В папке data несколько файлов Excel. Оставьте один, лучше с именем companies.xlsx."


def build():
    path, err = pick_xlsx()
    if err:
        report(["- " + err], False)
        sys.exit(1)
    if not path:
        report(["- Файл Excel в папке `data` не найден, данные дашборда не менялись.",
                "- Чтобы получить шаблон из текущих данных, запустите действие с режимом `export`."], True)
        return

    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    hdr_i = None
    for i, r in enumerate(rows[:15]):
        if any(norm(c).startswith("инн") for c in r if c is not None):
            hdr_i = i
            break
    if hdr_i is None:
        report([f"- В файле `{os.path.basename(path)}` не найдена строка заголовков с колонкой «ИНН»."], False)
        sys.exit(1)

    cols, rev = find_columns(rows[hdr_i])
    missing = [n for k, n in (("name", "Наименование"), ("inn", "ИНН"), ("okved", "ОКВЭД")) if k not in cols]
    if len(rev) < 2:
        missing.append("две колонки выручки с годом в названии, например «Выручка 2024, тыс. ₽» и «Выручка 2025, тыс. ₽»")
    if missing:
        report(["- Не хватает колонок: " + "; ".join(missing) + "."], False)
        sys.exit(1)

    (y0, c24, h24), (y1, c25, h25) = rev[-2], rev[-1]
    f24, f25 = unit_factor(h24), unit_factor(h25)
    warn = []
    out = {}
    skipped_norev = 0
    for ln, r in enumerate(rows[hdr_i + 1:], start=hdr_i + 2):
        get = lambda k: r[cols[k]] if k in cols and cols[k] < len(r) else None
        raw_name = get("name")
        inn = re.sub(r"\D", "", str(get("inn") or ""))
        if not raw_name and not inn:
            continue
        if len(inn) not in (10, 12):
            warn.append(f"Строка {ln}: ИНН «{get('inn')}» должен состоять из 10 или 12 цифр — строка пропущена.")
            continue
        v25 = to_number(r[c25] if c25 < len(r) else None)
        v24 = to_number(r[c24] if c24 < len(r) else None)
        if v25 == "bad" or v24 == "bad":
            warn.append(f"Строка {ln} (ИНН {inn}): выручка не число — строка пропущена.")
            continue
        if v25 is None or v25 <= 0:
            skipped_norev += 1
            continue
        if inn in out:
            warn.append(f"Строка {ln}: ИНН {inn} повторяется — оставлена первая строка.")
            continue
        okved = str(get("okved") or "").strip()
        form, short = split_form(raw_name)
        if "form" in cols and get("form"):
            fv = str(get("form")).strip().upper()
            form = "АО" if fv == "ПАО" else fv
        if form not in FORMS:
            form = ""
        name = clean_name(short) or clean_name(str(raw_name))
        d = None
        dv = norm(get("dir"))
        if dv:
            for k, idx in DIR_KEYS:
                if k in dv:
                    d = idx
                    break
        if d is None:
            d = OKVED_DIR.get(okved.split(".")[0])
        if d is None:
            warn.append(f"Строка {ln} (ИНН {inn}): не удалось определить направление по ОКВЭД «{okved}» — строка пропущена.")
            continue
        sv = norm(get("status"))
        s = 0
        if sv:
            s = next((idx for k, idx in STATUS_KEYS if k in sv), None)
            if s is None:
                warn.append(f"Строка {ln} (ИНН {inn}): неизвестный статус «{get('status')}» — считаю действующей.")
                s = 0
        r24v = "" if v24 is None else str(int(round(v24 * f24)))
        r25v = int(round(v25 * f25))
        if r25v <= 0:
            skipped_norev += 1
            continue
        out[inn] = (name, FORMS.index(form), inn, okved, d, s, r24v, r25v)

    if not out:
        report(["- В файле нет ни одной компании с выручкой за последний год — данные дашборда не менялись."] + ["- " + w for w in warn[:50]], False)
        sys.exit(1)

    recs = sorted(out.values(), key=lambda x: -x[7])
    raw = "~".join("|".join(str(v) for v in rec) for rec in recs)
    with open(JS_A, "w", encoding="utf-8", newline="\n") as f:
        f.write('window.RAW_A="' + raw + '";\n')
    with open(JS_B, "w", encoding="utf-8", newline="\n") as f:
        f.write('window.RAW_B="";\nwindow.YEARS=[' + str(y0) + "," + str(y1) + "];\n")

    total = f"{sum(x[7] for x in recs) / 1e6:.2f}".replace(".", ",")
    lines = [
        f"- Файл: `{os.path.basename(path)}`, годы: {y0} и {y1}.",
        f"- Компаний с выручкой за {y1} год: **{len(recs)}**, суммарная выручка **{total} млрд ₽**.",
        f"- Пропущено строк без выручки за {y1} год: {skipped_norev}.",
    ]
    if (y0, y1) != (2024, 2025):
        lines.append(f"- Внимание: подписи годов на дашборде пока фиксированы как 2024 и 2025, а в файле {y0} и {y1}. Цифры посчитаны верно, но подписи нужно поправить в ikt-revenue.html.")
    if warn:
        lines.append(f"\n## Замечания ({len(warn)})\n")
        lines += ["- " + w for w in warn[:200]]
        if len(warn) > 200:
            lines.append(f"- …и ещё {len(warn) - 200}.")
    report(lines, True)


def export():
    def read(path, var):
        with open(path, encoding="utf-8") as f:
            m = re.search(r'window\.' + var + r'="(.*?)";', f.read(), re.S)
        return m.group(1) if m else ""

    raw = "~".join(x for x in (read(JS_A, "RAW_A"), read(JS_B, "RAW_B")) if x)
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Компании"
    head = ["Наименование", "Форма", "ИНН", "ОКВЭД", "Направление", "Статус", "Выручка 2024, тыс. ₽", "Выручка 2025, тыс. ₽"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
    n = 0
    for line in raw.split("~"):
        p = line.split("|")
        if len(p) < 8:
            continue
        ws.append([p[0], FORMS[int(p[1])], p[2], p[3], DIRS[int(p[4])], STATUSES[int(p[5])],
                   int(p[6]) if p[6] else None, int(p[7])])
        n += 1
    for i, w in enumerate([48, 8, 14, 10, 24, 26, 20, 20], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    os.makedirs(DATA_DIR, exist_ok=True)
    wb.save(XLSX)
    report([f"- Создан `data/companies.xlsx` из текущих данных: {n} компаний.",
            "- Дальше обновляйте данные, загружая новую версию этого файла с тем же именем."], True)


if __name__ == "__main__":
    export() if "--export" in sys.argv else build()
