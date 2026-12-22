#!/usr/bin/env python3
"""Интерактивная сборка PDF-счёта из CSV/JSON и HTML-шаблона.

Папки лежат рядом со скриптом (так же на Windows и macOS):

    data/       CSV и JSON
    templates/  HTML-шаблоны (Jinja2)
    fonts/      DejaVu Sans
    output/     готовые PDF

Запуск:

    python generate_invoice.py

В шаблоне доступен объект invoice и те же поля на верхнем уровне:

    invoice_id, date, seller_name, seller_address, seller_inn,
    buyer_name, buyer_address, buyer_inn, currency, notes, items, total

У позиции: name, qty, price, line_total. Числа уже отформатированы.
CSV можно класть по строке на позицию: одинаковый invoice_id склеивается в один чек.
JSON — один объект, список или {"invoices": [...]}. У продавца и покупателя
можно передать вложенные seller / buyer: name, address, inn.
"""

from __future__ import annotations

import csv
import io
import json
import math
import os
import platform
import re
import subprocess
import sys
from contextlib import redirect_stderr
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from types import SimpleNamespace

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
TEMPLATES_DIR = ROOT / "templates"
OUTPUT_DIR = ROOT / "output"
FONTS_DIR = ROOT / "fonts"

MONEY = Decimal("0.01")
ALIASES: dict[str, tuple[str, ...]] = {
    "invoice_id": (
        "invoice_id",
        "invoice",
        "check_id",
        "number",
        "номер",
        "номер_счета",
        "номер_чека",
        "id",
    ),
    "date": ("date", "invoice_date", "дата"),
    "seller_name": ("seller_name", "seller", "продавец"),
    "seller_address": ("seller_address", "адрес_продавца"),
    "seller_inn": ("seller_inn", "инн_продавца", "inn_seller"),
    "buyer_name": ("buyer_name", "buyer", "customer", "покупатель", "клиент"),
    "buyer_address": ("buyer_address", "адрес_покупателя"),
    "buyer_inn": ("buyer_inn", "инн_покупателя"),
    "currency": ("currency", "валюта"),
    "item_name": (
        "item_name",
        "description",
        "service",
        "наименование",
        "товар",
        "услуга",
        "title",
        "name",
    ),
    "qty": ("qty", "quantity", "count", "количество", "кол_во", "колво"),
    "price": ("price", "unit_price", "цена"),
    "line_total": ("line_total", "amount", "sum", "сумма"),
    "notes": ("notes", "note", "comment", "примечание", "комментарий"),
    "total": ("total", "grand_total", "итого"),
}
ITEM_KEYS = ("item_name", "description", "service", "наименование", "товар", "услуга", "price", "unit_price", "цена", "qty", "quantity", "количество")
CURRENCY_SUFFIX = {
    "RUB": "₽",
    "RUR": "₽",
    "USD": "$",
    "EUR": "€",
    "KZT": "₸",
    "UAH": "₴",
    "GBP": "£",
}


def setup_console() -> None:
    for stream in (sys.stdout, sys.stderr, sys.stdin):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8")
        except (OSError, ValueError):
            pass


def norm_key(key: object) -> str:
    return str(key).strip().lower().replace(" ", "_").replace("-", "_")


def is_empty(value: object) -> bool:
    if value is None or isinstance(value, (dict, list)):
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    text = str(value).strip()
    return text == "" or text.lower() in {"nan", "none", "null"}


def pick(data: dict, keys: tuple[str, ...], default: str = "") -> object:
    if not isinstance(data, dict):
        return default
    by_norm: dict[str, object] = {}
    for key, value in data.items():
        by_norm.setdefault(norm_key(key), value)
    for key in keys:
        if key in data and not is_empty(data[key]):
            return data[key]
        value = by_norm.get(norm_key(key))
        if value is not None and not is_empty(value):
            return value
    return default


def field(data: dict, canonical: str, default: str = "") -> object:
    return pick(data, ALIASES[canonical], default)


def parse_decimal(value: object, default: Decimal = Decimal("0")) -> Decimal:
    if isinstance(value, Decimal):
        return value
    if is_empty(value):
        return default
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = str(value).strip().replace("\u00a0", "").replace(" ", "")
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    else:
        text = text.replace(",", ".")
    try:
        return Decimal(text)
    except InvalidOperation:
        return default


def clean_id(value: object) -> str:
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0+", text):
        return text.split(".", 1)[0]
    return text


def blank_invoice() -> dict:
    return {
        "invoice_id": "",
        "date": "",
        "seller_name": "",
        "seller_address": "",
        "seller_inn": "",
        "buyer_name": "",
        "buyer_address": "",
        "buyer_inn": "",
        "currency": "",
        "notes": "",
        "items": [],
        "total": Decimal("0.00"),
    }


def absorb_party(invoice: dict, record: dict, role: str, prefix: str) -> None:
    nested = None
    for key, value in record.items():
        if norm_key(key) == role:
            nested = value
            break
    if isinstance(nested, str) and not invoice[f"{prefix}_name"]:
        invoice[f"{prefix}_name"] = nested.strip()
        return
    if not isinstance(nested, dict):
        return
    values = {
        f"{prefix}_name": pick(nested, ("name", "title", "наименование", "фио")),
        f"{prefix}_address": pick(nested, ("address", "адрес")),
        f"{prefix}_inn": pick(nested, ("inn", "tax_id", "инн")),
    }
    for key, value in values.items():
        if not invoice[key] and not is_empty(value):
            invoice[key] = str(value).strip()


def fill_header(invoice: dict, record: dict) -> None:
    for key in (
        "invoice_id",
        "date",
        "seller_name",
        "seller_address",
        "seller_inn",
        "buyer_name",
        "buyer_address",
        "buyer_inn",
        "currency",
        "notes",
    ):
        if invoice[key]:
            continue
        value = field(record, key)
        if not is_empty(value):
            invoice[key] = clean_id(value) if key == "invoice_id" else str(value).strip()
    absorb_party(invoice, record, "seller", "seller")
    absorb_party(invoice, record, "buyer", "buyer")
    absorb_party(invoice, record, "customer", "buyer")
    if not invoice["currency"]:
        invoice["currency"] = "RUB"


def item_from_mapping(record: dict) -> dict | None:
    name = field(record, "item_name")
    price_raw = field(record, "price")
    total_raw = field(record, "line_total")
    if is_empty(name) and is_empty(price_raw) and is_empty(total_raw):
        return None
    qty = parse_decimal(field(record, "qty", "1"), default=Decimal("1"))
    if qty == 0:
        qty = Decimal("1")
    if not is_empty(price_raw):
        price = parse_decimal(price_raw)
        line_total = (qty * price).quantize(MONEY, rounding=ROUND_HALF_UP)
    else:
        line_total = parse_decimal(total_raw).quantize(MONEY, rounding=ROUND_HALF_UP)
        price = (line_total / qty).quantize(MONEY, rounding=ROUND_HALF_UP)
    return {
        "name": str(name).strip() or "Позиция",
        "qty": qty,
        "price": price,
        "line_total": line_total,
    }


def has_item_fields(record: dict) -> bool:
    norms = {norm_key(key) for key in record}
    return any(norm_key(key) in norms for key in ITEM_KEYS)


def finalize(invoice: dict, record: dict | None = None) -> dict | None:
    if not invoice["invoice_id"]:
        return None
    total = sum((item["line_total"] for item in invoice["items"]), Decimal("0.00"))
    if not invoice["items"] and record is not None:
        override = field(record, "total")
        if not is_empty(override):
            total = parse_decimal(override)
    invoice["total"] = total.quantize(MONEY, rounding=ROUND_HALF_UP)
    return invoice


def invoice_from_record(record: dict) -> dict | None:
    invoice = blank_invoice()
    fill_header(invoice, record)
    raw_items = None
    for key, value in record.items():
        if norm_key(key) in {"items", "lines", "positions", "позиции"} and isinstance(value, list):
            raw_items = value
            break
    if raw_items is not None:
        for item in raw_items:
            if isinstance(item, dict):
                parsed = item_from_mapping(item)
                if parsed:
                    invoice["items"].append(parsed)
    elif has_item_fields(record):
        parsed = item_from_mapping(record)
        if parsed:
            invoice["items"].append(parsed)
    return finalize(invoice, record)


def rows_to_invoices(rows: list[dict]) -> list[dict]:
    order: list[str] = []
    grouped: dict[str, dict] = {}
    for row in rows:
        if not isinstance(row, dict):
            continue
        invoice_id = clean_id(field(row, "invoice_id"))
        if not invoice_id:
            continue
        if invoice_id not in grouped:
            invoice = blank_invoice()
            invoice["invoice_id"] = invoice_id
            grouped[invoice_id] = invoice
            order.append(invoice_id)
        invoice = grouped[invoice_id]
        fill_header(invoice, row)
        parsed = item_from_mapping(row)
        if parsed:
            invoice["items"].append(parsed)
    result = []
    for invoice_id in order:
        ready = finalize(grouped[invoice_id])
        if ready:
            result.append(ready)
    return result


def looks_like_flat_rows(records: list) -> bool:
    if not records or not isinstance(records[0], dict):
        return False
    sample = records[0]
    for key, value in sample.items():
        if norm_key(key) in {"items", "lines", "positions", "позиции"} and isinstance(value, list):
            return False
    return has_item_fields(sample)


def read_text(path: Path) -> str:
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "cp1251"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def read_csv_rows(path: Path) -> list[dict]:
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "cp1251"):
        try:
            return _read_csv(path, encoding)
        except UnicodeDecodeError as exc:
            last_error = exc
    raise ValueError(f"Не получилось прочитать {path.name}: {last_error}")


def _read_csv(path: Path, encoding: str) -> list[dict]:
    try:
        import pandas as pd
    except ImportError:
        pd = None
    if pd is not None:
        frame = pd.read_csv(path, dtype=str, encoding=encoding, keep_default_na=False)
        rows = frame.to_dict(orient="records")
    else:
        with path.open(encoding=encoding, newline="") as handle:
            rows = list(csv.DictReader(handle))
    cleaned = []
    for row in rows:
        cleaned.append({str(key).strip(): value for key, value in row.items() if key is not None})
    return cleaned


def read_json_records(path: Path) -> list:
    data = json.loads(read_text(path))
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        if not is_empty(field(data, "invoice_id")) or any(
            norm_key(key) in {"seller", "buyer", "items"} for key in data
        ):
            return [data]
        for key in ("invoices", "checks", "чеки", "data"):
            for actual, value in data.items():
                if norm_key(actual) == key and isinstance(value, list):
                    return value
        return [data]
    raise ValueError(f"Не понял структуру JSON в {path.name}")


def load_invoices(path: Path) -> list[dict]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        records = read_csv_rows(path)
        return rows_to_invoices(records)
    if suffix == ".json":
        records = read_json_records(path)
        if looks_like_flat_rows(records):
            return rows_to_invoices([row for row in records if isinstance(row, dict)])
        invoices = []
        for record in records:
            if isinstance(record, dict):
                invoice = invoice_from_record(record)
                if invoice:
                    invoices.append(invoice)
        return invoices
    raise ValueError(f"Нужен CSV или JSON, а это {path.name}")


def format_amount(value: Decimal) -> str:
    quantized = value.quantize(MONEY, rounding=ROUND_HALF_UP)
    sign = "-" if quantized < 0 else ""
    quantized = abs(quantized)
    whole, frac = f"{quantized:.2f}".split(".")
    parts: list[str] = []
    while whole:
        parts.append(whole[-3:])
        whole = whole[:-3]
    return sign + " ".join(reversed(parts)) + "," + frac


def format_qty(value: Decimal) -> str:
    text = f"{value.quantize(Decimal('0.001'), rounding=ROUND_HALF_UP):f}"
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text.replace(".", ",")


def currency_suffix(code: str) -> str:
    normalized = (code or "RUB").upper()
    return CURRENCY_SUFFIX.get(normalized, normalized)


def format_money(value: Decimal, currency: str) -> str:
    return f"{format_amount(value)} {currency_suffix(currency)}"


def format_date(value: str) -> str:
    text = value.strip()
    if not text:
        return ""
    for fmt, chunk in (("%Y-%m-%d", 10), ("%d.%m.%Y", 10), ("%d/%m/%Y", 10), ("%Y/%m/%d", 10)):
        try:
            return datetime.strptime(text[:chunk], fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text.replace("Z", "")).strftime("%d.%m.%Y")
    except ValueError:
        return text


def present(invoice: dict) -> dict:
    currency = invoice["currency"] or "RUB"
    return {
        "invoice_id": invoice["invoice_id"],
        "date": format_date(invoice["date"]),
        "seller_name": invoice["seller_name"],
        "seller_address": invoice["seller_address"],
        "seller_inn": invoice["seller_inn"],
        "buyer_name": invoice["buyer_name"],
        "buyer_address": invoice["buyer_address"],
        "buyer_inn": invoice["buyer_inn"],
        "currency": currency,
        "notes": invoice["notes"],
        "items": [
            {
                "name": item["name"],
                "qty": format_qty(item["qty"]),
                "price": format_amount(item["price"]),
                "line_total": format_amount(item["line_total"]),
            }
            for item in invoice["items"]
        ],
        "total": format_money(invoice["total"], currency),
    }


def list_data_files() -> list[Path]:
    if not DATA_DIR.is_dir():
        return []
    return sorted(
        path
        for path in DATA_DIR.iterdir()
        if path.is_file() and path.suffix.lower() in {".csv", ".json"} and not path.name.startswith(".")
    )


def list_templates() -> list[Path]:
    if not TEMPLATES_DIR.is_dir():
        return []
    return sorted(
        path
        for path in TEMPLATES_DIR.iterdir()
        if path.is_file() and path.suffix.lower() in {".html", ".htm"} and not path.name.startswith(".")
    )


def print_menu(title: str, labels: list[str]) -> None:
    print()
    print(title)
    print("-" * max(len(title), 16))
    for index, label in enumerate(labels, start=1):
        print(f"  {index}. {label}")


def prompt_index(question: str, count: int) -> int:
    while True:
        raw = input(f"\n{question}: ").strip()
        if raw.lower() in {"q", "й", "quit", "exit"}:
            raise SystemExit(0)
        if raw.isdigit() and 1 <= int(raw) <= count:
            return int(raw) - 1
        print(f"  Введи число от 1 до {count}. Выход — q.")


def invoice_label(invoice: dict) -> str:
    view = present(invoice)
    parts = [view["invoice_id"]]
    if view["date"]:
        parts.append(view["date"])
    who = view["buyer_name"] or view["seller_name"]
    if who:
        parts.append(who)
    parts.append(view["total"])
    return " | ".join(parts)


def resolve_fonts() -> tuple[Path, Path | None]:
    regular_candidates = [
        FONTS_DIR / "DejaVuSans.ttf",
        FONTS_DIR / "Roboto-Regular.ttf",
        Path(r"C:\Windows\Fonts\DejaVuSans.ttf"),
        Path(r"C:\Windows\Fonts\Roboto-Regular.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/Library/Fonts/DejaVuSans.ttf"),
        Path("/System/Library/Fonts/Supplemental/Arial.ttf"),
        Path("/Library/Fonts/Arial.ttf"),
        Path(r"C:\Windows\Fonts\arial.ttf"),
    ]
    bold_candidates = [
        FONTS_DIR / "DejaVuSans-Bold.ttf",
        FONTS_DIR / "Roboto-Bold.ttf",
        Path(r"C:\Windows\Fonts\DejaVuSans-Bold.ttf"),
        Path(r"C:\Windows\Fonts\Roboto-Bold.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        Path("/Library/Fonts/DejaVuSans-Bold.ttf"),
        Path("/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
        Path("/Library/Fonts/Arial Bold.ttf"),
        Path(r"C:\Windows\Fonts\arialbd.ttf"),
    ]
    regular = next((path for path in regular_candidates if path.is_file()), None)
    if regular is None:
        raise FileNotFoundError(
            "Не нашёл шрифт с кириллицей. Положи DejaVuSans.ttf в папку fonts рядом со скриптом."
        )
    bold = next((path for path in bold_candidates if path.is_file()), None)
    return regular, bold


def inject_font(html: str, regular: Path, bold: Path | None) -> str:
    faces = [
        "@font-face {",
        '  font-family: "DejaVu Sans";',
        f'  src: url("{regular.resolve().as_uri()}");',
        "  font-weight: 400;",
        "  font-style: normal;",
        "}",
    ]
    if bold is not None:
        faces.extend(
            [
                "@font-face {",
                '  font-family: "DejaVu Sans";',
                f'  src: url("{bold.resolve().as_uri()}");',
                "  font-weight: 700;",
                "  font-style: normal;",
                "}",
            ]
        )
    faces.append('body, table, th, td, div, p, h1, h2, h3, span { font-family: "DejaVu Sans", sans-serif; }')
    style = "<style>\n" + "\n".join(faces) + "\n</style>"
    head_close = html.lower().rfind("</head>")
    if head_close != -1:
        return html[:head_close] + style + html[head_close:]
    return style + html


def safe_stem(invoice_id: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", invoice_id).strip().strip(".")
    return cleaned or "invoice"


def render_html(invoice: dict, template_path: Path) -> str:
    from jinja2 import Environment, FileSystemLoader, select_autoescape

    env = Environment(
        loader=FileSystemLoader(template_path.parent),
        autoescape=select_autoescape(["html", "xml"]),
    )
    view = present(invoice)
    # У dict есть метод items, и Jinja берёт его вместо ключа. Поэтому в шаблон
    # уходит объект, где invoice.items — это список позиций.
    invoice_view = SimpleNamespace(
        **{key: value for key, value in view.items() if key != "items"},
        items=[SimpleNamespace(**item) for item in view["items"]],
    )
    html = env.get_template(template_path.name).render(invoice=invoice_view, **view)
    regular, bold = resolve_fonts()
    return inject_font(html, regular, bold)


def prepare_native_libs() -> None:
    """Подсказать WeasyPrint, где лежат Pango и соседние библиотеки."""
    system = platform.system()
    if system == "Windows":
        if os.environ.get("WEASYPRINT_DLL_DIRECTORIES"):
            return
        folders = []
        for folder in (Path(r"C:\msys64\ucrt64\bin"), Path(r"C:\msys64\mingw64\bin")):
            if any((folder / name).is_file() for name in ("libgobject-2.0-0.dll", "libpango-1.0-0.dll")):
                folders.append(str(folder))
        if folders:
            os.environ["WEASYPRINT_DLL_DIRECTORIES"] = os.pathsep.join(folders)
        return
    if system == "Darwin" and not os.environ.get("DYLD_FALLBACK_LIBRARY_PATH"):
        folders = [path for path in (Path("/opt/homebrew/lib"), Path("/usr/local/lib")) if path.is_dir()]
        if folders:
            os.environ["DYLD_FALLBACK_LIBRARY_PATH"] = os.pathsep.join(str(path) for path in folders)


def write_pdf(html: str, template_path: Path, output_path: Path) -> Path:
    prepare_native_libs()
    try:
        with redirect_stderr(io.StringIO()):
            from weasyprint import HTML
    except ImportError as exc:
        raise RuntimeError(
            "Нет библиотеки WeasyPrint. Установи зависимости:\n"
            "  python -m pip install -r requirements.txt"
        ) from exc
    except OSError as exc:
        detail = str(exc).splitlines()[0]
        raise RuntimeError(
            "WeasyPrint не нашёл библиотеку Pango.\n"
            f"{detail}\n\n"
            "Windows:\n"
            "  1. Поставь MSYS2: https://www.msys2.org/\n"
            "  2. В терминале UCRT64 выполни:\n"
            "     pacman -S mingw-w64-ucrt-x86_64-pango\n"
            "  3. Скрипт сам возьмёт DLL из C:\\msys64\\ucrt64\\bin.\n"
            "     Если MSYS2 стоит в другом месте, задай WEASYPRINT_DLL_DIRECTORIES.\n"
            "macOS:\n"
            "  brew install pango\n"
            "Подробности: https://doc.courtbouillon.org/weasyprint/stable/first_steps.html"
        ) from exc

    output_path.parent.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    targets = [
        output_path,
        output_path.with_name(f"{output_path.stem}-{stamp}{output_path.suffix}"),
    ]
    last_error: Exception | None = None
    document = HTML(string=html, base_url=template_path.parent.resolve().as_uri())
    for target in targets:
        try:
            document.write_pdf(os.fspath(target))
            return target
        except PermissionError as exc:
            last_error = exc
    raise PermissionError(f"Не смог записать PDF: {last_error}")


def open_pdf(path: Path) -> None:
    system = platform.system()
    try:
        if system == "Windows":
            os.startfile(path)  # type: ignore[attr-defined]
        elif system == "Darwin":
            subprocess.run(["open", os.fspath(path)], check=True)
        else:
            subprocess.run(["xdg-open", os.fspath(path)], check=True)
    except (OSError, subprocess.CalledProcessError) as exc:
        print(f"PDF лежит тут, но открыть его не вышло: {exc}")
        print(path)


def main(argv: list[str] | None = None) -> int:
    setup_console()
    args = list(sys.argv[1:] if argv is None else argv)
    if "-h" in args or "--help" in args:
        print(__doc__)
        return 0

    print()
    print("Счета и чеки → PDF")
    print("=" * 22)
    print(f"Данные:   {DATA_DIR}")
    print(f"Шаблоны:  {TEMPLATES_DIR}")
    print(f"Куда PDF: {OUTPUT_DIR}")

    data_files = list_data_files()
    templates = list_templates()
    if not data_files:
        print(f"\nВ {DATA_DIR} нет CSV и JSON.")
        return 1
    if not templates:
        print(f"\nВ {TEMPLATES_DIR} нет HTML-шаблонов.")
        return 1

    print_menu("Файлы с данными", [path.name for path in data_files])
    print_menu("HTML-шаблоны", [path.name for path in templates])

    data_path = data_files[prompt_index("Номер файла данных", len(data_files))]
    template_path = templates[prompt_index("Номер HTML-шаблона", len(templates))]

    try:
        invoices = load_invoices(data_path)
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"\nНе смог прочитать {data_path.name}: {exc}")
        return 1
    if not invoices:
        print(f"\nВ {data_path.name} нет чеков с invoice id.")
        return 1

    print_menu("Доступные чеки", [invoice_label(invoice) for invoice in invoices])
    invoice = invoices[prompt_index("Номер чека (invoice id)", len(invoices))]

    output_path = OUTPUT_DIR / f"{safe_stem(invoice['invoice_id'])}.pdf"
    try:
        html = render_html(invoice, template_path)
        saved = write_pdf(html, template_path, output_path)
    except (OSError, RuntimeError, ValueError, ImportError) as exc:
        print(f"\nНе получилось собрать PDF: {exc}")
        if isinstance(exc, ImportError):
            print("Установи зависимости: python -m pip install -r requirements.txt")
        return 1
    except Exception as exc:
        name = type(exc).__name__
        if name in {"TemplateError", "TemplateSyntaxError", "UndefinedError"}:
            print(f"\nОшибка в шаблоне {template_path.name}: {exc}")
            return 1
        raise

    print(f"\nГотово: {saved}")
    print("Открываю PDF...")
    open_pdf(saved)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print("\nОк, выходим.")
        raise SystemExit(0)
