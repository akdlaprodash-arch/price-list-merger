#!/usr/bin/env python3
"""Merge supplier CSV/XLSX price lists into a single XLSX workbook."""
import argparse
import codecs
import csv
import io
import logging
import math
import os
import re
import tempfile
import unicodedata
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

LOG = logging.getLogger('prices')
BASE = Path(__file__).resolve().parent
COLUMNS = ['Артикул', 'Назва', 'Ціна_закупівлі', 'Наявність']
OUTPUT_COLUMNS = COLUMNS + ['Ціна_продажу']
ALIASES = {
    'Артикул': ['Артикул', 'SKU', 'Код', 'Код товару', 'Код товара', 'Article', 'Item code', 'Product code'],
    'Назва': ['Назва', 'Название', 'Найменування', 'Наименование', 'Назва товару', 'Название товара', 'Товар', 'Name', 'Product name', 'Product'],
    'Ціна_закупівлі': ['Ціна_закупівлі', 'Ціна закупки', 'Закупівельна ціна', 'Закупочная цена', 'Цена закупки', 'Ціна закупівлі', 'Ціна', 'Цена', 'Price', 'Cost', 'Purchase price', 'Wholesale price', 'Оптова ціна', 'Оптовая цена'],
    'Наявність': ['Наявність', 'Наличие', 'В наявності', 'В наличии', 'Залишок', 'Остаток', 'Кількість', 'Количество', 'Availability', 'Stock', 'Quantity'],
}


def header_key(value):
    return re.sub(r'[\W_]+', '', unicodedata.normalize('NFKC', str(value)).casefold())


LOOKUP = {header_key(alias): target for target, aliases in ALIASES.items() for alias in aliases}


def column_positions(headers):
    positions = {}
    for i, header in enumerate(headers):
        target = LOOKUP.get(header_key(header))
        if target:
            if target in positions:
                raise ValueError(f'неоднозначные колонки: {target}')
            positions[target] = i
    missing = [name for name in COLUMNS if name not in positions]
    if missing:
        raise ValueError('нет колонок: ' + ', '.join(missing))
    return [positions[name] for name in COLUMNS]


def normalize_frame(raw):
    if raw.empty:
        raise ValueError('нет строки заголовков')
    positions = column_positions(raw.iloc[0].tolist())
    frame = raw.iloc[1:, positions].copy()
    frame.columns = COLUMNS
    # Ignore wholly blank source records, not literal values such as NA or NULL.
    return frame.loc[~frame.apply(lambda col: col.map(lambda v: not cell_text(v))).all(axis=1)]


def cell_text(value):
    if value is None or pd.isna(value):
        return ''
    return str(value).strip()


def safe_text(value):
    text = cell_text(value)
    if len(text) > 32767 or ILLEGAL_CHARACTERS_RE.search(text):
        raise ValueError('текст несовместим с XLSX')
    return text


def read_csv_file(path):
    data = path.read_bytes()
    if data.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        encodings = ['utf-32']
    elif data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        encodings = ['utf-16']
    elif data.startswith(codecs.BOM_UTF8):
        encodings = ['utf-8-sig']
    else:
        encodings = ['utf-8', 'cp1251']
    errors = []
    for encoding in encodings:
        try:
            decoded = data.decode(encoding, errors='strict')
            if '\x00' in decoded:
                raise ValueError('нулевые байты в CSV')
        except (UnicodeError, ValueError) as exc:
            errors.append(f'{encoding}: {exc}')
            continue
        for delimiter in (';', ',', '\t', '|'):
            try:
                reader = csv.reader(io.StringIO(decoded, newline=''), delimiter=delimiter, strict=True)
                header = next((r for r in reader if any(c.strip() for c in r)), None)
                if header is None:
                    raise ValueError('пустой CSV')
                column_positions(header)
                rows = [header]
                for row in reader:
                    if not any(c.strip() for c in row):
                        continue
                    if len(row) != len(header):
                        raise ValueError(f'строка {reader.line_num}: ожидалось {len(header)} полей, получено {len(row)}')
                    rows.append(row)
                LOG.info('%s: кодировка %s, разделитель %r', path.name, encoding, delimiter)
                return normalize_frame(pd.DataFrame(rows, dtype=object))
            except (csv.Error, ValueError) as exc:
                errors.append(f'{encoding}/{delimiter!r}: {exc}')
    raise ValueError('CSV не распознан: ' + ' | '.join(errors))


# Currency markers only at the edges; letters inside digits are never stripped.
CURRENCY = r'(?:грн\.?|грив(?:ень|ні|ня)|uah|₴|usd|\$|eur|€|руб\.?|rub|₽|pln|zł|gbp|£)'
CURRENCY_EDGES = re.compile(rf'^\s*{CURRENCY}\s*|\s*{CURRENCY}\s*$', re.IGNORECASE)
GROUPED = re.compile(r"[0-9]{1,3}(?:[ '\u00a0\u202f\u2009]+[0-9]{3})+(?:[.,][0-9]+)?")


def parse_price(value, ambiguous='reject'):
    if isinstance(value, bool) or value is None or pd.isna(value):
        return None
    if isinstance(value, (int, float, Decimal)):
        text = str(value)
    else:
        text = cell_text(value)
        text = CURRENCY_EDGES.sub('', text).strip()
        text = text.replace('’', "'")
        if GROUPED.fullmatch(text):
            text = re.sub(r"[ '\u00a0\u202f\u2009]", '', text)
            text = text.replace(',', '.')
        elif ',' in text and '.' in text:
            sep = ',' if text.rfind(',') > text.rfind('.') else '.'
            group = '.' if sep == ',' else ','
            pattern = rf'[0-9]{{1,3}}(?:{re.escape(group)}[0-9]{{3}})+{re.escape(sep)}[0-9]+'
            if not re.fullmatch(pattern, text):
                return None
            text = text.replace(group, '').replace(sep, '.')
        elif ',' in text or '.' in text:
            sep = ',' if ',' in text else '.'
            if text.count(sep) > 1:
                if not re.fullmatch(rf'[0-9]{{1,3}}(?:{re.escape(sep)}[0-9]{{3}})+', text):
                    return None
                text = text.replace(sep, '')
            else:
                left, right = text.split(sep)
                if re.fullmatch(r'[1-9][0-9]{0,2}', left) and re.fullmatch(r'[0-9]{3}', right):
                    if ambiguous == 'reject':
                        return None
                    text = left + ('' if ambiguous == 'thousands' else '.') + right
                else:
                    text = text.replace(sep, '.')
        if not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)', text):
            return None
    try:
        price = Decimal(text)
        # Excel has 15 significant decimal digits; reject out-of-range magnitudes.
        if not price.is_finite() or price <= 0 or price > Decimal('999999999999999'):
            return None
        number = float(price)
        if not math.isfinite(number) or number < 2.2250738585072014e-308:
            return None
        return price
    except (InvalidOperation, ValueError, OverflowError):
        return None


def sale_price(price, markup):
    with localcontext() as ctx:
        ctx.prec = max(50, len(price.as_tuple().digits) + len(markup.as_tuple().digits) + 10)
        amount = (price * (Decimal(1) + markup / 100)).quantize(Decimal('1'), rounding=ROUND_HALF_UP)
    if amount > Decimal('999999999999999'):
        raise ValueError('цена продажи превышает точность XLSX')
    return int(amount)


@dataclass
class Stats:
    files: int = 0
    failed_files: int = 0
    failed_sheets: int = 0
    rows: int = 0
    invalid_price: int = 0
    invalid_article: int = 0
    invalid_text: int = 0
    invalid_sale: int = 0
    duplicates: int = 0
    saved: int = 0


def process_frame(frame, markup, ambiguous, seen, records, stats):
    for sku, name, cost, stock in frame.itertuples(index=False, name=None):
        stats.rows += 1
        try:
            sku, name, stock = map(safe_text, (sku, name, stock))
        except ValueError:
            stats.invalid_text += 1
            continue
        if not sku:
            stats.invalid_article += 1
            continue
        price = parse_price(cost, ambiguous)
        if price is None:
            stats.invalid_price += 1
            continue
        try:
            sale = sale_price(price, markup)
        except (InvalidOperation, ValueError, OverflowError):
            stats.invalid_sale += 1
            continue
        if sku in seen:
            stats.duplicates += 1
            continue
        seen.add(sku)
        records.append((sku, name, float(price), stock, sale))
        stats.saved += 1


def write_output(records, output):
    if len(records) > 1_048_575:
        raise ValueError('превышен лимит строк XLSX (с учетом заголовка)')
    output.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(prefix='.price-', suffix='.xlsx', dir=output.parent)
    os.close(fd)
    temp = Path(temp_name)
    try:
        with pd.ExcelWriter(temp, engine='openpyxl') as writer:
            pd.DataFrame(records, columns=OUTPUT_COLUMNS).to_excel(writer, index=False, sheet_name='Прайс')
            ws = writer.sheets['Прайс']
            ws.freeze_panes = 'A2'
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.fill = PatternFill('solid', fgColor='18394A')
                cell.font = Font(bold=True, color='FFFFFF')
                cell.alignment = Alignment(vertical='center')
            ws.row_dimensions[1].height = 25
            for col, width in zip('ABCDE', (22, 48, 22, 20, 22)):
                ws.column_dimensions[col].width = width
            for row in ws.iter_rows(min_row=2):
                for index in (0, 1, 3):
                    # Keep leading zeros and neutralize formula-like supplier text.
                    row[index].data_type = 's'
                    row[index].number_format = '@'
                row[2].number_format = '#,##0.00##########'
                row[4].number_format = '#,##0'
        os.replace(temp, output)
    finally:
        temp.unlink(missing_ok=True)


def run(input_dir, output, markup, ambiguous='reject'):
    stats = Stats()
    records, seen = [], set()
    if not input_dir.is_dir():
        LOG.error('Папка не найдена: %s', input_dir)
        return 1, stats
    try:
        files = sorted((p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() in ('.xlsx', '.csv') and not p.name.startswith(('~$', '.price-')) and p.resolve() != output.resolve()), key=lambda p: (p.name.casefold(), p.name))
    except OSError as exc:
        LOG.error('Ошибка чтения папки: %s', exc)
        return 1, stats
    for path in files:
        stats.files += 1
        before = stats.rows
        try:
            if path.suffix.lower() == '.csv':
                process_frame(read_csv_file(path), markup, ambiguous, seen, records, stats)
            else:
                with pd.ExcelFile(path, engine='openpyxl') as excel:
                    successful = 0
                    for sheet in excel.sheet_names:
                        try:
                            raw = pd.read_excel(excel, sheet_name=sheet, header=None, dtype=object, keep_default_na=False)
                            if raw.empty:
                                continue
                            # Accept the first nonblank row as header.
                            nonblank = raw.apply(lambda col: col.map(lambda v: bool(cell_text(v)))).any(axis=1)
                            if not nonblank.any():
                                continue
                            raw = raw.loc[nonblank.idxmax():]
                            process_frame(normalize_frame(raw), markup, ambiguous, seen, records, stats)
                            successful += 1
                        except Exception as exc:
                            stats.failed_sheets += 1
                            LOG.error('%s / %s: %s', path.name, sheet, exc)
                    if not successful:
                        raise ValueError('нет подходящих листов')
            LOG.info('%s: обработано строк %d', path.name, stats.rows - before)
        except Exception as exc:
            stats.failed_files += 1
            LOG.error('%s: %s', path.name, exc)
    if not records:
        LOG.error('Нет корректных товаров. Итоговый файл не изменен.')
        return 1, stats
    try:
        write_output(records, output)
    except Exception as exc:
        LOG.error('Ошибка записи %s: %s', output, exc)
        stats.saved = 0
        return 1, stats
    LOG.info('Результат: %s', output)
    return (2 if stats.failed_files or stats.failed_sheets else 0), stats


def markup_argument(text):
    try:
        value = Decimal(text.replace(',', '.'))
        if (not value.is_finite() or value < 0 or value > Decimal('1000000')
                or value.as_tuple().exponent < -12):
            raise ValueError
        return value
    except (InvalidOperation, ValueError):
        raise argparse.ArgumentTypeError('наценка должна быть числом от 0 до 1000000 (до 12 знаков после запятой)') from None


def main():
    logging.basicConfig(level=logging.INFO, format='%(levelname)s | %(message)s')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--input', type=Path, default=BASE / 'input_prices')
    parser.add_argument('--output', type=Path, default=BASE / 'output_price.xlsx')
    parser.add_argument('--markup', type=markup_argument, default=Decimal('25'))
    parser.add_argument('--ambiguous-price', choices=('reject', 'thousands', 'decimal'), default='reject', help='как понимать 1,234 или 1.234')
    args = parser.parse_args()
    if args.output.suffix.lower() != '.xlsx':
        parser.error('--output должен иметь расширение .xlsx')
    if args.output.exists() and not args.output.is_file():
        parser.error('--output должен быть файлом')
    status, stats = run(args.input, args.output, args.markup, args.ambiguous_price)
    print('\n--- Статистика ---', flush=True)
    for label, value in [
        ('Файлов найдено', stats.files), ('Файлов с ошибкой', stats.failed_files),
        ('Листов с ошибкой', stats.failed_sheets), ('Строк обработано', stats.rows),
        ('Удалено дублей', stats.duplicates), ('Некорректная цена', stats.invalid_price),
        ('Пустой артикул', stats.invalid_article), ('Некорректный текст', stats.invalid_text),
        ('Некорректная цена продажи', stats.invalid_sale), ('Строк записано', stats.saved),
    ]:
        print(f'{label}: {value}')
    return status


if __name__ == '__main__':
    raise SystemExit(main())
