"""
Clean WB KIZ xlsx: remove crypto-tail from each KIZ code.

WB с апреля 2026 принимает КИЗы в «truncated»-формате (31 символ):
    01{GTIN-14}21{serial-13}
а поля 91 (tech-key, 4) и 92 (crypto-signature, 44) можно не передавать.

Этот скрипт берёт xlsx-шаблон WB («Сборочные задания», колонка «КИЗ»),
обрезает каждый код до 31 символа и сохраняет результат рядом с исходным
файлом под именем `{исходное}_cleaned.xlsx`.

Запуск:
    - Windows drag-n-drop: перетащить xlsx на иконку clean_wb_kiz.exe.
    - CLI:  python clean_wb_kiz.py <file1.xlsx> [<file2.xlsx> ...]

Исходный файл не меняется. Принимаются несколько файлов за раз.
"""

from __future__ import annotations

import re
import sys
import traceback
from pathlib import Path
from typing import Iterable

try:
    from openpyxl import load_workbook
except ImportError:
    _missing_openpyxl = True
else:
    _missing_openpyxl = False


# Ровно 31 символ = «01» + GTIN-14 + «21» + serial-13.
# Serial может содержать любой печатный ASCII (в т.ч. кавычки, !, <, ;, пробел).
TRUNCATED_RE = re.compile(r'^01\d{14}21.{13}')

# Заголовок колонки с КИЗом в шаблоне WB (ищем без учёта регистра/пробелов).
KIZ_HEADER_CANDIDATES = ('киз', 'chestny znak', 'chz', 'код маркировки', 'код идентификации')


def _find_kiz_column(ws) -> int | None:
    """
    Находит индекс (1-based) колонки с КИЗ по заголовку в первой строке.
    Возвращает None если не нашёл.
    """
    for cell in ws[1]:
        if cell.value is None:
            continue
        header = str(cell.value).strip().lower()
        if header in KIZ_HEADER_CANDIDATES:
            return cell.column
    return None


def _truncate_kiz(value) -> tuple[str | None, str]:
    """
    Возвращает (новое_значение, статус).
    Статусы:
      'kept'       — значение пустое или не похоже на КИЗ, не трогаем
      'already_ok' — уже 31 символ, не трогаем
      'trimmed'    — обрезали до 31 символа
      'bad_format' — не соответствует формату, оставляем как есть
    """
    if value is None:
        return None, 'kept'
    text = str(value).strip()
    if not text:
        return value, 'kept'
    if not TRUNCATED_RE.match(text):
        return value, 'bad_format'
    if len(text) == 31:
        return value, 'already_ok'
    return text[:31], 'trimmed'


def process_file(src: Path) -> dict:
    """
    Обрабатывает один xlsx-файл. Возвращает словарь со статистикой.
    """
    if not src.exists():
        return {'src': src, 'ok': False, 'error': f'файл не найден: {src}'}
    if src.suffix.lower() != '.xlsx':
        return {'src': src, 'ok': False, 'error': 'нужен .xlsx (не .xls и не .xlsm)'}

    try:
        wb = load_workbook(str(src))
    except Exception as e:
        return {'src': src, 'ok': False, 'error': f'не смог открыть xlsx: {e}'}

    total_sheets = 0
    total_rows = 0
    trimmed = 0
    already_ok = 0
    bad_format = 0
    touched_sheets: list[str] = []

    for ws in wb.worksheets:
        col = _find_kiz_column(ws)
        if col is None:
            continue
        total_sheets += 1
        touched_sheets.append(ws.title)
        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col)
            new_val, status = _truncate_kiz(cell.value)
            if status == 'kept':
                continue
            total_rows += 1
            if status == 'trimmed':
                cell.value = new_val
                trimmed += 1
            elif status == 'already_ok':
                already_ok += 1
            elif status == 'bad_format':
                bad_format += 1

    if total_sheets == 0:
        return {
            'src': src,
            'ok': False,
            'error': 'не нашёл колонку «КИЗ» ни на одном листе',
        }

    dst = src.with_name(f'{src.stem}_cleaned{src.suffix}')
    try:
        wb.save(str(dst))
    except Exception as e:
        return {'src': src, 'ok': False, 'error': f'не смог сохранить: {e}'}

    return {
        'src': src,
        'dst': dst,
        'ok': True,
        'sheets': touched_sheets,
        'rows_total': total_rows,
        'trimmed': trimmed,
        'already_ok': already_ok,
        'bad_format': bad_format,
    }


def _format_report(results: list[dict]) -> tuple[str, bool]:
    """
    Возвращает (текст_отчёта, all_ok).
    """
    lines: list[str] = []
    all_ok = True
    for r in results:
        src = r['src']
        if not r['ok']:
            all_ok = False
            lines.append(f'❌ {src.name}\n    {r["error"]}')
            continue
        dst: Path = r['dst']
        lines.append(
            f'✅ {src.name}\n'
            f'    → {dst.name}\n'
            f'    листы: {", ".join(r["sheets"])}\n'
            f'    обрезано: {r["trimmed"]}, уже ок: {r["already_ok"]}, '
            f'невалидных: {r["bad_format"]} (всего строк: {r["rows_total"]})'
        )
    return '\n\n'.join(lines), all_ok


def _show_message(title: str, text: str, *, error: bool = False) -> None:
    """
    Показывает MessageBox через tkinter; если tkinter недоступен — печатает
    в консоль и ждёт Enter.
    """
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        if error:
            messagebox.showerror(title, text)
        else:
            messagebox.showinfo(title, text)
        root.destroy()
    except Exception:
        print(title)
        print('-' * len(title))
        print(text)
        try:
            input('\nНажмите Enter для закрытия...')
        except EOFError:
            pass


def run(argv: Iterable[str]) -> int:
    files = [Path(a) for a in argv if a]
    if not files:
        _show_message(
            'Clean WB KIZ',
            'Перетащите на иконку один или несколько xlsx-файлов '
            'с шаблоном WB (лист «Сборочные задания», колонка «КИЗ»).\n\n'
            'Рядом с каждым будет создан файл *_cleaned.xlsx, '
            'в котором коды обрезаны до 31 символа (без крипто-хвоста 91+92).',
        )
        return 0

    if _missing_openpyxl:
        _show_message(
            'Clean WB KIZ — ошибка',
            'Не установлен пакет openpyxl.\n\n'
            'Если запускаете .py — выполните:  pip install openpyxl\n'
            'Если запускаете .exe — пересоберите PyInstaller с openpyxl.',
            error=True,
        )
        return 2

    results = [process_file(f) for f in files]
    report, all_ok = _format_report(results)
    _show_message(
        'Clean WB KIZ' + ('' if all_ok else ' — с ошибками'),
        report,
        error=not all_ok,
    )
    return 0 if all_ok else 1


if __name__ == '__main__':
    try:
        sys.exit(run(sys.argv[1:]))
    except Exception:
        _show_message(
            'Clean WB KIZ — непредвиденная ошибка',
            traceback.format_exc(),
            error=True,
        )
        sys.exit(3)
