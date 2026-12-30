from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --- строки макета (одинаковые на всех листах) ---
TITLE_ROW = 6      # название отдела
GROUP_ROW = 7      # шапка-группы (ПЕРСОНАЛЬНЫЙ ИНСТРУКТОР, Секции, ...)
NAME_ROW = 8       # названия номенклатур
PRICE_ROW = 9      # строка "Расценки:"
FIRST_DATA_ROW = 10

FONT_NAME = "Arial"
MONEY_FORMAT = "# ##0.00"
COUNT_FORMAT = "0"

THIN = Side(style="thin", color="FF808080")
MEDIUM = Side(style="medium", color="FF000000")

HEADER_FILL = PatternFill("solid", fgColor="FF1F4E78")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFFFF", size=10)
MANUAL_FILL = PatternFill("solid", fgColor="FFFFFF00")   # ячейки для ручного ввода
ACCRUAL_FILL = PatternFill("solid", fgColor="FFF2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="FFD9E1F2")

# заливки для блоков номенклатуры, назначаются по порядку
GROUP_FILLS = [
    "FF99FF99", "FFCCFFCC", "FFCCFF99", "FFFFF2CC", "FFDDEBF7",
    "FFFCE4D6", "FFE2EFDA", "FFD9D2E9", "FFEAD1DC", "FFF4CCCC",
]

# категории, которые считаются персональными тренировками (для "Реализация отдела")
PERSONAL_CATEGORIES = ("Инструктор", "Тренер", "Мастер тренер", "Мастер премиум")

SKIP_POSITIONS = ("Оклад", "Бонусы")  # это отдельные столбцы для ручного ввода


def build_column_plan(dept_positions: dict) -> list[dict]:
    """
    Собирает столбцы-номенклатуры отдела в порядке config.

    Каждый элемент: {"группа", "категория", "позиция"}.
    У позиций без категории группой становится само название — так
    "дежурство" и "Вводная тренировка" получают свои отдельные блоки.
    """
    plan = []
    for category, positions in dept_positions.items():
        for position in positions:
            if position.name.strip() in SKIP_POSITIONS:
                continue
            group = position.name if category == "Безназвания" else category
            plan.append({"группа": group, "категория": category, "позиция": position})
    return plan


def group_spans(plan: list[dict]) -> list[tuple[str, int, int]]:
    """Границы блоков: [(название группы, индекс первого столбца, индекс последнего), ...]"""
    spans = []
    for index, column in enumerate(plan):
        if spans and spans[-1][0] == column["группа"]:
            name, start, _ = spans[-1]
            spans[-1] = (name, start, index)
        else:
            spans.append((column["группа"], index, index))
    return spans


def is_numeric_price(price) -> bool:
    return isinstance(price, (int, float))


def accrual_formula(plan: list[dict], start: int, end: int, first_col: int, row: int) -> str:
    """
    Начислено по блоку = количество × цена.

    SUMPRODUCT берём только для блоков от двух столбцов: по диапазону из одной
    ячейки он возвращает #ЗНАЧ!, если ячейка пустая. Столбцы с текстовой ценой
    (например «40%» у массажа) исключаем — иначе тоже #ЗНАЧ!.
    """
    columns = list(range(start, end + 1))
    numeric = [i for i in columns if is_numeric_price(plan[i]["позиция"].price) or plan[i]["позиция"].price is None]

    if not numeric:
        return None

    if len(numeric) == len(columns) and len(numeric) > 1:
        left = get_column_letter(first_col + start)
        right = get_column_letter(first_col + end)
        return f"=SUMPRODUCT({left}{row}:{right}{row},{left}${PRICE_ROW}:{right}${PRICE_ROW})"

    parts = []
    for i in numeric:
        letter = get_column_letter(first_col + i)
        parts.append(f"{letter}${PRICE_ROW}*{letter}{row}")
    return "=" + "+".join(parts)


def style_cell(cell, *, fill=None, bold=False, size=10, rotation=0, wrap=False,
               horizontal="center", vertical="center", number_format=None, border=None):
    cell.font = Font(name=FONT_NAME, bold=bold, size=size)
    if fill is not None:
        cell.fill = fill
    cell.alignment = Alignment(horizontal=horizontal, vertical=vertical,
                               wrap_text=wrap, textRotation=rotation)
    if number_format:
        cell.number_format = number_format
    cell.border = border or Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def write_department_sheet(ws, dept: str, dept_positions: dict,
                           dept_trainers: list[tuple[str, str]], counts: dict) -> None:
    plan = build_column_plan(dept_positions)
    spans = group_spans(plan)

    first_count_col = 6                      # A..E заняты под №/ФИО/категория/оклад/бонусы
    last_count_col = first_count_col + len(plan) - 1
    realization_col = last_count_col + 1     # Реализация отдела
    first_accrual_col = realization_col + 1  # Оклад, Бонусы, затем по блоку на группу
    accrual_count = 2 + len(spans)
    last_accrual_col = first_accrual_col + accrual_count - 1
    total_col = last_accrual_col + 1         # Итого начислено
    last_row = FIRST_DATA_ROW + len(dept_trainers) - 1
    totals_row = last_row + 1

    # --- заголовок отдела ---
    ws.cell(row=TITLE_ROW, column=1, value=dept)
    ws.merge_cells(start_row=TITLE_ROW, start_column=1, end_row=TITLE_ROW, end_column=total_col)
    title = ws.cell(row=TITLE_ROW, column=1)
    title.font = Font(name=FONT_NAME, bold=True, size=16)
    title.alignment = Alignment(horizontal="center", vertical="center")

    # --- постоянные столбцы слева ---
    fixed = [("№", 6), ("ФИО сотрудника", 34), ("Категория", 26), ("Оклад", 12.5), ("Бонусы", 12.5)]
    for index, (caption, width) in enumerate(fixed):
        col = index + 1
        ws.merge_cells(start_row=GROUP_ROW, start_column=col, end_row=NAME_ROW, end_column=col)
        cell = ws.cell(row=GROUP_ROW, column=col, value=caption)
        style_cell(cell, fill=HEADER_FILL, bold=True, wrap=True,
                   border=Border(left=MEDIUM, right=THIN, top=MEDIUM, bottom=THIN))
        cell.font = HEADER_FONT
        ws.column_dimensions[get_column_letter(col)].width = width

    # --- блоки номенклатуры ---
    for span_index, (group_name, start, end) in enumerate(spans):
        left_col = first_count_col + start
        right_col = first_count_col + end
        fill = PatternFill("solid", fgColor=GROUP_FILLS[span_index % len(GROUP_FILLS)])

        if left_col != right_col:
            ws.merge_cells(start_row=GROUP_ROW, start_column=left_col,
                           end_row=GROUP_ROW, end_column=right_col)
        group_cell = ws.cell(row=GROUP_ROW, column=left_col, value=group_name)
        style_cell(group_cell, fill=HEADER_FILL, bold=True, wrap=True,
                   border=Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=THIN))
        group_cell.font = HEADER_FONT

        for i in range(start, end + 1):
            col = first_count_col + i
            position = plan[i]["позиция"]

            name_cell = ws.cell(row=NAME_ROW, column=col, value=position.name)
            style_cell(name_cell, fill=fill, rotation=90, wrap=True, vertical="bottom")

            price_cell = ws.cell(row=PRICE_ROW, column=col, value=position.price)
            style_cell(price_cell, fill=fill, bold=True,
                       number_format=MONEY_FORMAT if is_numeric_price(position.price) else None,
                       border=Border(left=THIN, right=THIN, top=THIN, bottom=MEDIUM))
            if position.price is None:
                price_cell.fill = MANUAL_FILL

            ws.column_dimensions[get_column_letter(col)].width = 8.5

    # --- правый блок: реализация, начисления, итог ---
    ws.merge_cells(start_row=GROUP_ROW, start_column=realization_col,
                   end_row=NAME_ROW, end_column=realization_col)
    realization = ws.cell(row=GROUP_ROW, column=realization_col, value="Реализация отдела")
    style_cell(realization, fill=HEADER_FILL, bold=True, wrap=True,
               border=Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=THIN))
    realization.font = HEADER_FONT
    ws.column_dimensions[get_column_letter(realization_col)].width = 11

    ws.merge_cells(start_row=GROUP_ROW, start_column=first_accrual_col,
                   end_row=GROUP_ROW, end_column=last_accrual_col)
    accrual_header = ws.cell(row=GROUP_ROW, column=first_accrual_col, value="Начислено, в том числе:")
    style_cell(accrual_header, fill=HEADER_FILL, bold=True, wrap=True,
               border=Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=THIN))
    accrual_header.font = HEADER_FONT

    accrual_names = ["Оклад", "Бонусы"] + [name for name, _, _ in spans]
    for index, caption in enumerate(accrual_names):
        col = first_accrual_col + index
        cell = ws.cell(row=NAME_ROW, column=col, value=caption)
        style_cell(cell, fill=ACCRUAL_FILL, rotation=90, wrap=True, vertical="bottom")
        ws.cell(row=PRICE_ROW, column=col).border = Border(left=THIN, right=THIN, top=THIN, bottom=MEDIUM)
        ws.column_dimensions[get_column_letter(col)].width = 12.5

    ws.merge_cells(start_row=GROUP_ROW, start_column=total_col, end_row=NAME_ROW, end_column=total_col)
    total_header = ws.cell(row=GROUP_ROW, column=total_col, value="Итого начислено")
    style_cell(total_header, fill=HEADER_FILL, bold=True, wrap=True,
               border=Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=THIN))
    total_header.font = HEADER_FONT
    ws.column_dimensions[get_column_letter(total_col)].width = 15

    price_label = ws.cell(row=PRICE_ROW, column=2, value="Расценки:")
    style_cell(price_label, bold=True, horizontal="right",
               border=Border(left=THIN, right=THIN, top=THIN, bottom=MEDIUM))
    for col in (1, 3, 4, 5):
        ws.cell(row=PRICE_ROW, column=col).border = Border(left=THIN, right=THIN, top=THIN, bottom=MEDIUM)
    ws.cell(row=PRICE_ROW, column=realization_col).border = Border(left=THIN, right=THIN, top=THIN, bottom=MEDIUM)
    ws.cell(row=PRICE_ROW, column=total_col).border = Border(left=THIN, right=THIN, top=THIN, bottom=MEDIUM)

    # --- строки сотрудников ---
    personal_columns = [i for i, column in enumerate(plan) if column["категория"] in PERSONAL_CATEGORIES]

    for offset, (full_name, position_title) in enumerate(dept_trainers):
        row = FIRST_DATA_ROW + offset

        style_cell(ws.cell(row=row, column=1, value=offset + 1), number_format=COUNT_FORMAT)
        style_cell(ws.cell(row=row, column=2, value=full_name), horizontal="left")
        style_cell(ws.cell(row=row, column=3, value=position_title), horizontal="left")

        for col in (4, 5):  # Оклад, Бонусы — заполняются вручную
            style_cell(ws.cell(row=row, column=col), fill=MANUAL_FILL, number_format=MONEY_FORMAT)

        for index, column in enumerate(plan):
            value = counts.get((full_name, column["позиция"].name))
            cell = ws.cell(row=row, column=first_count_col + index, value=value or None)
            style_cell(cell, number_format=COUNT_FORMAT)

        if personal_columns:
            left = get_column_letter(first_count_col + min(personal_columns))
            right = get_column_letter(first_count_col + max(personal_columns))
            formula = f"=SUM({left}{row}:{right}{row})"
        else:
            formula = 0
        style_cell(ws.cell(row=row, column=realization_col, value=formula), number_format=COUNT_FORMAT)

        style_cell(ws.cell(row=row, column=first_accrual_col, value=f"=D{row}"), number_format=MONEY_FORMAT)
        style_cell(ws.cell(row=row, column=first_accrual_col + 1, value=f"=E{row}"), number_format=MONEY_FORMAT)

        for span_index, (_, start, end) in enumerate(spans):
            col = first_accrual_col + 2 + span_index
            formula = accrual_formula(plan, start, end, first_count_col, row)
            style_cell(ws.cell(row=row, column=col, value=formula), number_format=MONEY_FORMAT)

        first_letter = get_column_letter(first_accrual_col)
        last_letter = get_column_letter(last_accrual_col)
        total_cell = ws.cell(row=row, column=total_col, value=f"=SUM({first_letter}{row}:{last_letter}{row})")
        style_cell(total_cell, bold=True, number_format=MONEY_FORMAT)

    # --- строка итогов ---
    label = ws.cell(row=totals_row, column=2, value="Итоги:")
    style_cell(label, bold=True, fill=TOTAL_FILL, horizontal="right",
               border=Border(left=MEDIUM, right=THIN, top=MEDIUM, bottom=MEDIUM))
    for col in (1, 3):
        cell = ws.cell(row=totals_row, column=col)
        style_cell(cell, fill=TOTAL_FILL,
                   border=Border(left=THIN, right=THIN, top=MEDIUM, bottom=MEDIUM))

    for col in range(4, total_col + 1):
        letter = get_column_letter(col)
        is_money = col in (4, 5) or col >= first_accrual_col
        cell = ws.cell(row=totals_row, column=col,
                       value=f"=SUM({letter}{FIRST_DATA_ROW}:{letter}{last_row})")
        style_cell(cell, bold=True, fill=TOTAL_FILL,
                   number_format=MONEY_FORMAT if is_money else COUNT_FORMAT,
                   border=Border(left=THIN, right=THIN, top=MEDIUM, bottom=MEDIUM))

    ws.row_dimensions[TITLE_ROW].height = 26
    ws.row_dimensions[GROUP_ROW].height = 44
    ws.row_dimensions[NAME_ROW].height = 150
    ws.freeze_panes = ws.cell(row=FIRST_DATA_ROW, column=first_count_col)


def write_unmatched_sheet(ws, unmatched: list[dict], skipped_trainers: list[tuple[str, str]],
                          unknown_employees: list[str]) -> None:
    ws["A1"] = "Не разнесено — требует ручной проверки"
    ws["A1"].font = Font(name=FONT_NAME, bold=True, size=14)

    headers = ["Тренер", "Отдел", "Строки из отчёта", "Категория", "Вариант", "Количество", "Причина"]
    for index, caption in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=index, value=caption)
        style_cell(cell, fill=HEADER_FILL, bold=True, wrap=True)
        cell.font = HEADER_FONT

    row = 4
    for item in unmatched:
        values = [item["тренер"], item["отдел"], item["исходные"], item["категория"],
                  item["вариант"], item["количество"], item["причина"]]
        for index, value in enumerate(values, start=1):
            style_cell(ws.cell(row=row, column=index, value=value), horizontal="left")
        row += 1

    for full_name, dept in skipped_trainers:
        values = [full_name, dept, "", "", "", "", "отдел не найден в номенклатуре — лист не построен"]
        for index, value in enumerate(values, start=1):
            style_cell(ws.cell(row=row, column=index, value=value), horizontal="left")
        row += 1

    for full_name in unknown_employees:
        values = [full_name, "", "", "", "", "",
                  "есть в отчёте, но нет в листе «Тренеры» — услуги не посчитаны, добавь его в config"]
        for index, value in enumerate(values, start=1):
            cell = ws.cell(row=row, column=index, value=value)
            style_cell(cell, horizontal="left", fill=PatternFill("solid", fgColor="FFFCE4E4"))
            cell.font = Font(name=FONT_NAME, size=10, color="FF9C0006")
        row += 1

    for column, width in zip("ABCDEFG", (34, 26, 52, 24, 16, 12, 46)):
        ws.column_dimensions[column].width = width
    ws.freeze_panes = "A4"


def write_summary(output_path: Path, trainers: dict, nomenclature: dict,
                  counts: dict, unmatched: list[dict], unknown_employees: list[str]) -> None:
    """Строит сводную таблицу: по листу на каждый отдел + лист «Не разнесено»."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    skipped = []
    for full_name, info in trainers.items():
        if info["Отдел"] not in nomenclature:
            skipped.append((full_name, info["Отдел"]))

    for dept, dept_positions in nomenclature.items():
        dept_trainers = sorted(
            (name, info["Должность"]) for name, info in trainers.items()
            if info["Отдел"] == dept
        )
        if not dept_trainers:
            continue
        ws = wb.create_sheet(dept[:31])
        write_department_sheet(ws, dept, dept_positions, dept_trainers, counts)

    write_unmatched_sheet(wb.create_sheet("Не разнесено"), unmatched, skipped, unknown_employees)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
