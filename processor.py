import pandas as pd
import openpyxl
from pathlib import Path


def classify_category(raw_name: str) -> str:
    low = raw_name.lower()
    if "дежур" in low:
        return "Дежурства"
    if "вводн" in low or "пробн" in low:
        return "Вводные/пробные"
    if "секци" in low:
        return "Секции"
    if "премиум" in low:
        return "Мастер премиум"
    if "мастер" in low:
        return "Мастер тренер"
    if "групп" in low or "лагерь" in low:
        return "Групповые уроки / лагерь"
    if "тренер" in low:
        return "Тренер"
    if "инструктор" in low:
        return "Инструктор"
    return "не определено"


def classify_variant(raw_name: str) -> str:
    low = raw_name.lower()
    is_split = "сплит" in low
    is_triple = "3 чел" in low or "тройн" in low
    if is_split and is_triple:
        return "сплит_тройной"
    if is_split:
        return "сплит"
    return "обычное"


def join_unique(names) -> str:
    """Склеивает исходные названия строк отчёта, попавшие в одну группу, без повторов."""
    return "; ".join(dict.fromkeys(names))


def looks_like_full_name(text: str) -> bool:
    """
    Похоже ли значение на ФИО сотрудника, а не на название услуги.

    В отчёте нет ни отступов, ни жирного — строку сотрудника от строки услуги
    отличить можно только по списку «Тренеры». Если сотрудника там нет, его
    строка молча засчиталась бы как услуга предыдущего тренера, поэтому такие
    строки распознаём отдельно и выносим в список неизвестных.
    """
    words = text.split()
    if not 2 <= len(words) <= 3:
        return False
    if any(character.isdigit() for character in text):
        return False
    return all(word[0].isupper() for word in words if word)


def count_services(source_path: Path, trainers: dict[str, dict[str, str]]) -> tuple[pd.DataFrame, list[str]]:
    wb = openpyxl.load_workbook(source_path, data_only=True)
    ws = wb.active

    records = []
    unknown_employees: list[str] = []
    current_trainer = None
    is_first_row = True

    for row in ws.iter_rows(min_row=6, values_only=True):
        name = row[0]
        if name is None or name == "Итого":
            continue

        if is_first_row:
            is_first_row = False
            continue  # первая строка — итог по клубу, а не сотрудник

        if name in trainers:
            current_trainer = name
            continue

        if looks_like_full_name(name):
            # сотрудник, которого нет в листе «Тренеры» — его услуги считать не за кем
            if name not in unknown_employees:
                unknown_employees.append(name)
            current_trainer = None
            continue

        if current_trainer is None:
            continue  # строки до первого тренера или услуги неизвестного сотрудника

        services_count = row[2]  # столбец "Услуг"
        if services_count is None:
            continue

        records.append({
            "тренер": current_trainer,
            "отдел": trainers[current_trainer]["Отдел"],
            "категория": classify_category(name),
            "вариант": classify_variant(name),
            "количество": services_count,
            "исходное": name,
        })

    df = pd.DataFrame(records)
    grouped = df.groupby(["тренер", "отдел", "категория", "вариант"], as_index=False).agg(
        количество=("количество", "sum"),
        исходные=("исходное", join_unique),
    )
    return grouped, unknown_employees


# --- второй проход: выбор конкретной номенклатуры по количеству ---

TIERED_CATEGORIES = ("Инструктор", "Тренер", "Мастер тренер", "Мастер премиум")


def match_variant(position_name: str, variant: str) -> bool:
    low = position_name.lower()
    is_split = "сплит" in low
    is_triple = "тройн" in low
    if variant == "сплит_тройной":
        return is_split and is_triple
    if variant == "сплит":
        return is_split and not is_triple
    return not is_split


def pick_by_threshold(positions: list, count: float):
    """Из нескольких тарифов одной категории выбирает тот, в чей порог попадает количество."""
    if not positions:
        return None
    if len(positions) == 1:
        return positions[0]
    for pos in positions:
        low_ok = pos.min_count is None or count >= pos.min_count
        high_ok = pos.max_count is None or count <= pos.max_count
        if low_ok and high_ok:
            return pos
    return None


def find_position(dept_positions: dict, category: str, variant: str, count: float):
    """Находит строку номенклатуры отдела для посчитанной группы услуг."""
    all_positions = [p for group in dept_positions.values() for p in group]

    if category == "Дежурства":
        return next((p for p in all_positions if p.name.strip().lower() == "дежурство"), None)

    if category == "Вводные/пробные":
        return next((p for p in all_positions if p.name.lower().startswith("вводн")), None)

    if category == "Групповые уроки / лагерь":
        # базовый вариант отдела: точное "групп.занятие", иначе первая групповая позиция
        exact = next((p for p in all_positions if p.name.strip().lower() == "групп.занятие"), None)
        if exact is not None:
            return exact
        group_categories = ("Групповые уроки / лагерь", "ГП занятия для ЧК (бесплатно)")
        for cat in group_categories:
            if dept_positions.get(cat):
                return dept_positions[cat][0]
        # у некоторых отделов групповая позиция лежит без категории — ищем по названию
        return next(
            (p for p in all_positions
             if p.name.lower().startswith("групп") or "лагерь" in p.name.lower()),
            None,
        )

    if category in TIERED_CATEGORIES:
        candidates = [p for p in dept_positions.get(category, []) if match_variant(p.name, variant)]
        return pick_by_threshold(candidates, count)

    return None


def find_section_position(dept_positions: dict, price_hint: int | None, count: float):
    """Находит строку секции: сначала по цене из названия, затем по порогу количества."""
    sections = dept_positions.get("Секции", [])
    if not sections or price_hint is None:
        return None
    candidates = [p for p in sections if str(price_hint) in p.name]
    return pick_by_threshold(candidates, count)


def build_counts_by_position(
    services: pd.DataFrame,
    sections: pd.DataFrame,
    nomenclature: dict,
) -> tuple[dict[tuple[str, str], float], list[dict]]:
    """
    Раскладывает посчитанные группы по конкретным строкам номенклатуры.

    Возвращает:
      counts  — {(ФИО, название номенклатуры): количество}
      unmatched — список групп, для которых номенклатура не нашлась
    """
    counts: dict[tuple[str, str], float] = {}
    unmatched: list[dict] = []

    for _, row in services.iterrows():
        dept_positions = nomenclature.get(row["отдел"], {})
        position = find_position(dept_positions, row["категория"], row["вариант"], row["количество"])
        if position is None:
            unmatched.append({
                "тренер": row["тренер"],
                "отдел": row["отдел"],
                "категория": row["категория"],
                "вариант": row["вариант"],
                "количество": row["количество"],
                "исходные": row["исходные"],
                "причина": "нет подходящей номенклатуры",
            })
            continue
        key = (row["тренер"], position.name)
        counts[key] = counts.get(key, 0) + row["количество"]

    for _, row in sections.iterrows():
        if not row["тренер"]:
            continue  # строка отдела без привязки к сотруднику
        dept_positions = nomenclature.get(row["отдел"], {})
        position = find_section_position(dept_positions, row["цена_ориентир"], row["количество"])
        if position is None:
            unmatched.append({
                "тренер": row["тренер"],
                "отдел": row["отдел"],
                "категория": "Секции",
                "вариант": str(row["цена_ориентир"]),
                "количество": row["количество"],
                "исходные": row["исходные"],
                "причина": "нет подходящей секции",
            })
            continue
        key = (row["тренер"], position.name)
        counts[key] = counts.get(key, 0) + row["количество"]

    return counts, unmatched

import xlrd
import re

SECTION_PRICE_ALIASES: dict[tuple[str, str], int] = {
    ("Тренажёрный зал", "Кросфит ЧК"): 550,
    ("Скалодром", "Секция скалодром не ЧК"): 550,
    ("Скалодром", "RN Секция скалодром не ЧК"): 550,
    ("Детский фитнес (ДФ)", "Секция (Стопа+спина) не ЧК 12."): 400,
    ("Детский фитнес (ДФ)", "Секция (Гимнастика) не ЧК 12."): 400,
    ("Восточные единоборства (ВЕ)", "Секция (Грэпплинг) не ЧК_12"): 350,
}

EXCLUDED_SECTION_NAMES = {"Пробное посещение секции"}

DEPT_ALIASES = {
    "Тренажерный зал": "Тренажёрный зал",
    "Тренажёрный зал": "Тренажёрный зал",
    "Групповые программы": "Групповые программы (ГП)",
    "Восточные единоборства": "Восточные единоборства (ВЕ)",
    "Водные программы": "Водные программы (ВП)",
    "Скалодром": "Скалодром",
    "Футбол": "Футбол",
    "Детский фитнес": "Детский фитнес (ДФ)",
    "Массаж": "Массаж",
    "Фитнес-тестирование": "Фитнес-тестирование",
    "Фитнес-директор": "Фитнес-директор",
}


def section_price_options(nomenclature: dict, dept: str) -> list[int]:
    entries = nomenclature.get(dept, {}).get("Секции", [])
    prices = set()
    for position in entries:
        m = re.search(r"(\d{3,4})", position.name)
        if m:
            prices.add(int(m.group(1)))
    return sorted(prices)


def match_section_price(dept: str, raw_name: str, available: list[int]) -> int | None:
    alias = SECTION_PRICE_ALIASES.get((dept, raw_name))
    if alias is not None:
        return alias
    m = re.search(r"(\d{3,4})", raw_name)
    if not m or not available:
        return None
    raw_price = int(m.group(1))
    return min(available, key=lambda p: abs(p - raw_price))  # ближайшая цена, вверх или вниз


def count_sections(source_path: Path, trainers: dict, nomenclature: dict) -> pd.DataFrame:
    wb = xlrd.open_workbook(source_path)
    ws = wb.sheet_by_index(0)

    records = []
    current_dept = None
    current_trainer = None

    for r in range(8, ws.nrows):
        name = ws.cell_value(r, 0)
        if not isinstance(name, str) or name.strip() == "":
            continue
        name = name.strip()

        if name in DEPT_ALIASES:
            current_dept = DEPT_ALIASES[name]
            current_trainer = None
            continue

        if name in trainers:
            current_trainer = name
            continue

        if name in EXCLUDED_SECTION_NAMES:
            continue

        low = name.lower()
        if "секци" not in low and "кросфит" not in low:
            continue  # не секция — пропускаем (это блоки ПТ, дежурства и т.д., уже посчитаны в count_services)

        dept = trainers[current_trainer]["Отдел"] if current_trainer else current_dept
        if dept is None:
            continue

        count = ws.cell_value(r, 13)  # "Продажи с учетом возврата" -> Количество
        if not isinstance(count, (int, float)):
            continue

        available = section_price_options(nomenclature, dept)
        matched_price = match_section_price(dept, name, available)

        records.append({
            "тренер": current_trainer,
            "отдел": dept,
            "категория": "Секции",
            "цена_ориентир": matched_price,
            "количество": count,
            "исходное": name,
        })

    df = pd.DataFrame(records)
    # dropna=False — иначе строки без распознанной цены молча исчезнут из результата
    return df.groupby(
        ["тренер", "отдел", "категория", "цена_ориентир"], as_index=False, dropna=False
    ).agg(
        количество=("количество", "sum"),
        исходные=("исходное", join_unique),
    )