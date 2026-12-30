import sys
from pathlib import Path
from typing import NamedTuple
import pandas as pd

def get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        # Запущено как .exe (PyInstaller)
        return Path(sys.executable).parent
    else:
        # Запущено как обычный .py скрипт
        return Path(__file__).parent

def read_filenames(config_path: Path, sheet_name: str = "Название входных файлов") -> list[str]:
    df = pd.read_excel(config_path, sheet_name=sheet_name, header=None)
    return df[0].dropna().astype(str).str.strip().tolist()

def resolve_source_paths(base_dir: Path, filenames: list[str]) -> list[Path]:
    paths = []
    for name in filenames:
        p = base_dir / name
        if not p.exists():
            raise FileNotFoundError(f"Файл не найден: {p}")
        paths.append(p)
    return paths

def read_trainers(config_path: Path, sheet_name: str = "Тренеры") -> dict[str, dict[str, str]]:
    df = pd.read_excel(config_path, sheet_name=sheet_name, header=2)  # заголовки на 3-й строке (индекс 2)
    df = df.dropna(subset=["ФИО", "Отдел"])  # отсекаем итоговые/пустые строки в конце

    trainers = {}
    for _, row in df.iterrows():
        trainers[row["ФИО"]] = {
            "Отдел": row["Отдел"],
            "Должность": row["Должность"],
        }
    return trainers

class Position(NamedTuple):
    """Одна строка номенклатуры: название, цена и границы количества услуг для тарифа."""
    name: str
    price: float | str | None
    min_count: int | None  # "Порог от", включительно; None = без нижней границы
    max_count: int | None  # "Порог до", включительно; None = без верхней границы


def read_nomenclature(config_path: Path, sheet_name: str = "Номенклатура") -> dict[str, dict[str, list[Position]]]:
    df = pd.read_excel(config_path, sheet_name=sheet_name, header=3)
    df = df.dropna(subset=["Отдел", "Номенклатура"])  # отсекаем пустые/итоговые строки в конце

    nomenclature: dict[str, dict[str, list[Position]]] = {}
    for _, row in df.iterrows():
        dept = row["Отдел"]
        category = row["Категория"]
        if pd.isna(category):
            category = "Безназвания"

        name = row["Номенклатура"]
        price = row["Цена, сомони"]
        price = None if pd.isna(price) else price

        min_count = row["Порог от"]
        min_count = None if pd.isna(min_count) else int(min_count)
        max_count = row["Порог до"]
        max_count = None if pd.isna(max_count) else int(max_count)

        position = Position(name, price, min_count, max_count)
        nomenclature.setdefault(dept, {}).setdefault(category, []).append(position)

    return nomenclature
