import config
import processor
import writer
from pprint import pprint
base_dir = config.get_base_dir()
input_dir = base_dir / "input"
config_path = input_dir / "config.xlsx"

filenames = config.read_filenames(config_path)
paths = config.resolve_source_paths(input_dir, filenames)

trainers = config.read_trainers(config_path)
nomenclature = config.read_nomenclature(config_path)

services, unknown_employees = processor.count_services(input_dir / filenames[0], trainers)
sections = processor.count_sections(input_dir / filenames[1], trainers, nomenclature)

counts, unmatched = processor.build_counts_by_position(services, sections, nomenclature)

output_path = base_dir / "output" / "Сводная_таблица.xlsx"
writer.write_summary(output_path, trainers, nomenclature, counts, unmatched, unknown_employees)

print(f"Готово: {output_path}")
print(f"Разнесено позиций: {len(counts)}, не разнесено групп: {len(unmatched)}")
#pprint(unmatched)
if unknown_employees:
    print("В отчёте есть сотрудники, которых нет в листе «Тренеры» — их услуги не посчитаны:")
    for name in unknown_employees:
        print(f"   - {name}")
