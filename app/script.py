import os
import shutil
from openpyxl import load_workbook

FILES_FOLDER = "/data/input"
OUTPUT_FOLDER = "/data/output"


def get_excel_files(folder: str) -> list[str]:
    if not os.path.exists(folder):
        raise FileNotFoundError(f"Папка не найдена: {folder}")

    files = [
        os.path.join(folder, f)
        for f in os.listdir(folder)
        if f.endswith(".xlsx") and not f.startswith("~$")
    ]

    if not files:
        raise FileNotFoundError(f"В папке {folder} нет Excel-файлов")

    return files


def ensure_output_folder(folder: str):
    os.makedirs(folder, exist_ok=True)


def is_number(value) -> bool:
    return isinstance(value, (int, float))


def to_number(value):
    return value if is_number(value) else 0


def copy_single_file(source_file: str, output_file: str):
    shutil.copy2(source_file, output_file)
    print(f"Скопирован без изменений: {output_file}")


def merge_numeric_cells(files: list[str], output_file: str):
    if len(files) == 1:
        copy_single_file(files[0], output_file)
        return

    wb_result = load_workbook(files[0])
    ws_result = wb_result.active

    for file in files[1:]:
        wb = load_workbook(file, data_only=True)
        ws = wb.active

        print(f"Суммируем: {file}")

        max_row = max(ws_result.max_row, ws.max_row)
        max_col = max(ws_result.max_column, ws.max_column)

        for row in range(1, max_row + 1):
            for col in range(1, max_col + 1):
                cell_result = ws_result.cell(row=row, column=col)
                cell_current = ws.cell(row=row, column=col)

                v1 = cell_result.value
                v2 = cell_current.value

                if is_number(v1) or is_number(v2):
                    cell_result.value = to_number(v1) + to_number(v2)

        wb.close()

    wb_result.save(output_file)
    wb_result.close()

    print(f"Файл сохранен: {output_file}")


def main():
    ensure_output_folder(OUTPUT_FOLDER)

    files = get_excel_files(FILES_FOLDER)

    print("Найденные файлы:")
    for f in files:
        print("-", f)

    if not files:
        raise ValueError("Нет файлов для обработки")

    merge_numeric_cells(
        files,
        os.path.join(OUTPUT_FOLDER, "result.xlsx")
    )


if __name__ == "__main__":
    main()