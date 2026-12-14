import openpyxl
import pandas as pd
from openpyxl.utils import column_index_from_string
from pathlib import Path


def read_excel_data(
    file_path: str,
    id_column: str,
    name_column: str,
    category_range: list[str],
    sheet_name: str,
    header_row: int = 1
) -> tuple[pd.DataFrame, dict]:

    data = pd.read_excel(
        file_path,
        sheet_name=sheet_name,
        usecols=f"{id_column},{name_column}",
        header=header_row - 1,
        dtype=object,
        keep_default_na=False
    )

    data.columns = ["id", "name"]

    data = data.replace(r"^\s*$", pd.NA, regex=True)
    data = data.dropna(how="all")
    data = data.set_index("id")

    data[["category1", "category2", "category3", "category4"]] = None

    metadata = {
        "source_path": Path(file_path).resolve(),
        "sheet_name": sheet_name,
        "header_row": header_row,
        "id_column": column_index_from_string(id_column),
        "category_columns": [
            column_index_from_string(column)
            for column in category_range
        ],
        "category_headers": [
            "ГРУППА",
            "ПОДГРУППА",
            "КАТЕГОРИЯ",
            "ПОДКАТЕГОРИЯ"
        ]
    }

    return data, metadata


def save_excel_data(
    data: pd.DataFrame,
    metadata: dict,
    output_path: str
) -> None:

    if metadata["source_path"] == Path(output_path).resolve():
        raise ValueError("Нельзя перезаписывать исходный файл")

    wb = openpyxl.load_workbook(metadata["source_path"])
    sheet = wb[metadata["sheet_name"]]

    for column, header in zip(
        metadata["category_columns"],
        metadata["category_headers"]
    ):
        sheet.cell(row=metadata["header_row"], column=column).value = header

    for row in range(metadata["header_row"] + 1, sheet.max_row + 1):

        product_id = sheet.cell(
            row=row,
            column=metadata["id_column"]
        ).value

        if product_id is None or (
            isinstance(product_id, str) and not product_id.strip()
        ):
            continue

        categories = data.loc[
            product_id,
            ["category1", "category2", "category3", "category4"]
        ]

        for column, category in zip(
            metadata["category_columns"],
            categories
        ):
            sheet.cell(row=row, column=column).value = category

    wb.save(output_path)
    wb.close()
