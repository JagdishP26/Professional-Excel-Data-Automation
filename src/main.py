import pandas as pd
from typing import Dict, List, Tuple
from sheet_spec import SheetSpec
import argparse

# ---------------- CONFIG ----------------
DEFAULT_INPUT_FILE = "data/Detail_Requests_Tracker_Latest.xlsx"
OUTPUT_SHEET = "Master Steels Detail Data"

SHEET_SPECS: List[SheetSpec] = [
    SheetSpec(sheet_name="IndiaBluebeam Server", start_row=8, detail_id_col="C", file_name_col="D", page_no_col="E"),
    SheetSpec(sheet_name="All_Requests", start_row=8, detail_id_col="C", file_name_col="D", page_no_col="E"),
    SheetSpec(sheet_name="OLD DOC TO  10.3", start_row=3, detail_id_col="E", file_name_col="G", page_no_col="H"),
    SheetSpec(sheet_name="SC- 109-3149-591", start_row=5, detail_id_col="C", file_name_col="D", page_no_col="E"),
    SheetSpec(sheet_name="ANSHIL PRATHAMESH", start_row=2, detail_id_col="C", file_name_col="D", page_no_col="E"),
]
# ----------------------------------------

RawData = Dict[str, List[Tuple[object, object]]]

def normalize_file_page(file_name, page_no):
    # Normalize file name
    file = "" if pd.isna(file_name) else str(file_name).strip()

    # Normalize page number → int or None
    if pd.isna(page_no):
        page = None
    else:
        try:
            page = int(float(page_no))
        except (ValueError, TypeError):
            page = None

    return file, page

def read_sheet_raw_data(input_file: str, spec: SheetSpec):
    try:
        df = pd.read_excel(input_file, sheet_name=spec.sheet_name, header=None)
    except Exception as exc:
        raise RuntimeError(f"Error reading sheet '{spec.sheet_name}': {exc}") from exc

    start_row_idx, detail_col_idx, file_col_idx, page_col_idx = spec.to_indices()

    rows = []
    for _, row in df.iloc[start_row_idx:].iterrows():
        detail_id = row.iloc[detail_col_idx]
        file_name = row.iloc[file_col_idx]
        page_no = row.iloc[page_col_idx]

        if pd.isna(detail_id):
            continue

        file_name, page_no = normalize_file_page(file_name, page_no)
        if not file_name and not page_no:
            continue

        rows.append((detail_id, file_name, page_no))

    return rows


def get_all_raw_data(specs: List[SheetSpec], input_file: str):
    combined = {}  # detail_id -> set[(file, page)]

    for spec in specs:
        try:
            rows = read_sheet_raw_data(input_file, spec)
            print(f"✅ Processed '{spec.sheet_name}'")
        except Exception as exc:
            print(f"❌ Error processing '{spec.sheet_name}': {exc}")
            continue

        for detail_id, file_name, page_no in rows:
            combined.setdefault(detail_id, set()).add((file_name, page_no))

    return combined


def build_output_dataframe(raw_data: RawData) -> pd.DataFrame:
    output_rows: List[Dict[str, object]] = []
    max_files = 0

    for detail_id, entries in raw_data.items():
        row_data: Dict[str, object] = {"Detail ID": detail_id}

        for i, (file_name, page_no) in enumerate(entries, start=1):
            row_data[f"File Name {i}"] = file_name
            row_data[f"Page No {i}"] = page_no

        max_files = max(max_files, len(entries))
        output_rows.append(row_data)

    columns = ["Detail ID"]
    for i in range(1, max_files + 1):
        columns.extend([f"File Name {i}", f"Page No {i}"])

    return pd.DataFrame(output_rows, columns=columns)


def write_output_excel(output_file: str, sheet_name: str, df: pd.DataFrame) -> None:
    with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)


def main(input_file: str) -> None:
    all_raw_data = get_all_raw_data(SHEET_SPECS, input_file)
    combined_df = build_output_dataframe(all_raw_data)

    write_output_excel(input_file, OUTPUT_SHEET, combined_df)

    print(f"✅ Combined {len(combined_df)} total records into '{OUTPUT_SHEET}'")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Process Excel sheets and combine data.")
    parser.add_argument("input_file", nargs="?", default=DEFAULT_INPUT_FILE, help="Path to the input Excel file")
    args = parser.parse_args()
    main(args.input_file)
