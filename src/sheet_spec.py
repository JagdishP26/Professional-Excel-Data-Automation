from dataclasses import dataclass

@dataclass(frozen=True)
class SheetSpec:
    sheet_name: str
    start_row: int  # 1-based Excel row, e.g., 2
    detail_id_col: str  # Excel column letter, e.g., "C"
    file_name_col: str
    page_no_col: str

    def to_indices(self) -> tuple[int, int, int, int]:
        """Convert Excel-style row and columns to 0-based indices."""
        start_row_idx = self.start_row - 1  # 1-based to 0-based
        detail_col_idx = ord(self.detail_id_col.upper()) - ord('A')
        file_col_idx = ord(self.file_name_col.upper()) - ord('A')
        page_col_idx = ord(self.page_no_col.upper()) - ord('A')
        return start_row_idx, detail_col_idx, file_col_idx, page_col_idx