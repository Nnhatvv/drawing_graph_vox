import pandas as pd
import os
from typing import Dict, List, Optional


class CSVExcelGrouper:
    """
    Scan tất cả file CSV/Excel trong thư mục, tự động phân nhóm cột theo tên,
    tạo file Excel output với mỗi nhóm 1 sheet + sheet Group tổng hợp.

    Không phụ thuộc số lượng file đầu vào — 1 file, 2 file, hay 10 file đều chạy được.
    """

    def __init__(
        self,
        input_dir: str,
        output_excel: str,
        column_groups: Dict[str, List[str]],
        time_col: str = "Time",
    ):
        self.input_dir = input_dir
        self.output_excel = output_excel
        self.column_groups = column_groups
        self.time_col = time_col

    # --------------------------------------------------
    def _read_file(self, path: str) -> Optional[pd.DataFrame]:
        """Đọc CSV hoặc Excel, trả về DataFrame hoặc None nếu lỗi."""
        try:
            if path.lower().endswith(".csv"):
                return pd.read_excel(path)
            return pd.read_excel(path)
        except Exception as e:
            print(f"[WARN] Không đọc được {path}: {e}")
            return None

    # --------------------------------------------------
    def _collect_all_data(self) -> pd.DataFrame:
        """
        Đọc tất cả file trong input_dir, gom thành 1 DataFrame duy nhất.
        Các cột trùng tên được merge tự động theo time_col.
        """
        frames: List[pd.DataFrame] = []

        for file in sorted(os.listdir(self.input_dir)):
            if not file.lower().endswith((".csv", ".xls", ".xlsx")):
                continue

            path = os.path.join(self.input_dir, file)
            df = self._read_file(path)

            if df is None or self.time_col not in df.columns:
                print(f"[SKIP] {file}: không có cột '{self.time_col}'")
                continue

            df[self.time_col] = pd.to_datetime(df[self.time_col], errors="coerce")
            df = df.dropna(subset=[self.time_col])
            frames.append(df)
            print(f"[OK] Đọc {file}: {len(df)} dòng, cột = {list(df.columns)}")

        if not frames:
            raise ValueError(f"Không tìm thấy file hợp lệ trong '{self.input_dir}'")

        # Merge tất cả frame theo time_col (outer join)
        combined = frames[0]
        for df in frames[1:]:
            combined = pd.merge(combined, df, on=self.time_col, how="outer", suffixes=("", "_dup"))
            # Xóa cột trùng (_dup) nếu có
            dup_cols = [c for c in combined.columns if c.endswith("_dup")]
            combined.drop(columns=dup_cols, inplace=True)

        combined.sort_values(self.time_col, inplace=True)
        combined.reset_index(drop=True, inplace=True)
        return combined

    # --------------------------------------------------
    def build_base_excel(self, combined: pd.DataFrame):
        """
        Tạo file Excel với mỗi nhóm 1 sheet, dựa trên column_groups.
        Tự động tìm cột tồn tại trong combined — bỏ qua cột không có.
        """
        with pd.ExcelWriter(self.output_excel, engine="openpyxl") as writer:
            for sheet_name, cols in self.column_groups.items():
                cols_exist = [c for c in cols if c in combined.columns]
                if not cols_exist:
                    print(f"[SKIP] Nhóm '{sheet_name}': không tìm thấy cột nào trong data")
                    continue

                df_sheet = combined[[self.time_col] + cols_exist].copy()
                df_sheet.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"[SHEET] '{sheet_name}': {cols_exist}")

        print(f"[DONE] Đã tạo: {self.output_excel}")

    # --------------------------------------------------
    def create_group_sheet(self, combined: pd.DataFrame, freq: str = "1min"):
        """
        Tạo sheet Group: timeline đều theo freq, merge tất cả nhóm vào.
        """
        all_group_cols = [c for cols in self.column_groups.values() for c in cols]
        group_cols_exist = [c for c in all_group_cols if c in combined.columns]

        start = combined[self.time_col].min()
        end = combined[self.time_col].max()
        timeline = pd.date_range(start=start, end=end, freq=freq)

        df_group = pd.DataFrame({self.time_col: timeline})
        df_group = df_group.merge(
            combined[[self.time_col] + group_cols_exist],
            on=self.time_col,
            how="left"
        )

        with pd.ExcelWriter(
            self.output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace"
        ) as writer:
            df_group.to_excel(writer, sheet_name="Group", index=False)

        print(f"[GROUP] {len(df_group)} dòng, cột: {list(df_group.columns)}")
        return df_group

    # --------------------------------------------------
    def map_states(
        self,
        door_map: Dict[str, int] = None,
        switch_map: Dict[str, int] = None,
    ):
        """Chuẩn hóa trạng thái text -> số trong sheet Group."""
        door_map = door_map or {"opened": 8, "closed": 0, "open": 8, "close": 0}
        switch_map = switch_map or {"on": 1, "off": 0}

        df = pd.read_excel(self.output_excel, sheet_name="Group")

        for col in df.columns:
            if col == self.time_col:
                continue
            series = df[col].astype(str).str.strip().str.lower()
            if series.isin(door_map).any():
                df[col] = series.map(door_map)
            elif series.isin(switch_map).any():
                df[col] = series.map(switch_map)

        with pd.ExcelWriter(
            self.output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace"
        ) as writer:
            df.to_excel(writer, sheet_name="Group", index=False)

    # --------------------------------------------------
    def reorder_group_first(self):
        """Đưa sheet Group lên đầu danh sách sheet."""
        xls = pd.ExcelFile(self.output_excel)
        sheets = {n: xls.parse(n) for n in xls.sheet_names}

        if "Group" not in sheets:
            raise ValueError("Sheet 'Group' không tồn tại")

        with pd.ExcelWriter(self.output_excel, engine="openpyxl", mode="w") as writer:
            sheets["Group"].to_excel(writer, sheet_name="Group", index=False)
            for name, df in sheets.items():
                if name != "Group":
                    df.to_excel(writer, sheet_name=name, index=False)

    # --------------------------------------------------
    def run_all(self, freq: str = "1min"):
        """Pipeline đầy đủ: đọc → gom → tạo sheet → chuẩn hóa → sắp xếp."""
        print("=== Bước 1: Thu thập dữ liệu từ tất cả file ===")
        combined = self._collect_all_data()

        print("\n=== Bước 2: Tạo file Excel theo nhóm ===")
        self.build_base_excel(combined)

        print("\n=== Bước 3: Tạo sheet Group ===")
        self.create_group_sheet(combined, freq=freq)

        print("\n=== Bước 4: Chuẩn hóa trạng thái ===")
        self.map_states()

        print("\n=== Bước 5: Đưa sheet Group lên đầu ===")
        self.reorder_group_first()

        print(f"\n✅ Hoàn tất! Output: {self.output_excel}")


# --------------------------------------------------
# Ví dụ sử dụng
# --------------------------------------------------
if __name__ == "__main__":
    grouper = CSVExcelGrouper(
        input_dir="./data",
        output_excel="./output.xlsx",
        column_groups={
            "Temperature": ["Temp_1", "Temp_2", "Temp_3"],
            "Door":        ["Door_1", "Door_2"],
            "Switch":      ["Switch_1", "Switch_2"],
            "Power":       ["Power_kW", "Power_kWh"],
        },
        time_col="Time",
    )
    grouper.run_all(freq="1min")
