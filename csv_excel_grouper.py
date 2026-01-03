import pandas as pd
import os
from typing import Dict, List

class CSVExcelGrouper:
    """
    Gom nhiều file CSV / Excel thành 1 file Excel duy nhất,
    tạo sheet Group với timeline 1 phút và chuẩn hóa trạng thái.
    """

    def __init__(
        self,
        input_dir: str,
        output_excel: str,
        column_groups: Dict[str, List[str]],
        time_col: str = "Time"
    ):
        self.input_dir = input_dir
        self.output_excel = output_excel
        self.column_groups = column_groups
        self.time_col = time_col

    # --------------------------------------------------
    def _read_any_file(self, path: str):
        try:
            return pd.read_excel(path)
        except:
            return None

    # --------------------------------------------------
    def build_base_excel(self):
        """
        Tạo file Excel ban đầu, mỗi nhóm 1 sheet
        """
        sheet_used = set()
   

        with pd.ExcelWriter(self.output_excel, engine="openpyxl") as writer:
            for file in os.listdir(self.input_dir):
                if not file.lower().endswith((".xls", ".csv")):
                    continue

                path = os.path.join(self.input_dir, file)
                df = self._read_any_file(path)

                if df is None or self.time_col not in df.columns:
                    continue

                for sheet, cols in self.column_groups.items():
                    cols_exist = [self.time_col] + [c for c in cols if c in df.columns]
                    if len(cols_exist) <= 1:
                        continue

                    name = sheet
                    idx = 1
                    while name in sheet_used:
                        idx += 1
                        name = f"{sheet}_{idx}"

                    df[cols_exist].to_excel(writer, sheet_name=name, index=False)
                    sheet_used.add(name)

        return self.output_excel

    # --------------------------------------------------
    def create_group_sheet(self, freq: str = "1min"):
        """
        Tạo sheet Group với timeline đều theo sheet Temperature
        """
        xls = pd.ExcelFile(self.output_excel)

        def safe_read(name):
            return pd.read_excel(xls, name) if name in xls.sheet_names else None

        df_temp   = safe_read("Temperature")
        df_door   = safe_read("Door")
        df_switch = safe_read("Switch")
        df_power  = safe_read("Power")

        for df in [df_temp, df_door, df_switch, df_power]:
            if df is not None:
                df[self.time_col] = pd.to_datetime(df[self.time_col], errors="coerce")

        start = df_temp[self.time_col].min()
        end   = df_temp[self.time_col].max()

        timeline = pd.DataFrame({
            self.time_col: pd.date_range(start=start, end=end, freq=freq)
        })

        df_group = timeline.copy()

        for df in [df_temp, df_door, df_switch, df_power]:
            if df is not None:
                df_group = df_group.merge(df, on=self.time_col, how="left")

        with pd.ExcelWriter(
            self.output_excel,
            engine="openpyxl",
            mode="a",
            if_sheet_exists="replace"
        ) as writer:
            df_group.to_excel(writer, sheet_name="Group", index=False)

    # --------------------------------------------------
    def map_states(
        self,
        door_map: Dict[str, int] = None,
        switch_map: Dict[str, int] = None
    ):
        """
        Chuẩn hóa trạng thái chữ -> số
        """
        door_map = door_map or {"open": 1, "closed": 0}
        switch_map = switch_map or {"on": 1, "off": 0}

        df = pd.read_excel(self.output_excel, sheet_name="Group")

        for col in df.columns:
            series = (
                df[col]
                .astype(str)
                .str.strip()
                .str.lower()
            )

            if series.isin(door_map.keys()).any():
                df[col] = series.map(door_map)

            if series.isin(switch_map.keys()).any():
                df[col] = series.map(switch_map)

        with pd.ExcelWriter(
            self.output_excel,
            engine="openpyxl",
            mode="a",
            if_sheet_exists="replace"
        ) as writer:
            df.to_excel(writer, sheet_name="Group", index=False)

    # --------------------------------------------------
    def reorder_group_first(self):
        """
        Đưa sheet Group lên đầu
        """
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
    def run_all(self):
        """
        Pipeline đầy đủ
        """
        self.build_base_excel()
        self.create_group_sheet()
        self.map_states()
        self.reorder_group_first()
