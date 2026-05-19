import pandas as pd


def cut_df_by_hours(
    df: pd.DataFrame,
    hours: float,
    datetime_col: str = "datetime"
) -> pd.DataFrame:
    """
    Cắt DataFrame theo số giờ đầu tiên.

    Ví dụ:
    -------
    hours=10
    -> lấy dữ liệu từ thời điểm đầu tiên đến +10 giờ

    Parameters
    ----------
    df : pd.DataFrame
        DataFrame gốc

    hours : float
        Số giờ muốn lấy

    datetime_col : str
        Tên cột thời gian

    Returns
    -------
    pd.DataFrame
        DataFrame đã cắt
    """

    if df.empty:
        return df.copy()

    df_new = df.copy()

    # ===== CHUẨN HÓA THỜI GIAN =====
    if datetime_col in df_new.columns:
        df_new[datetime_col] = pd.to_datetime(
            df_new[datetime_col],
            errors="coerce"
        )

        df_new = df_new.dropna(subset=[datetime_col])

        start_time = df_new[datetime_col].min()
        end_time = start_time + pd.Timedelta(hours=hours)

        df_new = df_new[
            (df_new[datetime_col] >= start_time) &
            (df_new[datetime_col] <= end_time)
        ]

    elif isinstance(df_new.index, pd.DatetimeIndex):

        start_time = df_new.index.min()
        end_time = start_time + pd.Timedelta(hours=hours)

        df_new = df_new[
            (df_new.index >= start_time) &
            (df_new.index <= end_time)
        ]

    else:
        raise ValueError(
            f"Không tìm thấy cột '{datetime_col}' "
            "hoặc DatetimeIndex"
        )

    return df_new.reset_index(drop=True)