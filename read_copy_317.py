"""Load Copy of 3.17签入时间.xlsx, optional calendar-day filter, half-hour bin counts."""

from __future__ import annotations

import argparse
from collections.abc import Iterator
from datetime import date, datetime
from pathlib import Path

import pandas as pd

EXCEL_NAME = "Copy of 3.17签入时间.xlsx"
TIME_COL = "操作时间"
# 操作时间 in sheet: "HH:MM:SS DD/MM/YYYY"
TIME_FMT = "%H:%M:%S %d/%m/%Y"
# 用户输入的日历日，与表格日期部分一致
CALENDAR_DATE_FMT = "%d/%m/%Y"
DEFAULT_DATE_STR = "18/03/2026"


def load_df(path: Path) -> pd.DataFrame:
    if not path.is_file():
        raise FileNotFoundError(f"Missing file: {path}")
    return pd.read_excel(path)


def parse_calendar_date(s: str) -> date:
    """Parse '18/03/2026' style (DD/MM/YYYY) to a date."""
    return datetime.strptime(s.strip(), CALENDAR_DATE_FMT).date()


def operation_datetimes(df: pd.DataFrame, time_col: str = TIME_COL) -> pd.Series:
    return pd.to_datetime(df[time_col], format=TIME_FMT, errors="coerce")


def filter_by_calendar_day(df: pd.DataFrame, day: date, time_col: str = TIME_COL) -> pd.DataFrame:
    """只保留 操作时间 里日历日等于 day 的行。"""
    dt = operation_datetimes(df, time_col)
    mask = dt.dt.date == day
    return df.loc[mask].copy()


def calendar_dates_in_df(df: pd.DataFrame, time_col: str = TIME_COL) -> list[date]:
    """表中 操作时间 能解析出的所有日历日，升序。"""
    dt = operation_datetimes(df, time_col)
    return sorted({d for d in dt.dropna().dt.date.unique()})


def half_hour_bin_label(bin_index: int) -> str:
    """bin_index 0..47 -> '00:00-00:30' .. '23:30-24:00'."""
    start_m = bin_index * 30
    end_m = min((bin_index + 1) * 30, 24 * 60)
    sh, sm = divmod(start_m, 60)
    if end_m >= 24 * 60:
        return f"{sh:02d}:{sm:02d}-24:00"
    eh, em = divmod(end_m, 60)
    return f"{sh:02d}:{sm:02d}-{eh:02d}:{em:02d}"


def half_hour_bin_indices(df: pd.DataFrame, time_col: str = TIME_COL) -> pd.Series:
    """每行对应的半小时区间编号 0..47（与 half_hour_bin_counts 规则一致）。"""
    dt = operation_datetimes(df, time_col)
    n_bad = int(dt.isna().sum())
    if n_bad:
        raise ValueError(f"{time_col} 有 {n_bad} 行无法解析为时间")
    minutes = dt.dt.hour * 60 + dt.dt.minute
    return (minutes // 30).clip(0, 47)


def assign_half_hour_bins(
    df: pd.DataFrame,
    time_col: str = TIME_COL,
    label_col: str = "半小时区间",
    *,
    include_bin_index: bool = False,
) -> pd.DataFrame:
    """给每行打上半小时区间标签；可选附带 _half_hour_bin_idx（0..47）便于排序 / 筛选。"""
    bin_idx = half_hour_bin_indices(df, time_col)
    out = df.copy()
    out[label_col] = bin_idx.map(half_hour_bin_label)
    if include_bin_index:
        out["_half_hour_bin_idx"] = bin_idx.to_numpy()
    return out


def iter_half_hour_bins(
    df: pd.DataFrame,
    time_col: str = TIME_COL,
    *,
    skip_empty: bool = True,
) -> Iterator[tuple[str, pd.DataFrame]]:
    """按时间顺序产出 (区间标签, 该区间内的行)。默认跳过没有数据的区间。"""
    b = assign_half_hour_bins(df, time_col, include_bin_index=True)
    for i in range(48):
        sub = b.loc[b["_half_hour_bin_idx"] == i].drop(columns=["_half_hour_bin_idx"])
        if skip_empty and sub.empty:
            continue
        yield half_hour_bin_label(i), sub


def read_date_cli_or_prompt(cli_date: str | None) -> tuple[str, date]:
    """若命令行传入 --date 则用之；否则交互输入（回车用默认）。"""
    if cli_date is not None:
        s = cli_date.strip()
        try:
            return s, parse_calendar_date(s)
        except ValueError as e:
            raise SystemExit(
                f"日期格式应为 DD/MM/YYYY，例如 18/03/2026。解析失败: {cli_date!r}"
            ) from e

    while True:
        raw = input(
            f"请输入要统计的日历日 (DD/MM/YYYY)，直接回车默认 {DEFAULT_DATE_STR}: "
        ).strip()
        s = raw or DEFAULT_DATE_STR
        try:
            return s, parse_calendar_date(s)
        except ValueError:
            print(
                f"格式不对，请用 DD/MM/YYYY，例如 18/03/2026。您输入的是: {raw!r}"
            )


def half_hour_bin_counts(df: pd.DataFrame, time_col: str = TIME_COL) -> pd.DataFrame:
    """按 0:00–24:00 每半小时一个区间统计行数；区间 [开始, 结束)。"""
    bin_idx = half_hour_bin_indices(df, time_col)
    counts = bin_idx.value_counts().reindex(range(48), fill_value=0).astype(int)
    return pd.DataFrame(
        {
            "半小时区间": [half_hour_bin_label(i) for i in range(48)],
            "行数": counts.values,
        }
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="签入表按日历日 + 半小时区间统计行数")
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        metavar="DD/MM/YYYY",
        help="非交互：直接指定日历日；不传则在终端询问",
    )
    args = parser.parse_args()

    date_str, target_day = read_date_cli_or_prompt(args.date)
    print()

    base = Path(__file__).resolve().parent
    path = base / EXCEL_NAME

    df_all = load_df(path)
    df_day = filter_by_calendar_day(df_all, target_day)

    print("全表行数:", len(df_all))
    print(f"选定日历日 {date_str}（{target_day.isoformat()}）行数:", len(df_day))
    print()
    if df_day.empty:
        dt_all = operation_datetimes(df_all)
        avail = sorted({d.isoformat() for d in dt_all.dropna().dt.date.unique()})
        raise SystemExit(
            "该日无数据。表中出现的日历日（ISO）: " + (", ".join(avail) if avail else "（无有效时间）")
        )

    print(df_day.head().to_string())
    print()
    print(
        f"按半小时区间统计行数（仅 {date_str}，0:00–24:00，每档 [开始, 结束)）:"
    )
    print()
    print(half_hour_bin_counts(df_day).to_string(index=False))


if __name__ == "__main__":
    main()
