"""Streamlit：上传签入 Excel → 仅 EWR.H → 选日期 → 半小时条形图 + 分时段明细表。"""

from __future__ import annotations

from datetime import date, datetime
from io import BytesIO

import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st

from read_copy_317 import (
    CALENDAR_DATE_FMT,
    TIME_COL,
    assign_half_hour_bins,
    calendar_dates_in_df,
    filter_by_calendar_day,
    half_hour_bin_counts,
    half_hour_bin_label,
)

REQUIRED_COLS = {"操作时间", "操作机构"}
EWR_CODE = "EWR.H"
ALL_BINS = [half_hour_bin_label(i) for i in range(48)]


def _setup_matplotlib_fonts() -> None:
    plt.rcParams["font.sans-serif"] = [
        "PingFang SC",
        "Heiti SC",
        "Songti SC",
        "Arial Unicode MS",
        "DejaVu Sans",
    ]
    plt.rcParams["axes.unicode_minus"] = False


def _format_dmy(d: date) -> str:
    return d.strftime(CALENDAR_DATE_FMT)


def _parse_dmy(s: str) -> date:
    return datetime.strptime(s.strip(), CALENDAR_DATE_FMT).date()


def _bar_chart(counts: pd.DataFrame, title: str, *, horizontal: bool) -> None:
    """horizontal=True：横向条形，左侧时段文字不挤；柱端显示行数。竖向时柱顶标注。"""
    _setup_matplotlib_fonts()
    n = len(counts)
    vals = counts["行数"].astype(int).tolist()
    labels = counts["半小时区间"].tolist()
    # 0 不标数字，避免与坐标轴挤在一起；非 0 标在柱外
    text_labels = [str(v) if v > 0 else "" for v in vals]

    if horizontal:
        # 行高约 0.28 inch/档，48 档可滚动查看，比竖向挤 48 个横排标签更省力
        fig_h = max(7.0, n * 0.28)
        fig, ax = plt.subplots(figsize=(10, fig_h))
        y = range(n)
        bars = ax.barh(
            list(y), vals, height=0.82, color="steelblue", align="center", zorder=2
        )
        ax.set_yticks(list(y))
        ax.set_yticklabels(labels, fontsize=8)
        ax.invert_yaxis()
        ax.set_xlabel("操作量 (行数)")
        ax.set_ylabel("半小时区间")
        ax.set_title(title)
        xmax = max(vals) if vals else 0
        ax.set_xlim(0, max(xmax * 1.18, 1))
        ax.grid(axis="x", linestyle=":", alpha=0.5, zorder=0)
        ax.bar_label(bars, labels=text_labels, padding=3, fontsize=7)
    else:
        fig, ax = plt.subplots(figsize=(14, 5))
        x = range(n)
        bars = ax.bar(list(x), vals, color="steelblue", width=0.9, zorder=2)
        ax.set_xticks(list(x))
        ax.set_xticklabels(labels, rotation=90, ha="center", fontsize=7)
        ax.set_xlabel("Half an hour interval (0:00-24:00)")
        ax.set_ylabel("Operation Count")
        ax.set_title(title)
        ax.margins(x=0.005)
        ymax = max(vals) if vals else 0
        ax.set_ylim(0, max(ymax * 1.12, 1))
        ax.grid(axis="y", linestyle=":", alpha=0.5, zorder=0)
        ax.bar_label(bars, labels=text_labels, padding=2, fontsize=6)

    fig.tight_layout()
    st.pyplot(fig, use_container_width=True)
    plt.close(fig)


def main() -> None:
    st.set_page_config(page_title="签入查询 · EWR.H", layout="wide")
    st.title("签入查询（EWR.H）")
    st.caption("上传与 `Copy of 3.17签入时间` 相同结构的 xlsx：含「操作时间」「操作机构」等列。")

    uploaded = st.file_uploader("上传 Excel", type=["xlsx"])
    if uploaded is None:
        st.info("请上传 `.xlsx` 文件。")
        return

    try:
        df_raw = pd.read_excel(BytesIO(uploaded.getvalue()))
    except Exception as e:
        st.error(f"无法读取 Excel：{e}")
        return

    missing = REQUIRED_COLS - set(df_raw.columns)
    if missing:
        st.error(f"缺少必要列：{', '.join(sorted(missing))}")
        return

    org = df_raw["操作机构"].astype(str).str.strip()
    df_ewr = df_raw.loc[org == EWR_CODE].copy()
    st.metric("上传总行数", len(df_raw))
    st.metric(f"操作机构为 {EWR_CODE} 的行数", len(df_ewr))

    if df_ewr.empty:
        st.warning(f"没有「操作机构 == {EWR_CODE}」的数据。")
        return

    dates = calendar_dates_in_df(df_ewr)
    if not dates:
        st.warning(f"「{TIME_COL}」列无法解析出任何有效日期。")
        return

    options = [_format_dmy(d) for d in dates]
    default_ix = len(options) - 1
    choice = st.selectbox("选择日历日 (DD/MM/YYYY)", options=options, index=default_ix)
    selected = _parse_dmy(choice)

    df_day = filter_by_calendar_day(df_ewr, selected)
    if df_day.empty:
        st.warning("该日无数据。")
        return

    st.subheader("半小时操作量")
    counts = half_hour_bin_counts(df_day)
    title = f"Half an hour Operaiton Count · {EWR_CODE} · {selected.isoformat()}"
    chart_mode = st.radio(
        "图表展示方式",
        options=[
            "横向条形图（推荐：左侧时段、柱右显示数量）",
            "竖向条形图（柱顶显示数量）",
        ],
        horizontal=True,
        index=1,
        help="默认竖向；横向更易读 48 个时段标签。数量为 0 的档不标数字。",
    )
    _bar_chart(counts, title, horizontal=chart_mode.startswith("横向"))

    with st.expander("各时段数值表（与上图一致，可复制）"):
        st.dataframe(
            counts.rename(columns={"行数": "操作量"}),
            use_container_width=True,
            hide_index=True,
        )

    st.subheader("分时段签入明细")
    bin_pick = st.selectbox("选择半小时区间", options=ALL_BINS, index=0)
    df_b = assign_half_hour_bins(df_day, include_bin_index=True)
    sub = df_b.loc[df_b["半小时区间"] == bin_pick].drop(
        columns=["_half_hour_bin_idx", "半小时区间"],
        errors="ignore",
    )
    st.caption(f"区间 **{bin_pick}** 共 **{len(sub)}** 行")
    st.dataframe(sub, use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
