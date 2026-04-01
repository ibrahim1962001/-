"""
أداة تصنيف أكواد مواقع المخزن — Streamlit + Pandas
"""

from __future__ import annotations

import io
import re
from typing import Iterable

import pandas as pd
import streamlit as st

GROUND_LEVEL_SUFFIX = frozenset("ABC")
HIGH_LEVEL_SUFFIX = frozenset("DEFGHIJ")


def find_location_column(df: pd.DataFrame) -> str:
    for col in df.columns:
        if isinstance(col, str) and "location" in col.strip().lower():
            return col
    return str(df.columns[0])


def normalize_code(value: object) -> str | None:
    if pd.isna(value):
        return None
    s = str(value).strip()
    return s if s else None


def classify_location(code: str) -> str | None:
    """
    يُرجع أحد: rooms, ground_section, ground_levels, high_levels
    أو None إن لم يطابق أي قاعدة.
    """
    c = code.strip()
    upper = c.upper()

    # غرف: يبدأ بـ AC
    if upper.startswith("AC"):
        return "rooms"

    # جراوند: كود ثابت Ground10 (أي حالة أحرف)
    if upper == "GROUND10":
        return "ground_section"

    # جراوند: رقم ثم G مباشرة في البداية (مثل 26G-23)
    if re.match(r"^\d+G", c, re.IGNORECASE):
        return "ground_section"

    parts = c.split("-")
    if len(parts) >= 4:
        fourth = parts[3].strip()
        if fourth:
            first = fourth[0].upper()
            if first in GROUND_LEVEL_SUFFIX:
                return "ground_levels"
            if first in HIGH_LEVEL_SUFFIX:
                return "high_levels"

    return None


def classify_series(values: Iterable[object]) -> dict[str, list[str]]:
    buckets: dict[str, list[str]] = {
        "ground_levels": [],
        "high_levels": [],
        "ground_section": [],
        "rooms": [],
    }
    seen: set[str] = set()

    for raw in values:
        code = normalize_code(raw)
        if code is None:
            continue
        if code in seen:
            continue
        seen.add(code)

        cat = classify_location(code)
        if cat is not None:
            buckets[cat].append(code)

    for k in buckets:
        buckets[k].sort()

    return buckets


def dataframe_to_excel_bytes(series_or_df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        series_or_df.to_excel(writer, index=False, sheet_name="Locations")
    buf.seek(0)
    return buf.getvalue()


def main() -> None:
    st.set_page_config(
        page_title="تصنيف مواقع المخزن",
        page_icon="📦",
        layout="wide",
    )

    st.markdown(
        """
        <style>
        .block-container { padding-top: 1.2rem; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.title("📦 تصنيف أكواد مواقع المخزن")
    st.caption("رفع ملف Excel (.xlsx) أو CSV — يتم استخراج عمود الموقع تلقائياً.")

    uploaded = st.file_uploader(
        "اختر ملف البيانات",
        type=["xlsx", "csv"],
        help="يُفضّل Excel الحديث (.xlsx) مع تثبيت openpyxl",
    )

    if not uploaded:
        st.info("ارفع ملفاً لبدء المعالجة.")
        return

    try:
        name = uploaded.name.lower()
        if name.endswith(".csv"):
            raw = uploaded.read()
            df = None
            for enc in ("utf-8-sig", "utf-8", "cp1256"):
                try:
                    df = pd.read_csv(io.BytesIO(raw), encoding=enc)
                    break
                except UnicodeDecodeError:
                    continue
            if df is None:
                st.error("تعذّر فك ترميز ملف CSV. جرّب حفظه كـ UTF-8.")
                return
        else:
            df = pd.read_excel(uploaded, engine="openpyxl")
    except Exception as e:
        st.error(f"تعذّر قراءة الملف: {e}")
        return

    if df.empty:
        st.warning("الملف فارغ.")
        return

    loc_col = find_location_column(df)
    st.success(f"عمود المواقع المستخدم: **{loc_col}**")

    buckets = classify_series(df[loc_col])

    labels = {
        "ground_levels": "الأرضي (Ground Levels)",
        "high_levels": "العالي (High Levels)",
        "ground_section": "الجراوند (Ground Section)",
        "rooms": "الغرف (Rooms)",
    }

    total_classified_unique = sum(len(v) for v in buckets.values())
    st.metric("عدد الأكواد المصنّفة (فريدة)", total_classified_unique)

    cols = st.columns(2)
    order = ["ground_levels", "high_levels", "ground_section", "rooms"]

    for i, key in enumerate(order):
        with cols[i % 2]:
            st.subheader(labels[key])
            text = ", ".join(buckets[key])
            st.text_area(
                f"قائمة {labels[key]}",
                value=text,
                height=220,
                key=f"ta_{key}",
                label_visibility="collapsed",
            )
            excel_bytes = dataframe_to_excel_bytes(
                pd.DataFrame({loc_col: buckets[key]})
            )
            st.download_button(
                label=f"⬇ تحميل {labels[key]}",
                data=excel_bytes,
                file_name=f"{key}_locations.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_{key}",
            )

    unclassified_raw: list[str] = []
    for x in df[loc_col]:
        nc = normalize_code(x)
        if nc is None:
            continue
        if classify_location(nc) is None:
            unclassified_raw.append(nc)
    unq = sorted(set(unclassified_raw))
    if unq:
        with st.expander(f"أكواد لم تُصنَّف ({len(unq)} فريدة)", expanded=False):
            st.text(", ".join(unq))


if __name__ == "__main__":
    main()
