import argparse
import re
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
from openpyxl.utils import get_column_letter


def normalize_column_name(name: str) -> str:
    """
    Normalize a single column name: lowercase, trim, collapse spaces.
    """
    return re.sub(r"\s+", " ", str(name).strip().lower())


def build_normalized_columns_map(df: pd.DataFrame) -> Dict[str, str]:
    """
    Build a mapping from normalized column names to original column names.
    This allows flexible lookups and preserves the original spelling for use.
    """
    mapping: Dict[str, str] = {}
    for original in df.columns:
        normalized = normalize_column_name(original)
        # Prefer the first seen original name for a normalized key
        if normalized not in mapping:
            mapping[normalized] = original
    return mapping


def find_column(
    normalized_map: Dict[str, str],
    candidates: List[str],
) -> Optional[str]:
    """
    Find the first matching original column name by trying a list of candidate
    normalized names. Returns the original column name if found, else None.
    """
    for candidate in candidates:
        key = normalize_column_name(candidate)
        if key in normalized_map:
            return normalized_map[key]
    return None


def coerce_numeric(series: pd.Series) -> pd.Series:
    """
    Convert a pandas Series to numeric values, handling common currency/formatting.
    Non-convertible values become 0.0.
    """
    # Remove any character that is not digit, minus sign, or dot
    cleaned = series.astype(str).str.replace(r"[^0-9\.\-]", "", regex=True)
    numeric = pd.to_numeric(cleaned, errors="coerce")
    return numeric.fillna(0.0)


def infer_columns(df: pd.DataFrame) -> Dict[str, Optional[str]]:
    """
    Try to infer the required columns from the dataframe using a flexible list
    of candidate names in different possible spellings.
    """
    normalized_map = build_normalized_columns_map(df)

    username_candidates = [
        "username",
        "user name",
        "user_name",
        "creator",
        "creator name",
        "affiliate",
        "affiliate username",
        "seller",
        "seller name",
        "nama",
        "nama akun",
        "akun",
        "Creator username"
    ]

    # Canonical metric names as requested (order matters)
    metrics_to_candidates: Dict[str, List[str]] = {
        "Affiliate GMV": [
            "affiliate gmv",
            "gmv affiliate",
            "aff gmv",
            "gmv (affiliate)",
        ],
        "Affiliate LIVE GMV": [
            "affiliate live gmv",
            "live gmv affiliate",
            "aff live gmv",
            "gmv live (affiliate)",
            "affiliate live g.m.v",
        ],
        "Affiliate shoppable video GMV": [
            "affiliate shoppable video gmv",
            "shoppable video gmv affiliate",
            "aff shoppable video gmv",
            "affiliate sv gmv",
            "sv gmv affiliate",
        ],
        "Affiliate product card GMV": [
            "affiliate product card gmv",
            "product card gmv affiliate",
            "aff product card gmv",
            "affiliate productcard gmv",
            "productcard gmv affiliate",
        ],
    }

    username_col = find_column(normalized_map, username_candidates)

    metric_cols: Dict[str, Optional[str]] = {}
    for canonical, candidates in metrics_to_candidates.items():
        # Always include the canonical itself as the first candidate
        full_candidates = [canonical] + candidates
        found = find_column(normalized_map, full_candidates)
        metric_cols[canonical] = found

    return {
        "username": username_col,
        **metric_cols,
    }


def compute_pivot_by_username(
    df: pd.DataFrame,
    inferred_cols: Dict[str, Optional[str]],
) -> pd.DataFrame:
    """
    Compute the pivot (groupby username) summing the 4 requested metrics.
    Columns are returned in the specified order.
    """
    username_col = inferred_cols.get("username")
    if not username_col:
        raise ValueError(
            "Kolom 'username' tidak ditemukan. Harap pastikan ada kolom username."
        )

    ordered_metrics = [
        "Affiliate GMV",
        "Affiliate LIVE GMV",
        "Affiliate shoppable video GMV",
        "Affiliate product card GMV",
    ]

    existing_metric_map: Dict[str, str] = {}
    for canonical in ordered_metrics:
        original_col = inferred_cols.get(canonical)
        if original_col:
            existing_metric_map[canonical] = original_col

    if not existing_metric_map:
        raise ValueError(
            "Tidak ada kolom metrik yang ditemukan. Harap periksa nama kolom di file Excel."
        )

    # Prepare a working frame with username + existing metrics
    work_cols = [username_col] + list(existing_metric_map.values())
    work_df = df[work_cols].copy()

    # Coerce metric columns to numeric
    for original_metric_col in existing_metric_map.values():
        work_df[original_metric_col] = coerce_numeric(work_df[original_metric_col])

    grouped = (
        work_df.groupby(username_col, dropna=False)[list(existing_metric_map.values())]
        .sum(min_count=1)
        .fillna(0.0)
        .reset_index()
    )

    # Rename metric columns back to their canonical order
    rename_back = {v: k for k, v in existing_metric_map.items()}
    grouped = grouped.rename(columns=rename_back)

    # Ensure column order: username first, then the canonical metrics in order (present ones only)
    ordered_present_metrics = [m for m in ordered_metrics if m in grouped.columns]
    grouped = grouped[[username_col] + ordered_present_metrics]

    # Rename username column to exactly 'username' for output consistency
    grouped = grouped.rename(columns={username_col: "username"})

    # Sort by total GMV (sum across available metric columns) descending for readability
    grouped["_total_gmv_for_sort"] = grouped[ordered_present_metrics].sum(axis=1)
    grouped = grouped.sort_values("_total_gmv_for_sort", ascending=False).drop(
        columns=["_total_gmv_for_sort"]
    )

    return grouped


