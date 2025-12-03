import io
from datetime import datetime
from pathlib import Path
from typing import List, Tuple

import pandas as pd
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse

# Reuse transformation logic from the existing script
from process_cr_ponds_pivot import infer_columns, compute_pivot_by_username


app = FastAPI(title="CR PONDS Pivot API", version="1.1.0")

# CORS - allow local dev UI (Vite default: 5173). Adjust as needed.
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173", "http://127.0.0.1:5173", "*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def _safe_stem(filename: str) -> str:
    # Remove extension and sanitize
    return Path(filename).stem.replace("/", "_").replace("\\", "_").strip() or "file"


def _standardize_pivot(pivot_df: pd.DataFrame) -> pd.DataFrame:
    """
    Pastikan ke-4 metrik selalu ada, urut, dan tambahkan kolom Total.
    """
    ordered_metrics = [
        "Affiliate GMV",
        "Affiliate LIVE GMV",
        "Affiliate shoppable video GMV",
        "Affiliate product card GMV",
    ]
    df = pivot_df.copy()
    # Tambahkan kolom metrik yang hilang dengan 0.0
    for m in ordered_metrics:
        if m not in df.columns:
            df[m] = 0.0
    df = df[["username"] + ordered_metrics]
    df["Total"] = df[ordered_metrics].sum(axis=1)
    return df


def _dataframe_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "pivot_by_username") -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    buffer.seek(0)
    return buffer.read()


def _write_combined_with_headers(df: pd.DataFrame, columns_info: List[Tuple[str, str]], sheet_name: str = "pivot_combined") -> bytes:
    """
    Tulis DataFrame dengan header bertingkat (2 baris) secara manual.
    Baris 1: label grup (nama file) + kosong untuk 'username'
    Baris 2: label kolom (username/metrik)
    """
    from openpyxl.utils import get_column_letter

    flat_cols_len = len(columns_info)
    df_to_write = df.copy()
    df_to_write.columns = list(range(flat_cols_len))

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        # Data mulai baris ke-3, tanpa header
        df_to_write.to_excel(writer, index=False, header=False, sheet_name=sheet_name, startrow=2)
        ws = writer.sheets[sheet_name]

        # Header level-atas (row 1)
        for idx, (top, _) in enumerate(columns_info, start=1):
            ws.cell(row=1, column=idx, value=top if top else None)
        # Header level-bawah (row 2)
        for idx, (_, bottom) in enumerate(columns_info, start=1):
            ws.cell(row=2, column=idx, value=bottom)

        # Merge grup pada baris 1
        start_col = 1
        current = columns_info[0][0] if columns_info else ""
        for i in range(2, flat_cols_len + 1):
            nxt = columns_info[i - 1][0] if (i - 1) < flat_cols_len else None
            if nxt != current:
                if current and (i - 1) >= start_col:
                    ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=i - 1)
                start_col = i
                current = nxt
        if current and flat_cols_len >= start_col:
            ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=flat_cols_len)

        # Auto width sederhana
        min_width = 8
        max_width = 60
        padding = 2
        for col_idx in range(1, flat_cols_len + 1):
            max_len = 0
            for row in (1, 2):
                val = ws.cell(row=row, column=col_idx).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            for row in range(3, min(ws.max_row, 100) + 1):
                val = ws.cell(row=row, column=col_idx).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            width = max(min_width, min(max_width, max_len + padding))
            ws.column_dimensions[get_column_letter(col_idx)].width = width
    buffer.seek(0)
    return buffer.read()


def _process_to_pivot(file_bytes: bytes) -> pd.DataFrame:
    try:
        # Read first sheet by default
        df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0)
        if isinstance(df, dict):
            # Defensive: some pandas versions could return dict
            if not df:
                raise ValueError("Workbook tidak memiliki sheet.")
            _, df = next(iter(df.items()))
        if df.empty:
            raise ValueError("Dataframe kosong. Periksa isi file yang diunggah.")
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Gagal membaca Excel: {e}")

    try:
        inferred = infer_columns(df)
        pivot_df = compute_pivot_by_username(df, inferred)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Gagal memproses data: {e}")

    return _standardize_pivot(pivot_df)


def _combine_pivots_side_by_side(named_pivots: List[Tuple[str, pd.DataFrame]]) -> Tuple[pd.DataFrame, List[Tuple[str, str]]]:
    """
    Gabungkan beberapa pivot menyamping berdasarkan 'username'.
    Kembalikan: (df_flat, columns_info) di mana columns_info adalah list (top_label, bottom_label).
    """
    # Kumpulkan seluruh username
    all_usernames = pd.Index([])
    for _, pv in named_pivots:
        all_usernames = all_usernames.union(pv["username"])
    combined = pd.DataFrame({"username": all_usernames})

    frames = []
    columns_info: List[Tuple[str, str]] = [("", "username")]
    frames.append(combined.set_index("username"))

    for name, pv in named_pivots:
        metrics = ["Affiliate GMV", "Affiliate LIVE GMV", "Affiliate shoppable video GMV", "Affiliate product card GMV", "Total"]
        sub = pv.set_index("username")[metrics]
        # Align on all usernames
        sub = sub.reindex(all_usernames).fillna(0.0)
        frames.append(sub)
        for m in metrics:
            columns_info.append((name, m))

    # Gabungkan menyamping
    merged = pd.concat(frames, axis=1)
    # Jadikan username sebagai kolom biasa
    merged = merged.reset_index()
    return merged, columns_info


@app.post("/api/cr-ponds/pivot")
async def cr_ponds_pivot(files: List[UploadFile] = File(...)):
    if not files:
        raise HTTPException(status_code=400, detail="Minimal unggah 1 file.")

    # Proses semua file menjadi pivot standar
    named_pivots: List[Tuple[str, pd.DataFrame]] = []
    for f in files:
        try:
            content = await f.read()
            pivot_df = _process_to_pivot(content)
            name = _safe_stem(f.filename or "file.xlsx")
            named_pivots.append((name, pivot_df))
        finally:
            await f.close()

    ts = datetime.now().strftime("%Y%m%d-%H%M%S")

    if len(named_pivots) == 1:
        # Hanya satu file: kembalikan satu XLSX
        single_name = named_pivots[0][0]
        xbytes = _dataframe_to_excel_bytes(named_pivots[0][1], sheet_name="pivot_by_username")
        out_name = f"{single_name} - CR PONDS pivot by username.xlsx"
        return StreamingResponse(
            io.BytesIO(xbytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'},
        )

    # >= 2 file: gabungkan menyamping dengan header bertingkat manual
    combined_df, columns_info = _combine_pivots_side_by_side(named_pivots)
    xbytes = _write_combined_with_headers(combined_df, columns_info, sheet_name="pivot_combined")
    out_name = f"cr-ponds-pivot-combined-{ts}.xlsx"
    return StreamingResponse(
        io.BytesIO(xbytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{out_name}"'},
    )


