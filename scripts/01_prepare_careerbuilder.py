"""
Tiền xử lý bộ dữ liệu CareerBuilder 2012 (streaming file jobs.tsv 3.4GB tiết kiệm RAM)
và xuất ra các file .parquet gọn nhẹ sẵn sàng upload lên Google Colab / Kaggle.

Cách chạy:
    python scripts/01_prepare_careerbuilder.py --windows 1 --max-text-chars 600
"""

from __future__ import annotations

import argparse
import html
import re
from pathlib import Path

import pandas as pd

HTML_TAG_RE = re.compile(r"<[^>]+>")
WHITESPACE_RE = re.compile(r"\s+")


def clean_html_text(text: str | float, max_chars: int = 600) -> str:
    if not isinstance(text, str) or not text:
        return ""
    text = text.replace("\\r", " ").replace("\\n", " ").replace("\\t", " ")
    text = html.unescape(text)
    text = HTML_TAG_RE.sub(" ", text)
    text = WHITESPACE_RE.sub(" ", text).strip()
    return text[:max_chars]


def prepare_careerbuilder(
    input_dir: Path,
    output_dir: Path,
    windows: list[int],
    max_text_chars: int = 600,
    chunksize: int = 50_000,
) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    window_set = set(windows)
    print(f"[1/4] Đang xử lý CareerBuilder 2012 cho WindowID = {sorted(window_set)}...")

    # 1. Đọc apps.tsv
    apps_path = input_dir / "apps.tsv"
    apps = pd.read_csv(
        apps_path,
        sep="\t",
        usecols=["UserID", "WindowID", "Split", "ApplicationDate", "JobID"],
        dtype={"UserID": "int64", "WindowID": "int8", "Split": "string", "JobID": "int64"},
    )
    apps = apps[apps["WindowID"].isin(window_set)].copy()
    apps["ApplicationDate"] = pd.to_datetime(apps["ApplicationDate"], errors="coerce")
    apps.to_parquet(output_dir / "cb_apps.parquet", index=False)
    print(f"   -> cb_apps.parquet: {len(apps):,} lượt apply | "
          f"{apps['UserID'].nunique():,} users | {apps['JobID'].nunique():,} jobs")

    # 2. Đọc users.tsv
    users_path = input_dir / "users.tsv"
    users = pd.read_csv(
        users_path,
        sep="\t",
        low_memory=False,
    )
    users = users[users["WindowID"].isin(window_set)].copy()
    users.to_parquet(output_dir / "cb_users.parquet", index=False)
    print(f"   -> cb_users.parquet: {len(users):,} dòng")

    # 3. Đọc user_history.tsv & gộp chuỗi chức danh theo UserID + WindowID
    hist_path = input_dir / "user_history.tsv"
    hist = pd.read_csv(
        hist_path,
        sep="\t",
        usecols=["UserID", "WindowID", "Split", "Sequence", "JobTitle"],
        low_memory=False,
    )
    hist = hist[hist["WindowID"].isin(window_set)].copy()
    hist["JobTitle"] = hist["JobTitle"].fillna("").astype(str).str.strip()
    hist = hist[hist["JobTitle"] != ""]
    hist.to_parquet(output_dir / "cb_user_history.parquet", index=False)
    print(f"   -> cb_user_history.parquet: {len(hist):,} dòng lịch sử chức danh")

    # 4. Đọc streaming jobs.tsv (3.4GB) để không tràn RAM
    jobs_path = input_dir / "jobs.tsv"
    print(f"[4/4] Đang đọc streaming {jobs_path.name} (chỉ giữ WindowID {sorted(window_set)})...")
    job_chunks: list[pd.DataFrame] = []
    total_scanned = 0
    total_kept = 0

    reader = pd.read_csv(
        jobs_path,
        sep="\t",
        chunksize=chunksize,
        on_bad_lines="skip",
        low_memory=False,
        quoting=3,  # QUOTE_NONE giúp tránh lỗi dấu ngoặc kép hỏng trong HTML của CareerBuilder
    )

    for idx, chunk in enumerate(reader, start=1):
        total_scanned += len(chunk)
        chunk["WindowID"] = pd.to_numeric(chunk["WindowID"], errors="coerce")
        sub = chunk[chunk["WindowID"].isin(window_set)].copy()
        if sub.empty:
            continue

        sub["JobID"] = pd.to_numeric(sub["JobID"], errors="coerce")
        sub = sub.dropna(subset=["JobID"]).copy()
        sub["JobID"] = sub["JobID"].astype("int64")
        sub["WindowID"] = sub["WindowID"].astype("int8")

        sub["Title"] = sub["Title"].fillna("").map(lambda x: clean_html_text(x, 200))
        sub["Description"] = sub["Description"].fillna("").map(
            lambda x: clean_html_text(x, max_text_chars)
        )
        sub["Requirements"] = sub["Requirements"].fillna("").map(
            lambda x: clean_html_text(x, max_text_chars // 2)
        )
        sub["JobText"] = (
            sub["Title"] + ". " + sub["Requirements"] + " " + sub["Description"]
        ).str.strip()

        keep_cols = [
            "JobID",
            "WindowID",
            "Title",
            "City",
            "State",
            "Country",
            "StartDate",
            "EndDate",
            "JobText",
        ]
        job_chunks.append(sub[keep_cols])
        total_kept += len(sub)
        if idx % 5 == 0:
            print(f"      Đã quét {total_scanned:,} dòng -> giữ {total_kept:,} jobs...")

    if job_chunks:
        jobs_df = pd.concat(job_chunks, ignore_index=True).drop_duplicates(
            subset=["JobID", "WindowID"]
        )
    else:
        jobs_df = pd.DataFrame(
            columns=["JobID", "WindowID", "Title", "City", "State", "Country", "StartDate", "EndDate", "JobText"]
        )

    jobs_df["StartDate"] = pd.to_datetime(jobs_df["StartDate"], errors="coerce")
    jobs_df["EndDate"] = pd.to_datetime(jobs_df["EndDate"], errors="coerce")
    jobs_df.to_parquet(output_dir / "cb_jobs.parquet", index=False)

    # Thống kê nhanh độ phủ & cold-start
    train_apps = apps[apps["Split"] == "Train"]
    test_apps = apps[apps["Split"] == "Test"]
    train_users = set(train_apps["UserID"].unique())
    test_users = set(test_apps["UserID"].unique())
    cold_users = test_users - train_users
    print(f"   -> cb_jobs.parquet: {len(jobs_df):,} jobs")
    print("\n=== TÓM TẮT TẬP CAREERBUILDER ĐÃ XỬ LÝ ===")
    print(f"Train apps: {len(train_apps):,} | Test apps: {len(test_apps):,}")
    print(f"Test users: {len(test_users):,} | Cold-start users trong Test: {len(cold_users):,} "
          f"({(len(cold_users) / max(len(test_users), 1)) * 100:.1f}%)")
    print(f"File đã lưu tại: {output_dir.resolve()}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Tiền xử lý CareerBuilder 2012 sang Parquet.")
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path(r"D:\5th_Years\DSS\CareerBuilder 2012"),
        help="Thư mục chứa apps.tsv, users.tsv, user_history.tsv, jobs.tsv",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("data/processed/careerbuilder"),
        help="Thư mục đầu ra chứa file .parquet",
    )
    parser.add_argument(
        "--windows",
        type=int,
        nargs="+",
        default=[1],
        help="Danh sách WindowID cần lấy (mặc định: 1 để train nhanh trên Colab/Kaggle)",
    )
    parser.add_argument(
        "--max-text-chars",
        type=int,
        default=600,
        help="Số ký tự tối đa giữ lại cho Description",
    )
    args = parser.parse_args()
    prepare_careerbuilder(
        input_dir=args.input_dir,
        output_dir=args.output_dir,
        windows=args.windows,
        max_text_chars=args.max_text_chars,
    )


if __name__ == "__main__":
    main()
