"""
Tiền xử lý & hợp nhất dữ liệu tuyển dụng tiếng Việt từ:
  - D:\\5th_Years\\DSS\\medajob (job.csv, user_profiles.csv, ratings.csv)
  - D:\\5th_Years\\DSS\\VietJobs.csv

Xuất ra bộ dữ liệu chuẩn hóa dạng .parquet phục vụ:
  1. Sinh embedding tiếng Việt trên Google Colab / Kaggle (bge-m3 / vietnamese-bi-encoder)
  2. Chạy ứng dụng Demo Streamlit cục bộ
"""

from __future__ import annotations

import argparse
import ast
import json
import re
from pathlib import Path

import numpy as np
import pandas as pd

LOCATION_MAP = {
    "hồ chí minh": "Hồ Chí Minh",
    "ho chi minh": "Hồ Chí Minh",
    "tp.hcm": "Hồ Chí Minh",
    "tp hcm": "Hồ Chí Minh",
    "tphcm": "Hồ Chí Minh",
    "hcm": "Hồ Chí Minh",
    "hà nội": "Hà Nội",
    "ha noi": "Hà Nội",
    "đà nẵng": "Đà Nẵng",
    "da nang": "Đà Nẵng",
    "cần thơ": "Cần Thơ",
    "can tho": "Cần Thơ",
    "bình dương": "Bình Dương",
    "binh duong": "Bình Dương",
    "đồng nai": "Đồng Nai",
    "dong nai": "Đồng Nai",
    "hải phòng": "Hải Phòng",
    "hai phong": "Hải Phòng",
}


def normalize_location(val: object) -> str:
    if not isinstance(val, str) or not val.strip():
        return "Khác"
    parts = [p.strip() for p in re.split(r"[,;/|]", val) if p.strip()]
    normalized = []
    for p in parts:
        key = p.lower().strip()
        mapped = LOCATION_MAP.get(key)
        if not mapped:
            for k, v in LOCATION_MAP.items():
                if k in key:
                    mapped = v
                    break
        normalized.append(mapped if mapped else p.title())
    # Loại trùng giữ thứ tự
    return ", ".join(dict.fromkeys(normalized))


def parse_skills(val: object) -> list[str]:
    if not isinstance(val, str) or not val.strip():
        return []
    s = val.strip()
    if s.startswith("[") and s.endswith("]"):
        for parser in (json.loads, ast.literal_eval):
            try:
                parsed = parser(s)
                if isinstance(parsed, list):
                    return sorted({str(x).strip().lower() for x in parsed if str(x).strip()})
            except Exception:
                pass
    parts = re.split(r"[,;/|\n]", s)
    return sorted({p.strip().lower() for p in parts if len(p.strip()) >= 2})


def parse_salary_vnd(val: object) -> float:
    """Quy đổi lương về triệu VNĐ/tháng (NaN nếu thỏa thuận/không rõ)."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return np.nan
    if isinstance(val, (int, float)):
        num = float(val)
        if num <= 0:
            return np.nan
        return num / 1_000_000.0 if num > 1000 else num
    s = str(val).strip().lower()
    if not s or any(k in s for k in ("thỏa thuận", "cạnh tranh", "negotiable")):
        return np.nan
    nums = re.findall(r"\d+(?:\.\d+)?", s.replace(",", ""))
    if not nums:
        return np.nan
    num = float(nums[0])
    if num > 1000:
        return num / 1_000_000.0
    return num


def parse_exp_years(val: object) -> float:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return 0.0
    if isinstance(val, (int, float)):
        return max(0.0, float(val))
    s = str(val).lower()
    if any(k in s for k in ("không yêu cầu", "intern", "thực tập", "fresher")):
        return 0.0
    if "junior" in s:
        return 1.0
    if "mid" in s:
        return 2.5
    if "senior" in s:
        return 4.0
    if "lead" in s or "manager" in s:
        return 5.0
    nums = re.findall(r"\d+(?:\.\d+)?", s)
    return float(nums[0]) if nums else 1.0


def prepare_vietnamese(
    medajob_dir: Path,
    vietjobs_path: Path,
    output_dir: Path,
    max_vietjobs: int = 12_000,
    seed: int = 42,
) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    print("[1/3] Đang đọc dữ liệu medajob...")

    mj_jobs = pd.read_csv(medajob_dir / "job.csv", encoding="utf-8-sig")
    mj_profiles = pd.read_csv(medajob_dir / "user_profiles.csv", encoding="utf-8-sig")
    mj_ratings = pd.read_csv(medajob_dir / "ratings.csv", encoding="utf-8-sig")

    # Chuẩn hóa medajob jobs
    mj_clean = pd.DataFrame({
        "job_id": "MJ_" + mj_jobs["id"].astype(str),
        "source": "medajob",
        "title": mj_jobs["job_title"].fillna("").astype(str).str.strip(),
        "company": mj_jobs["company_name"].fillna("Không rõ").astype(str).str.strip(),
        "category": mj_jobs["sector_code"].fillna("Khác").astype(str).str.strip(),
        "location": mj_jobs["job_location"].map(normalize_location),
        "job_type": mj_jobs["job_type"].fillna("Full-time").astype(str).str.strip(),
        "exp_years": mj_jobs["experience_level"].map(parse_exp_years),
        "salary_min_m": mj_jobs["salary_min"].map(parse_salary_vnd),
        "salary_max_m": mj_jobs["salary_max"].map(parse_salary_vnd),
        "skills": mj_jobs["job_skills"].map(parse_skills),
        "description": mj_jobs["job_description"].fillna("").astype(str).str.slice(0, 800),
        "requirements": mj_jobs["job_applyrequirement"].fillna("").astype(str).str.slice(0, 500),
        "created_at": pd.to_datetime(mj_jobs["created_at"], errors="coerce"),
        "link": mj_jobs["link"].fillna("").astype(str),
    })
    mj_clean = mj_clean[mj_clean["title"] != ""].copy()
    print(f"   -> medajob jobs: {len(mj_clean):,} dòng")

    # Chuẩn hóa VietJobs.csv
    print(f"[2/3] Đang đọc & lọc {vietjobs_path.name}...")
    vj = pd.read_csv(vietjobs_path, encoding="utf-8-sig", low_memory=False)
    vj = vj.dropna(subset=["job_title"]).copy()
    vj["job_title"] = vj["job_title"].astype(str).str.strip()
    vj = vj[vj["job_title"] != ""].drop_duplicates(subset=["job_title", "location", "category"])

    if len(vj) > max_vietjobs:
        # Ưu tiên giữ các dòng có technical_skills hoặc salary rõ ràng
        has_rich = vj["technical_skills"].notna() | vj["salary_avg"].notna()
        rich_df = vj[has_rich]
        if len(rich_df) >= max_vietjobs:
            vj = rich_df.sample(n=max_vietjobs, random_state=seed)
        else:
            remain = max_vietjobs - len(rich_df)
            other_df = vj[~has_rich].sample(n=min(remain, (~has_rich).sum()), random_state=seed)
            vj = pd.concat([rich_df, other_df], ignore_index=True)

    vj = vj.reset_index(drop=True)
    vj_skills = (
        vj["technical_skills"].fillna("").astype(str) + ", " + vj["soft_skills"].fillna("").astype(str)
    ).map(parse_skills)

    vj_clean = pd.DataFrame({
        "job_id": ["VJ_" + str(i + 1) for i in range(len(vj))],
        "source": "vietjobs",
        "title": vj["job_title"],
        "company": "Doanh nghiệp (" + vj["category"].fillna("Tuyển dụng").astype(str) + ")",
        "category": vj["category"].fillna("Khác").astype(str).str.strip(),
        "location": vj["location"].map(normalize_location),
        "job_type": vj["contract_type"].fillna("Toàn thời gian").astype(str).str.strip(),
        "exp_years": vj["experience_required"].map(parse_exp_years),
        "salary_min_m": vj["salary_min"].map(parse_salary_vnd),
        "salary_max_m": vj["salary_max"].map(parse_salary_vnd),
        "skills": vj_skills,
        "description": vj["description"].fillna("").astype(str).str.slice(0, 800),
        "requirements": vj["requirements_text"].fillna("").astype(str).str.slice(0, 500),
        "created_at": pd.Timestamp("2026-10-01") - pd.to_timedelta(
            np.random.default_rng(seed).integers(0, 45, size=len(vj)), unit="D"
        ),
        "link": "",
    })
    print(f"   -> VietJobs đã lọc: {len(vj_clean):,} dòng")

    # Hợp nhất kho việc làm tiếng Việt
    all_jobs = pd.concat([mj_clean, vj_clean], ignore_index=True)
    all_jobs["skills_str"] = all_jobs["skills"].map(lambda xs: ", ".join(xs))
    all_jobs["job_text"] = (
        all_jobs["title"]
        + " | Ngành: " + all_jobs["category"]
        + " | Kỹ năng: " + all_jobs["skills_str"]
        + " | Địa điểm: " + all_jobs["location"]
        + " | Mô tả: " + all_jobs["description"]
        + " " + all_jobs["requirements"]
    ).str.strip()

    # Chuẩn hóa hồ sơ ứng viên medajob
    print("[3/3] Đang chuẩn hóa hồ sơ ứng viên & ratings...")
    users_clean = pd.DataFrame({
        "user_id": mj_profiles["user_id"].astype(int),
        "title": mj_profiles["title"].fillna("Ứng viên").astype(str).str.strip(),
        "skills": mj_profiles["user_skills"].map(parse_skills),
        "summary": mj_profiles["user_summary"].fillna("").astype(str).str.strip(),
        "years_experience": pd.to_numeric(mj_profiles["years_experience"], errors="coerce").fillna(0.0),
        "expected_salary_min_m": mj_profiles["expected_salary_min"].map(parse_salary_vnd),
        "expected_salary_max_m": mj_profiles["expected_salary_max"].map(parse_salary_vnd),
        "preferred_location": mj_profiles["preferred_location"].map(normalize_location),
        "preferred_job_type": mj_profiles["preferred_job_type"].fillna("Full-time").astype(str),
    })
    users_clean["skills_str"] = users_clean["skills"].map(lambda xs: ", ".join(xs))
    users_clean["user_text"] = (
        users_clean["title"]
        + " | Kỹ năng: " + users_clean["skills_str"]
        + " | Địa điểm mong muốn: " + users_clean["preferred_location"]
        + " | Tóm tắt: " + users_clean["summary"]
    ).str.strip()

    ratings_clean = mj_ratings.copy()
    ratings_clean["job_id"] = "MJ_" + ratings_clean["job_id"].astype(str)

    # Lưu parquet
    all_jobs.to_parquet(output_dir / "vn_jobs.parquet", index=False)
    users_clean.to_parquet(output_dir / "vn_users.parquet", index=False)
    ratings_clean.to_parquet(output_dir / "vn_ratings.parquet", index=False)

    print("\n=== TÓM TẮT DỮ LIỆU TIẾNG VIỆT ĐÃ HỢP NHẤT ===")
    print(f"Tổng số việc làm (vn_jobs.parquet): {len(all_jobs):,} "
          f"(medajob: {len(mj_clean):,} + VietJobs: {len(vj_clean):,})")
    print(f"Hồ sơ ứng viên (vn_users.parquet): {len(users_clean):,}")
    print(f"Lượt đánh giá (vn_ratings.parquet): {len(ratings_clean):,}")
    print(f"File đã lưu tại: {output_dir.resolve()}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Chuẩn hóa dữ liệu medajob + VietJobs.csv.")
    parser.add_argument("--medajob-dir", type=Path, default=Path(r"D:\5th_Years\DSS\medajob"))
    parser.add_argument("--vietjobs-path", type=Path, default=Path(r"D:\5th_Years\DSS\VietJobs.csv"))
    parser.add_argument("--output-dir", type=Path, default=Path("data/processed/vietnamese"))
    parser.add_argument("--max-vietjobs", type=int, default=12_000)
    args = parser.parse_args()
    prepare_vietnamese(
        medajob_dir=args.medajob_dir,
        vietjobs_path=args.vietjobs_path,
        output_dir=args.output_dir,
        max_vietjobs=args.max_vietjobs,
    )


if __name__ == "__main__":
    main()
