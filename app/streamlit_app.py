"""
Ứng dụng Demo Đồ án: Hệ thống Gợi ý Việc làm Lai theo Kiến trúc Cascade 3 Tầng
Chạy bằng lệnh:
    streamlit run app/streamlit_app.py
"""

from __future__ import annotations

import json
import time
from collections import Counter
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

ROOT_DIR = Path(__file__).resolve().parent.parent
VN_DIR = ROOT_DIR / "data" / "processed" / "vietnamese"
OUT_DIR = ROOT_DIR / "data" / "outputs"

st.set_page_config(
    page_title="Hybrid Job RecSys — Cascade 3 Tầng",
    page_icon="💼",
    layout="wide",
)


@st.cache_data(show_spinner="Đang tải kho dữ liệu việc làm tiếng Việt...")
def load_vn_data():
    jobs_path = VN_DIR / "vn_jobs.parquet"
    users_path = VN_DIR / "vn_users.parquet"
    ratings_path = VN_DIR / "vn_ratings.parquet"
    if not jobs_path.exists():
        return None, None, None
    jobs = pd.read_parquet(jobs_path)
    users = pd.read_parquet(users_path) if users_path.exists() else pd.DataFrame()
    ratings = pd.read_parquet(ratings_path) if ratings_path.exists() else pd.DataFrame()
    return jobs, users, ratings


@st.cache_resource(show_spinner="Đang xây dựng chỉ mục tìm kiếm (Tầng 1 Recall)...")
def build_recall_index(jobs: pd.DataFrame):
    """
    Tự động dùng Transformer Embeddings (vn_job_embeddings.npy từ Colab) nếu có;
    nếu chưa có sẽ dùng TF-IDF Bi-gram để demo chạy mượt ngay lập tức trên CPU.
    """
    emb_path = VN_DIR / "vn_job_embeddings.npy"
    vec = TfidfVectorizer(max_features=20_000, ngram_range=(1, 2))
    tfidf_mat = vec.fit_transform(jobs["job_text"].fillna(""))

    precomputed_embs = None
    if emb_path.exists():
        arr = np.load(emb_path)
        if len(arr) == len(jobs):
            precomputed_embs = arr
    return vec, tfidf_mat, precomputed_embs


@st.cache_resource(show_spinner="Đang nạp mô hình Transformer tiếng Việt...")
def load_vn_encoder():
    try:
        from sentence_transformers import SentenceTransformer
        return SentenceTransformer("bkai-foundation-models/vietnamese-bi-encoder")
    except Exception as exc:
        print(f"Không thể nạp mô hình Transformer tiếng Việt: {exc}")
        return None


def compute_skill_overlap(user_skills: set[str], job_skills: list[str] | np.ndarray) -> tuple[float, list[str], list[str]]:
    j_set = {str(s).strip().lower() for s in (job_skills if job_skills is not None else []) if str(s).strip()}
    if not user_skills or not j_set:
        return 0.0, [], sorted(j_set)[:6]
    matched = sorted(user_skills & j_set)
    missing = sorted(j_set - user_skills)[:6]
    # F1-like overlap ưu tiên tỷ lệ khớp kỹ năng yêu cầu của JD
    recall_j = len(matched) / len(j_set)
    recall_u = len(matched) / len(user_skills)
    score = 0.65 * recall_j + 0.35 * recall_u
    return float(score), matched, missing


def compute_salary_score(u_min: float, u_max: float, j_min: float, j_max: float) -> float:
    if pd.isna(j_min) and pd.isna(j_max):
        return 0.5  # Lương thỏa thuận -> điểm trung tính
    j_lo = j_min if pd.notna(j_min) else j_max
    j_hi = j_max if pd.notna(j_max) else j_min
    if pd.isna(u_min) and pd.isna(u_max):
        return 0.5
    u_lo = u_min if pd.notna(u_min) else 0.0
    u_hi = u_max if pd.notna(u_max) else u_lo * 1.5
    if j_hi >= u_lo and j_lo <= u_hi:
        return 1.0
    if j_hi < u_lo:
        return max(0.0, 1.0 - (u_lo - j_hi) / max(u_lo, 1.0))
    return 0.85  # Job trả cao hơn kỳ vọng vẫn khá tốt


def compute_location_score(u_loc: str, j_loc: str) -> float:
    if not u_loc or u_loc == "Tất cả":
        return 0.7
    u_parts = {p.strip().lower() for p in u_loc.split(",") if p.strip()}
    j_parts = {p.strip().lower() for p in str(j_loc).split(",") if p.strip()}
    if u_parts & j_parts:
        return 1.0
    return 0.1


def run_cascade_pipeline(
    jobs: pd.DataFrame,
    tfidf_vec: TfidfVectorizer,
    tfidf_mat,
    precomputed_embs,
    vn_encoder,
    user_query_text: str,
    user_skills: set[str],
    u_loc: str,
    u_sal_min: float,
    u_sal_max: float,
    u_exp: float,
    applied_job_indices: list[int],
    recall_k: int,
    weights: dict[str, float],
    enable_time_decay: bool,
    max_per_company: int,
):
    t0 = time.perf_counter()

    # === TẦNG 1: RECALL (Multi-Channel + Cold-Start Switching) ===
    q_vec = tfidf_vec.transform([user_query_text])
    sim_content = cosine_similarity(q_vec, tfidf_mat).flatten()
    if precomputed_embs is not None and vn_encoder is not None:
        query_emb = vn_encoder.encode(
            [user_query_text],
            normalize_embeddings=True,
            show_progress_bar=False,
        )
        sim_content = cosine_similarity(query_emb, precomputed_embs).flatten()

    is_warm = len(applied_job_indices) > 0
    if is_warm:
        # Nhánh hành vi (mô phỏng Collaborative/Profile Expansion từ các job user đã tương tác)
        interacted_profile = tfidf_mat[applied_job_indices].mean(axis=0)
        sim_behavior = cosine_similarity(np.asarray(interacted_profile), tfidf_mat).flatten()
        recall_score = 0.65 * sim_content + 0.35 * sim_behavior
    else:
        sim_behavior = np.zeros(len(jobs), dtype=np.float32)
        recall_score = sim_content

    # Loại bỏ các job đã ứng tuyển
    if applied_job_indices:
        recall_score[applied_job_indices] = -1.0

    k_eff = min(recall_k, len(jobs))
    top_idx = np.argpartition(-recall_score, kth=k_eff - 1)[:k_eff]

    # === TẦNG 2: RANKING (Kết hợp đa đặc trưng) ===
    ref_date = jobs["created_at"].max()
    rows = []
    for idx in top_idx:
        if recall_score[idx] < 0:
            continue
        row = jobs.iloc[idx]
        s_sem = float(sim_content[idx])
        s_beh = float(sim_behavior[idx])
        s_skill, matched, missing = compute_skill_overlap(user_skills, row["skills"])
        s_sal = compute_salary_score(u_sal_min, u_sal_max, row["salary_min_m"], row["salary_max_m"])
        s_loc = compute_location_score(u_loc, row["location"])
        exp_diff = abs(float(row["exp_years"]) - u_exp)
        s_exp = max(0.0, 1.0 - 0.2 * exp_diff)

        # Trọng số thích ứng Cold-Start vs Warm
        w_beh = weights["behavior"] if is_warm else 0.0
        w_sum = weights["semantic"] + weights["skill"] + weights["salary"] + weights["location"] + weights["exp"] + w_beh
        w_sum = max(w_sum, 1e-6)

        rank_score = (
            weights["semantic"] * s_sem
            + weights["skill"] * s_skill
            + weights["salary"] * s_sal
            + weights["location"] * s_loc
            + weights["exp"] * s_exp
            + w_beh * s_beh
        ) / w_sum

        age_days = max(0, (ref_date - row["created_at"]).days) if pd.notna(row["created_at"]) else 15
        time_boost = 1.0 / (1.0 + 0.015 * age_days) if enable_time_decay else 1.0
        final_score = rank_score * (0.9 + 0.1 * time_boost)

        rows.append({
            "idx": int(idx),
            "job_id": row["job_id"],
            "title": row["title"],
            "company": row["company"],
            "category": row["category"],
            "location": row["location"],
            "salary_min_m": row["salary_min_m"],
            "salary_max_m": row["salary_max_m"],
            "exp_years": row["exp_years"],
            "source": row["source"],
            "description": row["description"],
            "s_sem": s_sem,
            "s_skill": s_skill,
            "s_sal": s_sal,
            "s_loc": s_loc,
            "s_exp": s_exp,
            "s_beh": s_beh,
            "rank_score": rank_score,
            "final_score": final_score,
            "matched_skills": matched,
            "missing_skills": missing,
            "age_days": age_days,
        })

    ranked_df = pd.DataFrame(rows).sort_values("final_score", ascending=False)

    # === TẦNG 3: RE-RANKING (Đa dạng hóa theo Công ty / Tiêu đề) ===
    selected = []
    comp_counts: dict[str, int] = {}
    for _, r in ranked_df.iterrows():
        comp_key = str(r["company"]).lower().strip()
        if max_per_company > 0 and comp_counts.get(comp_key, 0) >= max_per_company:
            continue
        comp_counts[comp_key] = comp_counts.get(comp_key, 0) + 1
        selected.append(r)
        if len(selected) == 10:
            break

    top10_df = pd.DataFrame(selected)
    latency_ms = (time.perf_counter() - t0) * 1000.0
    return top10_df, k_eff, is_warm, latency_ms


def main():
    st.title("💼 Hệ thống Gợi ý Việc làm Lai — Kiến trúc Cascade 3 Tầng")
    st.caption(
        "Đồ án: Kết hợp Transformer Embeddings + GNN (LightGCN) + Learning-to-Rank (LightGBM) "
        "và cơ chế xử lý Cold-Start Switching"
    )

    jobs, users, ratings = load_vn_data()
    if jobs is None:
        st.error(
            "Chưa tìm thấy dữ liệu đã tiền xử lý tại `data/processed/vietnamese/vn_jobs.parquet`. "
            "Hãy chạy lệnh: `python scripts/02_prepare_vietnamese.py` trước!"
        )
        return

    tfidf_vec, tfidf_mat, precomputed_embs = build_recall_index(jobs)
    vn_encoder = load_vn_encoder() if precomputed_embs is not None else None

    if "applied_indices" not in st.session_state:
        st.session_state["applied_indices"] = []

    # === SIDEBAR: HỒ SƠ ỨNG VIÊN & CẤU HÌNH CASCADE ===
    with st.sidebar:
        st.header("👤 Hồ sơ Ứng viên")
        mode = st.radio(
            "Nguồn hồ sơ:",
            ["Chọn hồ sơ từ medajob", "Nhập CV mới (Test Cold-Start)"],
        )

        if mode == "Chọn hồ sơ từ medajob" and not users.empty:
            user_labels = [
                f"User #{r.user_id} — {r.title} ({r.years_experience:.0f} năm)"
                for r in users.itertuples(index=False)
            ]
            chosen_idx = st.selectbox("Chọn ứng viên:", range(len(user_labels)), format_func=lambda i: user_labels[i])
            u_row = users.iloc[chosen_idx]
            u_title = st.text_input("Vị trí mong muốn:", value=str(u_row["title"]))
            u_skills_str = st.text_area("Kỹ năng (cách nhau dấu phẩy):", value=str(u_row["skills_str"]), height=80)
            u_loc = st.text_input("Địa điểm mong muốn:", value=str(u_row["preferred_location"]))
            c1, c2 = st.columns(2)
            u_sal_min = c1.number_input("Lương min (triệu):", 0.0, 200.0, float(u_row["expected_salary_min_m"]) if pd.notna(u_row["expected_salary_min_m"]) else 10.0)
            u_sal_max = c2.number_input("Lương max (triệu):", 0.0, 200.0, float(u_row["expected_salary_max_m"]) if pd.notna(u_row["expected_salary_max_m"]) else 20.0)
            u_exp = st.slider("Số năm kinh nghiệm:", 0.0, 15.0, float(u_row["years_experience"]), 0.5)
        else:
            u_title = st.text_input("Vị trí mong muốn:", value="Data Analyst / AI Engineer")
            u_skills_str = st.text_area("Kỹ năng:", value="python, sql, machine learning, power bi, pandas", height=80)
            u_loc = st.selectbox("Địa điểm mong muốn:", ["Hồ Chí Minh", "Hà Nội", "Đà Nẵng", "Tất cả"])
            c1, c2 = st.columns(2)
            u_sal_min = c1.number_input("Lương min (triệu):", 0.0, 200.0, 12.0)
            u_sal_max = c2.number_input("Lương max (triệu):", 0.0, 200.0, 25.0)
            u_exp = st.slider("Số năm kinh nghiệm:", 0.0, 15.0, 1.5, 0.5)

        st.divider()
        st.header("⚙️ Cấu hình Cascade 3 Tầng")
        recall_k = st.slider("Tầng 1 — Recall Top-K:", 50, 500, 200, 50)
        with st.expander("Trọng số Tầng 2 (Ranking)", expanded=False):
            w_sem = st.slider("Ngữ nghĩa (Semantic)", 0.0, 1.0, 0.35, 0.05)
            w_skill = st.slider("Khớp kỹ năng (Skill)", 0.0, 1.0, 0.25, 0.05)
            w_sal = st.slider("Mức lương (Salary)", 0.0, 1.0, 0.15, 0.05)
            w_loc = st.slider("Địa điểm (Location)", 0.0, 1.0, 0.15, 0.05)
            w_exp = st.slider("Kinh nghiệm (Exp)", 0.0, 1.0, 0.10, 0.05)
            w_beh = st.slider("Hành vi (Warm CF/GNN)", 0.0, 1.0, 0.25, 0.05)
        enable_time_decay = st.checkbox("Tầng 3 — Ưu tiên tin mới (Time Decay)", value=True)
        max_per_company = st.slider("Tầng 3 — Tối đa tin / 1 công ty:", 1, 5, 2)

        if st.session_state["applied_indices"]:
            st.success(f"Đã tương tác {len(st.session_state['applied_indices'])} tin → Chế độ WARM USER")
            if st.button("🔄 Reset lịch sử tương tác (Về Cold-Start)"):
                st.session_state["applied_indices"] = []
                st.rerun()
        else:
            st.info("Chưa có tương tác → Chế độ COLD-START SWITCHING")

    # === 3 TABS CHÍNH ===
    tab1, tab2, tab3 = st.tabs([
        "🎯 Gợi ý Việc làm (Cascade 3 Tầng)",
        "📊 Phân tích Dữ liệu (EDA Tiếng Việt)",
        "🏆 Kết quả Thực nghiệm (CareerBuilder 2012)",
    ])

    with tab1:
        u_skills = {s.strip().lower() for s in u_skills_str.split(",") if s.strip()}
        query_text = f"{u_title} | Kỹ năng: {u_skills_str} | Địa điểm: {u_loc}"
        weights = {
            "semantic": w_sem,
            "skill": w_skill,
            "salary": w_sal,
            "location": w_loc,
            "exp": w_exp,
            "behavior": w_beh,
        }

        top10_df, k_eff, is_warm, latency_ms = run_cascade_pipeline(
            jobs=jobs,
            tfidf_vec=tfidf_vec,
            tfidf_mat=tfidf_mat,
            precomputed_embs=precomputed_embs,
            vn_encoder=vn_encoder,
            user_query_text=query_text,
            user_skills=u_skills,
            u_loc=u_loc,
            u_sal_min=u_sal_min,
            u_sal_max=u_sal_max,
            u_exp=u_exp,
            applied_job_indices=st.session_state["applied_indices"],
            recall_k=recall_k,
            weights=weights,
            enable_time_decay=enable_time_decay,
            max_per_company=max_per_company,
        )

        # Thanh KPI phễu Cascade 3 tầng
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Kho việc làm", f"{len(jobs):,}")
        m2.metric("Tầng 1 Recall", f"Top {k_eff}")
        m3.metric("Trạng thái User", "WARM" if is_warm else "COLD-START")
        m4.metric("Tầng 3 Output", f"Top {len(top10_df)}")
        m5.metric("Độ trễ (Latency)", f"{latency_ms:.1f} ms")

        if precomputed_embs is not None:
            st.caption("✅ Đã tải vector Transformer tiếng Việt (`vn_job_embeddings.npy`) từ Colab.")
        else:
            st.caption("ℹ️ Đang chạy Recall bằng TF-IDF Bi-gram cục bộ (copy `vn_job_embeddings.npy` từ Colab vào `data/processed/vietnamese/` để nâng cấp lên Transformer).")

        st.subheader("Top 10 Việc làm được gợi ý (kèm giải thích đa thành phần)")
        for rank_i, row in enumerate(top10_df.itertuples(index=False), start=1):
            sal_str = (
                f"{row.salary_min_m:.0f}–{row.salary_max_m:.0f} triệu"
                if pd.notna(row.salary_min_m) and pd.notna(row.salary_max_m)
                else ("Thỏa thuận")
            )
            with st.container(border=True):
                col_info, col_score = st.columns([3, 1.4])
                with col_info:
                    st.markdown(f"### #{rank_i} {row.title}")
                    st.markdown(
                        f"**{row.company}** · 📍 {row.location} · 💰 {sal_str} · "
                        f"🕒 KN: {row.exp_years:.1f} năm · `{row.source}`"
                    )
                    if row.matched_skills:
                        st.markdown("✅ **Kỹ năng khớp:** " + ", ".join(f"`{s}`" for s in row.matched_skills))
                    if row.missing_skills:
                        st.markdown("📌 **Kỹ năng JD yêu cầu thêm:** " + ", ".join(f"`{s}`" for s in row.missing_skills))
                    with st.expander("Xem mô tả công việc"):
                        st.write(row.description if row.description else "Không có mô tả chi tiết.")

                with col_score:
                    st.metric("Điểm tổng hợp", f"{row.final_score * 100:.1f} / 100")
                    st.progress(min(1.0, max(0.0, row.s_sem)), text=f"Ngữ nghĩa: {row.s_sem:.2f}")
                    st.progress(min(1.0, max(0.0, row.s_skill)), text=f"Kỹ năng: {row.s_skill:.2f}")
                    st.progress(min(1.0, max(0.0, row.s_loc)), text=f"Địa điểm: {row.s_loc:.2f}")
                    st.progress(min(1.0, max(0.0, row.s_sal)), text=f"Lương: {row.s_sal:.2f}")
                    if is_warm:
                        st.progress(min(1.0, max(0.0, row.s_beh)), text=f"Hành vi (Warm): {row.s_beh:.2f}")
                    if st.button("👍 Ứng tuyển / Lưu tin", key=f"apply_{row.job_id}_{rank_i}"):
                        if row.idx not in st.session_state["applied_indices"]:
                            st.session_state["applied_indices"].append(row.idx)
                            st.rerun()

    with tab2:
        st.subheader("Thống kê dữ liệu tuyển dụng Việt Nam (`medajob` + `VietJobs.csv`)")
        c1, c2, c3 = st.columns(3)
        c1.metric("Tổng tin tuyển dụng", f"{len(jobs):,}")
        c2.metric("Hồ sơ ứng viên (medajob)", f"{len(users):,}")
        c3.metric("Lượt đánh giá thực (ratings)", f"{len(ratings):,}")

        col_l, col_r = st.columns(2)
        with col_l:
            loc_counts = jobs["location"].value_counts().head(10).reset_index()
            loc_counts.columns = ["Địa điểm", "Số lượng tin"]
            fig_loc = px.bar(loc_counts, x="Số lượng tin", y="Địa điểm", orientation="h", title="Top 10 Địa điểm tuyển dụng")
            fig_loc.update_layout(yaxis={"categoryorder": "total ascending"})
            st.plotly_chart(fig_loc, use_container_width=True)

        with col_r:
            cat_counts = jobs["category"].value_counts().head(10).reset_index()
            cat_counts.columns = ["Ngành nghề", "Số lượng tin"]
            fig_cat = px.bar(cat_counts, x="Số lượng tin", y="Ngành nghề", orientation="h", title="Top 10 Ngành nghề phổ biến")
            fig_cat.update_layout(yaxis={"categoryorder": "total ascending"})
            st.plotly_chart(fig_cat, use_container_width=True)

        # Top kỹ năng phổ biến
        skill_counter = Counter()
        for sk_list in jobs["skills"]:
            if sk_list is not None:
                skill_counter.update(sk_list)
        top_skills = pd.DataFrame(skill_counter.most_common(15), columns=["Kỹ năng", "Tần suất"])
        fig_sk = px.bar(top_skills, x="Kỹ năng", y="Tần suất", title="Top 15 Kỹ năng được yêu cầu nhiều nhất")
        st.plotly_chart(fig_sk, use_container_width=True)

    with tab3:
        st.subheader("Kết quả Thực nghiệm Offline trên CareerBuilder 2012")
        metrics_path = OUT_DIR / "careerbuilder_metrics.json"
        shap_path = OUT_DIR / "shap_summary.png"

        if not metrics_path.exists():
            st.info(
                "Chưa có file kết quả từ Colab/Kaggle (`data/outputs/careerbuilder_metrics.json`).\n\n"
                "**Hướng dẫn:** Sau khi chạy xong notebook `notebooks/train_cascade_colab.ipynb` trên Google Colab / Kaggle, "
                "hãy tải 2 file `careerbuilder_metrics.json` và `shap_summary.png` về thư mục `data/outputs/` — "
                "tab này sẽ tự động vẽ bảng so sánh Baseline, Warm vs Cold-Start và biểu đồ SHAP."
            )
        else:
            payload = json.loads(metrics_path.read_text(encoding="utf-8"))
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Tập dữ liệu", payload.get("dataset", "CareerBuilder 2012"))
            k2.metric("User đánh giá", f"{payload.get('n_eval_users', 0):,}")
            k3.metric("Stage-1 Recall@200", f"{payload.get('stage1_recall_at_200', 0):.4f}")
            k4.metric("Latency TB", f"{payload.get('avg_latency_ms', 0):.2f} ms")

            split_choice = st.radio("Nhóm người dùng:", ["all", "warm", "cold"], horizontal=True)
            rows_m = []
            for model_name, vals in payload["metrics"].items():
                entry = {"Mô hình": model_name}
                entry.update(vals.get(split_choice, {}))
                rows_m.append(entry)
            df_m = pd.DataFrame(rows_m)
            st.dataframe(df_m, use_container_width=True)

            if "NDCG@10" in df_m.columns:
                fig_m = px.bar(
                    df_m,
                    x="Mô hình",
                    y=["NDCG@10", "Recall@10", "MRR@10"],
                    barmode="group",
                    title=f"So sánh các mô hình trên tập {split_choice.upper()}",
                )
                st.plotly_chart(fig_m, use_container_width=True)

            if shap_path.exists():
                st.subheader("Giải thích mức độ đóng góp đặc trưng (SHAP — Tầng 2 LightGBM)")
                st.image(str(shap_path), use_container_width=True)


if __name__ == "__main__":
    main()
