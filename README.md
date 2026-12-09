# Hybrid Job Recommendation System — Cascade 3 Tầng

Dự án đồ án xây dựng hệ thống gợi ý việc làm lai theo kiến trúc **Cascade 3 tầng** (`Recall → Ranking → Re-ranking`) kết hợp **Transformer Bi-Encoder**, **GNN (LightGCN)**, **LightGBM + SHAP** và cơ chế **Cold-Start Switching**.

## Cấu trúc thư mục
```text
hybrid-job-recsys/
├── scripts/
│   ├── 01_prepare_careerbuilder.py   # Streaming jobs.tsv (3.4GB) -> Parquet gọn nhẹ cho Colab/Kaggle
│   └── 02_prepare_vietnamese.py      # Hợp nhất medajob + VietJobs.csv -> Parquet cho Demo & Colab
├── notebooks/
│   └── train_cascade_colab.ipynb     # Notebook train & benchmark đầy đủ trên Google Colab / Kaggle GPU
├── app/
│   └── streamlit_app.py              # Giao diện Demo Streamlit 3 tab (Gợi ý + EDA + Kết quả Benchmark)
├── data/
│   ├── processed/                    # Chứa file .parquet sau khi tiền xử lý
│   └── outputs/                      # Đặt careerbuilder_metrics.json & shap_summary.png từ Colab về đây
└── requirements.txt
```

## Hướng dẫn chạy nhanh

### Bước 1: Tiền xử lý dữ liệu cục bộ (chỉ chạy 1 lần)
```powershell
python scripts/01_prepare_careerbuilder.py --windows 1
python scripts/02_prepare_vietnamese.py --max-vietjobs 12000
```

### Bước 2: Huấn luyện & Đánh giá trên Google Colab / Kaggle GPU
1. Upload thư mục `data/processed/` lên Google Drive (hoặc tạo Kaggle Dataset).
2. Mở file `notebooks/train_cascade_colab.ipynb` trên Colab/Kaggle (bật GPU T4/P100), chỉnh `DATA_DIR` và chạy tuần tự các cell.
3. Tải `careerbuilder_metrics.json`, `shap_summary.png` đặt vào `data/outputs/` (và `vn_job_embeddings.npy` đặt vào `data/processed/vietnamese/`).

### Bước 3: Chạy giao diện Demo Streamlit
```powershell
streamlit run app/streamlit_app.py
```
