# Student Marks Analysis Dashboard

An interactive Streamlit web application for cleaning, exploring, querying, and visualizing student exam marks from the bundled Student Performance dataset or any uploaded CSV/Excel marks file.

Live app: https://student-marks-analysis-0.streamlit.app/

## Features

- **Upload any marks dataset**: Accepts `.csv` (auto-delimiter detection with `latin-1` fallback), `.xlsx`, and `.xls` files up to 50 MB, processed strictly in memory.
- **Interactive column mapping & scale**: Auto-suggests subject score columns, optional student ID/name column, category filter columns, Maximum Marks, and Pass Mark (defaulting to 40% of Maximum Marks).
- **Automatic cleaning & Data Quality Report**: Trims headers and text, replaces missing markers (`NA`, `N/A`, `-`, blanks), merges category case variants by most frequent spelling, sets text blanks to `"Unknown"`, fills non-subject numeric blanks with the median, deduplicates by ID (or optionally exact duplicates), drops blank/out-of-range scores, and reports counts for every step.
- **Dynamic sidebar filters**: Filter by mapped categories and subjects with dataset-scoped keys and a one-click **Reset filters** button.
- **Interactive Plotly charts**: Subject-wise averages, score distribution (histogram and box plot), correlation heatmap (when 2+ subjects are selected), Grade Tier donut chart, and per-category comparisons.
- **Student search & individual report**: Search by RowID, ID/name, or attributes to inspect an individual student's marks against group averages.
- **Read-only SQL Explorer**: Query the full cleaned `students` table in an in-memory SQLite database (`PRAGMA query_only = ON`, 5-second timeout, 1,000-row limit) using 5 presets or custom `SELECT`/`WITH` SQL.
- **Exports**: Download filtered results (CSV/Excel), the full cleaned dataset (CSV/Excel), SQL query results (CSV), and a self-contained offline HTML report.

## Tech Stack

- **Python** (with built-in `sqlite3`, `csv`, `hashlib`, `pathlib`)
- **Streamlit** (UI, caching, testing)
- **Pandas** (data cleaning and aggregation)
- **Plotly** (interactive charts and HTML export)
- **OpenPyXL & xlrd** (`.xlsx` and `.xls` Excel support)

## Folder Structure

```text
.
├── app.py                     # Main Streamlit application
├── requirements.txt           # Pinned Python dependencies
├── README.md                  # Project documentation
├── LICENSE                    # MIT License
├── .gitignore                 # Git ignore rules
├── .streamlit/
│   └── config.toml            # Streamlit upload limit, telemetry, and theme config
├── output/
│   └── cleaned_student.csv    # Default cleaned dataset (30,641 students)
├── sample_data/
│   ├── README.md              # Notes on synthetic sample dataset
│   └── test1_messy_marks_out_of_50.csv
├── student_score.csv          # Raw source dataset (fallback if cleaned CSV is absent)
├── load_data.py               # Standalone inspection script
├── clean_data.py              # Standalone data cleaning script
├── analysis.py                # Standalone pandas analysis script
├── visualization.py           # Standalone matplotlib/seaborn chart script
└── test_dataset_switch.py     # Streamlit AppTest dataset-switching regression test
```

## How to Run Locally

1. Install dependencies:

```powershell
pip install -r requirements.txt
```

2. Start the Streamlit app:

```powershell
python -m streamlit run app.py
```

## Default Dataset

When no file is uploaded, the app automatically loads `output/cleaned_student.csv` (30,641 student records across `MathScore`, `ReadingScore`, and `WritingScore`). If `output/cleaned_student.csv` does not exist, it automatically falls back to `student_score.csv` and cleans it in memory on startup.

## Assumptions

- **Pass mark and grade tiers**: The default pass mark of `40` (40% of Maximum Marks, applied per subject — a student passes only when every selected subject meets or exceeds the pass mark) and the Grade Tier thresholds (`> 85%` Excellent, `>= 70%` Good, `>= 50%` Average, `< 50%` At Risk) are my own rules defined for this project.
- **Missing values**: Missing text values are labeled `"Unknown"` and missing non-subject numeric values (such as `NrSiblings`) are filled with the column median; rows with missing or out-of-range subject scores are excluded from analysis.

## Limitations

- Maximum file upload size is capped at **50 MB** (and files exceeding **200,000** rows may run slowly in memory).
- Uploaded files are processed in memory and are not persisted across sessions.
- The SQL Explorer executes read-only `SELECT`/`WITH` queries only, caps results at **1,000** rows, and aborts queries running longer than **5 seconds**.
- Large datasets in the browser preview and student search dropdown are capped (`500` preview rows, `200` search matches shown) for responsiveness.
