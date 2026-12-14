# Sample Test Data

`test1_messy_marks_out_of_50.csv` is **synthetic test data** created to test general dataset upload, automatic cleaning, and custom mark scales.

When uploading this file in the dashboard, use:
- **Maximum Marks (per subject):** `50`
- **Pass Mark (per subject):** `20`

It intentionally includes messy formatting (leading/trailing spaces, mixed casing in `Gender`, missing markers like `NA` and `-`, blank cells, duplicate `RollNo` entries, `"absent"` text in marks, and out-of-range outlier scores) to exercise the Data Quality Report.
