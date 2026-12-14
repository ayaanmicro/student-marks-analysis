"""Regression test verifying sidebar filters do not break when switching datasets."""

from __future__ import annotations

from pathlib import Path
import re

from streamlit.testing.v1 import AppTest

PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_CSV = PROJECT_DIR / "output" / "cleaned_student.csv"
TEST1_CSV = PROJECT_DIR / "sample_data" / "test1_messy_marks_out_of_50.csv"


def _run_switchable_app() -> None:
    """Run app.main() using the active dataset stored in st.session_state."""
    from pathlib import Path as _Path
    import sys as _sys
    from unittest.mock import patch as _patch
    import streamlit as _st

    _project_dir = _Path(_st.session_state["_project_dir"])
    if str(_project_dir) not in _sys.path:
        _sys.path.insert(0, str(_project_dir))
    import app as _app

    dataset_choice = _st.session_state.get("_test_dataset", "default")
    if dataset_choice == "test1":
        _path = _project_dir / "sample_data" / "test1_messy_marks_out_of_50.csv"
        _return = (_path.read_bytes(), "test1_messy_marks_out_of_50.csv", True)
    else:
        _path = _project_dir / "output" / "cleaned_student.csv"
        _return = (_path.read_bytes(), "output/cleaned_student.csv", False)

    with _patch.object(_app, "render_sidebar_upload", return_value=_return):
        _app.main()


def _extract_filtered_count(at: AppTest) -> int:
    """Parse 'Showing **X** of **Y** students' from app captions."""
    for cap in at.caption:
        match = re.search(r"Showing \*\*([\d,]+)\*\* of \*\*([\d,]+)\*\* students", cap.value)
        if match:
            return int(match.group(1).replace(",", ""))
    raise AssertionError("Could not find filtered student count caption.")


def _assert_all_filters_selected(at: AppTest, step_name: str) -> int:
    """Assert no exceptions/empty-filter warnings, row count > 0, and every filter has all options selected."""
    assert not at.exception, f"{step_name}: unexpected exception {at.exception}"
    for warn in at.warning:
        assert "No student records match" not in warn.value, f"{step_name}: {warn.value}"

    filtered_count = _extract_filtered_count(at)
    assert filtered_count > 0, f"{step_name}: filtered_count={filtered_count} (expected > 0)"

    filter_multiselects = [ms for ms in at.multiselect if str(ms.key or "").startswith("flt_")]
    assert filter_multiselects, f"{step_name}: no sidebar filter multiselects found"
    for ms in filter_multiselects:
        assert len(ms.value) == len(ms.options) and set(ms.value) == set(ms.options), (
            f"{step_name}: filter '{ms.label}' ({ms.key}) missing options: "
            f"selected={ms.value} vs options={ms.options}"
        )
    return filtered_count


def test_dataset_switching_preserves_full_filters() -> None:
    """Load default -> switch to test1_messy_marks_out_of_50.csv -> switch back -> verify filters."""
    assert DEFAULT_CSV.exists(), f"Missing {DEFAULT_CSV}"
    assert TEST1_CSV.exists(), f"Missing {TEST1_CSV}"

    at = AppTest.from_function(_run_switchable_app, default_timeout=30)

    # Step 1: Load default dataset
    at.session_state["_project_dir"] = str(PROJECT_DIR)
    at.session_state["_test_dataset"] = "default"
    at.run()
    count_1 = _assert_all_filters_selected(at, "Step 1 (Default dataset)")

    # Step 2: Switch to test1_messy_marks_out_of_50.csv in the same session
    at.session_state["_test_dataset"] = "test1"
    at.run()
    count_2 = _assert_all_filters_selected(at, "Step 2 (test1_messy_marks_out_of_50.csv)")

    # Step 3: Switch back to the default dataset in the same session
    at.session_state["_test_dataset"] = "default"
    at.run()
    count_3 = _assert_all_filters_selected(at, "Step 3 (Back to default dataset)")

    # Step 4: Narrow a filter, then click 'Reset filters' and verify all options restore
    gender_flt = [ms for ms in at.multiselect if ms.label == "Gender"][0]
    gender_flt.set_value(["male"]).run()
    assert _extract_filtered_count(at) < count_3
    at.button(key="reset_filters_btn").click().run()
    count_4 = _assert_all_filters_selected(at, "Step 4 (After Reset filters)")

    print(
        f"PASS: Step 1={count_1:,} rows | Step 2={count_2:,} rows | "
        f"Step 3={count_3:,} rows | Step 4 (Reset)={count_4:,} rows"
    )


if __name__ == "__main__":
    test_dataset_switching_preserves_full_filters()
