"""check_filings.py must pass the real workbook and catch a wrong figure."""
import shutil

import check_filings
import xlsx_surgery


def wrong_figures():
    wrong = []
    for row in check_filings.compare():
        if abs(row["workbook"] - row["filed"]) > 0.001:
            wrong.append((row["sheet"], row["cell"]))
    return wrong


def test_every_figure_matches_the_filings():
    assert len(check_filings.compare()) == 255
    assert wrong_figures() == []


def test_a_copying_error_is_caught(tmp_path, monkeypatch):
    """Put back the wrong 2025 earnings per share that the workbook used to have."""
    copy = tmp_path / "model.xlsx"
    shutil.copyfile(check_filings.WORKBOOK, copy)
    xlsx_surgery.set_cached_value(copy, "IS", "F42", 7.50)
    monkeypatch.setattr(check_filings, "WORKBOOK", copy)
    assert wrong_figures() == [("IS", "F42")]


def test_numbers_in_brackets_are_negative():
    assert check_filings.to_number("(3,068)") == -3068
    assert check_filings.to_number("7.49") == 7.49


def test_labels_are_found_with_stray_spaces():
    text = "Ter m debt 9,822 11,128 Term debt 95,281 98,959"
    end = check_filings.find_label(text, "Term debt", 2)
    assert text[end:].split()[0] == "95,281"
