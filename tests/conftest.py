import csv

import pytest


@pytest.fixture
def write_csv():
    def _write(path, rows):
        with open(path, "w", newline="", encoding="utf-8") as handle:
            csv.writer(handle).writerows(rows)
        return path

    return _write


@pytest.fixture
def roster(write_csv, tmp_path):
    path = tmp_path / "class.csv"
    write_csv(
        path,
        [
            ["Student ID", "Name"],
            ["S001", "Alice"],
            ["S002", "Ben"],
            ["S003", "Chloe"],
        ],
    )
    return path
