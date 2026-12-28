import csv
import io
from pathlib import Path

import pytest

from teal_csv.csv_merger import merge_csv_streams


def _read_csv_rows(path: Path) -> list[list[str]]:
    with path.open(newline="") as f:
        return list(csv.reader(f))


def test_merge_unpadded_drops_delete_and_skips_blank_rows(tmp_path: Path):
    stream_a = io.StringIO("a,delete,b,c\n1,x,2,3\n   , ,   ,   \n6,y,7,8\n")
    stream_b = io.StringIO("DELETE,c,d\nignored,9,4\n\nignored2,0,5\n")
    output = tmp_path / "merged.csv"

    merge_csv_streams([stream_a, stream_b], output=str(output), pad_headers=False)

    assert _read_csv_rows(output) == [
        ["a", "b", "c", "c", "d"],
        ["1", "2", "3", "9", "4"],
        ["6", "7", "8", "0", "5"],
    ]


def test_merge_padded_matches_example_and_handles_delete_and_blank_rows(tmp_path: Path):
    stream = io.StringIO(
        "a,b,c,c,d,d,e,e,f,g,DELETE\n"
        "1,2,3,3,4,4,5,5,6,7,drop1\n"
        " , , , , , , , , , ,   \n"
        "6,7,8,8,9,9,0,0,1,2,drop2\n"
    )
    output = tmp_path / "padded.csv"

    merge_csv_streams([stream], output=str(output), pad_headers=True)

    assert _read_csv_rows(output) == [
        ["a", "a", "b", "b", "c", "c", "d", "d", "e", "e", "f", "f", "g", "g"],
        ["1", "", "2", "", "3", "3", "4", "4", "5", "5", "6", "", "7", ""],
        ["6", "", "7", "", "8", "8", "9", "9", "0", "0", "1", "", "2", ""],
    ]


def test_merge_padded_across_multiple_streams_with_delete(tmp_path: Path):
    stream_1 = io.StringIO("x,Delete,y\n1,skip,2\n3,skip,4\n")
    stream_2 = io.StringIO("y,y,z\n5,6,7\n8,9,0\n")
    output = tmp_path / "multi_padded.csv"

    merge_csv_streams([stream_1, stream_2], output=str(output), pad_headers=True)

    # 'y' has 3 columns (max width), 'x' has 1 (needs 2 padding cols), 'z' has 1 (needs 2 padding cols).
    assert _read_csv_rows(output) == [
        ["x", "x", "x", "y", "y", "y", "z", "z", "z"],
        ["1", "", "", "2", "5", "6", "7", "", ""],
        ["3", "", "", "4", "8", "9", "0", "", ""],
    ]


def test_merge_empty_stream_raises(tmp_path: Path):
    output = tmp_path / "out.csv"
    with pytest.raises(ValueError, match="empty"):
        merge_csv_streams([io.StringIO("")], output=str(output))


def test_merge_only_blank_rows_raises(tmp_path: Path):
    stream = io.StringIO("a,b\n   ,\n\n\t  \n")
    output = tmp_path / "out.csv"
    with pytest.raises(ValueError, match="no data rows"):
        merge_csv_streams([stream], output=str(output))


def test_merge_respects_force_flag(tmp_path: Path):
    output = tmp_path / "exists.csv"
    output.write_text("existing\n", encoding="utf-8")

    stream = io.StringIO("a\n1\n")
    with pytest.raises(FileExistsError):
        merge_csv_streams([stream], output=str(output), force=False)

    stream.seek(0)
    merge_csv_streams([stream], output=str(output), force=True)
    assert _read_csv_rows(output) == [["a"], ["1"]]
