import csv
import os
from collections import defaultdict
from collections.abc import Iterable
from contextlib import ExitStack
from pathlib import Path
from typing import TextIO


def merge_csv_streams(
    streams: Iterable[TextIO],
    output: str = "merged.csv",
    force: bool = False,
    pad_headers: bool = False,
):
    if not force and os.path.exists(output):
        raise FileExistsError(f"Output file already exists: {output}")

    data = defaultdict(list)

    for stream in streams:
        reader = csv.reader(stream)
        try:
            headers = next(reader)
        except StopIteration as e:
            raise ValueError("CSV input is empty.") from e

        rows = []
        for row in reader:
            if any(cell.strip() != "" for cell in row):
                rows.append(row)

        if not rows:
            raise ValueError("CSV input contains no data rows.")

        for header, col in zip(headers, zip(*rows, strict=True), strict=True):
            if header.strip().lower() == "delete":
                continue
            data[header].append(list(col))

    max_width = max((len(runs) for runs in data.values()), default=0)
    row_count = next(
        (len(runs[0]) for runs in data.values() if runs and runs[0]),
        0,
    )

    out_headers = []
    out_columns = []
    for header, runs in data.items():
        for run_col in runs:
            out_headers.append(header)
            out_columns.append(run_col)

        if pad_headers and len(runs) < max_width:
            missing = max_width - len(runs)
            for _ in range(missing):
                out_headers.append(header)
                out_columns.append([""] * row_count)

    output_path = Path(output)
    if output_path.parent != Path(""):
        output_path.parent.mkdir(parents=True, exist_ok=True)

    mode = "w" if force else "x"
    with open(output, mode, newline="") as f:
        writer = csv.writer(f)
        writer.writerow(out_headers)
        writer.writerows(zip(*out_columns, strict=True))


def merge_csv(
    files: list[str],
    output: str = "merged.csv",
    force: bool = False,
    pad_headers: bool = False,
):
    if not force and os.path.exists(output):
        raise FileExistsError(f"Output file already exists: {output}")

    with ExitStack() as stack:
        streams = [
            stack.enter_context(open(filename, newline="")) for filename in files
        ]
        merge_csv_streams(
            streams,
            output=output,
            force=force,
            pad_headers=pad_headers,
        )
