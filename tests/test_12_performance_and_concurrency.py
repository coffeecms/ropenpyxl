"""Performance smoke tests, streaming-memory checks and concurrency tests."""

from __future__ import annotations

import concurrent.futures
import gc
import io
import os
import tempfile
import time
import tracemalloc
from pathlib import Path

import pytest

import ropenpyxl as rp

from conftest import ASSETS

psutil = pytest.importorskip("psutil")


def _process_rss_mb() -> float:
    return psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024)


@pytest.mark.benchmark
def test_large_fixture_streaming_speed_and_correctness() -> None:
    path = ASSETS / "large_5000.xlsx"
    # Warm up imports and allocator.
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as warm:
        list(warm["Sheet1"].values)

    start = time.perf_counter()
    with rp.load_workbook(path, read_only=True) as wb:
        sheet = wb["Sales"]
        cells = 0
        rows = 0
        for row in sheet.iter_rows(values_only=True):
            rows += 1
            cells += len(row)
    ours = time.perf_counter() - start
    assert rows == 5001 and cells == 5001 * 8

    import openpyxl

    start = time.perf_counter()
    wb2 = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheet2 = wb2["Sales"]
    cells2 = sum(len(row) for row in sheet2.iter_rows(values_only=True))
    wb2.close()
    baseline = time.perf_counter() - start
    assert cells2 == cells
    assert ours < 5.0, f"streaming read unexpectedly slow: {ours:.3f}s"
    assert ours < baseline / 1.2, f"ours={ours:.3f}s openpyxl={baseline:.3f}s"


@pytest.mark.benchmark
def test_write_only_low_memory_speed_smoke(tmp_path: Path) -> None:
    rows = 10_000
    path = tmp_path / "perf.xlsx"
    start = time.perf_counter()
    wb = rp.Workbook(write_only=True, memory_mode="low_memory")
    ws = wb.add_worksheet("Data")
    ws.append(["id", "name", "value", "flag", "note"])
    ws.append_rows(
        ([i, f"name-{i}", i * 1.25, i % 2 == 0, None] for i in range(rows))
    )
    wb.save(path)
    elapsed = time.perf_counter() - start
    assert elapsed < 8.0, f"low-memory write unexpectedly slow: {elapsed:.3f}s"
    assert path.stat().st_size > 10_000

    with rp.load_workbook(path, read_only=True) as ro:
        sheet = ro["Data"]
        assert sheet.max_row == rows + 1
        last = next(sheet.iter_rows(min_row=rows + 1, max_row=rows + 1, values_only=True))
        assert last[:4] == (rows - 1, f"name-{rows - 1}", (rows - 1) * 1.25, (rows - 1) % 2 == 0)


def test_large_fixture_random_access_matches_iteration() -> None:
    with rp.load_workbook(ASSETS / "large_5000.xlsx", read_only=True) as wb:
        sheet = wb["Sales"]
        for row_number in (1, 2, 123, 2500, 4999, 5001):
            row = next(sheet.iter_rows(min_row=row_number, max_row=row_number, values_only=True))
            for col in (1, 4, 6, 8):
                assert sheet.cell(row_number, col).value == row[col - 1]


@pytest.mark.slow
def test_streaming_read_python_memory_stays_bounded() -> None:
    with rp.load_workbook(ASSETS / "large_5000.xlsx", read_only=True) as wb:
        sheet = wb["Sales"]
        # Warm the sheet cache before measuring Python allocations.
        next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
        gc.collect()
        tracemalloc.start()
        count = 0
        for row in sheet.iter_rows(values_only=True):
            count += len(row)
        _, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()
        assert count == 5001 * 8
        # Rows are materialised one at a time; Python peak stays far below the
        # size of a fully materialised 40k-cell Python matrix.
        assert peak < 8 * 1024 * 1024, f"Python peak allocation was {peak / 1e6:.1f} MB"


@pytest.mark.slow
def test_low_memory_write_keeps_rss_bounded(tmp_path: Path) -> None:
    path = tmp_path / "rss.xlsx"
    gc.collect()
    before = _process_rss_mb()
    wb = rp.Workbook(write_only=True, memory_mode="low_memory")
    ws = wb.add_worksheet("Big")
    ws.append(["id", "a", "b", "c", "d", "e", "f"])
    ws.append_rows(([i, i + 1, i + 2, i + 3, i + 4, i + 5, f"text-{i}"] for i in range(25_000)))
    wb.save(path)
    gc.collect()
    after = _process_rss_mb()
    growth = after - before
    assert growth < 120, f"RSS grew by {growth:.1f} MB while streaming 25k rows"
    assert path.exists()


@pytest.mark.slow
def test_constant_memory_write_large(tmp_path: Path) -> None:
    path = tmp_path / "constant.xlsx"
    wb = rp.Workbook(write_only=True, memory_mode="constant_memory")
    ws = wb.add_worksheet("Big")
    ws.append(["id", "value", "text"])
    ws.append_rows(([i, i / 2, f"row-{i}"] for i in range(20_000)))
    wb.save(path)
    with rp.load_workbook(path, read_only=True) as ro:
        sheet = ro["Big"]
        assert sheet.max_row == 20_001
        last = next(sheet.iter_rows(min_row=20_001, max_row=20_001, values_only=True))
        assert last == (19_999, 9_999.5, "row-19999")


@pytest.mark.slow
def test_native_copy_of_generated_large_workbook(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    target = tmp_path / "copy.xlsx"
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("Data")
    ws.append(["id", "label", "value"])
    ws.append_rows(([i, f"label-{i}", i * 0.5] for i in range(15_000)))
    wb.save(source)

    start = time.perf_counter()
    rp.copy_workbook(source, target)
    elapsed = time.perf_counter() - start
    assert elapsed < 10.0
    with rp.load_workbook(target, read_only=True) as ro:
        sheet = ro["Data"]
        assert sheet.max_row == 15_001
        assert sheet["B2"].value == "label-0"
        assert sheet["C15001"].value == 14_999 * 0.5


def test_multiple_iterators_on_same_readonly_sheet() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        first = sheet.iter_rows(min_row=1, max_row=3, min_col=1, max_col=2, values_only=True)
        second = sheet.iter_rows(min_row=8, max_row=9, min_col=1, max_col=2, values_only=True)
        assert next(first) == ("id", "name")
        assert next(second) == ("Total", None)
        assert next(first) == (1, "Alice")
        assert next(second) == ("=1+1", None)
        with pytest.raises(StopIteration):
            next(second)
        assert list(first) == [(2, "Bob")]


def test_concurrent_writes_to_separate_files(tmp_path: Path) -> None:
    def write_one(task: int) -> Path:
        target = tmp_path / f"task_{task}.xlsx"
        wb = rp.Workbook(write_only=True)
        ws = wb.add_worksheet(f"Task{task}")
        ws.append(["task", "index", "value"])
        ws.append_rows(([task, i, i * task] for i in range(1, 501)))
        wb.save(target)
        return target

    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
        paths = list(pool.map(write_one, range(6)))

    assert len(paths) == 6
    for task, path in enumerate(paths):
        with rp.load_workbook(path, read_only=True) as wb:
            sheet = wb[f"Task{task}"]
            assert sheet.max_row == 501
            last = next(sheet.iter_rows(min_row=501, max_row=501, values_only=True))
            assert last == (task, 500, 500 * task)


def test_concurrent_reads_of_same_file() -> None:
    def read_sum(_: int) -> float:
        with rp.load_workbook(ASSETS / "large_5000.xlsx", read_only=True) as wb:
            sheet = wb["Sales"]
            return sum(
                row[0]
                for row in sheet.iter_rows(min_row=2, max_row=5001, min_col=5, max_col=5, values_only=True)
            )

    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
        totals = list(pool.map(read_sum, range(6)))
    assert len(set(totals)) == 1
    assert totals[0] > 0


def test_shared_readonly_workbook_used_by_multiple_threads() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx", read_only=True)
    try:
        def consume(_: int) -> tuple[int, int]:
            sheet = wb["Sheet1"]
            rows = list(sheet.iter_rows(min_row=1, max_row=6, min_col=1, max_col=4, values_only=True))
            return len(rows), sum(1 for row in rows if row[1] is not None)

        with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
            results = list(pool.map(consume, range(8)))
        # Rows 1-6, column B: header, Alice, Bob, Chi, Dũng, None -> 5 non-null.
        assert set(results) == {(6, 5)}
    finally:
        wb.close()


def test_concurrent_mixed_read_write() -> None:
    def job(index: int) -> int:
        if index % 2 == 0:
            data = rp.write_records(({"i": i, "job": index} for i in range(200)))
            return len(rp.read_records(data))
        with rp.load_workbook(ASSETS / "formulas_cached.xlsx", read_only=True, data_only=True) as wb:
            return int(wb["Calc"]["C2"].value)

    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
        results = list(pool.map(job, range(16)))
    assert results == [200 if i % 2 == 0 else 30 for i in range(16)]


def test_file_handles_are_released_for_deletion(tmp_path: Path) -> None:
    target = tmp_path / "open_readonly.xlsx"
    target.write_bytes((ASSETS / "basic.xlsx").read_bytes())
    wb = rp.load_workbook(target, read_only=True)
    _ = wb["Sheet1"]["A1"].value
    wb.close()
    os.unlink(target)
    assert not target.exists()

    target2 = tmp_path / "open_loaded.xlsx"
    target2.write_bytes((ASSETS / "basic.xlsx").read_bytes())
    wb2 = rp.load_workbook(target2)
    _ = wb2["Sheet1"]["A1"].value
    wb2.close()
    os.unlink(target2)
    assert not target2.exists()

    target3 = tmp_path / "iter_excel.xlsx"
    target3.write_bytes((ASSETS / "basic.xlsx").read_bytes())
    generator = rp.iter_excel(target3, "Sheet1")
    next(generator)
    generator.close()
    os.unlink(target3)
    assert not target3.exists()


def test_repeated_open_close_cycles(tmp_path: Path) -> None:
    target = tmp_path / "cycle.xlsx"
    payload = (ASSETS / "basic.xlsx").read_bytes()
    target.write_bytes(payload)
    for index in range(30):
        with rp.load_workbook(target, read_only=True) as wb:
            assert wb["Sheet1"]["B2"].value == "Alice"
        wb2 = rp.load_workbook(target)
        wb2["Sheet1"]["A1"] = f"cycle-{index}"
        if index % 5 == 0:
            data = wb2.to_bytes()
            assert len(data) > 1000
        wb2.close()


def test_write_only_temp_files_are_cleaned_up(tmp_path: Path) -> None:
    spool = tmp_path / "spool"
    spool.mkdir()
    wb = rp.Workbook(write_only=True, memory_mode="low_memory", temp_dir=spool)
    ws = wb.add_worksheet("S")
    ws.append_rows(([i, i * 2] for i in range(5000)))
    wb.save(tmp_path / "out.xlsx")
    assert list(spool.iterdir()) == []
    assert (tmp_path / "out.xlsx").exists()


def test_large_shared_strings_inline_and_shared(tmp_path: Path) -> None:
    shared = [f"region-{i % 5}" for i in range(2000)]
    for mode in ("low_memory", "standard"):
        path = tmp_path / f"strings_{mode}.xlsx"
        wb = rp.Workbook(write_only=True, memory_mode=mode)
        ws = wb.add_worksheet("S")
        ws.append_rows(([i, shared[i]] for i in range(len(shared))))
        wb.save(path)
        with rp.load_workbook(path, read_only=True) as ro:
            values = list(ro["S"].iter_rows(min_row=1, max_row=2000, min_col=2, max_col=2, values_only=True))
        assert [row[0] for row in values] == shared


def test_python_rows_written_without_copying_are_independent(tmp_path: Path) -> None:
    # A generator that mutates its yielded list after each iteration must not
    # corrupt rows already handed to the native writer.
    def rows():
        buffer = [0, 0, 0]
        for i in range(100):
            buffer[0] = i
            buffer[1] = i * 2
            buffer[2] = i * 3
            yield buffer

    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append_rows(rows())
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        values = list(ro["S"].values)
    assert values[0] == (0, 0, 0)
    assert values[50] == (50, 100, 150)
    assert values[99] == (99, 198, 297)


def test_benchmark_read_vs_openpyxl_normal_mode_is_much_faster() -> None:
    """Sanity-check the headline speed-up against openpyxl's default (non read-only) loader."""
    import openpyxl

    path = ASSETS / "large_5000.xlsx"
    start = time.perf_counter()
    with rp.load_workbook(path, read_only=True) as wb:
        _ = sum(1 for _ in wb["Sales"].iter_rows(values_only=True))
    ours = time.perf_counter() - start

    start = time.perf_counter()
    wb = openpyxl.load_workbook(path, data_only=True)
    _ = sum(1 for _ in wb["Sales"].iter_rows(values_only=True))
    wb.close()
    baseline = time.perf_counter() - start
    assert ours < baseline, f"ours={ours:.3f}s openpyxl-normal={baseline:.3f}s"
