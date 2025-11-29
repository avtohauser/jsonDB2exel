#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import os
import sys
from dataclasses import dataclass
from typing import Any, Dict, List, Optional

try:
    import orjson  # fastest
    def json_loads(b: bytes) -> Dict[str, Any]:
        return orjson.loads(b)
    def json_dumps(obj: Any) -> str:
        return orjson.dumps(obj).decode("utf-8")
except Exception:
    import json  # fallback
    def json_loads(b: bytes) -> Dict[str, Any]:
        return json.loads(b.decode("utf-8", errors="replace"))
    def json_dumps(obj: Any) -> str:
        return json.dumps(obj, ensure_ascii=False)

import xlsxwriter
from rich.console import Console
from rich.progress import Progress, BarColumn, TextColumn, TimeElapsedColumn, TimeRemainingColumn

EXCEL_MAX_ROWS = 1_048_576  # including header
DEFAULT_ROWS_PER_FILE = 750_000  # safe default for <=300MB in most cases


def safe_cell_value(v: Any) -> Any:
    """Convert JSON values to Excel-friendly values."""
    if v is None:
        return ""
    if isinstance(v, (str, int, float, bool)):
        return v
    # dict/list/etc -> JSON string
    try:
        return json_dumps(v)
    except Exception:
        return str(v)


def ensure_dir(p: str) -> None:
    os.makedirs(p, exist_ok=True)


def human_mb(n_bytes: int) -> float:
    return n_bytes / (1024 * 1024)


@dataclass
class WriterState:
    part_idx: int
    out_path: str
    workbook: xlsxwriter.Workbook
    sheet: Any
    row: int  # current data row index (1..)
    columns: List[str]
    col_index: Dict[str, int]


class JsonlToXlsxSplitter:
    def __init__(
        self,
        input_path: str,
        out_dir: str,
        base: str,
        max_mb: int,
        rows_per_file: int,
        safety_ratio: float,
        strict_schema: bool,
        columns_override: Optional[List[str]],
        sheet_name: str,
        verbose_errors: int,
    ):
        self.input_path = input_path
        self.out_dir = out_dir
        self.base = base
        self.max_bytes = int(max_mb * 1024 * 1024)
        self.rows_per_file = min(rows_per_file, EXCEL_MAX_ROWS - 1)  # reserve row 0 for header
        self.safety_bytes = int(self.max_bytes * safety_ratio)
        self.strict_schema = strict_schema
        self.columns_override = columns_override
        self.sheet_name = sheet_name
        self.verbose_errors = verbose_errors

        self.console = Console()
        self.error_count = 0
        self.error_samples_printed = 0

        ensure_dir(self.out_dir)

    def _make_writer(self, part_idx: int, columns: List[str]) -> WriterState:
        out_path = os.path.join(self.out_dir, f"{self.base}_part{part_idx:05d}.xlsx")

        wb = xlsxwriter.Workbook(
            out_path,
            {
                "constant_memory": True,
                "strings_to_urls": False,
                "nan_inf_to_errors": True,
            },
        )
        ws = wb.add_worksheet(self.sheet_name)

        header_fmt = wb.add_format(
            {"bold": True, "bg_color": "#111827", "font_color": "#F9FAFB", "border": 1}
        )
        ws.freeze_panes(1, 0)

        col_index = {c: i for i, c in enumerate(columns)}
        for i, c in enumerate(columns):
            ws.write(0, i, c, header_fmt)
            # lightweight nice widths
            ws.set_column(i, i, max(10, min(45, len(c) + 2)))

        return WriterState(
            part_idx=part_idx,
            out_path=out_path,
            workbook=wb,
            sheet=ws,
            row=1,
            columns=list(columns),
            col_index=col_index,
        )

    def _close_writer(self, st: WriterState) -> None:
        # Add autofilter over current used range
        last_row = max(1, st.row - 1)  # header+at least 1 row in filter range
        last_col = max(0, len(st.columns) - 1)
        try:
            st.sheet.autofilter(0, 0, last_row, last_col)
        except Exception:
            pass
        st.workbook.close()

        # Final size check
        try:
            size = os.path.getsize(st.out_path)
            if size > self.max_bytes:
                self.console.print(
                    f"[yellow]⚠ Файл больше лимита:[/] {os.path.basename(st.out_path)} "
                    f"= {human_mb(size):.1f} MB (лимит {human_mb(self.max_bytes):.0f} MB). "
                    f"Уменьши --rows-per-file или --safety."
                )
        except Exception:
            pass

    def _maybe_rotate_by_size(self, st: WriterState) -> bool:
        # Many writers only finalize at close, но файл растёт по ходу записи.
        try:
            if os.path.exists(st.out_path):
                size = os.path.getsize(st.out_path)
                return size >= self.safety_bytes
        except Exception:
            return False
        return False

    def run(self) -> None:
        if not os.path.isfile(self.input_path):
            raise FileNotFoundError(self.input_path)

        total_bytes = os.path.getsize(self.input_path)
        part_idx = 1
        st: Optional[WriterState] = None

        with open(self.input_path, "rb") as f, Progress(
            TextColumn("[bold]Конвертация[/]"),
            BarColumn(),
            TextColumn("{task.percentage:>6.2f}%"),
            TextColumn("•"),
            TextColumn("[cyan]{task.completed}/{task.total} bytes[/]"),
            TextColumn("•"),
            TimeElapsedColumn(),
            TextColumn("•"),
            TimeRemainingColumn(),
            console=self.console,
        ) as progress:
            task = progress.add_task("jsonl", total=total_bytes)

            def parse_first_record() -> Optional[Dict[str, Any]]:
                while True:
                    b = f.readline()
                    if not b:
                        return None
                    progress.update(task, advance=len(b))
                    b = b.strip()
                    if not b:
                        continue
                    # strip potential BOM
                    if b.startswith(b"\xef\xbb\xbf"):
                        b = b[3:]
                    try:
                        return json_loads(b)
                    except Exception as e:
                        self.error_count += 1
                        if self.error_samples_printed < self.verbose_errors:
                            self.console.print(f"[red]Bad JSON line (first pass):[/] {e}")
                            self.error_samples_printed += 1
                        continue

            first = parse_first_record()
            if first is None:
                self.console.print("[red]Пустой файл или нет валидных JSON строк.[/]")
                return

            if self.columns_override:
                columns = self.columns_override
            else:
                # Keep order from first record
                columns = list(first.keys())

            st = self._make_writer(part_idx, columns)
            self._write_record(st, first)

            # Main loop
            bytes_since_size_check = 0
            while True:
                b = f.readline()
                if not b:
                    break
                progress.update(task, advance=len(b))
                bytes_since_size_check += len(b)

                b = b.strip()
                if not b:
                    continue
                if b.startswith(b"\xef\xbb\xbf"):
                    b = b[3:]

                try:
                    rec = json_loads(b)
                except Exception as e:
                    self.error_count += 1
                    if self.error_samples_printed < self.verbose_errors:
                        self.console.print(f"[red]Bad JSON line:[/] {e}")
                        self.error_samples_printed += 1
                    continue

                assert st is not None

                # rotate by row count
                if st.row > self.rows_per_file:
                    self._close_writer(st)
                    part_idx += 1
                    st = self._make_writer(part_idx, st.columns)

                # rotate by approximate file size (check not too often)
                if bytes_since_size_check >= 2_000_000:  # every ~2MB input
                    bytes_since_size_check = 0
                    if self._maybe_rotate_by_size(st) and st.row > 2_000:  # don't rotate too early
                        self._close_writer(st)
                        part_idx += 1
                        st = self._make_writer(part_idx, st.columns)

                self._write_record(st, rec)

            assert st is not None
            self._close_writer(st)

        self.console.print(
            f"[green]✅ Готово.[/] Ошибок JSON строк: {self.error_count}. "
            f"Файлы в: {os.path.abspath(self.out_dir)}"
        )

    def _write_record(self, st: WriterState, rec: Dict[str, Any]) -> None:
        # Extend schema if needed
        if not self.strict_schema:
            for k in rec.keys():
                if k not in st.col_index:
                    st.col_index[k] = len(st.columns)
                    st.columns.append(k)
                    st.sheet.write(0, st.col_index[k], k)  # header
                    st.sheet.set_column(st.col_index[k], st.col_index[k], max(10, min(45, len(k) + 2)))

        # Build row aligned to columns (fast enough for small number of cols)
        if self.columns_override or self.strict_schema:
            cols = st.columns
        else:
            cols = st.columns

        row_vals = ["" for _ in range(len(cols))]
        for k, v in rec.items():
            idx = st.col_index.get(k)
            if idx is None:
                continue
            row_vals[idx] = safe_cell_value(v)

        st.sheet.write_row(st.row, 0, row_vals)
        st.row += 1


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Convert JSONL/NDJSON (1 JSON per line) to split XLSX parts (<= max size), streaming-safe."
    )
    p.add_argument("input", help="Path to .jsonl/.ndjson file")
    p.add_argument("-o", "--out-dir", default="out_xlsx", help="Output directory")
    p.add_argument("--base", default="export", help="Base name for output files")
    p.add_argument("--max-mb", type=int, default=300, help="Max size per XLSX file (MB)")
    p.add_argument("--rows-per-file", type=int, default=DEFAULT_ROWS_PER_FILE,
                   help=f"Max data rows per XLSX file (Excel limit: {EXCEL_MAX_ROWS-1})")
    p.add_argument("--safety", type=float, default=0.92,
                   help="Rotate earlier by size: max_bytes * safety (0.92 = 92%% of limit)")
    p.add_argument("--strict-schema", action="store_true",
                   help="Do not add new columns if new keys appear later")
    p.add_argument("--columns", default="",
                   help="Comma-separated columns order. If set, only these columns are exported.")
    p.add_argument("--sheet-name", default="data", help="Worksheet name")
    p.add_argument("--verbose-errors", type=int, default=5,
                   help="How many JSON parse errors to print (rest are counted silently)")
    return p.parse_args()


def main() -> None:
    args = parse_args()
    cols_override = [c.strip() for c in args.columns.split(",") if c.strip()] or None

    conv = JsonlToXlsxSplitter(
        input_path=args.input,
        out_dir=args.out_dir,
        base=args.base,
        max_mb=args.max_mb,
        rows_per_file=args.rows_per_file,
        safety_ratio=args.safety,
        strict_schema=args.strict_schema,
        columns_override=cols_override,
        sheet_name=args.sheet_name,
        verbose_errors=args.verbose_errors,
    )
    conv.run()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nInterrupted.", file=sys.stderr)
        sys.exit(130)
