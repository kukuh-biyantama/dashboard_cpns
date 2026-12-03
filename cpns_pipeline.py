#!/usr/bin/env python3
"""Download public SSCASN formasi data and save Excel, JSON, CSV, and summary files."""

from __future__ import annotations

import argparse
import csv
import json
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import defaultdict
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import Any, Callable

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


API_BASE = "https://api-rekrutmen.bkn.go.id/portal/api"
USER_AGENT = "cpns-formasi-pipeline/1.0"
ProgressCallback = Callable[[str], None]
CSV_FIELDS = [
    "id",
    "event_id",
    "nama_event",
    "rekrutmen_id",
    "instansi",
    "jenis_pengadaan",
    "jenis_formasi",
    "periode",
    "jabatan_kode",
    "nama_jabatan",
    "group_pendidikan",
    "nama_pendidikan",
    "lokasi_formasi",
    "is_disabilitas",
    "jumlah",
    "usia_min",
    "usia_max",
    "jobdesc",
    "penghasilan_min",
    "penghasilan_max",
    "is_butuh_str",
    "persyaratan",
]


class DataSourceError(RuntimeError):
    """Raised when the SSCASN API returns an unusable response."""


def fetch_json(url: str, timeout: int, max_retries: int) -> dict[str, Any]:
    request = urllib.request.Request(
        url,
        headers={
            "Accept": "application/json",
            "User-Agent": USER_AGENT,
        },
    )

    for attempt in range(max_retries + 1):
        try:
            with urllib.request.urlopen(request, timeout=timeout) as response:
                payload = json.loads(response.read().decode("utf-8"))
            if not isinstance(payload, dict):
                raise DataSourceError(f"Respons API bukan objek JSON: {url}")
            return payload
        except urllib.error.HTTPError as error:
            retryable = error.code == 429 or 500 <= error.code < 600
            if not retryable or attempt == max_retries:
                raise DataSourceError(
                    f"API mengembalikan HTTP {error.code} untuk {url}"
                ) from error
            retry_after = error.headers.get("Retry-After")
            try:
                if retry_after:
                    try:
                        wait_seconds = float(retry_after)
                    except ValueError:
                        retry_time = parsedate_to_datetime(retry_after)
                        wait_seconds = (
                            retry_time - datetime.now(timezone.utc)
                        ).total_seconds()
                    wait_seconds = min(max(wait_seconds, 0.0), 60.0)
                else:
                    wait_seconds = 2**attempt
            except ValueError:
                wait_seconds = 2**attempt
            time.sleep(wait_seconds)
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as error:
            if attempt == max_retries:
                raise DataSourceError(f"Gagal mengambil atau membaca {url}: {error}") from error
            time.sleep(2**attempt)

    raise DataSourceError(f"Gagal mengambil {url}")


def response_data(payload: dict[str, Any], resource: str) -> list[dict[str, Any]]:
    if payload.get("error") is not False:
        message = payload.get("message") or "API menandai respons sebagai gagal"
        raise DataSourceError(f"{resource}: {message}")
    data = payload.get("data")
    if not isinstance(data, list):
        raise DataSourceError(f"{resource}: properti 'data' bukan daftar")
    if any(not isinstance(item, dict) for item in data):
        raise DataSourceError(f"{resource}: berisi item yang bukan objek")
    return data


def fetch_events(timeout: int, max_retries: int) -> list[dict[str, Any]]:
    payload = fetch_json(f"{API_BASE}/event", timeout, max_retries)
    events = response_data(payload, "Daftar event")
    return [
        event
        for event in events
        if isinstance(event.get("event_id"), str)
        and isinstance(event.get("nama_event"), str)
    ]


def fetch_formasi(
    event_id: str, timeout: int, max_retries: int
) -> list[dict[str, Any]]:
    encoded_id = urllib.parse.quote(event_id, safe="")
    payload = fetch_json(f"{API_BASE}/spf/{encoded_id}", timeout, max_retries)
    return response_data(payload, f"Data formasi event {event_id}")


def filter_records(
    records: list[dict[str, Any]], jenis_pengadaan: str
) -> list[dict[str, Any]]:
    if jenis_pengadaan.casefold() == "semua":
        return records
    requested_type = jenis_pengadaan.casefold()
    return [
        record
        for record in records
        if (
            str(record.get("jenis_pengadaan", "")).casefold() == requested_type
            or str(record.get("jenis_pengadaan", ""))
            .casefold()
            .startswith(f"{requested_type} ")
        )
    ]


def _position_count(record: dict[str, Any]) -> int:
    value = record.get("jumlah")
    if value is None:
        return 0
    try:
        return int(value)
    except (TypeError, ValueError) as error:
        raise DataSourceError(
            f"Nilai jumlah formasi tidak valid pada record {record.get('id', '?')}: {value!r}"
        ) from error


def build_summary(records: list[dict[str, Any]]) -> dict[str, Any]:
    dimensions: dict[str, dict[str, dict[str, int]]] = {
        "event": defaultdict(lambda: {"records": 0, "jumlah_formasi": 0}),
        "instansi": defaultdict(lambda: {"records": 0, "jumlah_formasi": 0}),
        "jenis_pengadaan": defaultdict(lambda: {"records": 0, "jumlah_formasi": 0}),
        "jenis_formasi": defaultdict(lambda: {"records": 0, "jumlah_formasi": 0}),
    }

    total_positions = 0
    for record in records:
        positions = _position_count(record)
        total_positions += positions
        values = {
            "event": record.get("nama_event"),
            "instansi": record.get("instansi"),
            "jenis_pengadaan": record.get("jenis_pengadaan"),
            "jenis_formasi": record.get("jenis_formasi"),
        }
        for dimension, value in values.items():
            group = dimensions[dimension][str(value or "Tidak diketahui")]
            group["records"] += 1
            group["jumlah_formasi"] += positions

    return {
        "waktu_pengambilan": datetime.now().astimezone().isoformat(timespec="seconds"),
        "jumlah_record": len(records),
        "total_kebutuhan": total_positions,
        "ringkasan": {
            name: dict(sorted(groups.items()))
            for name, groups in dimensions.items()
        },
    }


def _csv_value(value: Any) -> Any:
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, separators=(",", ":"))
    return value


def _append_excel_row(worksheet: Any, values: list[Any]) -> None:
    excel_values = [_csv_value(value) for value in values]
    excel_values = [
        ILLEGAL_CHARACTERS_RE.sub("", value) if isinstance(value, str) else value
        for value in excel_values
    ]
    worksheet.append(excel_values)
    for cell in worksheet[worksheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def _report_progress(progress: ProgressCallback | None, message: str) -> None:
    if progress is not None:
        progress(message)


def _report_rows(
    progress: ProgressCallback | None,
    phase: str,
    completed: int,
    total: int,
    row_count: int | None = None,
) -> None:
    if progress is None or (completed % 1000 != 0 and completed != total):
        return
    details = f"{completed:,}/{total:,} record"
    if row_count is not None:
        details += f", {row_count:,} baris"
    _report_progress(progress, f"  {phase}: {details}")


def _write_excel(
    records: list[dict[str, Any]],
    summary: dict[str, Any],
    path: Path,
    progress: ProgressCallback | None = None,
) -> None:
    workbook = Workbook()
    formasi_sheet = workbook.active
    formasi_sheet.title = "Formasi"

    normalized_fields = {"nama_pendidikan", "persyaratan"}
    fields = [field for field in CSV_FIELDS if field not in normalized_fields]
    fields.extend(
        sorted(
            {
                key
                for record in records
                for key in record
                if key not in CSV_FIELDS
            }
        )
    )
    formasi_headers = fields
    _report_progress(progress, "Excel: membangun sheet Formasi...")
    _append_excel_row(formasi_sheet, formasi_headers)
    for index, record in enumerate(records, start=1):
        _append_excel_row(formasi_sheet, [record.get(field) for field in fields])
        _report_rows(progress, "Formasi", index, len(records))

    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    formasi_widths = {
        "nama_event": 32,
        "instansi": 32,
        "nama_jabatan": 36,
        "lokasi_formasi": 40,
        "jobdesc": 48,
    }
    _style_excel_table(formasi_sheet, formasi_headers, header_fill, formasi_widths)

    education_sheet = workbook.create_sheet("Pendidikan")
    education_headers = ["formasi_id", "urutan", "nama_pendidikan"]
    _report_progress(progress, "Excel: membangun sheet Pendidikan...")
    _append_excel_row(education_sheet, education_headers)
    education_row_count = 0
    for index, record in enumerate(records, start=1):
        education = record.get("nama_pendidikan")
        if education is not None and not isinstance(education, str):
            raise DataSourceError(
                f"nama_pendidikan tidak valid pada record {record.get('id', '?')}"
            )
        if isinstance(education, str):
            for education_index, name in enumerate(education.split("|"), start=1):
                name = name.strip()
                if name:
                    _append_excel_row(
                        education_sheet,
                        [record.get("id"), education_index, name],
                    )
                    education_row_count += 1
        _report_rows(
            progress,
            "Pendidikan",
            index,
            len(records),
            education_row_count,
        )
    _style_excel_table(
        education_sheet,
        education_headers,
        header_fill,
        {"nama_pendidikan": 48},
    )

    requirement_sheet = workbook.create_sheet("Persyaratan")
    requirement_fields = [
        "nama",
        "mandatory",
        "jenis_formasi_id",
        "jenis_formasi_nama",
        "jabatan_id",
        "lokasi_formasi_id",
    ]
    requirement_extras = sorted(
        {
            key
            for record in records
            for requirement in (record.get("persyaratan") or [])
            if isinstance(requirement, dict)
            for key in requirement
            if key not in {"id", *requirement_fields}
        }
    )
    requirement_headers = [
        "formasi_id",
        "urutan",
        "persyaratan_id",
        *requirement_fields,
        *requirement_extras,
    ]
    _report_progress(progress, "Excel: membangun sheet Persyaratan...")
    _append_excel_row(requirement_sheet, requirement_headers)
    requirement_row_count = 0
    for index, record in enumerate(records, start=1):
        requirements = record.get("persyaratan") or []
        if not isinstance(requirements, list):
            raise DataSourceError(
                f"persyaratan bukan daftar pada record {record.get('id', '?')}"
            )
        for index, requirement in enumerate(requirements, start=1):
            if not isinstance(requirement, dict):
                raise DataSourceError(
                    f"Persyaratan ke-{index} tidak valid pada record {record.get('id', '?')}"
                )
            _append_excel_row(
                requirement_sheet,
                [
                    record.get("id"),
                    index,
                    requirement.get("id"),
                    *[requirement.get(field) for field in requirement_fields],
                    *[requirement.get(field) for field in requirement_extras],
                ],
            )
            requirement_row_count += 1
        _report_rows(
            progress,
            "Persyaratan",
            index,
            len(records),
            requirement_row_count,
        )
    _style_excel_table(
        requirement_sheet,
        requirement_headers,
        header_fill,
        {"nama": 64, "jenis_formasi_nama": 30},
    )

    summary_sheet = workbook.create_sheet("Ringkasan")
    _append_excel_row(summary_sheet, ["Ringkasan formasi"])
    _append_excel_row(
        summary_sheet, ["Waktu pengambilan", summary["waktu_pengambilan"]]
    )
    _append_excel_row(summary_sheet, ["Jumlah record", summary["jumlah_record"]])
    _append_excel_row(summary_sheet, ["Total kebutuhan", summary["total_kebutuhan"]])
    _append_excel_row(summary_sheet, [])
    _append_excel_row(
        summary_sheet,
        ["Dimensi", "Kategori", "Jumlah record", "Jumlah kebutuhan"],
    )
    for cell in summary_sheet[6]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = header_fill
    for dimension, groups in summary["ringkasan"].items():
        for category, values in groups.items():
            _append_excel_row(
                summary_sheet,
                [
                    dimension,
                    category,
                    values["records"],
                    values["jumlah_formasi"],
                ],
            )
    summary_sheet.freeze_panes = "A7"
    summary_sheet.auto_filter.ref = f"A6:D{summary_sheet.max_row}"
    for column, width in {"A": 24, "B": 60, "C": 20, "D": 22}.items():
        summary_sheet.column_dimensions[column].width = width

    _report_progress(
        progress,
        "Excel: menyimpan workbook (penulisan/kompresi file sedang berlangsung)...",
    )
    workbook.save(path)
    workbook.close()
    _report_progress(progress, f"Excel: selesai ({path.stat().st_size:,} byte).")


def _style_excel_table(
    worksheet: Any,
    headers: list[str],
    header_fill: PatternFill,
    wide_columns: dict[str, int],
) -> None:
    for cell in worksheet[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for index, field in enumerate(headers, start=1):
        worksheet.column_dimensions[get_column_letter(index)].width = (
            wide_columns.get(field, 18)
        )


def write_outputs(
    records: list[dict[str, Any]],
    summary: dict[str, Any],
    output_dir: Path,
    timestamp: str,
    progress: ProgressCallback | None = None,
) -> tuple[Path, Path, Path, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    json_path = output_dir / f"formasi_{timestamp}.json"
    csv_path = output_dir / f"formasi_{timestamp}.csv"
    excel_path = output_dir / f"formasi_{timestamp}.xlsx"
    summary_path = output_dir / f"ringkasan_{timestamp}.json"

    _report_progress(progress, "JSON: menyimpan data lengkap...")
    with json_path.open("w", encoding="utf-8") as file:
        json.dump(records, file, ensure_ascii=False, indent=2)
        file.write("\n")
    _report_progress(progress, f"JSON: selesai ({json_path.stat().st_size:,} byte).")

    extra_fields = sorted(
        {key for record in records for key in record if key not in CSV_FIELDS}
    )
    _report_progress(progress, "CSV: menyimpan data tabular...")
    with csv_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=CSV_FIELDS + extra_fields,
            extrasaction="ignore",
        )
        writer.writeheader()
        for index, record in enumerate(records, start=1):
            writer.writerow({key: _csv_value(value) for key, value in record.items()})
            _report_rows(progress, "CSV", index, len(records))
    _report_progress(progress, f"CSV: selesai ({csv_path.stat().st_size:,} byte).")

    _report_progress(progress, "Ringkasan: menyimpan hasil agregasi...")
    with summary_path.open("w", encoding="utf-8") as file:
        json.dump(summary, file, ensure_ascii=False, indent=2)
        file.write("\n")
    _report_progress(progress, "Ringkasan: selesai.")

    _write_excel(records, summary, excel_path, progress)
    return json_path, csv_path, excel_path, summary_path


def run_pipeline(
    jenis_pengadaan: str = "CPNS",
    event_id: str | None = None,
    output_dir: Path = Path("data"),
    delay: float = 1.0,
    timeout: int = 120,
    max_retries: int = 3,
    progress: ProgressCallback | None = None,
) -> dict[str, Any]:
    if delay < 0:
        raise ValueError("--delay tidak boleh negatif")
    if timeout <= 0:
        raise ValueError("--timeout harus lebih besar dari 0")
    if max_retries < 0:
        raise ValueError("--max-retries tidak boleh negatif")

    _report_progress(progress, "Mengambil daftar event SSCASN...")
    events = fetch_events(timeout, max_retries)
    _report_progress(progress, f"Daftar event: {len(events):,} ditemukan.")
    if event_id:
        events = [event for event in events if event["event_id"] == event_id]
        if not events:
            raise DataSourceError(f"Event tidak ditemukan: {event_id}")

    records: list[dict[str, Any]] = []
    for index, event in enumerate(events):
        if index:
            time.sleep(delay)
        _report_progress(progress, f"Memuat {event['nama_event']}...")
        event_records = fetch_formasi(event["event_id"], timeout, max_retries)
        _report_progress(progress, f"  {len(event_records):,} record diterima.")
        records.extend(event_records)

    _report_progress(progress, f"Filter jenis pengadaan ({jenis_pengadaan})...")
    records_before_filter = len(records)
    records = filter_records(records, jenis_pengadaan)
    _report_progress(
        progress,
        f"Filter selesai: {len(records):,} record dipilih "
        f"dari {records_before_filter:,}.",
    )
    _report_progress(progress, "Menghitung ringkasan...")
    summary = build_summary(records)
    _report_progress(progress, "Ringkasan selesai.")
    timestamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S_%f")
    json_path, csv_path, excel_path, summary_path = write_outputs(
        records,
        summary,
        Path(output_dir),
        timestamp,
        progress=progress,
    )

    return {
        "jumlah_record": summary["jumlah_record"],
        "total_kebutuhan": summary["total_kebutuhan"],
        "output_files": {
            "json": str(json_path),
            "csv": str(csv_path),
            "excel": str(excel_path),
            "ringkasan": str(summary_path),
        },
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Ambil data formasi publik dari API SSCASN BKN."
    )
    parser.add_argument(
        "--jenis-pengadaan",
        default="CPNS",
        help="Jenis yang disimpan, misalnya CPNS atau PPPK. Gunakan 'semua' untuk tanpa filter (default: CPNS).",
    )
    parser.add_argument(
        "--event-id",
        help="Ambil satu event berdasarkan ID; default mengambil semua event yang tersedia.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("data"),
        help="Folder keluaran (default: data).",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=1.0,
        help="Jeda minimal antar permintaan daftar formasi dalam detik (default: 1).",
    )
    parser.add_argument(
        "--timeout", type=int, default=120, help="Timeout per permintaan (default: 120 detik)."
    )
    parser.add_argument(
        "--max-retries",
        type=int,
        default=3,
        help="Jumlah percobaan ulang untuk error jaringan/HTTP sementara (default: 3).",
    )
    args = parser.parse_args()
    if args.delay < 0:
        parser.error("--delay tidak boleh negatif")
    if args.timeout <= 0:
        parser.error("--timeout harus lebih besar dari 0")
    if args.max_retries < 0:
        parser.error("--max-retries tidak boleh negatif")
    return args


def main() -> int:
    args = parse_args()

    def progress(message: str) -> None:
        print(message, flush=True)

    try:
        result = run_pipeline(
            jenis_pengadaan=args.jenis_pengadaan,
            event_id=args.event_id,
            output_dir=args.output_dir,
            delay=args.delay,
            timeout=args.timeout,
            max_retries=args.max_retries,
            progress=progress,
        )
    except (DataSourceError, OSError, ValueError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1

    print(f"Record: {result['jumlah_record']:,}")
    print(f"Total kebutuhan: {result['total_kebutuhan']:,}")
    for output_type, path in result["output_files"].items():
        print(f"{output_type.upper()}: {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
