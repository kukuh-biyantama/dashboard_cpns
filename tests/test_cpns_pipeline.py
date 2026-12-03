import csv
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from cpns_pipeline import build_summary, filter_records, run_pipeline, write_outputs


class PipelineTests(unittest.TestCase):
    def setUp(self):
        self.records = [
            {
                "id": "a",
                "nama_event": "Event A",
                "instansi": "Instansi A",
                "jenis_pengadaan": "CPNS",
                "jenis_formasi": "UMUM",
                "jumlah": 3,
                "persyaratan": [
                    {
                        "id": "85a205d6-6feb-4923-90a8-32001989e779",
                        "nama": "Ijazah",
                        "mandatory": 1,
                    }
                ],
            },
            {
                "id": "b",
                "nama_event": "Event A",
                "instansi": "Instansi B",
                "jenis_pengadaan": "PPPK",
                "jenis_formasi": "KHUSUS",
                "jumlah": 2,
            },
        ]

    def test_filters_procurement_type_case_insensitively(self):
        self.assertEqual(filter_records(self.records, "cpns"), [self.records[0]])
        self.assertEqual(filter_records(self.records, "semua"), self.records)
        pppk_subtypes = [
            dict(self.records[1], jenis_pengadaan="PPPK Guru"),
            dict(self.records[1], jenis_pengadaan="PPPK Teknis"),
        ]
        self.assertEqual(filter_records(pppk_subtypes, "pppk"), pppk_subtypes)

    def test_summary_counts_records_and_positions(self):
        summary = build_summary(self.records)
        self.assertEqual(summary["jumlah_record"], 2)
        self.assertEqual(summary["total_kebutuhan"], 5)
        self.assertEqual(
            summary["ringkasan"]["jenis_pengadaan"]["CPNS"]["jumlah_formasi"], 3
        )

    def test_run_pipeline_returns_generated_output_paths(self):
        event = {"event_id": "event-1", "nama_event": "Event A"}
        with tempfile.TemporaryDirectory() as temp_dir:
            with (
                patch("cpns_pipeline.fetch_events", return_value=[event]),
                patch("cpns_pipeline.fetch_formasi", return_value=self.records),
            ):
                result = run_pipeline(
                    event_id="event-1",
                    output_dir=Path(temp_dir),
                )

            self.assertEqual(result["jumlah_record"], 1)
            self.assertEqual(result["total_kebutuhan"], 3)
            for path in result["output_files"].values():
                self.assertTrue(Path(path).exists())

    def test_outputs_include_excel_workbook_with_details_and_summary(self):
        record = dict(
            self.records[0],
            nama_pendidikan="S-1 Hukum | D-IV Akuntansi",
        )
        progress_messages = []
        with tempfile.TemporaryDirectory() as temp_dir:
            json_path, csv_path, excel_path, summary_path = write_outputs(
                [record],
                build_summary([record]),
                Path(temp_dir),
                "test",
                progress=progress_messages.append,
            )

            with json_path.open(encoding="utf-8") as file:
                self.assertEqual(
                    json.load(file)[0]["persyaratan"],
                    [
                        {
                            "id": "85a205d6-6feb-4923-90a8-32001989e779",
                            "nama": "Ijazah",
                            "mandatory": 1,
                        }
                    ],
                )
            with csv_path.open(encoding="utf-8-sig", newline="") as file:
                row = next(csv.DictReader(file))
            self.assertEqual(
                json.loads(row["persyaratan"]),
                [
                    {
                        "id": "85a205d6-6feb-4923-90a8-32001989e779",
                        "nama": "Ijazah",
                        "mandatory": 1,
                    }
                ],
            )
            self.assertTrue(summary_path.exists())

            workbook = load_workbook(excel_path, data_only=True)
            self.assertEqual(
                workbook.sheetnames,
                ["Formasi", "Pendidikan", "Persyaratan", "Ringkasan"],
            )
            formasi_sheet = workbook["Formasi"]
            headers = [cell.value for cell in formasi_sheet[1]]
            self.assertEqual(formasi_sheet.max_row, 2)
            self.assertNotIn("persyaratan", headers)
            self.assertNotIn("nama_pendidikan", headers)
            self.assertEqual(formasi_sheet["A2"].value, "a")

            education_sheet = workbook["Pendidikan"]
            self.assertEqual(education_sheet.max_row, 3)
            self.assertEqual(
                [education_sheet.cell(row, 3).value for row in (2, 3)],
                ["S-1 Hukum", "D-IV Akuntansi"],
            )
            self.assertEqual(
                [education_sheet.cell(row, 1).value for row in (2, 3)],
                ["a", "a"],
            )

            requirements_sheet = workbook["Persyaratan"]
            requirement_headers = [
                cell.value for cell in requirements_sheet[1]
            ]
            self.assertEqual(requirements_sheet.max_row, 2)
            self.assertEqual(requirements_sheet["A2"].value, "a")
            self.assertEqual(requirements_sheet["C2"].value, "85a205d6-6feb-4923-90a8-32001989e779")
            self.assertEqual(
                requirements_sheet.cell(2, requirement_headers.index("nama") + 1).value,
                "Ijazah",
            )

            summary_sheet = workbook["Ringkasan"]
            self.assertEqual(summary_sheet["A4"].value, "Total kebutuhan")
            self.assertEqual(summary_sheet["B4"].value, 3)
            workbook.close()
            self.assertTrue(any(message.startswith("JSON:") for message in progress_messages))
            self.assertTrue(
                any(message.startswith("Excel: membangun sheet Persyaratan")
                    for message in progress_messages)
            )
            self.assertTrue(
                any(message.startswith("Excel: selesai") for message in progress_messages)
            )

    def test_excel_cells_store_untrusted_strings_as_text(self):
        record = dict(self.records[0], instansi="=1+1", jobdesc="Teks\x01 bersih")
        with tempfile.TemporaryDirectory() as temp_dir:
            _, _, excel_path, _ = write_outputs(
                [record], build_summary([record]), Path(temp_dir), "formula"
            )
            workbook = load_workbook(excel_path, data_only=False)
            formasi_sheet = workbook["Formasi"]
            headers = [cell.value for cell in formasi_sheet[1]]
            cell = formasi_sheet.cell(2, headers.index("instansi") + 1)
            self.assertEqual(cell.value, "=1+1")
            self.assertEqual(cell.data_type, "s")
            jobdesc = formasi_sheet.cell(2, headers.index("jobdesc") + 1)
            self.assertEqual(jobdesc.value, "Teks bersih")
            workbook.close()


if __name__ == "__main__":
    unittest.main()
