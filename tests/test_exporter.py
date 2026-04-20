from __future__ import annotations

import tarfile
import tempfile
import unittest
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from openpyxl import load_workbook

from tpcw_report_to_calc.exporter import (
    collect_report_data,
    determine_default_output_path,
    determine_sheet_name,
    export_report_to_workbook,
)


REPO_ROOT = Path(__file__).resolve().parents[1]
SAMPLE_ARCHIVE_NAME = "F5-NGINXv5.3.4_CL28000_20260417_4"
SAMPLE_TARBALL = REPO_ROOT / "_ref" / f"{SAMPLE_ARCHIVE_NAME}.tar.gz"
SAMPLE_EXTRACT_DIR = REPO_ROOT / "_ref" / SAMPLE_ARCHIVE_NAME
SAMPLE_REPORT = SAMPLE_EXTRACT_DIR / "opt" / "tpcw" / "report" / "20260417_4" / "OSSC"


def ensure_sample_report() -> None:
    if SAMPLE_REPORT.exists():
        return
    SAMPLE_EXTRACT_DIR.mkdir(parents=True, exist_ok=True)
    with tarfile.open(SAMPLE_TARBALL, "r:gz") as archive:
        archive.extractall(SAMPLE_EXTRACT_DIR)


class ExporterTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        ensure_sample_report()

    def test_sheet_name_uses_report_bundle_directory(self) -> None:
        self.assertEqual(
            determine_sheet_name(SAMPLE_REPORT),
            "F5-NGINXv5.3.4_CL28000_20260417",
        )

    def test_default_output_path_uses_sheet_name(self) -> None:
        self.assertEqual(
            determine_default_output_path(SAMPLE_REPORT).name,
            "F5-NGINXv5.3.4_CL28000_20260417.xlsx",
        )

    def test_collect_report_data_preserves_server_order(self) -> None:
        data = collect_report_data(SAMPLE_REPORT, default_section_limit=1)
        self.assertEqual(
            [server.label for server in data.servers],
            [
                "CL1",
                "CL2",
                "CL3",
                "CL4",
                "HOST",
                "MASTER1",
                "MASTER2",
                "MASTER3",
                "NODE1-AP",
                "NODE2-AP",
                "NODE3-DB",
                "LB1",
                "NFS1",
                "WK-RSYSLOG",
            ],
        )

    def test_collect_report_data_extracts_cpu_block(self) -> None:
        data = collect_report_data(SAMPLE_REPORT, default_section_limit=1)
        first_server = data.servers[0]
        self.assertEqual(first_server.blocks[0].section, "CPU utilization")
        self.assertEqual(first_server.blocks[0].label, "CPU utilization (Time series graph)")
        self.assertTrue(first_server.blocks[0].image_path.name.startswith("sar_cpu_"))
        self.assertIn("TPC-W Test Tool Report", data.top_page_text)
        self.assertEqual(data.performance_sections[0].title, "throughput/responsetime")

    def test_export_generates_single_sheet_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "report.xlsx"
            export_report_to_workbook(
                SAMPLE_REPORT,
                output,
                default_section_limit=1,
                image_width=120,
                image_height=90,
            )
            workbook = load_workbook(output)
            self.assertEqual(workbook.sheetnames, ["F5-NGINXv5.3.4_CL28000_20260417"])
            sheet = workbook.active
            self.assertEqual(sheet["A1"].value, f"TPC-W report summary ({SAMPLE_REPORT.name})")
            self.assertIsNone(sheet.freeze_panes)
            header_row = None
            for row in range(1, sheet.max_row + 1):
                if sheet.cell(row, 1).value == "Resource":
                    header_row = row
                    break
            self.assertIsNotNone(header_row)
            assert header_row is not None
            top_row = None
            performance_row = None
            for row in range(1, header_row):
                if sheet.cell(row, 1).value == "TOP Page":
                    top_row = row
                if sheet.cell(row, 1).value == "Performance(throughput/response)":
                    performance_row = row
            self.assertIsNotNone(top_row)
            self.assertIsNotNone(performance_row)
            assert top_row is not None and performance_row is not None
            self.assertLess(top_row, performance_row)
            self.assertLess(performance_row, header_row)
            self.assertEqual(sheet.cell(header_row, 2).value, "CL1")
            self.assertEqual(sheet.cell(header_row, 15).value, "WK-RSYSLOG")
            self.assertEqual(sheet.cell(header_row + 1, 1).value, "CPU utilization")
            self.assertIn("CPU utilization", sheet.cell(header_row + 2, 1).value)


if __name__ == "__main__":
    unittest.main()
