# Copilot instructions for this repository

## Build, test, and lint

- Install dependencies with `python3 -m pip install -e .`
- Run the test suite with `python3 -m unittest discover -s tests -v`
- Run a single test with `python3 -m unittest tests.test_exporter.ExporterTest.test_export_generates_single_sheet_workbook -v`
- There is no lint configuration committed yet.

## High-level architecture

This repository now contains a Python exporter that turns a TPC-W HTML report tree into a single-sheet workbook that LibreOffice Calc can open.

- `README.md` defines the product goal: compare multiple servers side by side in one Calc sheet, with a default “show everything” mode and an optional reduced-output mode that limits items per resource category.
- `src/tpcw_report_to_calc/exporter.py` is the implementation entry point. It parses the top page for metadata and server order, parses each per-server page into ordered resource blocks, and writes a single-sheet `.xlsx` workbook.
- `_ref/.../OSSC/index.html` is the report entry point. It contains global run metadata such as report date, test date, client count, runtime, app server, and DBMS.
- `_ref/.../OSSC/index_thput.html` contains benchmark-wide throughput and response-time results. These are suite-level metrics, not tied to one server column.
- `_ref/.../OSSC/index_cpu.html` is an aggregate comparison page that already places one CPU graph per server on a single HTML page. It is the clearest reference for the intended side-by-side ordering in Calc output.
- `_ref/.../OSSC/index_cl*.html` and `index_oc*.html` are the per-server resource pages. Each page mixes section headings, image references, and HTML tables with summary values.
- `_ref/.../OSSC/index_conf.html` links per-host configuration snapshots under `conf/`, grouped by host/IP heading.
- `tests/test_exporter.py` exercises the parsing logic, canonical server ordering, and workbook generation against the `_ref` sample report.

The implied extraction pipeline is:

1. Read the top page for run metadata and navigation.
2. Follow the per-server pages to collect resource sections, image files, and summary tables.
3. Preserve the report’s server order when laying out workbook columns.
4. Write one header column for resource labels and one column per server.
5. Optionally apply per-category limits for the reduced-output mode described in the README.

## Key conventions

- **Use report navigation order as the canonical server order.** The sample report orders columns as `CL1`, `CL2`, `CL3`, `CL4`, `HOST`, `MASTER1`, `MASTER2`, `MASTER3`, `NODE1-AP`, `NODE2-AP`, `NODE3-DB`, `LB1`, `NFS1`, `WK-RSYSLOG`.
- **Trust the sample report labels over README prose when they differ.** The README lists names such as `NODE1-AP1`, `NODE2-AP2`, and `WK-RSSLOG`, but the actual HTML navigation uses `NODE1-AP`, `NODE2-AP`, and `WK-RSYSLOG`.
- **Keep the host-label-to-file mapping explicit.** Human labels do not always match the file stem directly: for example, `HOST` maps to `index_oc10.html`, while `MASTER1` maps to `index_oc1.html`.
- **Group assets by shared stem instead of guessing from titles.** Per-server pages reference files like `sar_cpu_28000_3000_cl1_20260417-140112.png`, and sidecar text summaries use the same suffix pattern, such as `cpu_avg_28000_3000_cl1_20260417-140112.txt`.
- **Treat aggregate pages and per-server pages differently.** `index_cpu.html` is already a cross-server comparison view, while `index_cl*.html` and `index_oc*.html` are the detailed source pages for each machine.
- **Config data is part of the source corpus.** `index_conf.html` groups linked files by host/IP heading (for example `CL1_192.168.122.101` or `OC10_172.20.140.83`), so any future export that includes configuration context should preserve that grouping.
- **The workbook output is `.xlsx`, not `.ods`.** The implementation targets a format that LibreOffice Calc opens directly while keeping image placement practical in Python.
- **Some sample `.png` files are empty.** The exporter must leave a visible `[image unavailable]` marker in the workbook instead of failing or silently dropping the row.
