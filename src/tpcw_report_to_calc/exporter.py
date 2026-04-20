from __future__ import annotations

import argparse
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

from bs4 import BeautifulSoup, Tag
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from PIL import UnidentifiedImageError


SERVER_LINK_RE = re.compile(r"^\.?/index_(?:cl\d+|oc\d+)\.html$")
FILE_SUFFIX_RE = re.compile(r"_\d+_\d+_(?:cl\d+|oc\d+)_\d{8}-\d{6}")
WHITESPACE_RE = re.compile(r"\s+")

TITLE_FILL = PatternFill("solid", fgColor="197310")
SECTION_FILL = PatternFill("solid", fgColor="DDEBF7")
HEADER_FILL = PatternFill("solid", fgColor="E2F0D9")
LABEL_FILL = PatternFill("solid", fgColor="F4F4F4")


@dataclass
class ResourceBlock:
    section: str
    label: str
    image_path: Path
    summary: str = ""

    @property
    def display_name(self) -> str:
        return f"{self.section} / {self.label}"

    @property
    def key(self) -> str:
        return f"{normalize_for_key(self.section)}::{normalize_for_key(self.label)}"


@dataclass
class ServerReport:
    label: str
    page_path: Path
    blocks: list[ResourceBlock] = field(default_factory=list)


@dataclass
class GlobalPageSection:
    title: str
    text: str = ""
    image_paths: list[Path] = field(default_factory=list)


@dataclass
class ReportData:
    report_dir: Path
    metadata: list[tuple[str, str]]
    top_page_text: str
    performance_sections: list[GlobalPageSection]
    servers: list[ServerReport]
    ordered_keys: list[str]


def normalize_text(value: str) -> str:
    return WHITESPACE_RE.sub(" ", value).strip()


def normalize_for_key(value: str) -> str:
    return normalize_text(value).lower()


def clean_image_stem(image_name: str) -> str:
    stem = Path(image_name).stem
    stem = FILE_SUFFIX_RE.sub("", stem)
    return stem.replace("_", " ")


def determine_sheet_name(report_dir: Path) -> str:
    current = report_dir.resolve()
    for parent in current.parents:
        if parent.name == "opt":
            return (parent.parent.name or current.name)[:31]
    return current.name[:31]


def determine_default_output_path(report_dir: Path) -> Path:
    return report_dir.resolve().parent / f"{determine_sheet_name(report_dir)}.xlsx"


def parse_limit_values(values: Iterable[str]) -> dict[str, int]:
    parsed: dict[str, int] = {}
    for value in values:
        if "=" not in value:
            raise ValueError(f"section limit must use SECTION=COUNT: {value}")
        section, raw_count = value.split("=", 1)
        section = normalize_text(section)
        if not section:
            raise ValueError(f"section limit is missing a section name: {value}")
        count = int(raw_count)
        if count < 1:
            raise ValueError(f"section limit must be >= 1: {value}")
        parsed[section] = count
    return parsed


def load_soup(path: Path) -> BeautifulSoup:
    return BeautifulSoup(path.read_text(encoding="utf-8", errors="ignore"), "html.parser")


def find_main_content_cell(soup: BeautifulSoup) -> Tag:
    cell = soup.find("td", attrs={"bgcolor": "#ffffff"})
    if not isinstance(cell, Tag):
        raise ValueError("could not find report content area")
    return cell


def parse_report_metadata(index_path: Path) -> list[tuple[str, str]]:
    soup = load_soup(index_path)
    content = find_main_content_cell(soup)
    lines = [
        normalize_text(line)
        for line in content.get_text("\n", strip=True).splitlines()
        if normalize_text(line)
    ]
    metadata: list[tuple[str, str]] = []
    for line in lines:
        if ":" not in line:
            continue
        key, value = line.split(":", 1)
        key = normalize_text(key)
        value = normalize_text(value)
        if key in {"Report Date", "Test Date", "Test Client", "RunTime", "APSERVER", "DBMS", "HARNESS"}:
            metadata.append((key, value))
    return metadata


def parse_top_page_text(index_path: Path) -> str:
    soup = load_soup(index_path)
    content = find_main_content_cell(soup)
    lines = [
        normalize_text(line)
        for line in content.get_text("\n", strip=True).splitlines()
        if normalize_text(line)
    ]
    return "\n".join(lines)


def parse_server_pages(index_path: Path) -> list[tuple[str, Path]]:
    soup = load_soup(index_path)
    pages: list[tuple[str, Path]] = []
    seen: set[Path] = set()
    for link in soup.find_all("a", href=True):
        href = normalize_text(link["href"])
        if not SERVER_LINK_RE.match(href):
            continue
        page_path = (index_path.parent / href.lstrip("./")).resolve()
        if page_path in seen:
            continue
        seen.add(page_path)
        label = normalize_text(link.get_text(" ", strip=True)).strip("[]")
        pages.append((label, page_path))
    if not pages:
        raise ValueError("could not find any per-server report pages")
    return pages


def extract_text_table(table: Tag) -> str:
    rows: list[str] = []
    table_rows = table.find_all("tr", recursive=False) or table.find_all("tr", recursive=True)
    for row in table_rows:
        cells = [normalize_text(cell.get_text(" ", strip=True)) for cell in row.find_all(["td", "th"], recursive=False)]
        cells = [cell for cell in cells if cell]
        if cells:
            rows.append(" | ".join(cells))
    if rows:
        return "\n".join(rows)
    return normalize_text(table.get_text(" ", strip=True))


def extract_blocks_from_table(section: str, table: Tag, page_path: Path) -> list[ResourceBlock]:
    image_entries: list[tuple[str | None, Path]] = []
    current_label: str | None = None
    for node in table.descendants:
        if not isinstance(node, Tag):
            continue
        if node.name == "li":
            current_label = normalize_text(node.get_text(" ", strip=True))
        elif node.name == "img" and node.get("src"):
            image_entries.append((current_label, (page_path.parent / node["src"]).resolve()))

    if not image_entries:
        return []

    label_counts = Counter(label or section for label, _ in image_entries)
    blocks: list[ResourceBlock] = []
    for label, image_path in image_entries:
        base_label = normalize_text(label or section)
        display_label = base_label
        if label_counts[base_label] > 1:
            display_label = f"{base_label} [{clean_image_stem(image_path.name)}]"
        blocks.append(
            ResourceBlock(
                section=section,
                label=display_label,
                image_path=image_path,
            )
        )
    return blocks


def parse_server_report(label: str, page_path: Path) -> ServerReport:
    soup = load_soup(page_path)
    content = find_main_content_cell(soup)
    blocks: list[ResourceBlock] = []
    current_section = ""
    pending_summary_index: int | None = None

    for child in content.find_all("table", recursive=False):
        child_classes = set(child.get("class", []))
        if "pgtitletable" in child_classes:
            current_section = normalize_text(child.get_text(" ", strip=True))
            pending_summary_index = None
            continue

        content_blocks = extract_blocks_from_table(current_section, child, page_path)
        if content_blocks:
            blocks.extend(content_blocks)
            pending_summary_index = len(blocks) - 1 if len(content_blocks) == 1 else None
            continue

        if pending_summary_index is not None and child.get("border") == "1":
            summary = extract_text_table(child)
            if summary:
                blocks[pending_summary_index].summary = summary
            pending_summary_index = None
            continue

        pending_summary_index = None

    return ServerReport(label=label, page_path=page_path, blocks=blocks)


def parse_global_page_sections(path: Path) -> list[GlobalPageSection]:
    if not path.exists():
        return []

    soup = load_soup(path)
    content = find_main_content_cell(soup)
    sections: list[GlobalPageSection] = []
    current_section = normalize_text(soup.title.get_text(" ", strip=True)) if soup.title else path.stem

    for table in content.find_all("table", recursive=False):
        child_classes = set(table.get("class", []))
        if "pgtitletable" in child_classes:
            current_section = normalize_text(table.get_text(" ", strip=True))
            continue

        text = extract_text_table(table)
        image_paths = [
            (path.parent / image["src"]).resolve()
            for image in table.find_all("img", src=True)
        ]
        if text or image_paths:
            sections.append(GlobalPageSection(title=current_section, text=text, image_paths=image_paths))

    return sections


def parse_throughput_sections(report_dir: Path) -> list[GlobalPageSection]:
    path = report_dir / "index_thput.html"
    return parse_global_page_sections(path)


def collect_report_data(
    report_dir: Path,
    section_limits: dict[str, int] | None = None,
    default_section_limit: int | None = None,
) -> ReportData:
    index_path = report_dir / "index.html"
    if not index_path.exists():
        raise FileNotFoundError(f"index.html was not found under {report_dir}")

    metadata = parse_report_metadata(index_path)
    servers = [parse_server_report(label, page_path) for label, page_path in parse_server_pages(index_path)]
    ordered_keys: list[str] = []
    key_to_section: dict[str, str] = {}
    seen_keys: set[str] = set()
    for server in servers:
        for block in server.blocks:
            if block.key in seen_keys:
                continue
            seen_keys.add(block.key)
            ordered_keys.append(block.key)
            key_to_section[block.key] = block.section

    filtered_keys: list[str] = []
    section_counts: Counter[str] = Counter()
    section_limits = section_limits or {}
    for key in ordered_keys:
        section = key_to_section[key]
        limit = section_limits.get(section, default_section_limit)
        if limit is not None and section_counts[section] >= limit:
            continue
        filtered_keys.append(key)
        section_counts[section] += 1

    return ReportData(
        report_dir=report_dir,
        metadata=metadata,
        top_page_text=parse_top_page_text(index_path),
        performance_sections=parse_throughput_sections(report_dir),
        servers=servers,
        ordered_keys=filtered_keys,
    )


def build_block_lookup(server: ServerReport) -> dict[str, ResourceBlock]:
    return {block.key: block for block in server.blocks}


def scale_image(image: XLImage, max_width: int, max_height: int) -> tuple[int, int]:
    width = image.width
    height = image.height
    scale = min(max_width / width, max_height / height, 1.0)
    image.width = int(width * scale)
    image.height = int(height * scale)
    return image.width, image.height


def load_workbook_image(path: Path) -> XLImage | None:
    try:
        with PILImage.open(path) as image:
            image.verify()
        return XLImage(str(path))
    except (FileNotFoundError, OSError, UnidentifiedImageError):
        return None


def write_merged_text_row(
    sheet,
    row: int,
    total_columns: int,
    value: str,
    *,
    fill: PatternFill | None = None,
    bold: bool = False,
) -> int:
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_columns)
    cell = sheet.cell(row, 1, value)
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    if fill is not None:
        cell.fill = fill
    if bold:
        cell.font = Font(bold=True)
    line_count = max(1, value.count("\n") + 1)
    sheet.row_dimensions[row].height = max(24, min(18 * line_count, 240))
    return row + 1


def render_global_sections(
    sheet,
    *,
    start_row: int,
    total_columns: int,
    title: str,
    sections: list[GlobalPageSection],
    image_width: int,
    image_height: int,
) -> int:
    row = write_merged_text_row(sheet, start_row, total_columns, title, fill=SECTION_FILL, bold=True)
    for section in sections:
        row = write_merged_text_row(sheet, row, total_columns, section.title, fill=LABEL_FILL, bold=True)
        if section.text:
            row = write_merged_text_row(sheet, row, total_columns, section.text)
        for image_path in section.image_paths:
            image = load_workbook_image(image_path)
            if image is None:
                row = write_merged_text_row(
                    sheet,
                    row,
                    total_columns,
                    f"[image unavailable] {image_path.name}",
                )
                continue
            _, scaled_height = scale_image(image, image_width, image_height)
            image.anchor = f"A{row}"
            sheet.add_image(image)
            sheet.row_dimensions[row].height = max(24, int(scaled_height * 0.78))
            row += 1
        row += 1
    return row


def export_report_to_workbook(
    report_dir: Path,
    output_path: Path,
    section_limits: dict[str, int] | None = None,
    default_section_limit: int | None = None,
    image_width: int = 280,
    image_height: int = 210,
) -> Path:
    data = collect_report_data(
        report_dir=report_dir,
        section_limits=section_limits,
        default_section_limit=default_section_limit,
    )

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = determine_sheet_name(report_dir)
    sheet.sheet_view.zoomScale = 75

    total_columns = 1 + len(data.servers)
    last_column = get_column_letter(total_columns)
    sheet.merge_cells(f"A1:{last_column}1")
    title_cell = sheet["A1"]
    title_cell.value = f"TPC-W report summary ({data.report_dir.name})"
    title_cell.font = Font(bold=True, size=16, color="FFFFFF")
    title_cell.fill = TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center")

    current_row = 3
    top_sections = [GlobalPageSection(title="index.html", text=data.top_page_text)]
    current_row = render_global_sections(
        sheet,
        start_row=current_row,
        total_columns=total_columns,
        title="TOP Page",
        sections=top_sections,
        image_width=image_width,
        image_height=image_height,
    )
    current_row = render_global_sections(
        sheet,
        start_row=current_row,
        total_columns=total_columns,
        title="Performance(throughput/response)",
        sections=data.performance_sections,
        image_width=image_width,
        image_height=image_height,
    )

    header_row = current_row + 1
    sheet.cell(header_row, 1, "Resource").font = Font(bold=True)
    sheet.cell(header_row, 1).fill = HEADER_FILL
    for idx, server in enumerate(data.servers, start=2):
        cell = sheet.cell(header_row, idx, server.label)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    sheet.freeze_panes = None
    sheet.column_dimensions["A"].width = 42
    for idx in range(2, total_columns + 1):
        sheet.column_dimensions[get_column_letter(idx)].width = 38

    server_lookups = {server.label: build_block_lookup(server) for server in data.servers}
    current_row = header_row + 1
    previous_section = None

    for key in data.ordered_keys:
        exemplar = next(server_lookups[server.label].get(key) for server in data.servers if key in server_lookups[server.label])
        if exemplar.section != previous_section:
            section_cell = sheet.cell(current_row, 1, exemplar.section)
            section_cell.font = Font(bold=True)
            section_cell.fill = SECTION_FILL
            sheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=total_columns)
            current_row += 1
            previous_section = exemplar.section

        label_row = current_row
        image_row = current_row + 1
        label_cell = sheet.cell(label_row, 1, exemplar.label)
        label_cell.fill = LABEL_FILL
        label_cell.alignment = Alignment(wrap_text=True, vertical="top")

        max_image_height = 0
        has_summary = False
        for idx, server in enumerate(data.servers, start=2):
            block = server_lookups[server.label].get(key)
            if block is None:
                continue
            summary_text = block.summary or clean_image_stem(block.image_path.name)
            if block.summary:
                has_summary = True
            image = load_workbook_image(block.image_path)
            if image is None:
                summary_text = f"{summary_text}\n[image unavailable] {block.image_path.name}"
                has_summary = True
            summary_cell = sheet.cell(label_row, idx, summary_text)
            summary_cell.alignment = Alignment(wrap_text=True, vertical="top")
            if image is not None:
                _, scaled_height = scale_image(image, image_width, image_height)
                max_image_height = max(max_image_height, scaled_height)
                image.anchor = f"{get_column_letter(idx)}{image_row}"
                sheet.add_image(image)

        sheet.row_dimensions[label_row].height = 72 if has_summary else 30
        sheet.row_dimensions[image_row].height = max(24, int(max_image_height * 0.78))
        current_row += 3

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Generate a single-sheet workbook that can be opened in LibreOffice Calc from a TPC-W report directory."
    )
    parser.add_argument("report_dir", type=Path, help="Path to the OSSC report directory that contains index.html")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Output workbook path (.xlsx). Defaults to <sheet_name>.xlsx next to the report directory.",
    )
    parser.add_argument(
        "--section-limit",
        action="append",
        default=[],
        metavar="SECTION=COUNT",
        help="Limit the number of rows emitted for a specific resource section. May be passed multiple times.",
    )
    parser.add_argument(
        "--default-section-limit",
        type=int,
        help="Default limit applied to every resource section when no section-specific limit is given.",
    )
    parser.add_argument("--image-width", type=int, default=280, help="Maximum width for each image in pixels.")
    parser.add_argument("--image-height", type=int, default=210, help="Maximum height for each image in pixels.")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_argument_parser()
    args = parser.parse_args(argv)

    if args.default_section_limit is not None and args.default_section_limit < 1:
        parser.error("--default-section-limit must be >= 1")

    try:
        section_limits = parse_limit_values(args.section_limit)
    except ValueError as exc:
        parser.error(str(exc))

    report_dir = args.report_dir.resolve()
    output_path = args.output.resolve() if args.output else determine_default_output_path(report_dir)
    export_report_to_workbook(
        report_dir=report_dir,
        output_path=output_path,
        section_limits=section_limits,
        default_section_limit=args.default_section_limit,
        image_width=args.image_width,
        image_height=args.image_height,
    )
    print(output_path)
    return 0
