"""
Parse a BHF-style vendor purchase order text file into a structured
spreadsheet matching output_template_blank.xlsx.

Usage:
    python parse_po.py sample_data/purchase_order_sample.txt \
        --template output_template_blank.xlsx \
        --output output/purchase_orders_output.xlsx

See README.md for the format assumptions this parser relies on.
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill

# ---------------------------------------------------------------------------
# Column order the output must match exactly (from output_template_blank.xlsx)
# ---------------------------------------------------------------------------
TEMPLATE_COLUMNS = [
    "FILENAME", "BUYER", "SHIP TERMS", "PO#", "REF MASTER PO#", "SHIP DATE",
    "VENDOR", "SHIP TO", "BILL TO", "Dept", "SKU", "UPC", "Vendor Part #",
    "Description", "Retail", "Cost", "EXT Cost", "CTNS", "CSPK", "EXT QTY",
    "Cube", "Kilograms", "Total Cost",
]

MISMATCH_FILL = PatternFill(start_color="FFF8CBAD", end_color="FFF8CBAD", fill_type="solid")

NUM_RE = re.compile(r"^-?[\d,]+\.?\d*$")
ITEM_LINE_RE = re.compile(r"^\d{3}\s")
UPC_LINE_RE = re.compile(r"^\s*\d{8,14}\s*$")


@dataclass
class HeaderFields:
    buyer: str = ""
    ship_terms: str = ""
    po_number: str = ""
    ref_master_po: str = ""
    ship_date: str = ""
    vendor: str = ""
    ship_to: str = ""
    bill_to: str = ""


@dataclass
class LineItem:
    dept: str
    sku: str
    upc: str
    vendor_part: str
    description: str
    retail: float
    cost: float
    ext_cost_printed: float
    ctns: int
    cspk: int
    ext_qty_printed: int
    cube: float
    kilograms: float
    ext_qty_recomputed: int = field(init=False)
    ext_cost_recomputed: float = field(init=False)
    qty_mismatch: bool = field(init=False)
    cost_mismatch: bool = field(init=False)

    def __post_init__(self) -> None:
        self.ext_qty_recomputed = self.ctns * self.cspk
        self.ext_cost_recomputed = round(self.cost * self.ext_qty_recomputed, 3)
        self.qty_mismatch = self.ext_qty_recomputed != self.ext_qty_printed
        self.cost_mismatch = abs(self.ext_cost_recomputed - self.ext_cost_printed) > 0.01


# ---------------------------------------------------------------------------
# Header field parsing (top of the PO: BUYER / SHIP TERMS / PO# / etc.)
# ---------------------------------------------------------------------------

def parse_labeled_fields(lines: list[str]) -> dict[str, str]:
    """Pull out every "LABEL: value" pair from the letterhead block (lines
    before the VENDOR section). Fields are laid out as several columns
    per line separated by runs of 2+ spaces; only the columns that contain
    a colon are data we care about (the rest is letterhead text like the
    company name or "PURCHASE ORDER")."""
    fields: dict[str, str] = {}
    for line in lines:
        if line.strip().upper() == "VENDOR":
            break
        for segment in re.split(r" {2,}", line.strip()):
            if ":" not in segment:
                continue
            label, _, value = segment.partition(":")
            fields[label.strip().upper()] = value.strip()
    return fields


# ---------------------------------------------------------------------------
# Address block parsing (VENDOR, and the two-column SHIP TO / BILL TO)
# ---------------------------------------------------------------------------

def _is_contact_line(line: str) -> bool:
    return line.strip().upper().startswith(("PHONE", "FAX"))


def parse_vendor_block(lines: list[str]) -> str:
    """VENDOR is a single-column address block:
        VENDOR
        ------
         50201 HARBOR POINT TRADING LTD
         ...
    Returns the name/address lines joined with '; ' (contact lines like
    PHONE/FAX are dropped -- see README assumptions)."""
    start = next(i for i, l in enumerate(lines) if l.strip().upper() == "VENDOR")
    out = []
    for line in lines[start + 2:]:
        if not line.strip():
            break
        if _is_contact_line(line):
            continue
        out.append(line.strip())
    return "; ".join(out)


def parse_ship_bill_to(lines: list[str]) -> tuple[str, str]:
    """SHIP TO and BILL TO are printed as two side-by-side columns:
        SHIP TO                                    BILL TO
        -------                                    -------
          331 DISTRIBUTION/NORTHEAST                  331 MERIDIAN SOURCING CO. INC.
          ...
    The split column is derived from where "BILL TO" starts on its header
    line, so this isn't hardcoded to one exact character offset."""
    start = next(i for i, l in enumerate(lines) if l.strip().upper().startswith("SHIP TO"))
    header_line = lines[start]
    split_col = header_line.upper().index("BILL TO")

    ship_lines, bill_lines = [], []
    for line in lines[start + 2:]:
        if not line.strip():
            break
        left, right = line[:split_col].strip(), line[split_col:].strip()
        if left and not _is_contact_line(left):
            ship_lines.append(left)
        if right and not _is_contact_line(right):
            bill_lines.append(right)
    return "; ".join(ship_lines), "; ".join(bill_lines)


# ---------------------------------------------------------------------------
# Line item parsing
# ---------------------------------------------------------------------------

def _split_item_fields(line: str) -> list[str]:
    """Split a "DPT SKU  VENDOR#  DESCRIPTION  RETAIL  COST  EXT_COST  CTNS
    CSPK  EXT_QTY  CUBE  KILOGRAMS" line into its 11 logical fields.

    Columns are normally separated by 2+ spaces, but when EXT COST is a
    large number the PO's fixed-width layout only leaves a single space
    before it, e.g. "61.600 124801.600" for COST + EXT COST. We detect
    that case (a chunk that is really two numbers joined by one space)
    and split it back apart."""
    head, vendor_part, description, *numeric_parts = re.split(r" {2,}", line.strip())
    expanded: list[str] = []
    for part in numeric_parts:
        if " " in part:
            sub_tokens = part.split(" ")
            if all(NUM_RE.match(t) for t in sub_tokens):
                expanded.extend(sub_tokens)
                continue
        expanded.append(part)
    return [head, vendor_part, description, *expanded]


def parse_line_items(lines: list[str]) -> list[LineItem]:
    start = next(i for i, l in enumerate(lines) if l.strip().upper().startswith("DPT "))
    body = lines[start + 2:]  # skip the header row and its dashed underline

    items: list[LineItem] = []
    i = 0
    while i < len(body):
        line = body[i]
        if not line.strip():
            break
        if not ITEM_LINE_RE.match(line):
            i += 1
            continue

        parts = _split_item_fields(line)
        if len(parts) != 11:
            raise ValueError(f"Expected 11 fields, got {len(parts)}: {parts!r}")
        head, vendor_part, description, retail, cost, ext_cost, ctns, cspk, ext_qty, cube, kg = parts
        dept, sku = head.split(" ", 1)

        upc = ""
        if i + 1 < len(body) and UPC_LINE_RE.match(body[i + 1]):
            upc = body[i + 1].strip()
            i += 1

        items.append(LineItem(
            dept=dept, sku=sku, upc=upc, vendor_part=vendor_part, description=description,
            retail=float(retail), cost=float(cost), ext_cost_printed=float(ext_cost),
            ctns=int(ctns), cspk=int(cspk), ext_qty_printed=int(ext_qty),
            cube=float(cube), kilograms=float(kg),
        ))
        i += 1

    return items


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------

def parse_purchase_order(path: Path) -> tuple[HeaderFields, list[LineItem]]:
    lines = path.read_text().splitlines()

    labeled = parse_labeled_fields(lines)
    vendor = parse_vendor_block(lines)
    ship_to, bill_to = parse_ship_bill_to(lines)
    items = parse_line_items(lines)

    header = HeaderFields(
        buyer=labeled.get("BUYER", ""),
        ship_terms=labeled.get("SHIP TERMS", ""),
        po_number=labeled.get("PO#", ""),
        ref_master_po=labeled.get("REF MASTER PO#", ""),
        ship_date=labeled.get("SHIP DATE", ""),
        vendor=vendor,
        ship_to=ship_to,
        bill_to=bill_to,
    )
    return header, items


def build_row(filename: str, header: HeaderFields, item: LineItem) -> list:
    return [
        filename, header.buyer, header.ship_terms, header.po_number, header.ref_master_po,
        header.ship_date, header.vendor, header.ship_to, header.bill_to,
        item.dept, item.sku, item.upc, item.vendor_part, item.description,
        item.retail, item.cost, item.ext_cost_printed, item.ctns, item.cspk,
        item.ext_qty_printed, item.cube, item.kilograms, item.ext_cost_recomputed,
    ]


def write_output(template_path: Path, output_path: Path, filename: str,
                  header: HeaderFields, items: list[LineItem]) -> None:
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    actual_columns = [cell.value for cell in ws[1]]
    if actual_columns != TEMPLATE_COLUMNS:
        raise ValueError(
            f"Template header changed; expected {TEMPLATE_COLUMNS!r}, got {actual_columns!r}"
        )

    ext_qty_col = TEMPLATE_COLUMNS.index("EXT QTY") + 1
    ext_cost_col = TEMPLATE_COLUMNS.index("EXT Cost") + 1

    for row_idx, item in enumerate(items, start=2):
        ws.append(build_row(filename, header, item))
        if item.qty_mismatch:
            ws.cell(row=row_idx, column=ext_qty_col).fill = MISMATCH_FILL
        if item.cost_mismatch:
            ws.cell(row=row_idx, column=ext_cost_col).fill = MISMATCH_FILL

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def print_validation_summary(items: list[LineItem]) -> bool:
    mismatches = [it for it in items if it.qty_mismatch or it.cost_mismatch]
    print(f"Parsed {len(items)} line items.")
    if not mismatches:
        print("Validation: all rows' EXT QTY and EXT COST match their recomputed values.")
        return True

    print(f"Validation: {len(mismatches)} row(s) do NOT match recomputed values:")
    for it in mismatches:
        if it.qty_mismatch:
            print(f"  SKU {it.sku}: EXT QTY printed={it.ext_qty_printed} "
                  f"recomputed={it.ext_qty_recomputed} (CTNS {it.ctns} x CSPK {it.cspk})")
        if it.cost_mismatch:
            print(f"  SKU {it.sku}: EXT COST printed={it.ext_cost_printed} "
                  f"recomputed={it.ext_cost_recomputed} (COST {it.cost} x EXT QTY {it.ext_qty_recomputed})")
    return False


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Purchase order .txt file to parse")
    parser.add_argument("--template", type=Path, default=Path("output_template_blank.xlsx"))
    parser.add_argument("--output", type=Path, default=Path("output/purchase_orders_output.xlsx"))
    args = parser.parse_args(argv)

    header, items = parse_purchase_order(args.input)
    write_output(args.template, args.output, args.input.name, header, items)
    all_valid = print_validation_summary(items)
    print(f"Wrote {args.output}")

    return 0 if all_valid else 1


if __name__ == "__main__":
    sys.exit(main())
