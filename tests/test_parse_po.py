import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from parse_po import (  # noqa: E402
    LineItem,
    _split_item_fields,
    parse_purchase_order,
)

SAMPLE = Path(__file__).resolve().parent.parent / "sample_data" / "purchase_order_sample.txt"


def test_header_fields_are_extracted():
    header, _ = parse_purchase_order(SAMPLE)
    assert header.buyer == "610 JORDAN MILLER"
    assert header.ship_terms == "FOB Ningbo,CHN"
    assert header.po_number == "TX9K2QP"
    assert header.ref_master_po == "TX9H1LM"
    assert header.ship_date == "5/02/26"
    assert header.vendor.startswith("50201 HARBOR POINT TRADING LTD")
    assert "PHONE" not in header.vendor  # contact lines are dropped
    assert header.ship_to.startswith("331 DISTRIBUTION/NORTHEAST")
    assert header.bill_to.startswith("331 MERIDIAN SOURCING CO. INC.")


def test_all_twelve_items_and_upcs_parsed():
    _, items = parse_purchase_order(SAMPLE)
    assert len(items) == 12
    assert all(item.upc for item in items)
    first = items[0]
    assert first.sku == "71097188"
    assert first.upc == "0091120032129"
    assert first.description == "NORDPEAK ASHER T CMFST GRY"


def test_sample_has_no_validation_mismatches():
    _, items = parse_purchase_order(SAMPLE)
    assert not any(item.qty_mismatch or item.cost_mismatch for item in items)


def test_split_item_fields_handles_merged_cost_and_ext_cost():
    # Real line from the sample: COST and EXT COST end up joined by a
    # single space ("61.600 124801.600") because EXT COST is a 6-digit
    # number and the PO's fixed-width layout only leaves one space of
    # padding here instead of the usual two+.
    line = ("210 71097225      04216         NORDPEAK SIMONE FQ CMFST BLU"
            "           179.99   61.600 124801.600  1013     2     2026  0.1349       9.96")
    parts = _split_item_fields(line)
    assert len(parts) == 11
    assert parts[4] == "61.600"
    assert parts[5] == "124801.600"


def test_line_item_flags_mismatch_when_printed_values_are_wrong():
    # Fabricated row: CTNS x CSPK = 100, but the PO prints EXT QTY as 999
    # and EXT COST as a number that doesn't match COST x 100 either.
    item = LineItem(
        dept="210", sku="99999999", upc="0000000000000", vendor_part="00000",
        description="TEST ITEM", retail=9.99, cost=5.00,
        ext_cost_printed=1.00, ctns=10, cspk=10, ext_qty_printed=999,
        cube=0.01, kilograms=1.0,
    )
    assert item.ext_qty_recomputed == 100
    assert item.qty_mismatch is True
    assert item.ext_cost_recomputed == 500.0
    assert item.cost_mismatch is True


def test_line_item_does_not_flag_correct_values():
    item = LineItem(
        dept="210", sku="99999999", upc="0000000000000", vendor_part="00000",
        description="TEST ITEM", retail=9.99, cost=5.00,
        ext_cost_printed=500.0, ctns=10, cspk=10, ext_qty_printed=100,
        cube=0.01, kilograms=1.0,
    )
    assert item.qty_mismatch is False
    assert item.cost_mismatch is False
