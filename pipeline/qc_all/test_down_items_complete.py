"""Verify merged parent/child names across pages of a generated PDF."""
from __future__ import annotations

import os
import tempfile
from pathlib import Path
from unittest.mock import patch

import pdfplumber

from synthetic_report_fixture import COLOR, ORDER, REPORT, SKU, URL, write_source, write_table_pdf

EXPECTED_DOWN_COMPONENTS = {
    "羽绒成分测定-含绒量": "-",
    "羽绒成分测定-含绒量极限偏差": "-",
    "羽绒成分测定-绒子含量": "79.4",
    "羽绒成分测定-长毛片含量": "-",
    "羽绒成分测定-异色毛绒": "0.4",
    "羽绒成分测定-绒丝+羽丝": "7.3",
    "羽绒成分测定-杂质": "0.3",
    "羽绒成分测定-陆禽毛": "0",
}

EXPECTED_INDEPENDENT_ITEMS = {
    "蓬松度": "18.4",
    "浊度": "900",
    "水分率": "12.3",
    "残脂率": "0.7",
    "耗氧量": "0.9",
    "气味": "-",
    "羽毛羽绒品种-鹅毛绒含量": "-",
}


def _rows_by_item(rows):
    by_item = {}
    for row in rows:
        by_item.setdefault(row["item"], []).append(row)
    return by_item


def main():
    header = ["检测项目", "检测方法", "子项", "实测值", "单项判定"]
    page2 = [header]
    for i, (name, value) in enumerate(EXPECTED_DOWN_COMPONENTS.items()):
        parent, child = name.split("-", 1)
        page2.append([parent if i == 0 else "", "方法甲", child, value, "符合"])
    for name, value in EXPECTED_INDEPENDENT_ITEMS.items():
        parent, _, child = name.partition("-")
        page2.append([parent, "方法甲", child, value, "符合"])
    page3 = [header, ["蓬松度", "方法乙", "", "746", "符合"]]
    with tempfile.TemporaryDirectory(prefix="qc_down_contract_") as directory:
        work = Path(directory)
        pdf_path = work / "sample.pdf"
        write_table_pdf(pdf_path, [[], page2, page3])
        with pdfplumber.open(pdf_path) as pdf:
            pages = [{"page": n, "text": page.extract_text() or ""} for n, page in enumerate(pdf.pages, 1)]
        write_source(work, pages)
        with patch.dict(os.environ, {"QC_WORK_DIR": str(work)}):
            import extract_table_items_checkpoint as parser
            rows, stats = parser.process_pdf({"url": URL, "path": str(pdf_path), "status": "downloaded"})

    by_item = _rows_by_item(rows)
    missing = sorted((EXPECTED_DOWN_COMPONENTS | EXPECTED_INDEPENDENT_ITEMS) - by_item.keys())
    assert not missing, (
        f"{REPORT} missing complete down items: {missing}; "
        f"extracted={sorted(by_item)}; stats={dict(stats)}"
    )

    for item, expected_result in (EXPECTED_DOWN_COMPONENTS | EXPECTED_INDEPENDENT_ITEMS).items():
        matching = [row for row in by_item[item] if row["page"] == 2]
        assert matching, f"{item} was not traced to {REPORT} page 2"
        assert any(row["result"] == expected_result for row in matching), (
            item,
            expected_result,
            [row["result"] for row in matching],
        )
        for row in matching:
            assert row["report_no"] == REPORT
            assert row["source_order_no"] == ORDER
            assert row["sku"] == SKU
            assert row["color"] == COLOR
            assert row["url"] == URL

    # A merged-cell child must never escape as an ambiguous standalone item.
    forbidden_standalone = {
        "含绒量",
        "含绒量极限偏差",
        "绒子含量",
        "长毛片含量",
        "异色毛绒",
        "绒丝+羽丝",
        "杂质",
        "陆禽毛",
        "鹅毛绒含量",
    }
    leaked = sorted(forbidden_standalone & by_item.keys())
    assert not leaked, f"merged-cell children lost their parent name: {leaked}"

    # The same report has a second fluffiness method on page 3; it must remain
    # traceable and must not overwrite the page-2 result.
    page3_fluffiness = [row for row in by_item["蓬松度"] if row["page"] == 3]
    assert any(row["result"] == "746" for row in page3_fluffiness), page3_fluffiness

    print(
        f"down item completeness contract ok: report={REPORT}, "
        f"page2_required={len(EXPECTED_DOWN_COMPONENTS) + len(EXPECTED_INDEPENDENT_ITEMS)}, "
        f"rows={len(rows)}"
    )


if __name__ == "__main__":
    main()
