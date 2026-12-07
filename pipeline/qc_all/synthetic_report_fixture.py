"""Small, locally generated inputs for report parser and builder regressions."""
import json
from pathlib import Path

URL = "https://example.test/synthetic.pdf"
SKU = "200000000007"
ORDER = "DEMO-ORDER-07"
REPORT = "DEMO0007"
COLOR = "蓝色"


def write_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")


def write_source(work, pages=()):
    record = {
        "sku": SKU, "order_no": ORDER, "selected_colors": [COLOR], "urls": [URL],
        "source_workbook": "synthetic.xlsx", "source_sheet": "样本",
        "source_row": 2, "source_cell": "D2", "sample_type": "合成样本",
    }
    write_json(work / "source_records.json", {
        "selected_records": [record], "selected_skus": [SKU],
        "summary_keys": [{"sku": SKU, "color": COLOR}],
        "selected_urls": [URL], "source_workbook": "synthetic.xlsx",
    })
    write_json(work / "download_manifest.json", [{
        "url": URL, "status": "downloaded", "path": str(work / "sample.pdf"),
    }])
    write_json(work / "pdf_text.json", [{
        "report_no": REPORT, "url": URL, "pages": list(pages),
        "text_source": "native", "text_chars": sum(len(page["text"]) for page in pages),
    }])
    return record


def write_table_pdf(path, pages):
    """Draw grid lines and Unicode text using the standard Chinese CID font.

    Each page is a sequence of five-column rows. A blank parent cell following
    a child row shares its upper neighbour's first column, as in a merged cell.
    """
    pages_id = 2
    font_id = 3
    objects = [
        "<< /Type /Catalog /Pages 2 0 R >>", "",
        "<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light "
        "/Encoding /UniGB-UCS2-H /DescendantFonts [4 0 R] >>",
        "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light "
        "/FontDescriptor 5 0 R /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> >>",
        "<< /Type /FontDescriptor /FontName /STSong-Light /Flags 6 /FontBBox [-40 -250 1000 900] /ItalicAngle 0 /Ascent 850 /Descent -200 /CapHeight 700 /StemV 80 >>",
    ]
    page_ids = []
    xs = (24, 160, 238, 386, 460, 552)
    for table in pages:
        page_id = len(objects) + 1
        page_ids.append(page_id)
        commands = []
        top, step = 740, 26
        if table:
            for x in xs:
                commands.append(f"{x} {top} m {x} {top - step * len(table)} l S")
            for index, cells in enumerate(table):
                y = top - step * index
                x0 = xs[1] if not cells[0] and cells[2] else xs[0]
                commands.append(f"{x0} {y} m {xs[-1]} {y} l S")
                for x, value in zip(xs, cells):
                    if value:
                        encoded = value.encode("utf-16-be").hex()
                        commands.append(f"BT /F1 10 Tf {x+4} {y-16} Td <{encoded}> Tj ET")
            y = top - step * len(table)
            commands.append(f"{xs[0]} {y} m {xs[-1]} {y} l S")
        stream = "\n".join(commands)
        objects.extend([
            f"<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 580 800] "
            f"/Resources << /Font << /F1 {font_id} 0 R >> >> /Contents {page_id+1} 0 R >>",
            f"<< /Length {len(stream)} >>\nstream\n{stream}\nendstream",
        ])
    kids = " ".join(f"{page_id} 0 R" for page_id in page_ids)
    objects[1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(pages)} >>"
    pdf = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for number, obj in enumerate(objects, 1):
        offsets.append(len(pdf))
        pdf.extend(f"{number} 0 obj\n{obj}\nendobj\n".encode("ascii"))
    xref = len(pdf)
    pdf.extend(f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode())
    for offset in offsets[1:]:
        pdf.extend(f"{offset:010d} 00000 n \n".encode())
    pdf.extend(f"trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode())
    Path(path).write_bytes(pdf)
