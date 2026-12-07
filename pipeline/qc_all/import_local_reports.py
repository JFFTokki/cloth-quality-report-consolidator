"""Index a local PDF batch for the existing QC pipeline without copying source files."""
import argparse
import hashlib
import json
from pathlib import Path

import pdfplumber


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("input_dir", type=Path)
    parser.add_argument("work_dir", type=Path)
    parser.add_argument("--source-metadata", type=Path, help="Reviewed per-PDF metadata with source evidence")
    parser.add_argument("--season", default="", help="Optional season for the local PDF batch")
    args = parser.parse_args()
    if args.source_metadata:
        manifest = json.loads((args.work_dir / "download_manifest.json").read_text())
        metadata = json.loads(args.source_metadata.read_text())
        by_id = {row["pdf_id"]: row for row in metadata}
        if len(by_id) != len(manifest) or set(by_id) != {r["pdf_id"] for r in manifest}:
            raise SystemExit("Reviewed metadata must cover every PDF exactly once")
        records = []
        for row in manifest:
            meta = by_id[row["pdf_id"]]
            if not meta.get("sku") or not meta.get("evidence"):
                raise SystemExit(f"Missing SKU or source evidence for PDF {row['pdf_id']}")
            colors = meta.get("colors") or ["未标明颜色"]
            records.append({
                "source_workbook": str(args.input_dir.resolve()), "source_sheet": "本地PDF清单",
                "source_row": row["pdf_id"], "source_cell": row["original_filename"],
                "sku": meta["sku"], "order_no": "", "subcategory": meta.get("subcategory", ""),
                "color_raw": "，".join(colors), "colors": colors, "selected_colors": colors,
                "sample_type": meta.get("sample_type", ""), "overall_result": "",
                "modified_time": "", "urls": [row["url"]], "is_selected": True,
                "metadata_evidence": meta["evidence"], "source_kind": "local_pdf",
            })
        target = args.work_dir / "source_records.json"
        if target.exists():
            raise SystemExit(f"Refusing overwrite: {target}")
        payload = {
            "source_workbook": str(args.input_dir.resolve()), "season": args.season,
            "source_warnings": ["来源为本地PDF目录，没有来源Excel；来源表行对应本地PDF清单序号，来源单元格对应原始文件名。货号、颜色、样品名称取自报告正文；未提供业务小类和来源判定。"],
            "selected_skus": sorted({r["sku"] for r in records}), "records": records,
            "selected_records": records, "invalid_records": [], "exempt_records": [],
            "selected_urls": [r["url"] for r in manifest],
            "summary_keys": [dict(sku=s, color=c) for s, c in sorted({(r["sku"], c) for r in records for c in r["colors"]})],
        }
        target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps({"source_records": len(records), "skus": len(payload["selected_skus"]),
                          "sku_colors": len(payload["summary_keys"])}, ensure_ascii=False))
        return
    files = sorted(p.resolve() for p in args.input_dir.rglob("*") if p.suffix.lower() == ".pdf")
    if not files:
        raise SystemExit("No PDF files found")
    target = args.work_dir / "download_manifest.json"
    if target.exists():
        raise SystemExit(f"Refusing overwrite: {target}")
    rows = []
    for index, path in enumerate(files, 1):
        row = {"pdf_id": index, "url": path.as_uri(), "final_url": path.as_uri(),
               "path": str(path), "original_filename": path.name, "status": "cached",
               "acquisition_method": "user_supplied_local_pdf", "size": path.stat().st_size,
               "sha256": hashlib.sha256(path.read_bytes()).hexdigest(), "error": ""}
        try:
            if not path.read_bytes()[:1024].lstrip().startswith(b"%PDF-"):
                raise ValueError("Invalid PDF signature")
            with pdfplumber.open(path) as pdf:
                row["page_count"] = len(pdf.pages)
                if not pdf.pages:
                    raise ValueError("PDF has no pages")
        except Exception as exc:
            row.update(status="failed", error=f"{type(exc).__name__}: {exc}")
        rows.append(row)
    args.work_dir.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"files": len(rows), "pages": sum(r.get("page_count", 0) for r in rows),
                      "failures": sum(r["status"] == "failed" for r in rows)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
