import hashlib
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

from source_relationship import source_relationship_id


ROOT = Path(__file__).resolve().parents[2]
EXPORTER = ROOT / "pipeline" / "qc_all" / "export_streaming_leader_workbook.py"
RENDERER = ROOT / "pipeline" / "qc_all" / "render_streaming_previews.py"
WRAPPER = ROOT / "quality-report-consolidator" / "scripts" / "validate_and_export.mjs"
STREAM_PYTHON = os.environ.get("QC_STREAM_PYTHON", sys.executable)


def write_bytes(path, content):
    path.write_bytes(content)
    return hashlib.sha256(content).hexdigest()


def build_fixture(temp):
    url = "https://example.test/shared.pdf"
    source_index = []
    detail_rows = []
    for source_row, issue_date in ((2, "2026-02-31"), (3, "2024-02-29")):
        relationship_id = source_relationship_id(
            workbook="source.xlsx", sheet="Sheet1", row=source_row, cell=f"J{source_row}",
            url=url, sku="200000000001", color="黑色", sample_type="成衣",
        )
        source_index.append({
            "source_relationship_id": relationship_id, "source_workbook": "source.xlsx", "source_sheet": "Sheet1",
            "source_row": source_row, "source_cell": f"J{source_row}", "url": url, "sku": "200000000001",
            "color": "黑色", "sample_type": "成衣", "processing_status": "已解析", "order_no": f"ORDER-{source_row}",
            "overall_result": "合格", "selected": "是",
        })
        detail_rows.append({
            "source_relationship_id": relationship_id, "source_workbook": "source.xlsx", "source_sheet": "Sheet1",
            "source_row": source_row, "source_cell": f"J{source_row}", "sku": "200000000001", "subcategory": "测试小类",
            "color": "黑色", "sample_type": "成衣", "source_order_no": f"ORDER-{source_row}", "url": url,
            "raw_item": "pH值", "simple_item": "pH值", "standard_item": "pH值", "status": "自动归并",
            "include_horizontal": True, "report_issue_date": issue_date, "report_issue_date_status": "已识别",
            "report_issue_date_reason": "历史识别结果", "verdict": "符合", "result": "6.0",
        })
    invalid_relationship_id = source_relationship_id(
        workbook="source.xlsx", sheet="Sheet1", row=4, cell="J4",
        url=url, sku="0", color="白色", sample_type="成衣",
    )
    source_index.append({
        "source_relationship_id": invalid_relationship_id, "source_workbook": "source.xlsx", "source_sheet": "Sheet1",
        "source_row": 4, "source_cell": "J4", "url": url, "sku": "0", "color": "白色",
        "sample_type": "成衣", "processing_status": "解析异常", "order_no": "ORDER-4",
        "overall_result": "", "selected": "是",
    })
    errors = [{
        "source_relationship_id": invalid_relationship_id, "source_workbook": "source.xlsx", "source_sheet": "Sheet1",
        "source_row": 4, "source_cell": "J4", "url": url, "sku": "0", "color": "白色",
        "sample_type": "成衣", "processing_status": "解析异常", "raw_item": "未识别检测项",
        "detail": "测试异常：非法货号只保留在明细审计，不进入货号总览",
    }]
    metadata = {
        "source_workbook": "source.xlsx", "classification_default": "基础检测", "traditional_to_simplified_applied": True,
        "pipeline_versions": {"table_parser": "test-parser", "mapping_rules": "test-rules"},
        "sample_skus": ["200000000001"], "sample_records": 2, "sample_urls": [url], "source_index": source_index,
        "stats": {}, "report_metadata_by_url": {url: {
            "report_issue_date": "", "report_issue_date_status": "未发现", "report_issue_date_reason": "测试数据未提供签发日期",
            "institution": "测试检验机构", "cma_mark": "未发现", "cnas_mark": "未发现",
            "cma_evidence": "测试数据未发现CMA标识", "cnas_evidence": "测试数据未发现CNAS标识",
        }},
    }
    bundle = temp / "stream_bundle"
    bundle.mkdir()
    metadata_bytes = (json.dumps(metadata, ensure_ascii=False, separators=(",", ":")) + "\n").encode()
    detail_bytes = b"".join((json.dumps(row, ensure_ascii=False, separators=(",", ":")) + "\n").encode() for row in detail_rows)
    error_bytes = b"".join((json.dumps(row, ensure_ascii=False, separators=(",", ":")) + "\n").encode() for row in errors)
    manifest = {
        "format": "quality-report-consolidator-stream/v1",
        "metadata": {"file": "metadata.json", "sha256": write_bytes(bundle / "metadata.json", metadata_bytes)},
        "detailRows": {"file": "detail_rows.jsonl", "rows": len(detail_rows), "sha256": write_bytes(bundle / "detail_rows.jsonl", detail_bytes)},
        "errors": {"file": "errors.jsonl", "rows": len(errors), "sha256": write_bytes(bundle / "errors.jsonl", error_bytes)},
    }
    payload = {**metadata, "detail_rows": detail_rows, "errors": errors}
    records = temp / "report_data.json"
    records.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    manifest["validationSource"] = {
        "file": records.name, "size": records.stat().st_size,
        "sha256": hashlib.sha256(records.read_bytes()).hexdigest(),
    }
    (bundle / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False), encoding="utf-8")
    downloads = temp / "download_manifest.json"
    downloads.write_text(json.dumps([{"url": url, "status": "downloaded"}]), encoding="utf-8")
    validation_result = temp / "direct.validation.json"
    validation_result.write_text(json.dumps({
        "validationStatus": "完整通过",
        "streamBundleBindings": {
            "metadata": {"sha256": hashlib.sha256(metadata_bytes).hexdigest()},
            "detailRows": {"rows": len(detail_rows), "sha256": hashlib.sha256(detail_bytes).hexdigest()},
            "errors": {"rows": len(errors), "sha256": hashlib.sha256(error_bytes).hexdigest()},
        },
    }, ensure_ascii=False), encoding="utf-8")
    return bundle, records, downloads, validation_result


def assert_workbook(path):
    workbook = load_workbook(path, data_only=False)
    assert workbook.sheetnames == ["货号检测总览", "质检全项目明细"]
    overview = workbook["货号检测总览"]
    detail = workbook["质检全项目明细"]
    assert overview.freeze_panes is None and detail.freeze_panes is None
    assert str(overview["A1"].fill.fgColor.rgb).endswith("17365D")
    assert overview["A1"].font.name == "Carlito" and overview["A1"].font.sz == 18
    assert str(overview["A2"].fill.fgColor.rgb).endswith("FFF4CE")
    assert str(overview["A4"].fill.fgColor.rgb).endswith("1F4E78")
    assert overview.row_dimensions[1].height == 34 and overview.row_dimensions[4].height == 38
    assert detail.row_dimensions[1].height == 34 and detail.row_dimensions[5].height == 44
    assert abs(detail.column_dimensions["I"].width - 18) < 0.05
    assert overview.tables["LeaderOverview"].tableStyleInfo.name == "TableStyleMedium2"
    assert overview.tables["LeaderOverview"].ref == "A4:O5"
    assert overview["A5"].value == "200000000001"
    assert detail.tables["LeaderDetail"].tableStyleInfo.name == "TableStyleMedium2"
    assert overview.tables["LeaderOverview"].autoFilter is not None
    assert detail.tables["LeaderDetail"].autoFilter is not None
    headers = [cell.value for cell in detail[5]]
    index = {header: position for position, header in enumerate(headers)}
    rows = [list(row) for row in detail.iter_rows(min_row=6, values_only=True) if row[index["记录类型"]] == "检测结果明细"]
    assert rows[0][index["报告签发日期"]] in (None, "")
    assert rows[0][index["报告签发日期识别状态"]] == "待复核"
    assert "非法日历日期" in rows[0][index["报告签发日期异常原因"]]
    assert rows[1][index["报告签发日期"]].strftime("%Y-%m-%d") == "2024-02-29"
    assert rows[0][index["来源关系ID"]] != rows[1][index["来源关系ID"]]
    gray_header = detail.cell(5, headers.index("诊断信息") + 1)
    assert str(gray_header.fill.fgColor.rgb).endswith("D9D9D9")
    gray_body = detail.cell(6, headers.index("诊断信息") + 1)
    assert str(gray_body.fill.fgColor.rgb).endswith("F2F2F2")
    workbook.close()


def main():
    with tempfile.TemporaryDirectory(prefix="qc_stream_export_") as temp_dir:
        temp = Path(temp_dir)
        bundle, records, downloads, validation_result = build_fixture(temp)
        direct_output = temp / "direct.xlsx"
        direct = subprocess.run([
            STREAM_PYTHON, str(EXPORTER), str(bundle), str(direct_output), "--validated-records", str(records),
            "--validation-result", str(validation_result),
        ], cwd=ROOT, capture_output=True, text=True)
        assert direct.returncode == 0, direct.stderr or direct.stdout
        assert_workbook(direct_output)
        diagnostics = json.loads(direct_output.with_suffix(".export.json").read_text(encoding="utf-8"))
        assert diagnostics["formalExporter"] is True
        assert diagnostics["writer"] == "xlsxwriter-constant-memory"
        assert diagnostics["archiveIntegrityStatus"] == "passed"
        assert diagnostics["visualPreviewStatus"] == "external_review_required"
        render = subprocess.run([
            STREAM_PYTHON, str(RENDERER), diagnostics["previewWorkbooks"]["overview"],
            diagnostics["previewWorkbooks"]["detail"], str(direct_output),
        ], cwd=ROOT, capture_output=True, text=True)
        assert render.returncode == 0, render.stderr + render.stdout
        diagnostics = json.loads(direct_output.with_suffix(".export.json").read_text(encoding="utf-8"))
        assert diagnostics["visualPreviewStatus"] == "passed"
        assert diagnostics["previewsDistinct"] is True
        assert direct_output.with_name("direct_overview_preview.png").is_file()
        assert direct_output.with_name("direct_detail_preview.png").is_file()
        assert direct_output.with_name("direct_overview_preview.png").read_bytes() != direct_output.with_name("direct_detail_preview.png").read_bytes()

        formal_output = temp / "formal.xlsx"
        environment = os.environ.copy()
        environment["QC_PYTHON"] = STREAM_PYTHON
        formal = subprocess.run(
            ["node", str(WRAPPER), str(records), str(downloads), str(formal_output), "--stream-bundle", str(bundle)],
            cwd=ROOT, capture_output=True, text=True, env=environment,
        )
        assert formal.returncode == 0, formal.stderr or formal.stdout
        assert_workbook(formal_output)
        assert not formal_output.with_name(f".{formal_output.stem}.building.xlsx").exists()
        formal_diagnostics = json.loads(formal_output.with_suffix(".export.json").read_text(encoding="utf-8"))
        assert formal_diagnostics["visualPreviewStatus"] == "passed"
        assert "previewWorkbooks" not in formal_diagnostics
        assert all(Path(path).is_file() for path in formal_diagnostics["previewImages"].values())

        manifest_path = bundle / "manifest.json"
        original_manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        errors_path = bundle / original_manifest["errors"]["file"]
        original_errors = errors_path.read_bytes()
        errors_path.write_bytes(original_errors + b"\n")
        tampered_manifest = json.loads(json.dumps(original_manifest))
        tampered_manifest["errors"]["sha256"] = hashlib.sha256(errors_path.read_bytes()).hexdigest()
        manifest_path.write_text(json.dumps(tampered_manifest, ensure_ascii=False), encoding="utf-8")
        tampered = subprocess.run([
            STREAM_PYTHON, str(EXPORTER), str(bundle), str(temp / "tampered.xlsx"),
            "--validated-records", str(records), "--validation-result", str(validation_result),
        ], cwd=ROOT, capture_output=True, text=True)
        assert tampered.returncode != 0
        assert "Validated payload does not match stream bundle content" in (tampered.stderr + tampered.stdout)
        errors_path.write_bytes(original_errors)
        manifest_path.write_text(json.dumps(original_manifest, ensure_ascii=False), encoding="utf-8")

        escaped_manifest = json.loads(json.dumps(original_manifest))
        escaped_manifest["metadata"] = {"file": "../report_data.json", "sha256": hashlib.sha256(records.read_bytes()).hexdigest()}
        manifest_path.write_text(json.dumps(escaped_manifest, ensure_ascii=False), encoding="utf-8")
        escaped = subprocess.run([
            STREAM_PYTHON, str(EXPORTER), str(bundle), str(temp / "escaped.xlsx"),
            "--validated-records", str(records), "--validation-result", str(validation_result),
        ], cwd=ROOT, capture_output=True, text=True)
        assert escaped.returncode != 0
        assert "escapes bundle directory" in (escaped.stderr + escaped.stdout)
        manifest_path.write_text(json.dumps(original_manifest, ensure_ascii=False), encoding="utf-8")

        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        manifest["validationSource"]["sha256"] = "0" * 64
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False), encoding="utf-8")
        failed_output = temp / "failed.xlsx"
        failed = subprocess.run(
            ["node", str(WRAPPER), str(records), str(downloads), str(failed_output), "--stream-bundle", str(bundle)],
            cwd=ROOT, capture_output=True, text=True, env=environment,
        )
        assert failed.returncode != 0
        assert not failed_output.with_suffix(".validation.json").exists()
        assert failed_output.with_name("failed_external-review-required.validation.json").is_file()
        assert "partial artifacts quarantined" in (failed.stderr + failed.stdout)

        blocked = subprocess.run(
            ["node", str(WRAPPER), str(records), str(downloads), str(temp / "blocked.xlsx")],
            cwd=ROOT, capture_output=True, text=True,
            env={**environment, "QC_LARGE_EXPORTER": str(EXPORTER)},
        )
        assert blocked.returncode != 0
        assert "overrides are forbidden" in (blocked.stderr + blocked.stdout)
        blocked_records = subprocess.run(
            ["node", str(WRAPPER), str(records), str(downloads), str(temp / "blocked-records.xlsx")],
            cwd=ROOT, capture_output=True, text=True,
            env={**environment, "QC_EXPORT_RECORDS_PATH": str(records)},
        )
        assert blocked_records.returncode != 0
        assert "overrides are forbidden" in (blocked_records.stderr + blocked_records.stdout)
    print("formal streaming export and visual contract ok")


if __name__ == "__main__":
    main()
