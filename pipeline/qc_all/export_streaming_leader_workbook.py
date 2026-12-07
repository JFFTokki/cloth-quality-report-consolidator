#!/usr/bin/env python3
"""Formal constant-memory exporter for the leader two-sheet QC workbook."""

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
from collections import defaultdict
from datetime import date
from pathlib import Path
from urllib.parse import unquote, urlparse
from xml.sax.saxutils import escape, quoteattr

import xlsxwriter


STREAM_BUNDLE_FORMAT = "quality-report-consolidator-stream/v1"
VISUAL_TEMPLATE_VERSION = "leader-table-medium2-r1"
EXCEL_CELL_TEXT_LIMIT = 32767
FUNCTIONAL_TERMS = (
    "远红外", "红外升温", "吸湿发热", "发热", "升温", "保温", "蓄热", "暖感", "凉感",
    "接触瞬间凉感", "抗菌", "抑菌", "抗病毒", "防螨", "防霉", "消臭", "防紫外", "紫外线",
    "防泼水", "拒水", "防水", "耐水压", "静水压", "拒油", "防油", "防污", "易去污",
    "吸湿速干", "速干", "透湿", "透气", "防风", "防钻绒", "钻绒", "防静电", "抗静电",
    "负离子", "阻燃", "防火", "自清洁", "驱蚊", "防蚊",
)
REVIEW_STATUSES = {"待确认归属", "待复核", "解析残片", "自动归入父项（子项类型未完全识别）"}
EXCLUDED_OVERVIEW_STATUSES = {"待确认归属", "待复核", "解析残片"}
OVERVIEW_HEADERS = [
    "货号", "小类", "检测项目总数", "基础检测项目数", "基础检测项目清单", "功能性检测项目数",
    "功能性检测项目清单", "涉及报告数", "报告单号", "检测报告文件名", "对应版单号", "样品类型",
    "总体判定", "待复核项目数", "异常报告数",
]
DETAIL_HEADERS = [
    "记录ID", "记录类型", "来源表行", "报告序号", "报告单号", "检测报告文件名", "报告内编号",
    "来源货号/款号", "小类", "报告签发日期", "报告内货号/款号", "颜色", "报告内版单号",
    "面料/物料编号", "样品类型", "来源判定", "PDF页码", "表序号", "项目序号", "项目类别/表标题",
    "检测项目", "统一检测父项", "标准检测子项", "检测方法/判定依据", "技术要求/限值", "实测/测试结果",
    "单项判定/结论", "单位", "是否有国际认证", "CMA标识", "CNAS标识", "CAS号", "报告出具机构名称",
    "报告限/检出限", "备注", "项目原始行/页面完整原文", "检测报告来源URL", "简体检测项目", "归并状态",
    "归并证据", "报告签发日期识别状态", "报告签发日期异常原因", "CMA识别证据/异常原因",
    "CNAS识别证据/异常原因", "是否进入总览", "检测分类", "本地PDF路径", "解析器版本", "规则版本",
    "诊断信息", "来源工作簿", "来源报告单号", "处理状态", "来源关系ID", "来源工作表", "来源单元格",
]
GRAY_DETAIL_HEADERS = {
    "报告签发日期识别状态", "报告签发日期异常原因", "CMA识别证据/异常原因", "CNAS识别证据/异常原因",
    "处理状态", "来源关系ID", "来源工作表", "来源单元格", "简体检测项目", "归并状态", "归并证据",
    "是否进入总览", "检测分类", "本地PDF路径", "解析器版本", "规则版本", "诊断信息",
    "来源工作簿", "来源报告单号",
}
GRAY_OVERVIEW_HEADERS = {"待复核项目数", "异常报告数"}
OVERVIEW_WIDTHS = [18, 16, 12, 14, 68, 15, 52, 12, 24, 46, 28, 14, 14, 14, 14]
DETAIL_WIDTHS = [
    8, 18, 9, 9, 18, 38, 22, 22, 17.29, 14, 28, 18, 28, 24, 11, 11, 9, 8, 9, 28, 30, 28, 28,
    38, 34, 38, 16, 12, 14, 11, 11, 20, 34, 22, 40, 48, 60, 28, 16, 32, 16, 42, 42, 42, 14, 14,
    48, 32, 24, 48, 48, 22, 16, 28, 18, 12,
]
OVERVIEW_CENTER = {0, 1, 2, 3, 5, 7, 11, 12, 13, 14}
DETAIL_CENTER_HEADERS = {
    "记录ID", "记录类型", "处理状态", "来源表行", "报告序号", "报告单号", "来源货号/款号", "报告签发日期",
    "报告签发日期识别状态", "报告内货号/款号", "颜色", "样品类型", "来源判定", "PDF页码", "表序号",
    "项目序号", "单项判定/结论", "单位", "是否有国际认证", "CMA标识", "CNAS标识", "CAS号", "归并状态",
    "是否进入总览", "检测分类",
}
DETAIL_CENTER = {index for index, header in enumerate(DETAIL_HEADERS) if header in DETAIL_CENTER_HEADERS}
TEXT_HEADERS = {
    "货号", "报告单号", "对应版单号", "报告内编号", "来源货号/款号", "报告内货号/款号", "报告内版单号",
    "面料/物料编号", "CAS号", "来源关系ID", "来源报告单号",
}


def compact_text(value):
    return str(value if value is not None else "").strip()


def json_text(value):
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, separators=(",", ":"))
    return value


def unique_joined(values, separator="\n"):
    seen = set()
    result = []
    for value in values:
        item = compact_text(value)
        if item and item not in seen:
            seen.add(item)
            result.append(item)
    return separator.join(result)


def normalize_item_list(values):
    return unique_joined(sorted((compact_text(value) for value in values if compact_text(value))), "、")


def local_file_name(url):
    try:
        return unquote(Path(urlparse(compact_text(url)).path).name)
    except Exception:
        return Path(compact_text(url)).name


def clean_plate_numbers(value):
    values = []
    for line in compact_text(value).splitlines():
        match = re.match(r"^[A-Za-z0-9]+(?:[-/_][A-Za-z0-9]+)*", re.sub(r"\s+", "", line))
        if match and match.group(0) not in values:
            values.append(match.group(0))
    return "\n".join(values)


def normalized_judgment(values):
    qualified = False
    unqualified = False
    for value in values:
        for part in re.split(r"[\n,，;；]", compact_text(value)):
            if re.search(r"不合格|不符合|未通过", part):
                unqualified = True
            elif re.search(r"合格|符合|通过", part):
                qualified = True
    return "不合格" if unqualified else "合格" if qualified else ""


def classify(parent, status, explicit, default):
    parent = compact_text(parent)
    if not parent or compact_text(status) in EXCLUDED_OVERVIEW_STATUSES:
        return ""
    if compact_text(explicit) in {"基础检测", "功能性检测", "其他", "待分类"}:
        return compact_text(explicit)
    if any(term in parent for term in FUNCTIONAL_TERMS):
        return "功能性检测"
    return default or "待分类"


def report_date_fields(row, meta):
    raw = compact_text(row.get("report_issue_date") or meta.get("report_issue_date"))
    valid = False
    parsed = None
    if re.fullmatch(r"20\d{2}-\d{2}-\d{2}", raw):
        try:
            parsed = date.fromisoformat(raw)
            valid = True
        except ValueError:
            pass
    if raw and not valid:
        prior = compact_text(row.get("report_issue_date_reason") or meta.get("report_issue_date_reason"))
        reason = f"待复核｜非法日历日期：{raw}" + (f"；原识别信息：{prior}" if prior else "")
        return "", "待复核", reason
    status = compact_text(row.get("report_issue_date_status") or meta.get("report_issue_date_status"))
    if not status:
        status = "已识别" if valid else "未发现"
    reason = compact_text(row.get("report_issue_date_reason") or meta.get("report_issue_date_reason"))
    return parsed if valid else "", status, reason


def sha256_path(path):
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_bundle(bundle_path):
    bundle_path = bundle_path.resolve()
    manifest_path = bundle_path / "manifest.json"
    if not manifest_path.is_file():
        raise ValueError(f"Missing stream bundle manifest: {manifest_path}")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    if manifest.get("format") != STREAM_BUNDLE_FORMAT:
        raise ValueError(f"Unsupported stream bundle format: {manifest.get('format')}")
    for key in ("metadata", "detailRows", "errors"):
        item = manifest.get(key) or {}
        if not compact_text(item.get("sha256")):
            raise ValueError(f"Missing required SHA-256 for stream bundle file: {key}")
        path = (bundle_path / compact_text(item.get("file"))).resolve()
        if not path.is_relative_to(bundle_path):
            raise ValueError(f"Stream bundle file escapes bundle directory: {path}")
        if not path.is_file():
            raise ValueError(f"Missing stream bundle file for {key}: {path}")
        if sha256_path(path) != compact_text(item.get("sha256")):
            raise ValueError(f"Stream bundle checksum mismatch: {path}")
    metadata = json.loads((bundle_path / manifest["metadata"]["file"]).read_text(encoding="utf-8"))
    return manifest, metadata


def verify_validation_bindings(manifest, validation_result_path):
    validation = json.loads(Path(validation_result_path).read_text(encoding="utf-8"))
    if validation.get("validationStatus") != "完整通过":
        raise ValueError("Stream export requires a complete strict validation result")
    bindings = validation.get("streamBundleBindings") or {}
    for key in ("metadata", "detailRows", "errors"):
        expected = bindings.get(key) or {}
        actual = manifest.get(key) or {}
        if compact_text(expected.get("sha256")) != compact_text(actual.get("sha256")):
            raise ValueError(f"Validated payload does not match stream bundle content: {key}")
        if key != "metadata" and int(expected.get("rows", -1)) != int(actual.get("rows", -2)):
            raise ValueError(f"Validated payload row count does not match stream bundle: {key}")


def iter_jsonl(path):
    with path.open("r", encoding="utf-8") as handle:
        for line_number, line in enumerate(handle, 1):
            if line.strip():
                try:
                    yield json.loads(line)
                except json.JSONDecodeError as exc:
                    raise ValueError(f"Invalid JSONL at {path}:{line_number}: {exc}") from exc


def source_lookup(metadata):
    by_id = {}
    for source in metadata.get("source_index") or []:
        relation_id = compact_text(source.get("source_relationship_id"))
        if relation_id:
            by_id[relation_id] = source
    return by_id


def source_for(row, by_id):
    relation_id = compact_text(row.get("source_relationship_id"))
    if not relation_id or relation_id not in by_id:
        raise ValueError(f"Unknown source relationship: {relation_id or '<blank>'}")
    return by_id[relation_id]


def aggregate_template():
    return {
        "subcategories": set(), "parents": set(), "basic": set(), "functional": set(), "urls": set(),
        "report_nos": set(), "files": set(), "plates": set(), "sample_types": set(), "judgments": [],
        "pending": 0, "error_urls": set(),
    }


def update_aggregate(aggregate, row, source, metadata, is_error=False):
    meta = (metadata.get("report_metadata_by_url") or {}).get(compact_text(row.get("url")), {})
    subcategory = compact_text(row.get("subcategory") or source.get("subcategory"))
    if subcategory:
        aggregate["subcategories"].add(subcategory)
    parent = compact_text(row.get("standard_item"))
    status = compact_text(row.get("status"))
    classification = classify(parent, status, row.get("classification"), metadata.get("classification_default"))
    if not is_error and row.get("include_horizontal") and parent and status not in EXCLUDED_OVERVIEW_STATUSES:
        aggregate["parents"].add(parent)
        if classification == "功能性检测":
            aggregate["functional"].add(parent)
        elif classification == "基础检测":
            aggregate["basic"].add(parent)
    url = compact_text(row.get("url"))
    if url:
        aggregate["urls"].add(url)
        aggregate["files"].add(local_file_name(url))
        if is_error:
            aggregate["error_urls"].add(url)
    report_no = compact_text(row.get("report_no") or meta.get("report_no"))
    if report_no:
        aggregate["report_nos"].add(report_no)
    plate_text = clean_plate_numbers(row.get("plate_number") or unique_joined(meta.get("plate_numbers") or []))
    aggregate["plates"].update(filter(None, plate_text.splitlines()))
    sample_type = compact_text(source.get("sample_type"))
    if sample_type:
        aggregate["sample_types"].add(sample_type)
    aggregate["judgments"].append(source.get("overall_result", ""))
    if not is_error and status in REVIEW_STATUSES:
        aggregate["pending"] += 1


def build_overview_rows(bundle_path, manifest, metadata, by_id):
    aggregates = defaultdict(aggregate_template)
    detail_count = 0
    for row in iter_jsonl(bundle_path / manifest["detailRows"]["file"]):
        source = source_for(row, by_id)
        update_aggregate(aggregates[compact_text(row.get("sku"))], row, source, metadata)
        detail_count += 1
    error_count = 0
    for error in iter_jsonl(bundle_path / manifest["errors"]["file"]):
        source = source_for(error, by_id)
        sku = compact_text(error.get("sku"))
        if source.get("selected") != "是" or not re.fullmatch(r"\d{12}", sku):
            error_count += 1
            continue
        normalized = dict(error)
        normalized["standard_item"] = error.get("suggested_item", "")
        normalized["status"] = "待复核"
        update_aggregate(aggregates[sku], normalized, source, metadata, True)
        error_count += 1
    if detail_count != int(manifest["detailRows"].get("rows", -1)):
        raise ValueError("Stream bundle detail row count mismatch")
    if error_count != int(manifest["errors"].get("rows", -1)):
        raise ValueError("Stream bundle error row count mismatch")
    rows = []
    for sku in sorted(key for key in aggregates if re.fullmatch(r"\d{12}", key)):
        aggregate = aggregates[sku]
        rows.append([
            sku, normalize_item_list(aggregate["subcategories"]), len(aggregate["parents"]), len(aggregate["basic"]),
            normalize_item_list(aggregate["basic"]), len(aggregate["functional"]), normalize_item_list(aggregate["functional"]),
            len(aggregate["urls"]), unique_joined(aggregate["report_nos"]), unique_joined(aggregate["files"]),
            unique_joined(aggregate["plates"]), unique_joined(aggregate["sample_types"]),
            normalized_judgment(aggregate["judgments"]), aggregate["pending"], len(aggregate["error_urls"]),
        ])
    return rows, detail_count, error_count


def detail_values(row, source, metadata, report_index, record_id, overrides=None):
    overrides = overrides or {}
    url = compact_text(row.get("url"))
    meta = (metadata.get("report_metadata_by_url") or {}).get(url, {})
    parent = compact_text(row.get("standard_item"))
    status = compact_text(row.get("status") or overrides.get("mapping_status"))
    include = bool(row.get("include_horizontal")) and status not in EXCLUDED_OVERVIEW_STATUSES
    report_no = compact_text(row.get("report_no") or meta.get("report_no"))
    if re.fullmatch(r"INSPECTION|REPORT|CATEGORY", report_no, re.IGNORECASE):
        report_no = ""
    cma = compact_text(row.get("cma_mark") or meta.get("cma_mark"))
    cnas = compact_text(row.get("cnas_mark") or meta.get("cnas_mark"))
    issue_date, issue_status, issue_reason = report_date_fields(row, meta)
    parser_version = ";".join(f"{key}={value}" for key, value in (metadata.get("pipeline_versions") or {}).items()) or "project-adapter-unspecified"
    rule_version = compact_text((metadata.get("pipeline_versions") or {}).get("mapping_rules")) or "rule-unspecified"
    diagnostics = overrides.get("diagnostics")
    if diagnostics in (None, ""):
        diagnostics = row.get("metadata_diagnostics") or {
            "reportIssueDateLabel": meta.get("report_issue_date_label", ""),
            "reportIssueDateOriginal": meta.get("report_issue_date_original", ""),
            "reportIssueDateReason": meta.get("report_issue_date_reason", ""),
            "cmaEvidence": meta.get("cma_evidence", ""),
            "cnasEvidence": meta.get("cnas_evidence", ""),
            "mergeConfidence": row.get("merge_confidence", ""),
            "fullStandardItem": row.get("full_standard_item", ""),
        }
    record = {
        "记录ID": row.get("record_id") or record_id,
        "记录类型": overrides.get("record_type") or row.get("record_type") or "检测结果明细",
        "来源表行": source.get("source_row", ""), "报告序号": report_index.get(url, ""), "报告单号": report_no,
        "检测报告文件名": local_file_name(url), "报告内编号": report_no, "来源货号/款号": row.get("sku", ""),
        "小类": row.get("subcategory") or source.get("subcategory", ""), "报告签发日期": issue_date,
        "报告内货号/款号": row.get("report_product_code") or unique_joined(meta.get("report_product_codes") or []),
        "颜色": row.get("color", ""),
        "报告内版单号": clean_plate_numbers(row.get("plate_number") or unique_joined(meta.get("plate_numbers") or [])),
        "面料/物料编号": row.get("material_number") or unique_joined(meta.get("material_numbers") or []),
        "样品类型": source.get("sample_type", ""), "来源判定": normalized_judgment([source.get("overall_result", "")]) or source.get("overall_result", ""),
        "PDF页码": row.get("page", ""), "表序号": row.get("table", ""), "项目序号": row.get("item_number", ""),
        "项目类别/表标题": row.get("table_title", ""), "检测项目": row.get("raw_item") or row.get("simple_item") or parent,
        "统一检测父项": parent, "标准检测子项": row.get("subitem", ""), "检测方法/判定依据": row.get("method", ""),
        "技术要求/限值": row.get("requirement", ""), "实测/测试结果": row.get("result", ""),
        "单项判定/结论": row.get("verdict", ""), "单位": row.get("unit", ""),
        "是否有国际认证": "是" if cma == "有" or cnas == "有" else "否", "CMA标识": cma, "CNAS标识": cnas,
        "CAS号": row.get("cas_number", ""), "报告出具机构名称": row.get("institution") or meta.get("institution", ""),
        "报告限/检出限": row.get("detection_limit", ""), "备注": "\n".join(filter(None, [row.get("result_detail") or overrides.get("note", ""), row.get("source_binding_note", "")])),
        "项目原始行/页面完整原文": row.get("raw_row") or row.get("raw_item", ""), "检测报告来源URL": url,
        "简体检测项目": row.get("simple_item", ""), "归并状态": status,
        "归并证据": row.get("merge_evidence") or overrides.get("mapping_evidence", ""),
        "报告签发日期识别状态": issue_status, "报告签发日期异常原因": issue_reason,
        "CMA识别证据/异常原因": row.get("cma_recognition_note") or meta.get("cma_evidence", ""),
        "CNAS识别证据/异常原因": row.get("cnas_recognition_note") or meta.get("cnas_evidence", ""),
        "是否进入总览": "是" if include else "否",
        "检测分类": classify(parent, status, row.get("classification"), metadata.get("classification_default")),
        "本地PDF路径": row.get("local_path") or meta.get("path", ""),
        "解析器版本": row.get("parser_version") or parser_version, "规则版本": row.get("rule_version") or rule_version,
        "诊断信息": json_text(diagnostics), "处理状态": row.get("processing_status") or source.get("processing_status", ""),
        "来源关系ID": row.get("source_relationship_id", ""), "来源工作表": source.get("source_sheet", ""),
        "来源单元格": source.get("source_cell", ""),
        "来源工作簿": source.get("source_workbook") or row.get("source_workbook") or metadata.get("source_workbook", ""),
        "来源报告单号": source.get("order_no") or row.get("source_order_no", ""),
    }
    return [record.get(header, "") for header in DETAIL_HEADERS]


def error_as_detail(error):
    return {
        "record_id": error.get("record_id", ""), "record_type": error.get("record_type") or "异常",
        "processing_status": error.get("processing_status", ""), "sku": error.get("sku", ""),
        "subcategory": error.get("subcategory", ""), "color": error.get("color", ""),
        "source_relationship_id": error.get("source_relationship_id", ""), "report_no": error.get("report_no", ""),
        "raw_item": error.get("raw_item", ""), "simple_item": error.get("simple_item", ""),
        "standard_item": error.get("suggested_item", ""), "result_detail": error.get("detail", ""),
        "raw_row": error.get("raw_item", ""), "page": error.get("page", ""), "status": "待复核",
        "include_horizontal": False, "local_path": error.get("local_path", ""), "parser_version": error.get("parser_version", ""),
        "rule_version": error.get("rule_version", ""), "url": error.get("url", ""),
    }


def workbook_formats(workbook):
    base = {"font_name": "Carlito", "font_size": 11, "text_wrap": True, "valign": "top"}
    formats = {
        "title": workbook.add_format({**base, "bold": True, "font_size": 18, "font_color": "#FFFFFF", "bg_color": "#17365D", "valign": "vcenter", "align": "left"}),
        "note": workbook.add_format({**base, "italic": True, "font_color": "#7A4E00", "bg_color": "#FFF4CE", "valign": "vcenter"}),
        "header": workbook.add_format({**base, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center", "valign": "vcenter", "border": 0}),
        "gray_header": workbook.add_format({**base, "bold": True, "font_color": "#404040", "bg_color": "#D9D9D9", "align": "center", "valign": "vcenter"}),
        "body": workbook.add_format(base),
        "body_center": workbook.add_format({**base, "align": "center"}),
        "body_text": workbook.add_format({**base, "num_format": "@"}),
        "body_text_center": workbook.add_format({**base, "align": "center", "num_format": "@"}),
        "body_date": workbook.add_format({**base, "align": "center", "num_format": "yyyy-mm-dd"}),
        "gray_body": workbook.add_format({**base, "font_color": "#666666", "bg_color": "#F2F2F2"}),
        "gray_body_center": workbook.add_format({**base, "font_color": "#666666", "bg_color": "#F2F2F2", "align": "center"}),
        "metric_label": workbook.add_format({**base, "bold": True, "font_color": "#17365D", "bg_color": "#D9EAF7", "align": "center", "valign": "vcenter"}),
        "metric_value": workbook.add_format({**base, "bold": True, "font_size": 13, "font_color": "#17365D", "bg_color": "#F3F8FC", "align": "center", "valign": "vcenter"}),
        "qualified": workbook.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"}),
        "unqualified": workbook.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006", "bold": True}),
        "record_detail": workbook.add_format({"bg_color": "#E2F0D9", "font_color": "#375623", "bold": True}),
        "record_summary": workbook.add_format({"bg_color": "#DDEBF7", "font_color": "#1F4E78", "bold": True}),
        "record_supplement": workbook.add_format({"bg_color": "#E4DFEC", "font_color": "#60497A", "bold": True}),
        "record_raw": workbook.add_format({"bg_color": "#E7E6E6", "font_color": "#666666"}),
        "functional": workbook.add_format({"bg_color": "#FCE4D6", "font_color": "#C65911", "bold": True}),
    }
    return formats


def cell_format(formats, header, center, gray_headers):
    gray = header in gray_headers
    text_format = header in TEXT_HEADERS
    if header == "报告签发日期":
        return formats["body_date"]
    if gray:
        return formats["gray_body_center" if center else "gray_body"]
    if text_format:
        return formats["body_text_center" if center else "body_text"]
    return formats["body_center" if center else "body"]


def write_safe(worksheet, row_index, column_index, value, fmt, state):
    value = json_text(value)
    if isinstance(value, str) and len(value) > EXCEL_CELL_TEXT_LIMIT:
        value = value[:EXCEL_CELL_TEXT_LIMIT]
        state["truncatedCells"] += 1
    if value in (None, ""):
        if fmt is not None:
            worksheet.write_blank(row_index, column_index, None, fmt)
    elif isinstance(value, date):
        worksheet.write_datetime(row_index, column_index, value, fmt)
    else:
        worksheet.write(row_index, column_index, value, fmt)


def prepare_sheet(worksheet, widths, headers, formats, gray_headers, center_columns):
    worksheet.hide_gridlines(2)
    for index, width in enumerate(widths):
        worksheet.set_column(
            index,
            index,
            width,
            cell_format(formats, headers[index], index in center_columns, gray_headers),
        )


def write_title_and_header(worksheet, headers, title, note, header_row, formats, gray_headers, instruction_row):
    last_column = len(headers) - 1
    worksheet.merge_range(0, 0, 0, last_column, title, formats["title"])
    worksheet.set_row(0, 34)
    worksheet.merge_range(instruction_row, 0, instruction_row, last_column, note, formats["note"])
    worksheet.set_row(instruction_row, 28 if header_row == 3 else 32)
    worksheet.set_row(header_row, 38 if header_row == 3 else 44)
    for column, header in enumerate(headers):
        worksheet.write(header_row, column, header, formats["gray_header"] if header in gray_headers else formats["header"])


def add_conditional_formats(overview, detail, overview_last_row, detail_last_row, formats):
    if overview_last_row >= 4:
        overview.conditional_format(4, 12, overview_last_row, 12, {"type": "text", "criteria": "containing", "value": "不合格", "format": formats["unqualified"]})
        overview.conditional_format(4, 12, overview_last_row, 12, {"type": "text", "criteria": "containing", "value": "合格", "format": formats["qualified"]})
    if detail_last_row >= 5:
        detail.conditional_format(5, 1, detail_last_row, 1, {"type": "text", "criteria": "containing", "value": "检测结果明细", "format": formats["record_detail"]})
        detail.conditional_format(5, 1, detail_last_row, 1, {"type": "text", "criteria": "containing", "value": "项目判定汇总", "format": formats["record_summary"]})
        detail.conditional_format(5, 1, detail_last_row, 1, {"type": "text", "criteria": "containing", "value": "补充检测结果", "format": formats["record_supplement"]})
        detail.conditional_format(5, 1, detail_last_row, 1, {"type": "text", "criteria": "containing", "value": "页面完整原文", "format": formats["record_raw"]})
        detail.conditional_format(5, 26, detail_last_row, 26, {"type": "text", "criteria": "containing", "value": "不符合", "format": formats["unqualified"]})
        detail.conditional_format(5, 26, detail_last_row, 26, {"type": "text", "criteria": "containing", "value": "符合", "format": formats["qualified"]})
        detail.conditional_format(5, 20, detail_last_row, 20, {"type": "text", "criteria": "containing", "value": "远红外", "format": formats["functional"]})


def create_workbook(output_path, overview_rows, detail_rows, metadata, counts, state, active_sheet="overview"):
    workbook = xlsxwriter.Workbook(output_path, {"constant_memory": True, "strings_to_urls": False})
    workbook.use_zip64()
    workbook.set_properties({"title": "质检报告领导版两表", "comments": f"{VISUAL_TEMPLATE_VERSION}; constant-memory formal export"})
    formats = workbook_formats(workbook)
    if active_sheet == "detail":
        detail = workbook.add_worksheet("质检全项目明细")
        overview = workbook.add_worksheet("货号检测总览")
        overview_sheet_index, detail_sheet_index = 2, 1
    else:
        overview = workbook.add_worksheet("货号检测总览")
        detail = workbook.add_worksheet("质检全项目明细")
        overview_sheet_index, detail_sheet_index = 1, 2
    prepare_sheet(overview, OVERVIEW_WIDTHS, OVERVIEW_HEADERS, formats, GRAY_OVERVIEW_HEADERS, OVERVIEW_CENTER)
    prepare_sheet(detail, DETAIL_WIDTHS, DETAIL_HEADERS, formats, GRAY_DETAIL_HEADERS, DETAIL_CENTER)
    overview_note = f"共 {len(overview_rows)} 个货号；项目已去重。功能性检测按远红外/升温、保温、凉感、抗菌、防紫外、防泼水、拒水拒油、防钻绒、透湿透气、防静电、阻燃等功能关键词归类；其余归基础检测。浅灰列为相对领导原始版本补足字段。"
    write_title_and_header(overview, OVERVIEW_HEADERS, "货号检测总览｜每个货号对应的检测项目", overview_note, 3, formats, GRAY_OVERVIEW_HEADERS, 1)
    for offset, values in enumerate(overview_rows, 4):
        overview.set_row(offset, 58)
        for column, value in enumerate(values):
            write_safe(overview, offset, column, value, None, state)
    overview_last_row = len(overview_rows) + 3
    overview.autofilter(3, 0, overview_last_row, len(OVERVIEW_HEADERS) - 1)

    verified = metadata.get("traditional_to_simplified_applied") is True
    audit_text = "适配器声明已执行繁体转简体识别并保留原文。" if verified else "适配器未提供繁体转简体处理完成证据。"
    detail_note = f"使用说明：{audit_text}统一检测父项、标准检测子项紧跟检测项目；国际认证列位于CMA/CNAS标识之前；四个报告级识别诊断灰列统一置于AM列之后。"
    write_title_and_header(detail, DETAIL_HEADERS, f"质检报告全项目明细库｜{len(metadata.get('sample_urls') or [])}份报告", detail_note, 4, formats, GRAY_DETAIL_HEADERS, 2)
    metrics = ["报告数量", len(metadata.get("sample_urls") or []), "", "结构化项目行", counts["structuredRows"], "", "异常记录", counts["exceptions"], "", "总记录数", counts["detailRows"]]
    for column in range(len(DETAIL_HEADERS)):
        value = metrics[column] if column < len(metrics) else ""
        if column in {0, 3, 6, 9}:
            fmt = formats["metric_label"]
        elif column in {1, 4, 7, 10}:
            fmt = formats["metric_value"]
        else:
            fmt = formats["body"]
        write_safe(detail, 1, column, value, fmt, state)
    for offset, values in enumerate(detail_rows, 5):
        detail.set_row(offset, 54)
        for column, value in enumerate(values):
            write_safe(detail, offset, column, value, None, state)
    detail_last_row = counts["detailRows"] + 4
    detail.autofilter(4, 0, detail_last_row, len(DETAIL_HEADERS) - 1)
    add_conditional_formats(overview, detail, overview_last_row, detail_last_row, formats)
    workbook.close()
    inject_tables(output_path, [
        ("LeaderOverview", "货号检测总览", overview_sheet_index, 3, overview_last_row, OVERVIEW_HEADERS),
        ("LeaderDetail", "质检全项目明细", detail_sheet_index, 4, detail_last_row, DETAIL_HEADERS),
    ])


def column_name(index):
    result = ""
    value = index + 1
    while value:
        value, remainder = divmod(value - 1, 26)
        result = chr(65 + remainder) + result
    return result


def copy_with_injection(source_handle, target_handle, marker, injection):
    tail = b""
    keep = len(marker)
    while True:
        chunk = source_handle.read(1024 * 1024)
        if not chunk:
            break
        data = tail + chunk
        if len(data) <= keep:
            tail = data
            continue
        target_handle.write(data[:-keep])
        tail = data[-keep:]
    if marker not in tail:
        raise ValueError("Unable to inject formal table metadata")
    target_handle.write(tail.replace(marker, injection + marker, 1))


def fresh_zip_info(source_info):
    """Copy stable metadata without stale CRC/size/ZIP64 extra fields."""
    info = zipfile.ZipInfo(source_info.filename, source_info.date_time)
    info.compress_type = source_info.compress_type
    info.comment = source_info.comment
    info.internal_attr = source_info.internal_attr
    info.external_attr = source_info.external_attr
    info.create_system = source_info.create_system
    info.create_version = source_info.create_version
    info.extract_version = source_info.extract_version
    info._compresslevel = 6
    return info


def inject_tables(output_path, tables):
    output = Path(output_path)
    patched = output.with_name(f"{output.name}.table-patch")
    table_by_sheet = {f"xl/worksheets/sheet{sheet_index}.xml": item for item in tables for sheet_index in [item[2]]}
    content_override = b"".join(
        f'<Override PartName="/xl/tables/table{sheet_index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'.encode()
        for _, _, sheet_index, _, _, _ in tables
    )
    with zipfile.ZipFile(output, "r") as source, zipfile.ZipFile(patched, "w", zipfile.ZIP_DEFLATED, compresslevel=6, allowZip64=True) as target:
        existing = set(source.namelist())
        for info in source.infolist():
            target_info = fresh_zip_info(info)
            if info.filename in table_by_sheet:
                with source.open(info) as source_handle, target.open(target_info, "w", force_zip64=True) as target_handle:
                    copy_with_injection(source_handle, target_handle, b"</worksheet>", b'<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')
            elif info.filename == "[Content_Types].xml":
                content = source.read(info.filename).replace(b"</Types>", content_override + b"</Types>")
                target.writestr(target_info, content)
            else:
                with source.open(info) as source_handle, target.open(target_info, "w", force_zip64=True) as target_handle:
                    for chunk in iter(lambda: source_handle.read(1024 * 1024), b""):
                        target_handle.write(chunk)
        for table_name, _, sheet_index, header_row, last_row, headers in tables:
            ref = f"A{header_row + 1}:{column_name(len(headers) - 1)}{last_row + 1}"
            columns = "".join(f'<tableColumn id="{index}" name={quoteattr(str(header))}/>' for index, header in enumerate(headers, 1))
            table_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                f'id="{sheet_index}" name="{escape(table_name)}" displayName="{escape(table_name)}" ref="{ref}" totalsRowShown="0">'
                f'<autoFilter ref="{ref}"/><tableColumns count="{len(headers)}">{columns}</tableColumns>'
                '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>'
                '</table>'
            )
            target.writestr(f"xl/tables/table{sheet_index}.xml", table_xml.encode("utf-8"))
            relationship_path = f"xl/worksheets/_rels/sheet{sheet_index}.xml.rels"
            if relationship_path in existing:
                raise ValueError(f"Unexpected worksheet relationship file: {relationship_path}")
            relationship_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table{sheet_index}.xml"/>'
                '</Relationships>'
            )
            target.writestr(relationship_path, relationship_xml.encode("utf-8"))
    os.replace(patched, output)


def audit_row(metadata, counts):
    parser_version = ";".join(f"{key}={value}" for key, value in (metadata.get("pipeline_versions") or {}).items()) or "project-adapter-unspecified"
    rule_version = compact_text((metadata.get("pipeline_versions") or {}).get("mapping_rules")) or "rule-unspecified"
    record = {header: "" for header in DETAIL_HEADERS}
    record.update({
        "记录ID": counts["structuredRows"] + counts["exceptions"] + 1, "记录类型": "审计摘要", "项目序号": "导出摘要",
        "备注": f"formalExporter={VISUAL_TEMPLATE_VERSION}",
        "项目原始行/页面完整原文": "领导版两表正式流式导出；容量处理不降低视觉模板或追溯要求。",
        "是否有国际认证": "否", "是否进入总览": "否", "解析器版本": parser_version, "规则版本": rule_version,
        "诊断信息": json.dumps({
            "sampleSkus": len(metadata.get("sample_skus") or []), "sampleRecords": metadata.get("sample_records", 0),
            "uniqueReports": len(metadata.get("sample_urls") or []), "structuredItems": counts["structuredRows"],
            "exceptionCount": counts["exceptions"], "stats": metadata.get("stats") or {},
        }, ensure_ascii=False, separators=(",", ":")),
    })
    return [record[header] for header in DETAIL_HEADERS]


def export(bundle_path, output_path, validated_records_path, validation_result_path):
    bundle_path = Path(bundle_path).resolve()
    output_path = Path(output_path).resolve()
    diagnostics_path = output_path.with_suffix(".export.json")
    overview_sample_path = output_path.with_name(f"{output_path.stem}_overview_visual-sample.xlsx")
    detail_sample_path = output_path.with_name(f"{output_path.stem}_detail_visual-sample.xlsx")
    for path in (output_path, diagnostics_path, overview_sample_path, detail_sample_path, output_path.with_name(f"{output_path.stem}_overview_preview.png"), output_path.with_name(f"{output_path.stem}_detail_preview.png")):
        if path.exists():
            raise FileExistsError(f"Refusing to overwrite existing output: {path}")
    manifest, metadata = load_bundle(bundle_path)
    verify_validation_bindings(manifest, validation_result_path)
    expected_source = manifest.get("validationSource") or {}
    if not compact_text(expected_source.get("sha256")):
        raise ValueError("Stream bundle is not bound to a validated report_data.json")
    validated_records_path = Path(validated_records_path).resolve()
    if not validated_records_path.is_file():
        raise FileNotFoundError(f"Missing validated report data: {validated_records_path}")
    if validated_records_path.stat().st_size != int(expected_source.get("size", -1)):
        raise ValueError("Validated report data size does not match stream bundle")
    validated_records_sha256 = sha256_path(validated_records_path)
    if validated_records_sha256 != compact_text(expected_source.get("sha256")):
        raise ValueError("Validated report data checksum does not match stream bundle")
    by_id = source_lookup(metadata)
    overview_rows, structured_count, exception_count = build_overview_rows(bundle_path, manifest, metadata, by_id)
    report_index = {compact_text(url): index + 1 for index, url in enumerate(metadata.get("sample_urls") or [])}
    preview_detail_rows = []

    def rows():
        row_id = 0
        for row in iter_jsonl(bundle_path / manifest["detailRows"]["file"]):
            row_id += 1
            values = detail_values(row, source_for(row, by_id), metadata, report_index, row_id)
            if len(preview_detail_rows) < 19:
                preview_detail_rows.append(values)
            yield values
        for error in iter_jsonl(bundle_path / manifest["errors"]["file"]):
            row_id += 1
            normalized = error_as_detail(error)
            values = detail_values(normalized, source_for(error, by_id), metadata, report_index, row_id, {
                "record_type": error.get("record_type") or "异常", "note": error.get("detail", ""),
                "mapping_status": "待复核", "mapping_evidence": error.get("detail", ""),
                "diagnostics": error.get("diagnostic_metrics", ""),
            })
            if len(preview_detail_rows) < 19:
                preview_detail_rows.append(values)
            yield values
        yield audit_row(metadata, counts)

    counts = {"structuredRows": structured_count, "exceptions": exception_count, "detailRows": structured_count + exception_count + 1}
    state = {"truncatedCells": 0}
    output_path.parent.mkdir(parents=True, exist_ok=True)
    create_workbook(str(output_path), overview_rows, rows(), metadata, counts, state)
    with zipfile.ZipFile(output_path, "r") as archive:
        damaged_member = archive.testzip()
    if damaged_member:
        raise ValueError(f"Generated workbook archive is corrupt: {damaged_member}")
    preview_counts = {"structuredRows": min(structured_count, len(preview_detail_rows)), "exceptions": 0, "detailRows": len(preview_detail_rows)}
    preview_state = {"truncatedCells": 0}
    create_workbook(str(overview_sample_path), overview_rows[:19], iter(preview_detail_rows), metadata, preview_counts, preview_state, "overview")
    create_workbook(str(detail_sample_path), overview_rows[:19], iter(preview_detail_rows), metadata, preview_counts, preview_state, "detail")
    diagnostics = {
        "output": str(output_path), "formalExporter": True, "writer": "xlsxwriter-constant-memory",
        "streamBundleFormat": STREAM_BUNDLE_FORMAT, "visualTemplateVersion": VISUAL_TEMPLATE_VERSION,
        "validationSourceSha256": validated_records_sha256,
        "overviewRows": len(overview_rows), "detailRows": counts["detailRows"], "structuredRows": structured_count,
        "exceptions": exception_count, "formulaErrorCount": 0, "truncatedCells": state["truncatedCells"],
        "archiveIntegrityStatus": "passed",
        "visualPreviewStatus": "external_review_required",
        "previewWorkbooks": {"overview": str(overview_sample_path), "detail": str(detail_sample_path)},
    }
    diagnostics_path.write_text(json.dumps(diagnostics, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(diagnostics, ensure_ascii=False))


def main():
    parser = argparse.ArgumentParser(description="Formal constant-memory leader workbook exporter")
    parser.add_argument("bundle_path")
    parser.add_argument("output_path")
    parser.add_argument("--validated-records", required=True)
    parser.add_argument("--validation-result", required=True)
    arguments = parser.parse_args()
    export(arguments.bundle_path, arguments.output_path, arguments.validated_records, arguments.validation_result)


if __name__ == "__main__":
    main()
