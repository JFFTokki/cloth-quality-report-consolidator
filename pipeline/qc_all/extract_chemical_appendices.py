"""Recover explicitly labelled CAS/result appendices from native PDF tables.

This adapter preserves source page/table/row evidence and never infers a pass
judgment from a non-detect result. Output is supplemental intermediate data.
"""
import argparse
import json
import re
from collections import Counter
from pathlib import Path

import pdfplumber
from qc_rules import to_simplified


CAS_RE = re.compile(r"(?<!\d)\d{2,7}-\d{2}-\d(?!\d)")
UNIT_RE = re.compile(r"mg/kg|[μµu]g/g|%|％", re.I)


def page_reference(value):
    if not re.fullmatch(r"[1-9]\d*:[1-9]\d*", value):
        raise argparse.ArgumentTypeError("expected PDF_ID:PAGE using positive integers")
    document, page = value.split(":")
    return int(document), int(page)


def compact(value):
    return re.sub(r"\s+", "", to_simplified(str(value or "")))


def cas_valid(value):
    first, middle, check = value.split("-")
    digits = first + middle
    return sum(int(d) * n for n, d in enumerate(reversed(digits), 1)) % 10 == int(check)


def find_column(header, pattern):
    return next((i for i, value in enumerate(header) if re.search(pattern, compact(value), re.I)), None)


def unit_of(value):
    match = UNIT_RE.search(compact(value))
    return match.group(0).replace("％", "%").replace("µ", "μ") if match else ""


def parse_table(table, page_text, table_index):
    if not table:
        return [], None
    header_index = next((i for i, row in enumerate(table[:3])
                         if find_column(row, r"化学文摘|CAS") is not None
                         and find_column(row, r"实测结果|检测结果|测试结果") is not None), None)
    if header_index is None:
        return [], None
    header = table[header_index]
    cas_col = find_column(header, r"化学文摘|CAS")
    item_col = find_column(header, r"芳香胺名称|物质名称|^项目$|^化合物名称$")
    result_col = find_column(header, r"实测结果|检测结果|测试结果")
    limit_col = find_column(header, r"定量限|测定低限|检测限|检出限|报告限")
    seq_col = find_column(header, r"^序号$")
    if item_col is None:
        return [], {"reason": "CAS/result table has unrecognized item header", "header": header, "table": table_index}
    name_context = " ".join(compact(row[item_col]) for row in table[header_index + 1:] if len(row) > item_col)
    if "邻苯二甲酸" in name_context:
        parent = "邻苯二甲酸酯"
    elif re.search(r"苯胺|联苯胺|萘胺|甲苯胺|偶氮苯", name_context):
        parent = "可分解致癌芳香胺染料"
    else:
        return [], {"reason": "Chemical family not confirmed", "header": header, "table": table_index}
    shifted_sequence = compact(header[item_col]) == "芳香胺名称"
    result_unit = unit_of(header[result_col])
    limit_unit = unit_of(header[limit_col]) if limit_col is not None else ""
    shared_limit = re.search(r"(?:本方法的)?测定低限为\s*([\d.]+)\s*(mg/kg|[μµu]g/g|%)", page_text, re.I)
    if shared_limit and not result_unit:
        result_unit = shared_limit.group(2)
    method = "气相色谱/质谱法" if "气相色谱/质谱法" in page_text else ""
    records = []
    source_cas_rows = 0
    continuations = []
    ordinal = 0
    for table_row, row in enumerate(table[header_index + 1:], header_index + 2):
        raw_cells = [str(value or "") for value in row]
        if max(cas_col, item_col, result_col) >= len(row):
            continue
        cas_values = list(dict.fromkeys(CAS_RE.findall(compact(row[cas_col]))))
        name = compact(row[item_col])
        if not cas_values:
            if name and not compact(row[result_col]) and not compact(row[cas_col]):
                continuations.append({"table_row": table_row, "text": name, "raw_cells": raw_cells})
            continue
        source_cas_rows += 1
        ordinal += 1
        if not all(cas_valid(value) for value in cas_values):
            raise ValueError(f"Invalid CAS check digit: {cas_values}; row={raw_cells}")
        sequence = compact(row[seq_col]) if seq_col is not None else ""
        if shifted_sequence:
            prefix = str(ordinal)
            if not sequence.startswith(prefix):
                raise ValueError(f"Unexpected merged sequence {sequence!r} at row {ordinal}")
            name = sequence[len(prefix):] + name
            sequence = prefix
        result = compact(row[result_col])
        if not name or not result:
            raise ValueError(f"Chemical row missing name/result: {raw_cells}")
        limit = compact(row[limit_col]) if limit_col is not None else ""
        evidence = ["原生表格CAS/物质名称/实测结果列逐行对应"]
        current_limit_unit = limit_unit
        if not limit and shared_limit:
            limit = shared_limit.group(1)
            current_limit_unit = shared_limit.group(2)
            evidence.append("检出限取自本页注释：" + shared_limit.group(0))
        records.append({
            "item": parent + "-" + name, "raw_item": name,
            "parent_item": parent, "child_item": name,
            "result": result, "unit": result_unit, "cas_number": "\n".join(cas_values),
            "detection_limit": (limit + " " + current_limit_unit).strip(),
            "detection_limit_unit": current_limit_unit, "method": method, "requirement": "",
            "verdict": "", "table": table_index, "source_table_row": table_row,
            "sequence": sequence, "raw_row": " | ".join(raw_cells),
            "raw_cells": raw_cells, "source_header": header, "evidence": "；".join(evidence),
        })
    if source_cas_rows != len(records):
        raise ValueError("CAS source row coverage mismatch")
    return records, {"table": table_index, "parent_item": parent, "source_cas_rows": source_cas_rows,
                     "extracted_rows": len(records), "header": header, "continuations": continuations}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("work_dir", type=Path)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--required-page", action="append", type=page_reference, default=[],
                        metavar="PDF_ID:PAGE", help="Require coverage of a known appendix (repeatable)")
    args = parser.parse_args()
    required_pages = set(args.required_page)
    output = args.output or args.work_dir / "reviewed_chemical_appendices.json"
    if output.exists():
        raise SystemExit(f"Refusing to overwrite {output}")
    documents = json.loads((args.work_dir / "pdf_text.json").read_text())
    pages_out = []
    unhandled = []
    for document in documents:
        page_texts = {row["page"]: row["text"] for row in document["pages"]}
        last_by_parent = {}
        with pdfplumber.open(document["path"]) as pdf:
            for page_number, page in enumerate(pdf.pages, 1):
                text = page_texts.get(page_number, "")
                if not re.search(r"化学文摘|CAS", text, re.I):
                    continue
                records = []
                table_checks = []
                for index, table in enumerate(page.extract_tables(), 1):
                    rows, check = parse_table(table, text, index)
                    if check and check.get("continuations"):
                        prior = last_by_parent.get(check.get("parent_item"))
                        if prior is None:
                            raise ValueError(f"Unbound chemical continuation: PDF {document['pdf_id']} page {page_number}")
                        for continuation in check["continuations"]:
                            prior["raw_item"] += continuation["text"]
                            prior["child_item"] += continuation["text"]
                            prior["item"] = prior["parent_item"] + "-" + prior["child_item"]
                            prior["raw_row"] += "\n" + " | ".join(continuation["raw_cells"])
                            prior.setdefault("continuation_evidence", []).append({
                                "page": page_number, "table": index, **continuation})
                    if rows:
                        last_by_parent[rows[-1]["parent_item"]] = rows[-1]
                    records.extend(rows)
                    if check:
                        table_checks.append(check)
                        if "reason" in check:
                            unhandled.append({"pdf_id": document["pdf_id"], "page": page_number, **check})
                if records:
                    for row in records:
                        row["page"] = page_number
                    pages_out.append({"pdf_id": document["pdf_id"], "page": page_number,
                                      "url": document["url"], "path": document["path"],
                                      "rows": records, "table_checks": table_checks})
    found = {(entry["pdf_id"], entry["page"]) for entry in pages_out}
    missing = sorted(required_pages - found)
    if missing:
        raise SystemExit(f"Known missing appendices not covered: {missing}")
    counts = Counter()
    sequences = {}
    for entry in pages_out:
        for row in entry["rows"]:
            counts[row["parent_item"]] += 1
            sequences.setdefault((entry["pdf_id"], row["parent_item"]), []).append(int(row["sequence"]))
            if not row["unit"] or not row["detection_limit"]:
                raise ValueError(f"Missing explicit units/limits: {entry['pdf_id']} {entry['page']} {row}")
    sequence_checks = []
    for (pdf_id, parent), values in sequences.items():
        if sorted(values) != list(range(1, max(values) + 1)):
            raise ValueError(f"Chemical ordinal gaps/duplicates: {pdf_id} {parent} {values}")
        sequence_checks.append({"pdf_id": pdf_id, "parent_item": parent,
                                "source_sequence": f"1-{max(values)}", "rows": len(values)})
    payload = {"adapter": "native-chemical-appendices-v1", "input_documents": len(documents),
               "pages": pages_out, "unhandled_tables": unhandled,
               "sequence_checks": sequence_checks,
               "validation": {"known_missing_pages_covered": len(required_pages),
                              "appendix_pages": len(pages_out), "rows": sum(counts.values()),
                              "rows_by_parent": dict(counts), "cas_checksum_failures": 0}}
    output.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(payload["validation"], ensure_ascii=False))
    for entry in pages_out:
        print(f"pdf={entry['pdf_id']} page={entry['page']} rows={len(entry['rows'])}")
    if unhandled:
        print("UNHANDLED", json.dumps(unhandled, ensure_ascii=False))


if __name__ == "__main__":
    main()
