import json
import os
import re
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[2]
INPUT = ROOT / "质检报告汇总.xlsx"
INPUTS = [
    Path(value).expanduser().resolve()
    for value in os.environ.get("QC_INPUT_WORKBOOKS", str(INPUT)).split(os.pathsep)
    if value.strip()
]
OUTPUT = Path(os.environ.get("QC_WORK_DIR", Path(__file__).resolve().parent)).resolve() / "source_records.json"
UNSPECIFIED_COLOR = "未标明颜色"
VALID_SEASON = os.environ.get("QC_SEASON", "all")
SELECTION_MODE = os.environ.get("QC_SOURCE_SELECTION", "all")
INCLUDE_ALL_INVALID_RECORDS = os.environ.get("QC_INCLUDE_ALL_INVALID_RECORDS") == "1"
EXEMPT_ORDER_NOS = set(re.findall(r"[^,，;；\s]+", os.environ.get("QC_EXEMPT_ORDER_NOS", "")))
ONLY_SKUS_RAW = os.environ.get("QC_ONLY_SKUS")
INVALID_SUBCATEGORIES = {"", "#N/A", "小类"}
SOURCE_WARNINGS = []
EXCLUDE_SKUS_FILES = [
    value
    for name in ("QC_EXCLUDE_SKUS_FILE", "QC_EXCLUDE_SKUS_FILES")
    for value in os.environ.get(name, "").split(os.pathsep)
    if value.strip()
]


HEADER_ALIASES = {
    "order_no": ("ORDER_NO", "报告单号", "源报告单号"),
    "sku": ("货号", "款号"),
    "subcategory": ("小类",),
    "color_raw": ("颜色",),
    "material_code": ("物料编码", "面料编码"),
    "material_color": ("物料颜色", "面料颜色"),
    "brand": ("品牌",),
    "season": ("SEASONS", "季度"),
    "sample_type": ("样品类型", "检测部位"),
    "overall_result": ("RESULT", "总体判定", "判定"),
    "attachment_raw": ("附件", "PDF链接"),
    "modified_by": ("LAST_MODIFIED_BY", "最后修改人"),
    "modified_time": ("LAST_MODIFIED_TIME", "最后修改时间"),
}


# Private source systems may supply their own column names without adding
# organization-specific schemas to the public adapter.
header_config = os.environ.get("QC_HEADER_ALIASES")
if header_config:
    overrides = json.loads(Path(header_config).expanduser().read_text(encoding="utf-8"))
    if not isinstance(overrides, dict):
        raise ValueError("QC_HEADER_ALIASES must be a JSON object")
    for field, aliases in overrides.items():
        if field not in HEADER_ALIASES or not isinstance(aliases, list) or not all(
            isinstance(alias, str) and alias.strip() for alias in aliases
        ):
            raise ValueError(f"Invalid source header aliases for {field!r}")
        HEADER_ALIASES[field] = (*aliases, *HEADER_ALIASES[field])


def split_colors(value: str) -> list[str]:
    colors = [part.strip() for part in re.split(r"[,，;；\n]+", str(value or "")) if part.strip()]
    return colors or [UNSPECIFIED_COLOR]


def split_urls(value: str) -> list[str]:
    urls = re.findall(r"https?://[^;；,，\s]+", str(value or ""))
    return list(dict.fromkeys(url.rstrip(".;；，,") for url in urls))


def invalid_sku(sku: str) -> bool:
    return not re.fullmatch(r"\d{12}", str(sku or "").strip())


def split_skus(value: str) -> list[str]:
    return list(dict.fromkeys(re.findall(r"(?<!\d)\d{12}(?!\d)", str(value or ""))))


def parse_requested_skus(raw: str | None) -> list[str]:
    if raw is None:
        return []
    skus = split_skus(raw)
    if not skus:
        raise SystemExit("QC_ONLY_SKUS已设置，但没有可用的12位款号；为避免误跑全量，已停止")
    return skus


def cell_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def find_column(headers: list[str], logical_name: str, required: bool = True) -> int | None:
    aliases = (*HEADER_ALIASES[logical_name], logical_name)
    for alias in aliases:
        if alias in headers:
            return headers.index(alias)
    if required:
        raise SystemExit(f"源表缺少必要列：{logical_name}，候选表头={aliases}")
    return None


def read_source_rows() -> tuple[list[dict], list[dict]]:
    records = []
    invalid_records = []
    for input_path in INPUTS:
        wb = load_workbook(input_path, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        ignored_nonempty_sheets = [
            sheet.title for sheet in wb.worksheets[1:]
            if sheet.max_row > 1 or sheet.max_column > 1
        ]
        if ignored_nonempty_sheets:
            SOURCE_WARNINGS.append(
                f"源表{input_path.name}只读取首个工作表{ws.title}；已忽略非空辅助工作表：{', '.join(ignored_nonempty_sheets)}"
            )
        source_sheet = ws.title
        rows_iter = ws.iter_rows(values_only=True)
        headers = [cell_text(value) for value in next(rows_iter)]
        columns = {
            key: find_column(headers, key, required=key != "subcategory" or SELECTION_MODE == "one_per_subcategory")
            for key in HEADER_ALIASES
        }
        for source_row, row in enumerate(rows_iter, start=2):
            values = {
                key: cell_text(row[index]) if index is not None and index < len(row) else ""
                for key, index in columns.items()
            }
            if values["order_no"] in HEADER_ALIASES["order_no"] and values["sku"] in HEADER_ALIASES["sku"]:
                continue
            if VALID_SEASON.lower() != "all" and values["season"] != VALID_SEASON:
                continue

            sku_raw = values["sku"]
            urls = split_urls(values["attachment_raw"])
            sku_values = split_skus(sku_raw) or [sku_raw]
            for sku in sku_values:
                record = {
                    "source_workbook": str(input_path),
                    "source_sheet": source_sheet,
                    "source_row": source_row,
                    "source_cell": f"{get_column_letter(columns['attachment_raw'] + 1)}{source_row}" if columns["attachment_raw"] is not None else "",
                    "order_no": values["order_no"],
                    "sku": sku,
                    "sku_raw": sku_raw,
                    "subcategory": values.get("subcategory", ""),
                    "color_raw": values["color_raw"],
                    "colors": split_colors(values["color_raw"]),
                    "material_code": values["material_code"],
                    "material_color": values["material_color"],
                    "brand": values["brand"],
                    "season": values["season"],
                    "sample_type": values["sample_type"],
                    "overall_result": values["overall_result"],
                    "attachment_raw": values["attachment_raw"],
                    "urls": urls,
                    "modified_by": values["modified_by"],
                    "modified_time": values["modified_time"],
                    "invalid_reason": "",
                    "business_exempt": values["order_no"] in EXEMPT_ORDER_NOS,
                    "business_exempt_reason": "业务确认免检" if values["order_no"] in EXEMPT_ORDER_NOS else "",
                    "is_selected": False,
                    "selected_colors": [],
                }
                if invalid_sku(sku):
                    record["invalid_reason"] = "无有效货号"
                    invalid_records.append(record)
                elif not urls:
                    record["invalid_reason"] = "无PDF链接"
                    invalid_records.append(record)
                records.append(record)
        wb.close()
    return records, invalid_records


def load_excluded_skus(paths: list[str]) -> set[str]:
    excluded = set()
    for filename in paths:
        payload = json.loads(Path(filename).read_text(encoding="utf-8"))
        if isinstance(payload, list):
            values = payload
        elif isinstance(payload, dict):
            values = payload.get("skus") or payload.get("selected_skus") or []
        else:
            values = []
        for value in values:
            excluded.update(re.findall(r"(?<!\d)\d{12}(?!\d)", str(value)))
    return excluded


def choose_one_sku_per_subcategory(records: list[dict], excluded_skus: set[str]) -> tuple[list[str], list[dict]]:
    grouped = defaultdict(list)
    for record in records:
        subcategory = cell_text(record.get("subcategory"))
        if subcategory in INVALID_SUBCATEGORIES:
            continue
        if invalid_sku(record.get("sku", "")) or not record.get("urls"):
            continue
        grouped[subcategory].append(record)

    selected_skus = []
    used_skus = set()
    selections = []
    for subcategory in sorted(grouped):
        candidates = grouped[subcategory]
        preferred = [
            row for row in candidates
            if row["sku"] not in used_skus and row["sku"] not in excluded_skus
        ]
        chosen = next(iter(preferred), None)
        if chosen is None:
            chosen = next((row for row in candidates if row["sku"] not in used_skus), candidates[0])
        selected_skus.append(chosen["sku"])
        used_skus.add(chosen["sku"])
        candidate_skus = {row["sku"] for row in candidates}
        selections.append({
            "subcategory": subcategory,
            "sku": chosen["sku"],
            "source_row": chosen["source_row"],
            "order_no": chosen["order_no"],
            "candidate_records": len(candidates),
            "candidate_skus": len(candidate_skus),
            "excluded_candidate_skus": len(candidate_skus & excluded_skus),
            "used_excluded_fallback": chosen["sku"] in excluded_skus,
        })
    return selected_skus, selections


records, invalid_records = read_source_rows()
excluded_skus = load_excluded_skus(EXCLUDE_SKUS_FILES)
only_skus = parse_requested_skus(ONLY_SKUS_RAW)

if only_skus:
    available_skus = {
        record["sku"]
        for record in records
        if not invalid_sku(record.get("sku", "")) and record.get("urls")
    }
    missing_skus = [sku for sku in only_skus if sku not in available_skus]
    if missing_skus:
        raise SystemExit(
            f"QC_ONLY_SKUS包含源表无有效PDF链接的款号：{', '.join(missing_skus)}；为避免遗漏，已停止"
        )
    selected_skus = only_skus
    selected_sku_set = set(selected_skus)
    subcategory_selections = []
elif SELECTION_MODE == "one_per_subcategory":
    selected_skus, subcategory_selections = choose_one_sku_per_subcategory(records, excluded_skus)
    selected_sku_set = set(selected_skus)
else:
    subcategory_selections = []
    selected_sku_set = {
        record["sku"]
        for record in records
        if not invalid_sku(record.get("sku", "")) and record.get("urls")
    }
    selected_skus = sorted(selected_sku_set)

for record in records:
    if record.get("business_exempt"):
        continue
    if not record.get("urls") or invalid_sku(record.get("sku", "")):
        continue
    if record["sku"] in selected_sku_set:
        record["is_selected"] = True
        record["selected_colors"] = record["colors"]

selected_records = [record for record in records if record["is_selected"]]
exempt_records = [record for record in records if record.get("business_exempt")]
download_records = selected_records + (
    [record for record in invalid_records if record.get("urls") and not record.get("business_exempt")]
    if INCLUDE_ALL_INVALID_RECORDS else []
)
selected_urls = list(dict.fromkeys(url for record in download_records for url in record["urls"]))
summary_keys = sorted(
    [
        {"sku": record["sku"], "color": color}
        for record in selected_records
        for color in record["selected_colors"]
    ],
    key=lambda row: (row["sku"], row["color"]),
)
seen = set()
summary_keys = [
    row for row in summary_keys
    if (row["sku"], row["color"]) not in seen and not seen.add((row["sku"], row["color"]))
]

payload = {
    "source_workbook": "；".join(str(path) for path in INPUTS),
    "source_workbooks": [str(path) for path in INPUTS],
    "source_warnings": SOURCE_WARNINGS,
    "season": VALID_SEASON,
    "selection_mode": SELECTION_MODE,
    "only_skus": only_skus,
    "include_all_invalid_records": INCLUDE_ALL_INVALID_RECORDS,
    "exempt_order_nos": sorted(EXEMPT_ORDER_NOS),
    "exclude_skus_files": EXCLUDE_SKUS_FILES,
    "excluded_skus_count": len(excluded_skus),
    "selected_skus": selected_skus,
    "selected_subcategories": [row["subcategory"] for row in subcategory_selections],
    "subcategory_selections": subcategory_selections,
    "records": records,
    "invalid_records": invalid_records,
    "selected_records": selected_records,
    "exempt_records": exempt_records,
    "selected_urls": selected_urls,
    "summary_keys": summary_keys,
}
OUTPUT.parent.mkdir(parents=True, exist_ok=True)
OUTPUT.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
for warning in SOURCE_WARNINGS:
    print(f"WARNING: {warning}")
print(
    json.dumps(
        {
            "season": VALID_SEASON,
            "selection_mode": SELECTION_MODE,
            "selected_skus": len(payload["selected_skus"]),
            "selected_subcategories": len(payload["selected_subcategories"]),
            "excluded_skus_count": len(excluded_skus),
            "excluded_fallback_subcategories": sum(
                1 for row in subcategory_selections if row.get("used_excluded_fallback")
            ),
            "source_records": len(records),
            "invalid_records": len(invalid_records),
            "selected_source_records": len(selected_records),
            "exempt_source_records": len(exempt_records),
            "download_source_records": len(download_records),
            "summary_rows": len(summary_keys),
            "unique_selected_urls": len(selected_urls),
            "multi_url_selected_records": sum(len(record["urls"]) > 1 for record in selected_records),
            "unspecified_color_records": sum(UNSPECIFIED_COLOR in record["colors"] for record in selected_records),
        },
        ensure_ascii=False,
        indent=2,
    )
)
