"""Optional local terminology for legacy mapping and human-review tools."""
import json
import os
from pathlib import Path


DEFAULT_ITEM_ALIASES = {
    "纤维含量": ["纤维含量", "纤维成分及含量"],
    "pH值": ["pH值"],
    "甲醛含量": ["甲醛含量"],
    "耐摩擦色牢度": ["耐摩擦色牢度", "干摩擦", "湿摩擦"],
    "耐水色牢度": ["耐水色牢度"],
    "耐皂洗色牢度": ["耐皂洗色牢度"],
}

# These labels describe candidate groups for a reviewer. A project can supply
# its own vocabulary independently of the confirmed production mapping workbook.
DEFAULT_SUGGESTED_GROUPS = {
    "耐摩擦色牢度": ["耐摩擦色牢度", "干摩擦", "湿摩擦"],
}
DEFAULT_GROUP_LABELS = {"干摩擦": "耐摩擦色牢度", "湿摩擦": "耐摩擦色牢度"}


def read_rules():
    filename = os.environ.get("QC_REVIEW_RULES")
    if not filename:
        return {}
    raw = json.loads(Path(filename).expanduser().read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError("QC_REVIEW_RULES must contain a JSON object")
    for name, groups in raw.items():
        if name not in {"item_aliases", "suggested_groups", "pending_groups", "table_labels", "extraction_labels"}:
            raise ValueError(f"Unknown QC_REVIEW_RULES section: {name!r}")
        if not isinstance(groups, dict):
            raise ValueError(f"Expected an object for {name!r}")
        for key, value in groups.items():
            values = [value] if name.endswith("_labels") else value
            if not key or not isinstance(values, list) or not all(isinstance(item, str) and item for item in values):
                raise ValueError(f"Invalid entry in QC_REVIEW_RULES: {name!r}, {key!r}")
    return raw


_rules = read_rules()
ITEM_ALIASES = _rules.get("item_aliases", DEFAULT_ITEM_ALIASES)
SUGGESTED_GROUPS = _rules.get("suggested_groups", DEFAULT_SUGGESTED_GROUPS)
PENDING_GROUPS = _rules.get("pending_groups", DEFAULT_SUGGESTED_GROUPS)
TABLE_LABELS = _rules.get("table_labels", DEFAULT_GROUP_LABELS)
EXTRACTION_LABELS = _rules.get("extraction_labels", DEFAULT_GROUP_LABELS)
