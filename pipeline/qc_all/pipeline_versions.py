import hashlib
import os
from pathlib import Path


TEXT_EXTRACTOR_VERSION = "text-extractor-v4"
OCR_CONFIG_VERSION = "macos-vision-ocr-v2"
HEADER_PARSER_VERSION = "report-header-v11"
TABLE_PARSER_VERSION = "table-parser-v9"
MAPPING_RULE_VERSION = "qc-mapping-v2"

# A cached header inference may use deployment-specific institution aliases.
institution_rules_path = os.environ.get("QC_INSTITUTION_RULES")
if institution_rules_path:
    rules_hash = hashlib.sha256(Path(institution_rules_path).expanduser().read_bytes()).hexdigest()
    HEADER_PARSER_VERSION += "-" + rules_hash
    TABLE_PARSER_VERSION += "-" + rules_hash
    MAPPING_RULE_VERSION += "-" + rules_hash
