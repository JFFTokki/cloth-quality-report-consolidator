import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[2]
SCRIPT = ROOT / "pipeline" / "qc_all" / "select_source.py"


def make_source(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([
        "报告单号",
        "款号",
        "小类",
        "颜色",
        "物料编码",
        "物料颜色",
        "品牌",
        "季度",
        "样品类型",
        "判定",
        "PDF链接",
        "最后修改人",
        "最后修改时间",
    ])
    for index, sku in enumerate(("200000000001", "200000000002"), start=1):
        sheet.append([
            f"R{index}", sku, "羽绒服", "黑色", "M1", "黑色", "品牌", "2026Q4", "成衣", "合格",
            f"https://example.test/{sku}.pdf", "tester", "2026-08-10",
        ])
    workbook.save(path)


def run_selector(source: Path, output_dir: Path, only_skus: str) -> subprocess.CompletedProcess:
    env = {
        **os.environ,
        "QC_INPUT_WORKBOOKS": str(source),
        "QC_WORK_DIR": str(output_dir),
        "QC_ONLY_SKUS": only_skus,
        "QC_SEASON": "2026Q4",
    }
    return subprocess.run(
        [sys.executable, str(SCRIPT)],
        cwd=ROOT,
        env=env,
        capture_output=True,
        text=True,
        check=False,
    )


def main() -> None:
    with tempfile.TemporaryDirectory() as temp_dir:
        temp = Path(temp_dir)
        source = temp / "source.xlsx"
        make_source(source)

        selected_dir = temp / "selected"
        selected = run_selector(source, selected_dir, "200000000002")
        assert selected.returncode == 0, selected.stderr
        payload = json.loads((selected_dir / "source_records.json").read_text(encoding="utf-8"))
        assert payload["selected_skus"] == ["200000000002"]
        assert payload["only_skus"] == ["200000000002"]
        assert len(payload["selected_records"]) == 1
        assert payload["selected_urls"] == ["https://example.test/200000000002.pdf"]

        missing = run_selector(source, temp / "missing", "200000000003")
        assert missing.returncode != 0
        assert "源表无有效PDF链接" in (missing.stdout + missing.stderr)
    print("targeted source selection contract ok")


if __name__ == "__main__":
    main()
