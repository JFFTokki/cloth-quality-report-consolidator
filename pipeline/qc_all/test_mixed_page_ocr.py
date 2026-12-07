"""Focused OCR boundary regressions; no PDF batch, Swift or network is started."""
import ast
import json
import re
import tempfile
import unittest
from collections import Counter, defaultdict
from pathlib import Path
from types import SimpleNamespace

from qc_rules import simplify_document_text, simplify_ocr_blocks


HERE = Path(__file__).resolve().parent


def load_functions(filename, names, bindings):
    tree = ast.parse((HERE / filename).read_text(encoding="utf-8-sig"))
    nodes = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
    if {node.name for node in nodes} != set(names):
        raise AssertionError(f"Missing functions in {filename}: {names}")
    scope = {"Path": Path, "re": re, "json": json, "Counter": Counter,
             "defaultdict": defaultdict, **bindings}
    exec(compile(ast.Module(body=nodes, type_ignores=[]), filename, "exec"), scope)
    return scope


class FakePage:
    width = 600
    height = 800

    def __init__(self, text):
        self.text = text

    def extract_text(self, **kwargs):
        return self.text

    def crop(self, box):
        return self


class FakePDF:
    def __init__(self):
        self.pages = [FakePage("报告文字" * 100), FakePage("pH值 5.7 符合")]

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


class MixedPageOCRTests(unittest.TestCase):
    def test_nonconsecutive_page_numbers_follow_source_images(self):
        calls = []

        def fake_run(command, **kwargs):
            calls.append(command)
            if command[0] == "pdftoppm":
                page = int(command[command.index("-f") + 1])
                # Deliberately unpadded names sort 10 before 2; OCR page_index
                # is an input-image index, never the original PDF page number.
                Path(command[-1] + f"-{page}.png").touch()
                return SimpleNamespace(returncode=0, stdout="", stderr="")
            images = command[command.index("ocr.swift") + 1:]
            lines = [json.dumps({"status": "ok", "page_index": index,
                                 "blocks": [{"text": Path(image).stem}]})
                     for index, image in enumerate(images, 1)]
            return SimpleNamespace(returncode=0, stdout="\n".join(lines), stderr="")

        with tempfile.TemporaryDirectory(prefix="qc-page-number-test-") as directory:
            scope = load_functions("extract_text.py", {"run_vision_ocr"}, {
                "OCR_ENABLED": True, "OCR_RUNTIME": {"pdftoppm": "pdftoppm", "swift": "swift", "sdk": "sdk"},
                "ROOT": Path(directory), "OCR_HELPER": "ocr.swift", "tempfile": tempfile,
                "subprocess": SimpleNamespace(run=fake_run), "simplify_ocr_blocks": simplify_ocr_blocks,
                "ocr_blocks_to_text": lambda blocks, original=False: " ".join(b["text"] for b in blocks),
            })
            pages, error = scope["run_vision_ocr"]("input.pdf", page_numbers=[2, 10])
        self.assertEqual(error, "")
        self.assertEqual({p["page"]: p["text"] for p in pages}, {2: "page-2", 10: "page-10"})
        self.assertEqual([c[c.index("-f") + 1] for c in calls if c[0] == "pdftoppm"], ["2", "10"])

    def manifest_scope(self, previous=None):
        calls = {"open": 0, "ocr": []}

        def open_pdf(path):
            calls["open"] += 1
            return FakePDF()

        def empty_ocr(path, page_numbers=None):
            calls["ocr"].append(page_numbers)
            return [{"page": 2, "text": "", "original_text": "", "ocr_blocks": []}], ""

        scope = load_functions("extract_text.py", {"process_manifest_row"}, {
            "previous": previous or {}, "OCR_ENABLED": True,
            "TEXT_EXTRACTOR_VERSION": "text-test", "OCR_CONFIG_VERSION": "ocr-test",
            "HEADER_PARSER_VERSION": "header-test", "HEADER_TOP_MIN_Y": 0.7,
            "pdfplumber": SimpleNamespace(open=open_pdf), "run_vision_ocr": empty_ocr,
            "simplify_document_text": simplify_document_text,
            "ensure_report_header": lambda document: None,
            "extract_report_metadata": lambda document: {},
            "guess_report_no": lambda text, fallback: "TEST0001",
        })
        return scope, calls

    def test_empty_ocr_preserves_sparse_native_text_and_page_identity(self):
        scope, calls = self.manifest_scope()
        document, _ = scope["process_manifest_row"]({"url": "file:///input.pdf", "path": "input.pdf",
                                                    "sha256": "abc", "status": "cached", "pdf_id": 1})
        self.assertEqual(document["extract_error"], "")
        self.assertEqual(calls["ocr"], [[2]])
        self.assertEqual(document["pages"][1]["page"], 2)
        self.assertEqual(document["pages"][1]["text"], "pH值 5.7 符合")
        self.assertEqual(document["pages"][1]["native_original_text"], "pH值 5.7 符合")
        self.assertEqual(document["pages"][0]["text"], "报告文字" * 100)

    def test_failed_ocr_cache_retries_even_when_total_text_is_long(self):
        url = "file:///input.pdf"
        cached = {"url": url, "pdf_sha256": "abc", "text_extractor_version": "text-test",
                  "ocr_config_version": "ocr-test", "header_parser_version": "header-test",
                  "text_chars": 1000, "ocr_attempted": True, "ocr_error": "page 2 failed"}
        scope, calls = self.manifest_scope({url: cached})
        document, message = scope["process_manifest_row"]({"url": url, "path": "input.pdf",
                                                          "sha256": "abc", "status": "cached", "pdf_id": 1})
        self.assertEqual(calls["open"], 1)
        self.assertEqual(calls["ocr"], [[2]])
        self.assertNotIn("cached", message)
        self.assertEqual(document["ocr_error"], "")

    def test_ocr_failure_prevents_success_with_other_parsed_rows(self):
        scope = load_functions("extract_table_items_checkpoint.py", {"classify_processing_status"}, {})
        classify = scope["classify_processing_status"]
        document = {"text_source": "native+vision_ocr", "text_chars": 1000, "ocr_error": "page 2 failed"}
        self.assertEqual(classify({"status": "cached"}, {}, document, 3), ("部分解析", "page 2 failed"))
        self.assertEqual(classify({"status": "cached"}, {}, document, 0), ("OCR失败", "page 2 failed"))

    def test_mixed_document_reaches_coordinate_parser(self):
        def block(text, x, y):
            return {"text": text, "mid_x": x, "mid_y": y}

        blocks = [block("序号", .08, .8), block("检测项目", .25, .8),
                  block("检测结果", .65, .8), block("单项判定", .85, .8),
                  block("1", .08, .6), block("甲醛含量", .25, .6),
                  block("未检出", .65, .6), block("符合", .85, .6)]
        url = "file:///mixed.pdf"
        scope = load_functions("extract_table_items_checkpoint.py", {"process_ocr_document", "ocr_header_key"}, {
            "pdf_text": {url: {"text_source": "native+vision_ocr", "pages": [
                {"page": 1, "text": "原生页"}, {"page": 10, "ocr_blocks": blocks, "original_text": "甲醛含量 未检出 符合"}]}},
            "get_report_no": lambda value: "TEST0001", "records_by_url": {url: [{"sku": "200000000007"}]},
            "compact": lambda value: re.sub(r"\s+", "", value), "ocr_text_norm": lambda value: str(value).strip(),
            "normalize_item_part": lambda value: value, "normalize_item_name": lambda value: value,
            "valid_item": bool, "infer_verdict": lambda result, verdict: verdict,
            "extract_cas_numbers": lambda *args: "", "extract_detection_limit": lambda *args: "",
        })
        rows, stats = scope["process_ocr_document"](url)
        self.assertEqual(len(rows), 1)
        self.assertEqual((rows[0]["item"], rows[0]["result"], rows[0]["page"]), ("甲醛含量", "未检出", 10))
        self.assertEqual(rows[0]["raw_row"], "甲醛含量 未检出 符合")
        self.assertEqual(stats["ocr_pages_positioned"], 1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
