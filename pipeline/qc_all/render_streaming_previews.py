#!/usr/bin/env python3
"""Render the two small XlsxWriter visual samples with macOS Quick Look."""

import argparse
import hashlib
import json
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from PIL import Image


def inspect_image(path):
    with Image.open(path) as image:
        rgb = image.convert("RGB")
        width, height = rgb.size
        if width <= 1 or height <= 1:
            return {"width": width, "height": height, "contentDetected": False, "palettePixels": {}}
        sample_every = max(1, (width * height) // 100000)
        expected_palette = {
            "title": (23, 54, 93),
            "note": (255, 244, 206),
            "header": (31, 78, 120),
            "tableBody": (219, 229, 241),
        }
        palette_pixels = {key: 0 for key in expected_palette}
        pixels = rgb.get_flattened_data() if hasattr(rgb, "get_flattened_data") else rgb.getdata()
        for index, pixel in enumerate(pixels):
            if index % sample_every:
                continue
            for key, expected in expected_palette.items():
                if pixel == expected:
                    palette_pixels[key] += 1
        return {
            "width": width, "height": height,
            "contentDetected": all(count >= 25 for count in palette_pixels.values()),
            "palettePixels": palette_pixels,
        }


def inspect_sample_workbook(path, expected_sheet, expected_title):
    namespace = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as archive:
        workbook_root = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        sheets = workbook_root.find("x:sheets", namespace)
        first_sheet = sheets[0].attrib.get("name") if sheets is not None and len(sheets) else ""
        sheet_root = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
        title_text = "".join(node.text or "" for node in sheet_root.findall(".//x:row[@r='1']//x:t", namespace))
    return {
        "expectedSheet": expected_sheet,
        "firstSheet": first_sheet,
        "titleMatched": expected_title in title_text,
        "structureMatched": first_sheet == expected_sheet and expected_title in title_text,
    }


def render(workbook_path, output_path, expected_sheet, expected_title):
    with tempfile.TemporaryDirectory(prefix="qc_stream_preview_") as temp_dir:
        result = subprocess.run(
            ["qlmanage", "-t", "-s", "1600", "-o", temp_dir, str(workbook_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip() or result.stdout.strip() or "Quick Look render failed")
        candidates = list(Path(temp_dir).glob("*.png"))
        if len(candidates) != 1:
            raise RuntimeError(f"Quick Look produced {len(candidates)} PNG files for {workbook_path}")
        diagnostics = inspect_image(candidates[0])
        diagnostics["sampleWorkbook"] = inspect_sample_workbook(workbook_path, expected_sheet, expected_title)
        if diagnostics["contentDetected"]:
            shutil.copyfile(candidates[0], output_path)
        return diagnostics


def main():
    parser = argparse.ArgumentParser(description="Render streaming leader workbook visual samples")
    parser.add_argument("overview_sample")
    parser.add_argument("detail_sample")
    parser.add_argument("output_path")
    arguments = parser.parse_args()
    output = Path(arguments.output_path).resolve()
    samples = {"overview": Path(arguments.overview_sample).resolve(), "detail": Path(arguments.detail_sample).resolve()}
    preview_paths = {
        "overview": output.with_name(f"{output.stem}_overview_preview.png"),
        "detail": output.with_name(f"{output.stem}_detail_preview.png"),
    }
    for preview in preview_paths.values():
        if preview.exists():
            raise FileExistsError(f"Refusing to overwrite existing output: {preview}")
    preview_diagnostics = {}
    try:
        expectations = {
            "overview": ("货号检测总览", "货号检测总览"),
            "detail": ("质检全项目明细", "质检报告全项目明细库"),
        }
        for key in ("overview", "detail"):
            preview_diagnostics[key] = render(samples[key], preview_paths[key], *expectations[key])
    except Exception as exc:
        preview_diagnostics["error"] = f"{type(exc).__name__}: {exc}"
    preview_hashes = {
        key: hashlib.sha256(path.read_bytes()).hexdigest()
        for key, path in preview_paths.items() if path.is_file()
    }
    previews_distinct = len(preview_hashes) == 2 and len(set(preview_hashes.values())) == 2
    diagnostics_path = output.with_suffix(".export.json")
    diagnostics = json.loads(diagnostics_path.read_text(encoding="utf-8"))
    diagnostics["previewDiagnostics"] = preview_diagnostics
    diagnostics["visualPreviewStatus"] = (
        "passed" if previews_distinct and all(
            preview_diagnostics.get(key, {}).get("contentDetected")
            and preview_diagnostics.get(key, {}).get("sampleWorkbook", {}).get("structureMatched")
            for key in ("overview", "detail")
        )
        else "external_review_required"
    )
    diagnostics["previewHashes"] = preview_hashes
    diagnostics["previewsDistinct"] = previews_distinct
    diagnostics["previewImages"] = {key: str(path) for key, path in preview_paths.items() if path.is_file()}
    diagnostics_path.write_text(json.dumps(diagnostics, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if diagnostics["visualPreviewStatus"] == "passed":
        for sample in samples.values():
            sample.unlink()
        diagnostics.pop("previewWorkbooks", None)
        diagnostics["visualSampleWorkbooksDeletedAfterPass"] = True
        diagnostics_path.write_text(json.dumps(diagnostics, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({
        "visualPreviewStatus": diagnostics["visualPreviewStatus"],
        "previewDiagnostics": preview_diagnostics,
        "previewHashes": preview_hashes,
        "previewsDistinct": previews_distinct,
    }, ensure_ascii=False, indent=2))
    if diagnostics["visualPreviewStatus"] != "passed":
        raise SystemExit(3)


if __name__ == "__main__":
    main()
