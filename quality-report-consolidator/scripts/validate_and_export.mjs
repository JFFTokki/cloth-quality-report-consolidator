import fs from "node:fs";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const args = process.argv.slice(2);
const streamBundleIndex = args.indexOf("--stream-bundle");
let streamBundlePath = null;
if (streamBundleIndex >= 0) {
  streamBundlePath = args[streamBundleIndex + 1];
  if (!streamBundlePath || streamBundlePath.startsWith("--")) {
    throw new Error("--stream-bundle requires a bundle directory");
  }
  args.splice(streamBundleIndex, 2);
}
const allowPartialIndex = args.indexOf("--allow-partial");
const allowPartial = allowPartialIndex >= 0;
if (allowPartial) args.splice(allowPartialIndex, 1);
const [recordsPath, downloadsPath, outputPath] = args;
if (!recordsPath || !downloadsPath || !outputPath) {
  throw new Error("Usage: node validate_and_export.mjs report_data.json download_manifest.json output.xlsx [--allow-partial] [--stream-bundle DIR]");
}
if (process.env.QC_LARGE_EXPORTER || process.env.QC_LARGE_VISUAL_APPROVED || process.env.QC_EXPORT_RECORDS_PATH) {
  throw new Error("Formal export input/exporter overrides are forbidden; validate and export the same recordsPath, using --stream-bundle for large data");
}

const scriptDir = path.dirname(fileURLToPath(import.meta.url));
const validationPath = outputPath.replace(/\.xlsx$/i, ".validation.json");
const exportDiagnosticsPath = outputPath.replace(/\.xlsx$/i, ".export.json");
const reviewOutputPath = outputPath.replace(/\.xlsx$/i, "_external-review-required.xlsx");
const reviewValidationPath = reviewOutputPath.replace(/\.xlsx$/i, ".validation.json");
const reviewDiagnosticsPath = reviewOutputPath.replace(/\.xlsx$/i, ".export.json");
const overviewPreviewPath = outputPath.replace(/\.xlsx$/i, "_overview_preview.png");
const detailPreviewPath = outputPath.replace(/\.xlsx$/i, "_detail_preview.png");
const overviewVisualSamplePath = outputPath.replace(/\.xlsx$/i, "_overview_visual-sample.xlsx");
const detailVisualSamplePath = outputPath.replace(/\.xlsx$/i, "_detail_visual-sample.xlsx");
const buildingOutputPath = path.join(path.dirname(outputPath), `.${path.basename(outputPath).replace(/\.xlsx$/i, "")}.building.xlsx`);
const buildingDiagnosticsPath = buildingOutputPath.replace(/\.xlsx$/i, ".export.json");
const buildingOverviewPreviewPath = buildingOutputPath.replace(/\.xlsx$/i, "_overview_preview.png");
const buildingDetailPreviewPath = buildingOutputPath.replace(/\.xlsx$/i, "_detail_preview.png");
const buildingOverviewVisualSamplePath = buildingOutputPath.replace(/\.xlsx$/i, "_overview_visual-sample.xlsx");
const buildingDetailVisualSamplePath = buildingOutputPath.replace(/\.xlsx$/i, "_detail_visual-sample.xlsx");
const reviewOverviewPreviewPath = reviewOutputPath.replace(/\.xlsx$/i, "_overview_preview.png");
const reviewDetailPreviewPath = reviewOutputPath.replace(/\.xlsx$/i, "_detail_preview.png");
const reviewOverviewVisualSamplePath = reviewOutputPath.replace(/\.xlsx$/i, "_overview_visual-sample.xlsx");
const reviewDetailVisualSamplePath = reviewOutputPath.replace(/\.xlsx$/i, "_detail_visual-sample.xlsx");
for (const reservedPath of [
  outputPath, validationPath, exportDiagnosticsPath,
  reviewOutputPath, reviewValidationPath, reviewDiagnosticsPath,
  overviewPreviewPath, detailPreviewPath, reviewOverviewPreviewPath, reviewDetailPreviewPath,
  overviewVisualSamplePath, detailVisualSamplePath, reviewOverviewVisualSamplePath, reviewDetailVisualSamplePath,
  buildingOutputPath, buildingDiagnosticsPath, buildingOverviewPreviewPath, buildingDetailPreviewPath,
  buildingOverviewVisualSamplePath, buildingDetailVisualSamplePath,
]) {
  if (fs.existsSync(reservedPath)) throw new Error(`Refusing to overwrite existing output: ${reservedPath}`);
}
function quarantineFormalArtifacts() {
  for (const [source, target] of [
    [buildingOutputPath, reviewOutputPath],
    [validationPath, reviewValidationPath],
    [buildingDiagnosticsPath, reviewDiagnosticsPath],
    [buildingOverviewPreviewPath, reviewOverviewPreviewPath],
    [buildingDetailPreviewPath, reviewDetailPreviewPath],
    [buildingOverviewVisualSamplePath, reviewOverviewVisualSamplePath],
    [buildingDetailVisualSamplePath, reviewDetailVisualSamplePath],
  ]) {
    if (fs.existsSync(source)) fs.renameSync(source, target);
  }
}
const python = process.env.QC_PYTHON || "python3";
const validationArgs = [
  path.join(scriptDir, "validate_records.py"),
  recordsPath,
  "--downloads",
  downloadsPath,
  "--output",
  validationPath,
];
if (allowPartial) validationArgs.push("--allow-partial");
const validation = spawnSync(python, validationArgs, { encoding: "utf8" });
if (validation.stdout) process.stdout.write(validation.stdout);
if (validation.stderr) process.stderr.write(validation.stderr);
if (validation.status !== 0) process.exit(validation.status || 2);

const result = JSON.parse(fs.readFileSync(validationPath, "utf8"));
if (result.validationStatus !== "完整通过" && !(allowPartial && result.validationStatus === "部分完成")) {
  throw new Error(`Export blocked by validation status: ${result.validationStatus}`);
}
if (result.validationStatus === "部分完成" && !/(部分|partial|preview|预览|验证)/i.test(path.basename(outputPath))) {
  throw new Error("Partial export filename must visibly include 部分, partial, preview, 预览, or 验证");
}

const projectRoot = path.resolve(scriptDir, "..", "..");
const streamingExporter = path.join(projectRoot, "pipeline", "qc_all", "export_streaming_leader_workbook.py");
const exporter = spawnSync(
  streamBundlePath ? python : process.execPath,
  streamBundlePath
    ? [streamingExporter, streamBundlePath, buildingOutputPath, "--validated-records", recordsPath, "--validation-result", validationPath]
    : [path.join(scriptDir, "export_leader_workbook.mjs"), recordsPath, buildingOutputPath],
  { encoding: "utf8" },
);
if (exporter.stdout) process.stdout.write(exporter.stdout);
if (exporter.stderr) process.stderr.write(exporter.stderr);
if (exporter.status !== 0) {
  quarantineFormalArtifacts();
  console.error(`Formal export failed; partial artifacts quarantined with external-review-required names`);
  process.exit(exporter.status || 2);
}
let gateFailure = "";
let exportDiagnostics = null;
try {
  if (streamBundlePath) {
    const renderer = spawnSync(
      python,
      [
        path.join(projectRoot, "pipeline", "qc_all", "render_streaming_previews.py"),
        buildingOverviewVisualSamplePath,
        buildingDetailVisualSamplePath,
        buildingOutputPath,
      ],
      { encoding: "utf8" },
    );
    if (renderer.stdout) process.stdout.write(renderer.stdout);
    if (renderer.stderr) process.stderr.write(renderer.stderr);
    if (renderer.status !== 0) gateFailure = `visual renderer exited ${renderer.status || 3}`;
  }
  exportDiagnostics = JSON.parse(fs.readFileSync(buildingDiagnosticsPath, "utf8"));
  const invalidStreamingExporter = streamBundlePath && (
    exportDiagnostics.formalExporter !== true
    || exportDiagnostics.writer !== "xlsxwriter-constant-memory"
    || exportDiagnostics.streamBundleFormat !== "quality-report-consolidator-stream/v1"
    || exportDiagnostics.archiveIntegrityStatus !== "passed"
    || exportDiagnostics.previewsDistinct !== true
  );
  if (exportDiagnostics.formulaErrorCount || exportDiagnostics.truncatedCells || exportDiagnostics.visualPreviewStatus !== "passed" || invalidStreamingExporter) {
    gateFailure ||= "export diagnostics did not satisfy the formal-delivery contract";
  }
} catch (error) {
  gateFailure = `${error.name}: ${error.message}`;
}
if (gateFailure) {
  quarantineFormalArtifacts();
  console.error(`Formal export gate failure: ${gateFailure}`);
  console.error(`Formal export blocked; review artifact retained at ${reviewOutputPath}`);
  process.exit(3);
}
exportDiagnostics.output = path.resolve(outputPath);
if (exportDiagnostics.previewWorkbooks) {
  exportDiagnostics.previewWorkbooks = {
    overview: path.resolve(overviewVisualSamplePath),
    detail: path.resolve(detailVisualSamplePath),
  };
}
if (exportDiagnostics.previewImages) {
  exportDiagnostics.previewImages = {
    overview: path.resolve(overviewPreviewPath),
    detail: path.resolve(detailPreviewPath),
  };
}
fs.writeFileSync(buildingDiagnosticsPath, `${JSON.stringify(exportDiagnostics, null, 2)}\n`, "utf8");
for (const [source, target] of [
  [buildingOutputPath, outputPath],
  [buildingDiagnosticsPath, exportDiagnosticsPath],
  [buildingOverviewPreviewPath, overviewPreviewPath],
  [buildingDetailPreviewPath, detailPreviewPath],
  [buildingOverviewVisualSamplePath, overviewVisualSamplePath],
  [buildingDetailVisualSamplePath, detailVisualSamplePath],
]) {
  if (fs.existsSync(source)) fs.renameSync(source, target);
}
