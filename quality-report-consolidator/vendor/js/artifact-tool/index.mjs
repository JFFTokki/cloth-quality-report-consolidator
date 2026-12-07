import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

function colName(index) {
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function parseCell(address) {
  const match = /^([A-Z]+)(\d+)$/i.exec(String(address).trim());
  if (!match) throw new Error(`Unsupported cell address: ${address}`);
  let col = 0;
  for (const ch of match[1].toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(match[2]) - 1, col: col - 1 };
}

function parseAddress(address) {
  const [start, end = start] = String(address).split(":");
  const a = parseCell(start);
  const b = parseCell(end);
  return {
    row: Math.min(a.row, b.row),
    col: Math.min(a.col, b.col),
    rowCount: Math.abs(a.row - b.row) + 1,
    colCount: Math.abs(a.col - b.col) + 1,
  };
}

function makeFormat(range) {
  return {
    fill: {},
    font: {},
    get horizontalAlignment() { return range._format.horizontalAlignment; },
    set horizontalAlignment(value) { range._format.horizontalAlignment = value; },
    get verticalAlignment() { return range._format.verticalAlignment; },
    set verticalAlignment(value) { range._format.verticalAlignment = value; },
    get rowHeight() { return range._format.rowHeight; },
    set rowHeight(value) { range._format.rowHeight = value; },
    get columnWidth() { return range._format.columnWidth; },
    set columnWidth(value) { range._format.columnWidth = value; },
    get wrapText() { return range._format.wrapText; },
    set wrapText(value) { range._format.wrapText = value; },
  };
}

class Range {
  constructor(sheet, row, col, rowCount = 1, colCount = 1) {
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.rowCount = rowCount;
    this.colCount = colCount;
    this._format = { fill: {}, font: {} };
    this.format = makeFormat(this);
    this.format.fill = new Proxy(this._format.fill, {
      set: (target, key, value) => {
        target[key] = value;
        this.sheet._formats.push({ range: this._rangePayload(), kind: "fill", key, value });
        return true;
      },
    });
    this.format.font = new Proxy(this._format.font, {
      set: (target, key, value) => {
        target[key] = value;
        this.sheet._formats.push({ range: this._rangePayload(), kind: "font", key, value });
        return true;
      },
    });
  }

  _rangePayload() {
    return { row: this.row, col: this.col, rowCount: this.rowCount, colCount: this.colCount };
  }

  get address() {
    const start = `${colName(this.col)}${this.row + 1}`;
    const end = `${colName(this.col + this.colCount - 1)}${this.row + this.rowCount}`;
    return start === end ? start : `${start}:${end}`;
  }

  set values(matrix) {
    this.sheet._values.push({ range: this._rangePayload(), values: matrix });
  }

  setNumberFormat(format) {
    this.sheet._numberFormats.push({ range: this._rangePayload(), format });
  }

  get conditionalFormats() {
    return {
      add: (type, options) => {
        this.sheet._conditionalFormats.push({ range: this._rangePayload(), type, options });
      },
    };
  }
}

class TableCollection {
  constructor(sheet) {
    this.sheet = sheet;
  }

  add(address, hasHeaders, name) {
    const table = { address, hasHeaders, name, style: "", showFilterButton: false };
    this.sheet._tables.push(table);
    return table;
  }
}

class Worksheet {
  constructor(name) {
    this.name = name;
    this.showGridLines = true;
    this._values = [];
    this._formats = [];
    this._rangeFormats = [];
    this._numberFormats = [];
    this._merges = [];
    this._tables = [];
    this._conditionalFormats = [];
    this.tables = new TableCollection(this);
  }

  getRangeByIndexes(row, col, rowCount, colCount) {
    const range = new Range(this, row, col, rowCount, colCount);
    return new Proxy(range, {
      get: (target, key) => {
        if (key === "format") {
          return new Proxy(target.format, {
            set: (formatTarget, formatKey, value) => {
              target._format[formatKey] = value;
              target.sheet._rangeFormats.push({ range: target._rangePayload(), key: formatKey, value });
              return true;
            },
            get: (formatTarget, formatKey) => formatTarget[formatKey],
          });
        }
        return target[key];
      },
    });
  }

  getRange(address) {
    const r = parseAddress(address);
    return this.getRangeByIndexes(r.row, r.col, r.rowCount, r.colCount);
  }

  mergeCells(address) {
    this._merges.push(address);
  }
}

class WorksheetCollection {
  constructor() {
    this.items = [];
  }

  add(name) {
    const sheet = new Worksheet(name);
    this.items.push(sheet);
    return sheet;
  }
}

export class Workbook {
  constructor() {
    this.worksheets = new WorksheetCollection();
  }

  static create() {
    return new Workbook();
  }

  async inspect({ searchTerm, options = {}, maxChars = 4000 } = {}) {
    const regex = options.useRegex ? new RegExp(searchTerm) : null;
    const rows = [];
    for (const sheet of this.worksheets.items) {
      for (const block of sheet._values) {
        block.values.forEach((row, r) => {
          row.forEach((value, c) => {
            const text = String(value ?? "");
            const matched = regex ? regex.test(text) : text.includes(searchTerm);
            if (matched) rows.push(JSON.stringify({ sheet: sheet.name, address: `${colName(block.range.col + c)}${block.range.row + r + 1}`, value: text }));
          });
        });
      }
    }
    return { ndjson: `${rows.join("\n")}`.slice(0, maxChars) };
  }

  async render() {
    return new FileBlob(Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=",
      "base64",
    ));
  }
}

export class FileBlob {
  constructor(buffer) {
    this.buffer = Buffer.from(buffer);
  }

  static async load(filePath) {
    return new FileBlob(await fs.readFile(filePath));
  }

  async arrayBuffer() {
    return this.buffer.buffer.slice(this.buffer.byteOffset, this.buffer.byteOffset + this.buffer.byteLength);
  }

  async save(filePath) {
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, this.buffer);
  }
}

export class SpreadsheetFile {
  static async exportXlsx(workbook) {
    const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), "qc-artifact-tool-"));
    const payloadPath = path.join(tmpDir, "workbook.json");
    const outputPath = path.join(tmpDir, "output.xlsx");
    const packageDir = path.dirname(fileURLToPath(import.meta.url));
    const payload = {
      sheets: workbook.worksheets.items.map((sheet) => ({
        name: sheet.name,
        showGridLines: sheet.showGridLines,
        values: sheet._values,
        formats: sheet._formats,
        rangeFormats: sheet._rangeFormats,
        numberFormats: sheet._numberFormats,
        merges: sheet._merges,
        tables: sheet._tables,
        conditionalFormats: sheet._conditionalFormats,
      })),
    };
    try {
      await fs.writeFile(payloadPath, JSON.stringify(payload), "utf8");
      const python = process.env.QC_PYTHON || "python3";
      const result = spawnSync(python, [path.join(packageDir, "xlsx_export.py"), payloadPath, outputPath], {
        encoding: "utf8",
      });
      if (result.status !== 0) {
        throw new Error(`Workbook export failed: ${result.error?.message || result.stderr || result.stdout}`);
      }
      return new FileBlob(await fs.readFile(outputPath));
    } finally {
      await fs.rm(tmpDir, { recursive: true, force: true });
    }
  }
}
