import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";
import os from "node:os";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const base = path.dirname(fileURLToPath(import.meta.url));
const input = process.argv[2];
if (!input) throw new Error("Prepared report JSON path is required.");
const data = JSON.parse(await fs.readFile(input, "utf8"));
const reference = JSON.parse(await fs.readFile(path.join(base, "reference_format.json"), "utf8"));
const marker = path.join(os.homedir(), ".codex/plugins/cache/openai-primary-runtime/spreadsheets/26.1013.11914/skills/spreadsheets/container_tools/mark_artifact_operation_started.mjs");
execFileSync(process.execPath, [marker, "--operation-kind", "create", "--expected-output-count", "1", "--output-format", "xlsx"], { stdio: "inherit" });
const wb = Workbook.create();
const metrics = new Set(["Total activity", "Homepage clicks", "Pulse page views", "Clicks", "Views"]);

for (const { name, headers, rows } of data.sheets) {
  console.log(`Building ${name}: ${rows.length.toLocaleString()} rows...`);
  const sheet = wb.worksheets.add(name);
  const values = [headers, ...rows];
  const last = String.fromCharCode(64 + headers.length);
  const end = values.length;
  const all = sheet.getRange(`A1:${last}${end}`);
  all.values = values;
  sheet.showGridLines = true;
  all.format.font = { name: reference.text.font.name, size: reference.text.font.size, color: "#000000" };
  all.format.rowHeight = reference.defaultRowHeight;
  all.format.verticalAlignment = "top";
  all.setNumberFormat("General");
  const header = sheet.getRange(`A1:${last}1`);
  header.format.font.bold = true;
  header.format.horizontalAlignment = "center";
  header.format.borders = { preset: "all", style: "thin", color: "#000000" };
  const widths = headers.map((label, j) => {
    if (name === "Report notes") return j === 0 ? 25 : 110;
    if (metrics.has(label)) return Math.max(label.length + 2, 14);
    return Math.min(85, values.reduce((width, row) => Math.max(width, String(row[j] ?? "").length + 2), 16));
  });
  const wrapped = [];
  headers.forEach((label, j) => {
    const col = String.fromCharCode(65 + j);
    const cells = sheet.getRange(`${col}2:${col}${end}`);
    sheet.getRange(`${col}1:${col}${end}`).format.columnWidth = widths[j];
    if (metrics.has(label)) cells.format.horizontalAlignment = "right";
    else { cells.format.wrapText = true; wrapped.push(j); }
  });
  rows.forEach((row, i) => {
    const lines = Math.max(1, ...wrapped.map(j => String(row[j] ?? "").split("\n").reduce((n, line) => n + Math.max(1, Math.ceil(line.length / Math.max(1, widths[j] - 2))), 0)));
    if (lines > 1) sheet.getRange(`A${i + 2}:${last}${i + 2}`).format.rowHeight = lines * reference.defaultRowHeight + 3;
    if ((i + 1) % 5000 === 0) console.log(`  Formatted ${(i + 1).toLocaleString()} rows...`);
  });
  sheet.freezePanes.freezeRows(1);
}

const output = path.join(base, "Pulse-Webstats-With-Sources-20260416-20261016.xlsx");
console.log("Exporting Excel workbook...");
const xlsx = await SpreadsheetFile.exportXlsx(wb);
await xlsx.save(output);
console.log(`Saved: ${output}`);
const work = path.dirname(input);
for (const [name, range, filename] of [
  ["Combined stats", "A1:I6", "combined-preview.png"],
  ["Homepage clicks", "A1:E6", "clicks-preview.png"],
  ["Pulse pages", "A1:E6", "pages-preview.png"],
  ["Click sources", "A1:G6", "click-sources-preview.png"],
  ["Page sources", "A1:F6", "page-sources-preview.png"],
  ["Report notes", "A1:B7", "notes-preview.png"],
]) {
  const preview = await wb.render({ sheetName: name, range, scale: 1, format: "png" });
  await fs.writeFile(path.join(work, filename), new Uint8Array(await preview.arrayBuffer()));
}
console.log("Workbook and previews complete.");
console.log(data.summary);
