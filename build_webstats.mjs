import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const out = path.dirname(fileURLToPath(import.meta.url));

console.log("Reading prepared data...");
const data = JSON.parse(
  await fs.readFile(path.join(out, "six_month_review_data.json"), "utf8")
);
const reference = JSON.parse(
  await fs.readFile(path.join(out, "reference_format.json"), "utf8")
);

const wb = Workbook.create();
const metrics = new Set([
  "Total activity", "Homepage clicks", "Pulse page views", "Clicks", "Views",
]);

for (const { name, headers, rows } of data.sheets) {
  console.log(`Building ${name}: ${rows.length.toLocaleString()} rows...`);

  const sheet = wb.worksheets.add(name);
  const values = [headers, ...rows];
  const last = String.fromCharCode(64 + headers.length);
  const end = values.length;
  const all = sheet.getRange(`A1:${last}${end}`);

  // Preserve the previous report's plain Excel layout.
  all.values = values;
  sheet.showGridLines = true;
  all.format.font = {
    name: reference.text.font.name,
    size: reference.text.font.size,
    color: "#000000",
  };
  all.format.rowHeight = reference.defaultRowHeight;
  all.format.verticalAlignment = "top";
  all.setNumberFormat("General");

  const header = sheet.getRange(`A1:${last}1`);
  header.format.font.bold = true;
  header.format.horizontalAlignment = "center";
  header.format.borders = {
    preset: "all", style: "thin", color: "#000000",
  };

  const widths = headers.map((_, j) =>
    Math.min(
      90,
      Math.max(12, ...values.map(row => String(row[j] ?? "").length + 2))
    )
  );
  const wrapped = [];

  headers.forEach((label, j) => {
    const col = String.fromCharCode(65 + j);
    const cells = sheet.getRange(`${col}2:${col}${end}`);

    sheet.getRange(`${col}1:${col}${end}`).format.columnWidth = widths[j];

    if (metrics.has(label)) {
      cells.format.horizontalAlignment = "right";
    } else {
      cells.format.wrapText = true;
      wrapped.push(j);
    }
  });

  // Fit names, both URL columns and visible comments.
  rows.forEach((row, i) => {
    const lines = Math.max(
      1,
      ...wrapped.map(j =>
        Math.ceil(
          String(row[j] ?? "").length / Math.max(1, widths[j] - 2)
        )
      )
    );

    if (lines > 1) {
      sheet.getRange(`A${i + 2}:${last}${i + 2}`).format.rowHeight =
        lines * reference.defaultRowHeight + 3;
    }

    if ((i + 1) % 1000 === 0) {
      console.log(`  Formatted ${i + 1} rows...`);
    }
  });

  sheet.freezePanes.freezeRows(1);
}

wb.recalculate();

// Save a small inspection record for the final review.
const inspection = await wb.inspect({
  kind: "table",
  range: "'Combined stats'!A1:G4",
  include: "values",
  tableMaxRows: 4,
  tableMaxCols: 7,
  maxChars: 1600,
});
await fs.writeFile(
  path.join(out, "webstats.inspect.ndjson"),
  inspection.ndjson
);

console.log("Exporting Excel workbook...");
const file = path.join(out, "Pulse-Webstats-20260416-20261016.xlsx");
const xlsx = await SpreadsheetFile.exportXlsx(wb);
await xlsx.save(file);
console.log(`Saved: ${file}`);

// Create previews so we can check readability before sharing.
for (const [sheetName, range, filename] of [
  ["Combined stats", "A1:G8", "webstats_combined_preview.png"],
  ["Homepage clicks", "A1:D8", "webstats_clicks_preview.png"],
  ["Pulse pages", "A1:D8", "webstats_pages_preview.png"],
]) {
  console.log(`Rendering preview: ${sheetName}...`);

  const preview = await wb.render({
    sheetName, range, scale: 1, format: "png",
  });

  await fs.writeFile(
    path.join(out, filename),
    new Uint8Array(await preview.arrayBuffer())
  );
}

console.log("Workbook and previews complete.");
console.log(data.summary);