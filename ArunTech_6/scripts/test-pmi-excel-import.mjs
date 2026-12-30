// E2E test for the COMPLETE PMI Excel import (multi-sheet + text columns +
// header details + extra columns). Run:  node scripts/test-pmi-excel-import.mjs
// Node 24 runs the TS lib directly (type stripping); the workbook is built
// with the project's own xlsx dependency.
import assert from "node:assert/strict";
import { importPmiExcelFile } from "../src/lib/pmi-excel.ts";
import { normalizePmiFormState } from "../src/lib/pmi-form.ts";
import * as XLSX from "xlsx";

const LONG_DESC =
  "Stainless steel pipe spool Z-14 near reactor inlet, insulation removed, " +
  "surface prepared per ISO 8501-1 St2; location marked with yellow paint. ".repeat(3);

// ── Build a realistic workbook: 3 sheets + header details + extra column ──
const wb = XLSX.utils.book_new();

// Sheet 1: Work Shop — title rows, merged ALLOY CONTENT (%) band, extra "Remarks"
const ws1 = XLSX.utils.aoa_to_sheet([
  ["Arun Tech Industrial Services Pvt Ltd"],
  ["Customer: Aarti Industries Ltd"],
  ["Report No: PMI-2026-014", "Date: 28/12/2026"],
  ["Instrument: Oxford X-Met8000", "Serial Number: XM-88213"],
  [],
  ["SL NO.", "JOB NUMBER", "SERIAL NUMBER", "DESCRIPTION", "ALLOY CONTENT (%)", "", "", "", "", "", "ALLOY", "REMARKS"],
  ["", "", "", "", "Cr %", "Ni %", "Mo %", "Mn %", "Fe %", "V %", "", "", ""],
  [1, "JOB-8891", "SP-001", LONG_DESC, 18.2, 8.1, 2.05, 1.4, 68.9, 0.08, "SS 304", "Surface OK"],
  ["2", "JOB-8892", "SP-002", "Carbon steel elbow, painted", "0.22", "0.11", "0.03", "0.85", "98.4", "0.01", "CS A106", "Minor pitting"],
  [3, "JOB-8893", "SP-003", "", 16.1, 10.2, 2.11, 1.6, 69.2, 0.09, "SS 316", ""],
]);
XLSX.utils.book_append_sheet(wb, ws1, "Work Shop");

// Sheet 2: Bearing White Metal — Sn/Sb/Mo/Pb set
const ws2 = XLSX.utils.aoa_to_sheet([
  ["SL NO.", "JOB NUMBER", "SERIAL NUMBER", "DESCRIPTION", "Sn", "Sb", "Mo", "Pb", "Fe", "V", "Cu", "Co", "ALLOY"],
  [1, "JOB-9001", "BRG-01", "Turbine bearing pad, white metal", 84.5, 9.2, 0.4, 2.1, 1.9, 0.02, 0.9, 0.1, "Babbitt Gr2"],
  [2, "JOB-9002", "BRG-02", "Thrust pad re-metalled", 83.8, 9.8, 0.3, 2.6, 2.2, 0.01, 1.0, 0.1, "Babbitt Gr2"],
]);
XLSX.utils.book_append_sheet(wb, ws2, "Bearing White Metal");

// Sheet 3: Stores — columns in a DIFFERENT ORDER (header matching must win)
const ws3 = XLSX.utils.aoa_to_sheet([
  ["ALLOY", "Co", "DESCRIPTION", "Cu", "Fe", "Cr", "V", "Mn", "Mo", "Ni", "JOB NUMBER"],
  ["SS 316L", 0.12, "Store shelf item — flange", 12.1, 66.4, 16.6, 0.06, 1.7, 2.15, 10.9, "JOB-7100"],
]);
XLSX.utils.book_append_sheet(wb, ws3, "Stores");

const buf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
const file = new File([buf], "pmi-complete.xlsx");

// ── Parse ──
const summary = await importPmiExcelFile(file, ["Cr", "Ni", "Mo", "Mn", "Fe", "V", "Cu", "Co"]);
console.log("sheets:", JSON.stringify(summary.sheets));
console.log("headerFields:", JSON.stringify(summary.headerFields));
console.log("extraColumns:", JSON.stringify(summary.extraColumns));
console.log("mappedColumns:", JSON.stringify(summary.mappedColumns));
console.log("locations:", [...new Set(summary.rows.map((r) => r.location))]);

// ── Assertions ──
assert.equal(summary.sheets.length, 3, "all 3 sheets imported");
assert.equal(summary.rows.length, 6, "all data rows across sheets (3+2+1)");
assert.equal(summary.headerFields.customerName, "Aarti Industries Ltd");
assert.equal(summary.headerFields.date, "28/12/2026");
assert.equal(summary.headerFields.instrumentModel, "Oxford X-Met8000");
assert.equal(summary.headerFields.serialNumber, "XM-88213");
assert.equal(summary.extraColumns.includes("REMARKS"), true, "Remarks imported as extra column");

const ws1Rows = summary.rows.filter((r) => r.location === "Work Shop");
assert.equal(ws1Rows.length, 3, "Work Shop rows routed by sheet name");
assert.equal(ws1Rows[0].heatNo, "SP-001", "SERIAL NUMBER column imported (no Heat column in file)");
assert.equal(ws1Rows[0].description, LONG_DESC.trim(), "long description preserved without truncation");
assert.equal(ws1Rows[0].alloy, "SS 304", "ALLOY CONTENT (%) band mapped to Alloy");
assert.equal(ws1Rows[0].values["Cr"], "18.2", "numeric reading preserved");
assert.equal(ws1Rows[0].values["REMARKS"], "Surface OK", "extra text column preserved");
assert.equal(ws1Rows[1].jobNo, "JOB-8892", "text Job Number (string) imported");
assert.equal(ws1Rows[1].values["Cr"], "0.22", "numeric-as-text preserved");
assert.equal(ws1Rows[1].values["REMARKS"], "Minor pitting", "text remarks preserved");
assert.equal(ws1Rows[2].description, "", "blank cell stays empty — nothing fabricated");

const brg = summary.rows.filter((r) => r.location === "Bearing White Metal");
assert.equal(brg.length, 2, "bearing sheet imported");
assert.equal(brg[0].values["Sn"], "84.5", "bearing Sn imported");
assert.equal(brg[0].alloy, "Babbitt Gr2", "bearing alloy imported");

const stores = summary.rows.filter((r) => r.location === "Stores");
assert.equal(stores.length, 1, "Stores sheet imported");
assert.equal(stores[0].values["Cr"], "16.6", "different column ORDER mapped by header");
assert.equal(stores[0].jobNo, "JOB-7100", "Job Number mapped despite moved position");

// ── Persistence round-trip: normalize (save shape) keeps everything ──
const groups = [
  {
    key: "workshop",
    label: "Location",
    location: "Work Shop",
    activeElements: ["Cr", "Ni", "Mo", "Mn", "Fe", "V", "Cu", "Co", "Remarks"],
    hiddenColumns: [],
    rows: ws1Rows.map((r, i) => ({
      id: `r${i}`,
      jobNo: r.jobNo,
      heatNo: r.heatNo,
      description: r.description,
      values: { ...r.values },
      alloy: r.alloy,
    })),
  },
];
const saved = normalizePmiFormState({ ...summary.headerFields, groups });
assert.equal(saved.customerName, "Aarti Industries Ltd", "header field survives normalize");
const row0 = saved.groups[0].rows[0];
assert.equal(row0.description, LONG_DESC.trim(), "no truncation after normalize (save)");
assert.equal(row0.values["REMARKS"], "Surface OK", "extra column survives normalize");
assert.ok(saved.groups[0].activeElements.includes("Remarks"), "extra column stays active after normalize");
console.log("\n✅ ALL PMI EXCEL IMPORT TESTS PASSED —", summary.rows.length, "rows,", summary.sheets.length, "sheets,", summary.extraColumns.length, "extra columns");
