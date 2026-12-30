// ─── PECT Report — Pulsed Eddy Current Testing — form state library ───
// A separate, fully functional inspection-report family placed after
// Scorpion in the report categories. The report follows the standard
// ArunTech structure (Pipeline UT / Vessel UT / Tank report conventions):
//
//   · Report details (report number, client, plant, location, date, inspector)
//   · Equipment Technical Data (identification, insulation, service, design
//     and operating conditions)
//   · Reference Standard & Scope of Inspection
//   · PECT Testing Parameters (instrument, probe, scan pattern, lift-off,
//     calibration)
//   · PECT Results (editable scan-results table)
//   · Observations & Summary, Conclusion & Recommendation
//   · Inspection Photographs + Calibration Certificates
//   · Sign-off (Inspected By / Reviewed By / Approved By)
//
// Persistence: the whole editor state is JSON in PectInspection.formState;
// photos / certificates / signature scans are PectPhoto rows on disk
// (storage/photos/). The same normalize runs on the client (edit), on the
// API (save) and in the PDF/Word generators, so all three always agree.
// Sections can be hidden per report (display-only — stored data is kept).

export const PECT_REPORT_TYPE = "PECT" as const;
export type PectReportType = typeof PECT_REPORT_TYPE;

export const PECT_REPORT_TITLE = "PECT Report" as const;
/** Long title printed on the report front page / page headers. */
export const PECT_FULL_TITLE = "Pulsed Eddy Current (PECT) Inspection Report";

/** Removable sections — hiding is DISPLAY-only (values stay saved). */
export interface PectRemovableSection {
  key: string;
  label: string;
}
export const PECT_REMOVABLE_SECTIONS: readonly PectRemovableSection[] = [
  { key: "equipment", label: "Equipment Technical Data" },
  { key: "standard", label: "Reference Standard & Scope of Inspection" },
  { key: "parameters", label: "PECT Testing Parameters" },
  { key: "results", label: "PECT Results" },
  { key: "observations", label: "Observations & Summary" },
  { key: "conclusion", label: "Conclusion & Recommendation" },
];

/** One row of the PECT scan-results table. Serial numbers are derived from
    row order on every surface (editor, review, PDF, Word). */
export interface PectResultRow {
  id: string;
  /** Scan location / area (e.g. "12 m line, 6 o'clock"). */
  location: string;
  /** Component / item description. */
  component: string;
  /** Scan grid / matrix size (e.g. "20 × 20 mm"). */
  gridSize: string;
  /** Nominal thickness (mm). */
  nominalThk: string;
  /** PECT thickness reading (mm). */
  pectReading: string;
  /** Minimum remaining thickness (mm). */
  minRemaining: string;
  /** Lift-off (mm). */
  liftOff: string;
  /** Remark / observation for the row. */
  remark: string;
}

export interface PectSignatory {
  name: string;
  designation: string;
  date: string;
}

export interface PectFormState {
  // ── Equipment technical data ──
  unitName: string;
  equipmentName: string;
  equipmentIdNo: string;
  drawingNumber: string;
  materialOfConstruction: string;
  insulationType: string;
  outerDiameter: string;
  serviceMedium: string;
  designTemperature: string;
  designPressure: string;
  operatingTemperature: string;
  operatingPressure: string;
  nominalThickness: string;
  // ── Reference standard & scope ──
  applicableStandard: string;
  standardEdition: string;
  scopeOfInspection: string;
  // ── PECT testing parameters ──
  instrumentModel: string;
  instrumentSerialNo: string;
  probeType: string;
  probeSize: string;
  frequencyRange: string;
  scanPattern: string;
  gridSize: string;
  liftOffRange: string;
  calibrationStandard: string;
  calibrationBlockRef: string;
  calibrationDueDate: string;
  // ── Results ──
  results: PectResultRow[];
  // ── Findings ──
  observations: string;
  conclusion: string;
  recommendation: string;
  // ── Sign-off ──
  signPrepared: PectSignatory;
  signReviewed: PectSignatory;
  signApproved: PectSignatory;
  // ── Hidden sections (display-only removal) ──
  hiddenSections: string[];
}

/** Stable row ids (client-generated, never renumbered). */
export function newPectRowId(): string {
  return `pec-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

export function newPectResultRow(): PectResultRow {
  return {
    id: newPectRowId(),
    location: "",
    component: "",
    gridSize: "",
    nominalThk: "",
    pectReading: "",
    minRemaining: "",
    liftOff: "",
    remark: "",
  };
}

function blankSignatory(): PectSignatory {
  return { name: "", designation: "", date: "" };
}

export function defaultPectFormState(): PectFormState {
  return {
    unitName: "",
    equipmentName: "",
    equipmentIdNo: "",
    drawingNumber: "",
    materialOfConstruction: "",
    insulationType: "",
    outerDiameter: "",
    serviceMedium: "",
    designTemperature: "",
    designPressure: "",
    operatingTemperature: "",
    operatingPressure: "",
    nominalThickness: "",
    applicableStandard: "",
    standardEdition: "",
    scopeOfInspection: "",
    instrumentModel: "",
    instrumentSerialNo: "",
    probeType: "",
    probeSize: "",
    frequencyRange: "",
    scanPattern: "",
    gridSize: "",
    liftOffRange: "",
    calibrationStandard: "",
    calibrationBlockRef: "",
    calibrationDueDate: "",
    results: [newPectResultRow()],
    observations: "",
    conclusion: "",
    recommendation: "",
    signPrepared: blankSignatory(),
    signReviewed: blankSignatory(),
    signApproved: blankSignatory(),
    hiddenSections: [],
  };
}

const MAX_ROWS = 300;
const MAX_TEXT = 200;
const MAX_LONG_TEXT = 2000;

function str(v: unknown, cap = MAX_TEXT): string {
  return String(v ?? "").slice(0, cap);
}

function normSignatory(v: unknown): PectSignatory {
  const o = (v ?? {}) as Record<string, unknown>;
  return {
    name: str(o.name, 120),
    designation: str(o.designation, 120),
    date: str(o.date, 20),
  };
}

function normResultRow(r: unknown): PectResultRow {
  const o = (r ?? {}) as Record<string, unknown>;
  const s = (k: string, cap = MAX_TEXT) =>
    typeof o[k] === "string" || typeof o[k] === "number" ? str(o[k], cap) : "";
  return {
    id: str(o.id, 60) || newPectRowId(),
    location: s("location"),
    component: s("component", 300),
    gridSize: s("gridSize"),
    nominalThk: s("nominalThk"),
    pectReading: s("pectReading"),
    minRemaining: s("minRemaining"),
    liftOff: s("liftOff"),
    remark: s("remark", 300),
  };
}

/** Normalize a saved formState JSON (or object) into the typed shape —
    accepts partial / legacy blobs so saved reports always reopen cleanly.
    Runs on the client (edit), on the API (save) and in the generators. */
export function normalizePectFormState(input: unknown): PectFormState {
  let o: Record<string, unknown> = {};
  if (typeof input === "string") {
    if (input.trim() === "") return defaultPectFormState();
    try {
      o = (JSON.parse(input) ?? {}) as Record<string, unknown>;
    } catch {
      return defaultPectFormState();
    }
  } else if (input && typeof input === "object") {
    o = input as Record<string, unknown>;
  }
  const base = defaultPectFormState();
  const s = (key: keyof PectFormState, cap = MAX_TEXT) =>
    str(o[key as string], cap);

  base.unitName = s("unitName");
  base.equipmentName = s("equipmentName");
  base.equipmentIdNo = s("equipmentIdNo");
  base.drawingNumber = s("drawingNumber");
  base.materialOfConstruction = s("materialOfConstruction");
  base.insulationType = s("insulationType");
  base.outerDiameter = s("outerDiameter");
  base.serviceMedium = s("serviceMedium");
  base.designTemperature = s("designTemperature");
  base.designPressure = s("designPressure");
  base.operatingTemperature = s("operatingTemperature");
  base.operatingPressure = s("operatingPressure");
  base.nominalThickness = s("nominalThickness");
  base.applicableStandard = s("applicableStandard");
  base.standardEdition = s("standardEdition");
  base.scopeOfInspection = str(o.scopeOfInspection, MAX_LONG_TEXT);
  base.instrumentModel = s("instrumentModel");
  base.instrumentSerialNo = s("instrumentSerialNo");
  base.probeType = s("probeType");
  base.probeSize = s("probeSize");
  base.frequencyRange = s("frequencyRange");
  base.scanPattern = s("scanPattern");
  base.gridSize = s("gridSize");
  base.liftOffRange = s("liftOffRange");
  base.calibrationStandard = s("calibrationStandard");
  base.calibrationBlockRef = s("calibrationBlockRef");
  base.calibrationDueDate = s("calibrationDueDate", 20);
  base.observations = str(o.observations, MAX_LONG_TEXT);
  base.conclusion = str(o.conclusion, MAX_LONG_TEXT);
  base.recommendation = str(o.recommendation, MAX_LONG_TEXT);
  base.signPrepared = normSignatory(o.signPrepared);
  base.signReviewed = normSignatory(o.signReviewed);
  base.signApproved = normSignatory(o.signApproved);
  base.hiddenSections = Array.isArray(o.hiddenSections)
    ? (o.hiddenSections as unknown[])
        .filter((k): k is string => typeof k === "string")
        .filter((k) => PECT_REMOVABLE_SECTIONS.some((sec) => sec.key === k))
    : [];
  base.results = Array.isArray(o.results)
    ? (o.results as unknown[]).slice(0, MAX_ROWS).map(normResultRow)
    : base.results;
  // A results table with zero rows always keeps one editable blank row in
  // the editor (the PDF prints an em-dash row for a genuinely empty table).
  if (base.results.length === 0) base.results = [newPectResultRow()];
  return base;
}

/** True when the results table has at least one row with content. */
export function pectResultsHaveData(rows: PectResultRow[]): boolean {
  return rows.some(
    (r) =>
      r.location.trim() !== "" ||
      r.component.trim() !== "" ||
      r.gridSize.trim() !== "" ||
      r.nominalThk.trim() !== "" ||
      r.pectReading.trim() !== "" ||
      r.minRemaining.trim() !== "" ||
      r.liftOff.trim() !== "" ||
      r.remark.trim() !== "",
  );
}
