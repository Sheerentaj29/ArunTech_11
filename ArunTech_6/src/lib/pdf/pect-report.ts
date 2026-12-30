// ─── PECT Report PDF generator ───
// Independent module. Follows the SAME design standards as the report
// family (identical font family and sizes, heading hierarchy, light-blue
// table headers, borders, margins and the shared page header with the
// ArunTech logo | company name + title | client logo and the "Page N"
// footer). Sections (Pulsed Eddy Current Testing):
//   1  Equipment Technical Data
//   2  Reference Standard & Scope of Inspection
//   3  PECT Testing Parameters
//   4  PECT Results
//   5  Observations & Summary
//   6  Conclusion & Recommendation
//   7  Inspection Photographs        (user uploads)
//   8  Calibration Certificates      (user uploads)
//   ── Sign-Off (Prepared / Reviewed / Approved — the family layout) ──
// The TABLE OF CONTENTS is drawn only in the FINAL generated report (never
// in the filling form): a two-pass render records each section's page
// number first, then prints the TOC with real page numbers. Tables keep
// their heading with their first rows and repeat their header row after a
// page break, so no table is ever split from its heading.
import PDFDocument from "pdfkit";
import { existsSync, readFileSync } from "fs";
import { join } from "path";
import { PassThrough } from "stream";
import { db } from "@/lib/db";
import {
  MARGIN,
  FONT_BOLD,
  FONT_REGULAR,
  loadEmbeddableImage,
  findServiceLogo,
  imageSize,
  fitInside,
} from "./pipeline-report";
import { drawCommonSignOff, commonSignOffHeight, type SignOffRole } from "./signoff";
import { CLIENT_LOGO_DIR, resolveClientLogo } from "@/lib/client-logo-mapping";
import { REVIEWED_BY_NAME, REVIEWED_BY_DESIGNATION } from "../reviewed-by";
import {
  REPORT_COMPANY_NAME,
  REPORT_COMPANY_BLUE,
  REPORT_COMPANY_FONT_PT,
  REPORT_TITLE_FONT_PT,
  FRONT_LOGO_BOX_PORTRAIT,
  fmtReportDateDMY,
} from "@/lib/report-frontpage";
import {
  normalizePectFormState,
  PECT_REPORT_TITLE,
  PECT_FULL_TITLE,
  type PectFormState,
} from "@/lib/pect-form";

type Doc = PDFDocument.PDFDocument;

// ── Page geometry — A4 portrait, the same margins as the family ──
const PAGE_W = 595.28;
const PAGE_H = 841.89;
const USABLE_W = PAGE_W - 2 * MARGIN;
const CONTENT_BOTTOM = PAGE_H - 34;

// ── Font sizes — the family hierarchy (main 16 / sub 14 / body 12) ──
const FONT_SIZE_SUB = 14;
const FONT_SIZE_TABLE = 9;

const HEAD_FILL = "#f1f4f9";
const HEAD_STROKE = "#999999";

// ── TOC layout ──
const TOC_ROW_H = 26;
const TOC_TITLE = "TABLE OF CONTENTS";

interface PectTocEntry {
  num: string;
  title: string;
  page: number;
}

function registerFonts(doc: Doc) {
  const cdir = join(process.env.WORKSPACE_ROOT || process.cwd(), "assets", "fonts");
  if (existsSync(join(cdir, "Carlito-Regular.ttf"))) doc.registerFont("Calibri", join(cdir, "Carlito-Regular.ttf"));
  if (existsSync(join(cdir, "Carlito-Bold.ttf"))) doc.registerFont("Calibri-Bold", join(cdir, "Carlito-Bold.ttf"));
  if (existsSync(join(cdir, "Carlito-Italic.ttf"))) doc.registerFont("Calibri-Italic", join(cdir, "Carlito-Italic.ttf"));
  if (existsSync(join(cdir, "Carlito-BoldItalic.ttf"))) doc.registerFont("Calibri-BoldItalic", join(cdir, "Carlito-BoldItalic.ttf"));
}

function safeParse(json: string | null | undefined): unknown {
  if (!json) return {};
  try { return JSON.parse(json); } catch { return {}; }
}

function dash(v: string | null | undefined): string {
  const s = String(v ?? "").trim();
  return s !== "" ? s : "-";
}

/** Word-wrap a plain string into lines that fit maxW at the given size. */
function wrapCell(doc: Doc, text: string, maxW: number, font: string, size: number): string[] {
  const words = String(text ?? "").split(/\s+/).filter(Boolean);
  if (words.length === 0) return [""];
  const lines: string[] = [];
  let cur = "";
  for (const w of words) {
    const candidate = cur ? `${cur} ${w}` : w;
    const width = doc.font(font).fontSize(size).widthOfString(candidate);
    if (width > maxW && cur) {
      lines.push(cur);
      cur = w;
    } else {
      cur = candidate;
    }
  }
  if (cur) lines.push(cur);
  return lines;
}

/** TOC pages needed for the collected entries (single level) — matches the
    rowsPerPage math of the TOC page (fresh page, header + heading offset). */
function tocPagesNeeded(entries: PectTocEntry[]): number {
  if (entries.length === 0) return 1;
  const pageTop = MARGIN + FRONT_LOGO_BOX_PORTRAIT.h + 14;
  const usableH = CONTENT_BOTTOM - pageTop - 44;
  const rowsPerPage = Math.max(1, Math.floor(usableH / TOC_ROW_H));
  return Math.max(1, Math.ceil(entries.length / rowsPerPage));
}

interface Col {
  w: number;
  align?: "left" | "center";
}

// ─── Core renderer — one full pass (header + identification + TOC + body).
// When `collected` is an array it records TOC entries (recording pass,
// with a placeholder TOC page so numbering matches the final pass); when
// `tocEntries` is provided it prints the finalized TOC. ───
async function renderPectPdf(
  writable: import("stream").Writable,
  reportId: string,
  tocEntries: PectTocEntry[] | null,
  collected: PectTocEntry[] | null,
  tocPages: number,
): Promise<void> {
  const report = await db.pectInspection.findUnique({
    where: { id: reportId },
    include: {
      client: {
        select: {
          id: true, name: true, logoPath: true,
          contactName: true, contactPhone: true, contactEmail: true, address: true,
        },
      },
      plant: { select: { id: true, name: true, location: true } },
      photos: { orderBy: [{ category: "asc" }, { sortOrder: "asc" }] },
    },
  });
  if (!report) throw new Error(`PECT report not found: ${reportId}`);

  const state: PectFormState = normalizePectFormState(safeParse(report.formState));
  const hidden = new Set(state.hiddenSections ?? []);
  const show = (key: string) => !hidden.has(key);

  const doc = new PDFDocument({ size: [PAGE_W, PAGE_H], margin: MARGIN, info: {
    Title: `${report.reportNumber} — ${PECT_FULL_TITLE}`,
    Author: REPORT_COMPANY_NAME,
  } });
  doc.pipe(writable);
  registerFonts(doc);

  // ── Logos — uploaded logoPath first, then the normalized-name map ──
  const serviceLogoPath = findServiceLogo();
  let clientLogoPath = report.client.logoPath ?? null;
  if (!clientLogoPath || !existsSync(clientLogoPath)) {
    const mappedFile = resolveClientLogo(report.client.name);
    clientLogoPath = mappedFile ? join(CLIENT_LOGO_DIR, mappedFile) : null;
    if (clientLogoPath && !existsSync(clientLogoPath)) clientLogoPath = null;
  }
  const logoPrepared = new Map<string, Buffer>();
  for (const lp of [serviceLogoPath, clientLogoPath]) {
    if (!lp || logoPrepared.has(lp)) continue;
    const prepared = await loadEmbeddableImage(lp);
    if (prepared) logoPrepared.set(lp, prepared);
  }
  const logoImageCache = new Map<string, { buf: Buffer; dims: { w: number; h: number } }>();

  const logoH = FRONT_LOGO_BOX_PORTRAIT.h;
  const logoW = FRONT_LOGO_BOX_PORTRAIT.w;

  const drawLogoInBox = (logoPath: string | null, boxX: number, boxY: number, boxW: number, boxH: number, fallbackText: string) => {
    const hasLogo = Boolean(logoPath && existsSync(logoPath));
    if (!hasLogo) doc.rect(boxX, boxY, boxW, boxH).stroke("#ddd");
    if (logoPath && hasLogo) {
      try {
        let cached = logoImageCache.get(logoPath);
        if (!cached) {
          const prepared = logoPrepared.get(logoPath);
          const buf = prepared ?? readFileSync(logoPath);
          cached = { buf, dims: imageSize(buf, doc) };
          logoImageCache.set(logoPath, cached);
        }
        const dims = cached.dims;
        if (dims.w > 0 && dims.h > 0) {
          const availW = boxW * 0.92;
          const availH = boxH * 0.88;
          const ratio = Math.min(availW / dims.w, availH / dims.h);
          const drawW = dims.w * ratio;
          const drawH = dims.h * ratio;
          doc.image(cached.buf, boxX + (boxW - drawW) / 2, boxY + (boxH - drawH) / 2, {
            width: drawW, height: drawH,
          });
        }
      } catch {
        doc.fontSize(7).fillColor("#999").font(FONT_REGULAR);
        doc.text(fallbackText, boxX, boxY + (boxH - 14) / 2, { width: boxW, align: "center" });
      }
    } else {
      doc.fontSize(7).fillColor("#999").font(FONT_REGULAR);
      doc.text(fallbackText, boxX, boxY + (boxH - 14) / 2, { width: boxW, align: "center" });
    }
    doc.fillColor("#000");
  };

  // ── The shared page header — the SAME arrangement as the family ──
  const drawPageHeader = (topY: number): number => {
    const hPad = 5;
    const centerX = MARGIN + logoW + hPad;
    const centerW = USABLE_W - 2 * (logoW + hPad);
    doc.font(FONT_BOLD).fontSize(REPORT_COMPANY_FONT_PT).fillColor(REPORT_COMPANY_BLUE);
    doc.text(REPORT_COMPANY_NAME, centerX, topY + 21, { width: centerW, align: "center" });
    doc.fillColor("#000");
    doc.font(FONT_BOLD).fontSize(REPORT_TITLE_FONT_PT).fillColor("#000");
    doc.text(PECT_REPORT_TITLE.toUpperCase(), centerX, topY + 40, { width: centerW, align: "center" });
    doc.fillColor("#000");
    drawLogoInBox(serviceLogoPath, MARGIN, topY, logoW, logoH, "ARUNTECH\nLogo");
    const clientShort = report.client.name.length > 28
      ? report.client.name.slice(0, 28)
      : report.client.name;
    drawLogoInBox(clientLogoPath, PAGE_W - MARGIN - logoW, topY, logoW, logoH, `${clientShort}\nClient Logo`);
    return topY + logoH + 14;
  };

  function drawPageFooter(pageNo: number): void {
    const pg: any = doc.page as any;
    const margins = pg.margin ?? pg.margins;
    const prevBottom = margins.bottom;
    margins.bottom = 14;
    doc.font(FONT_REGULAR).fontSize(9).fillColor("#333");
    doc.text(`Page ${pageNo}`, MARGIN, PAGE_H - 30, { width: USABLE_W, align: "center", lineBreak: false });
    margins.bottom = prevBottom;
    doc.fillColor("#000");
  }

  const photoBuf = new Map<string, Buffer | null>();
  const loadPhoto = async (id: string): Promise<Buffer | null> => {
    if (photoBuf.has(id)) return photoBuf.get(id)!;
    const rec = report.photos.find((p) => p.id === id);
    let buf: Buffer | null = null;
    if (rec) {
      try { buf = await loadEmbeddableImage(rec.filePath); } catch { buf = null; }
    }
    photoBuf.set(id, buf);
    return buf;
  };
  const photosIn = (category: string) =>
    report.photos
      .filter((p) => p.category === category)
      .sort((a, b) => a.sortOrder - b.sortOrder);

  // ── PAGE 1 ──
  let pageNo = 1;
  let y = drawPageHeader(MARGIN);
  drawPageFooter(pageNo);

  const addPage = (): void => {
    doc.addPage();
    pageNo += 1;
    y = drawPageHeader(MARGIN);
    drawPageFooter(pageNo);
  };

  const ensureSpace = (minSpace: number): void => {
    if (y + minSpace > CONTENT_BOTTOM) addPage();
  };

  /** Section heading — records the TOC entry (recording pass) and prints
      the numbered heading. */
  const sectionHeading = (numLabel: string, title: string): void => {
    ensureSpace(60);
    if (collected) collected.push({ num: numLabel, title, page: pageNo });
    doc.font(FONT_BOLD).fontSize(FONT_SIZE_SUB).fillColor("#000");
    doc.text(`${numLabel}. ${title}`, MARGIN, y, { width: USABLE_W, lineBreak: false });
    y += 24;
    doc.fillColor("#000");
  };

  // ── Generic bordered table renderer ──
  interface RowCell { text: string; align?: "left" | "center"; bold?: boolean }
  interface BodyRow { cells: RowCell[]; }

  function drawTable(cols: Col[], headRows: string[][], bodyRows: BodyRow[]) {
    const drawHeader = () => {
      const headHs = headRows.map((cells) =>
        Math.max(...cells.map((c, ci) => wrapCell(doc, c, cols[Math.min(ci, cols.length - 1)].w - 6, FONT_BOLD, FONT_SIZE_TABLE).length)) * (FONT_SIZE_TABLE + 3) + 8,
      );
      let hy = y;
      headRows.forEach((cells, ri) => {
        const rowH = headHs[ri];
        let x = MARGIN;
        cells.forEach((c, ci) => {
          const col = cols[Math.min(ci, cols.length - 1)];
          doc.rect(x, hy, col.w, rowH).fillAndStroke(HEAD_FILL, HEAD_STROKE);
          doc.fillColor("#000");
          const lines = wrapCell(doc, c, col.w - 6, FONT_BOLD, FONT_SIZE_TABLE);
          doc.font(FONT_BOLD).fontSize(FONT_SIZE_TABLE);
          let ly = hy + 4;
          for (const line of lines) {
            doc.text(line, x + 3, ly, { width: col.w - 6, align: col.align === "left" ? "left" : "center", lineBreak: false });
            ly += FONT_SIZE_TABLE + 3;
          }
          x += col.w;
        });
        hy += rowH;
      });
      y = hy;
    };
    drawHeader();

    for (const row of bodyRows) {
      const cellLines = row.cells.map((c, ci) =>
        wrapCell(doc, c.text, cols[Math.min(ci, cols.length - 1)].w - 6, c.bold ? FONT_BOLD : FONT_REGULAR, FONT_SIZE_TABLE),
      );
      const rowH = Math.max(
        ...cellLines.map((ls) => ls.length),
        1,
      ) * (FONT_SIZE_TABLE + 3) + 6;
      if (y + rowH > CONTENT_BOTTOM) {
        addPage();
        drawHeader();
      }
      let x = MARGIN;
      row.cells.forEach((c, ci) => {
        const col = cols[Math.min(ci, cols.length - 1)];
        doc.rect(x, y, col.w, rowH).stroke(HEAD_STROKE);
        doc.font(c.bold ? FONT_BOLD : FONT_REGULAR).fontSize(FONT_SIZE_TABLE).fillColor("#000");
        const lines = cellLines[ci];
        let ly = y + 3;
        for (const line of lines) {
          doc.text(line, x + 3, ly, { width: col.w - 6, align: c.align === "left" ? "left" : "center", lineBreak: false });
          ly += FONT_SIZE_TABLE + 3;
        }
        doc.fillColor("#000");
        x += col.w;
      });
      y += rowH;
    }
  }

  /** A two-column label/value info grid (Equipment Data, Parameters). */
  function drawInfoGrid(pairs: Array<[string, string]>): void {
    const labelW = (USABLE_W - 12) / 4; // 4 columns: label value label value
    const valueW = labelW;
    let i = 0;
    while (i < pairs.length) {
      const chunk = pairs.slice(i, i + 2);
      const rowHs = chunk.map(([l, v]) =>
        Math.max(
          wrapCell(doc, l, labelW - 8, FONT_BOLD, FONT_SIZE_TABLE).length,
          wrapCell(doc, v, valueW - 8, FONT_REGULAR, FONT_SIZE_TABLE).length,
        ) * (FONT_SIZE_TABLE + 3) + 8,
      );
      const rowH = Math.max(...rowHs, 22);
      ensureSpace(rowH + 6);
      let x = MARGIN;
      for (const [label, value] of chunk) {
        doc.rect(x, y, labelW, rowH).fillAndStroke(HEAD_FILL, HEAD_STROKE);
        doc.rect(x + labelW, y, valueW, rowH).stroke(HEAD_STROKE);
        doc.font(FONT_BOLD).fontSize(FONT_SIZE_TABLE).fillColor("#000");
        doc.text(label, x + 4, y + 5, { width: labelW - 8, lineBreak: false });
        doc.font(FONT_REGULAR).fontSize(FONT_SIZE_TABLE).fillColor("#000");
        doc.text(dash(value), x + labelW + 4, y + 5, { width: valueW - 8 });
        doc.fillColor("#000");
        x += labelW + valueW;
      }
      y += rowH;
      i += 2;
    }
    y += 10;
  }

  /** A documentary paragraph (Scope / Observations / Conclusion). */
  function drawParagraph(text: string): void {
    const lines = wrapCell(doc, text || "", USABLE_W - 4, FONT_REGULAR, FONT_SIZE_TABLE + 1);
    if (lines.length === 1 && lines[0] === "") {
      drawTable([{ w: USABLE_W }], [[""]], []);
      return;
    }
    for (const line of lines) {
      ensureSpace(FONT_SIZE_TABLE + 8);
      doc.font(FONT_REGULAR).fontSize(FONT_SIZE_TABLE + 1).fillColor("#000");
      doc.text(line, MARGIN + 4, y + 3, { width: USABLE_W - 8, lineBreak: false });
      y += FONT_SIZE_TABLE + 5;
    }
    doc.rect(MARGIN, y - (lines.length * (FONT_SIZE_TABLE + 5)) - 1, USABLE_W, lines.length * (FONT_SIZE_TABLE + 5) + 8).stroke(HEAD_STROKE);
    y += 12;
    doc.fillColor("#000");
  }

  // ═══ Identification block ═══
  {
    const plantLocation = [report.plant?.name, report.plant?.location]
      .map((s) => (s ?? "").trim())
      .filter(Boolean)
      .join(" · ");
    const labelW = 150;
    const valueW = USABLE_W - labelW;
    const infoRows: Array<[string, string]> = [
      ["Report No.", dash(report.reportNumber)],
      ["Date", report.inspectionDate ? fmtReportDateDMY(report.inspectionDate) : "-"],
      ["Client", dash(report.client?.name)],
      ["Plant Location", dash(plantLocation || report.location)],
      ["Inspector Name", dash(report.inspectorName)],
    ];
    for (const [label, value] of infoRows) {
      const rowH = 24;
      doc.rect(MARGIN, y, labelW, rowH).fillAndStroke(HEAD_FILL, HEAD_STROKE);
      doc.rect(MARGIN + labelW, y, valueW, rowH).stroke(HEAD_STROKE);
      doc.font(FONT_BOLD).fontSize(FONT_SIZE_TABLE + 1).fillColor("#000");
      doc.text(label, MARGIN + 6, y + (rowH - FONT_SIZE_TABLE) / 2 + 1, { width: labelW - 12, lineBreak: false });
      doc.font(FONT_REGULAR).fontSize(FONT_SIZE_TABLE + 1).fillColor("#000");
      doc.text(value, MARGIN + labelW + 6, y + (rowH - FONT_SIZE_TABLE) / 2 + 1, { width: valueW - 12, lineBreak: false });
      doc.fillColor("#000");
      y += rowH;
    }
    y += 14;
  }

  // ═══ TABLE OF CONTENTS — final report only (never in the filling form) ═══
  for (let tp = 0; tp < tocPages; tp += 1) {
    addPage();
    if (tocEntries) {
      doc.font(FONT_BOLD).fontSize(16).fillColor("#000");
      doc.text(TOC_TITLE, MARGIN, y, { width: USABLE_W, lineBreak: false });
      y += 34;
      const rowsPerPage = Math.max(1, Math.floor((CONTENT_BOTTOM - y - 10) / TOC_ROW_H));
      const entriesOnPage = tocEntries.slice(tp * rowsPerPage, (tp + 1) * rowsPerPage);
      for (const e of entriesOnPage) {
        const label = `${e.num}. ${e.title}`;
        doc.font(FONT_BOLD).fontSize(12).fillColor("#000");
        doc.text(label, MARGIN, y, { width: USABLE_W - 60, lineBreak: false, ellipsis: true });
        const labelW = Math.min(doc.widthOfString(label), USABLE_W - 70);
        const dotsStart = MARGIN + labelW + 6;
        const dotsEnd = PAGE_W - MARGIN - 30;
        if (dotsEnd > dotsStart) {
          // Dot leaders drawn as a repeated-dot run so they fill the gap.
          const dotCount = Math.max(3, Math.floor((dotsEnd - dotsStart) / 4.5));
          doc.font(FONT_REGULAR).fontSize(12).fillColor("#555");
          doc.text(".".repeat(dotCount), dotsStart, y + 1, { lineBreak: false, characterSpacing: 1.4 });
          doc.font(FONT_BOLD).fontSize(12).fillColor("#000");
          doc.text(String(e.page), dotsEnd, y, { width: 24, align: "right", lineBreak: false });
        }
        y += TOC_ROW_H;
        doc.fillColor("#000");
      }
    }
  }
  // Sections always start on a fresh page after the TOC.
  addPage();

  let sectionNo = 0;
  const nextSection = () => String(++sectionNo);

  // ═══ 1. EQUIPMENT TECHNICAL DATA ═══
  if (show("equipment")) {
    sectionHeading(nextSection(), "Equipment Technical Data");
    drawInfoGrid([
      ["Unit / Area", state.unitName],
      ["Equipment Name", state.equipmentName],
      ["Equipment ID No.", state.equipmentIdNo],
      ["Drawing Number", state.drawingNumber],
      ["Material of Construction", state.materialOfConstruction],
      ["Insulation Type", state.insulationType],
      ["Outer Diameter (mm)", state.outerDiameter],
      ["Service Medium", state.serviceMedium],
      ["Design Temperature", state.designTemperature],
      ["Design Pressure", state.designPressure],
      ["Operating Temperature", state.operatingTemperature],
      ["Operating Pressure", state.operatingPressure],
      ["Nominal Thickness (mm)", state.nominalThickness],
    ]);
  }

  // ═══ 2. REFERENCE STANDARD & SCOPE OF INSPECTION ═══
  if (show("standard")) {
    sectionHeading(nextSection(), "Reference Standard & Scope of Inspection");
    drawTable([{ w: USABLE_W }], [["Reference Standard"]], [
      { cells: [{ text: dash(state.applicableStandard), align: "left" }] },
      { cells: [{ text: state.standardEdition.trim() !== "" ? `Edition: ${state.standardEdition}` : "-", align: "left" }] },
    ]);
    y += 6;
    drawTable([{ w: USABLE_W }], [["Scope of Inspection"]], [
      { cells: [{ text: state.scopeOfInspection.trim() !== "" ? state.scopeOfInspection : "-", align: "left" }] },
    ]);
    y += 6;
  }

  // ═══ 3. PECT TESTING PARAMETERS ═══
  if (show("parameters")) {
    sectionHeading(nextSection(), "PECT Testing Parameters");
    drawInfoGrid([
      ["Instrument Model", state.instrumentModel],
      ["Instrument Serial No.", state.instrumentSerialNo],
      ["Probe Type", state.probeType],
      ["Probe Size", state.probeSize],
      ["Frequency Range", state.frequencyRange],
      ["Scan Pattern", state.scanPattern],
      ["Scan Grid Size", state.gridSize],
      ["Lift-off Range (mm)", state.liftOffRange],
      ["Calibration Standard", state.calibrationStandard],
      ["Calibration Block Ref.", state.calibrationBlockRef],
      ["Calibration Due Date", state.calibrationDueDate],
    ]);
  }

  // ═══ 4. PECT RESULTS ═══
  if (show("results")) {
    sectionHeading(nextSection(), "PECT Results");
    const resultRows = state.results;
    const cols: Col[] = [];
    const widths = [30, 88, 108, 52, 52, 55, 55, 45, 45];
    for (const w of widths) cols.push({ w });
    // scale to exactly USABLE_W
    const scale = USABLE_W / widths.reduce((a, b) => a + b, 0);
    for (const c of cols) c.w = c.w * scale;
    const headRows = [[
      "S. No.", "Location", "Component / Item", "Grid Size (mm)", "Nominal Thk (mm)",
      "PECT Reading (mm)", "Min. Remaining Thk (mm)", "Lift-off (mm)", "Remark",
    ]];
    const bodyRows: BodyRow[] = [];
    if (resultRows.some((r) => Object.entries(r).some(([k, v]) => k !== "id" && String(v ?? "").trim() !== ""))) {
      resultRows.forEach((r, ri) => {
        bodyRows.push({
          cells: [
            { text: String(ri + 1), align: "center" },
            { text: r.location, align: "left" },
            { text: r.component, align: "left" },
            { text: r.gridSize, align: "center" },
            { text: r.nominalThk, align: "center" },
            { text: r.pectReading, align: "center" },
            { text: r.minRemaining, align: "center" },
            { text: r.liftOff, align: "center" },
            { text: r.remark, align: "left" },
          ],
        });
      });
    } else {
      bodyRows.push({ cells: cols.map((_, i) => ({ text: i === 0 ? "-" : "", align: "center" })) });
    }
    drawTable(cols, headRows, bodyRows);
    y += 6;
  }

  // ═══ 5. OBSERVATIONS & SUMMARY ═══
  if (show("observations")) {
    sectionHeading(nextSection(), "Observations & Summary");
    drawParagraph(state.observations);
  }

  // ═══ 6. CONCLUSION & RECOMMENDATION ═══
  if (show("conclusion")) {
    sectionHeading(nextSection(), "Conclusion & Recommendation");
    drawParagraph(state.conclusion);
    if (state.recommendation.trim() !== "") {
      ensureSpace(50);
      doc.font(FONT_BOLD).fontSize(FONT_SIZE_TABLE + 1).fillColor("#000");
      doc.text("Recommendation:", MARGIN, y, { width: USABLE_W, lineBreak: false });
      y += 18;
      doc.fillColor("#000");
      drawParagraph(state.recommendation);
    }
  }

  // ═══ 7. INSPECTION PHOTOGRAPHS ═══
  const photos = photosIn("PHOTO");
  if (photos.length > 0) {
    sectionHeading(nextSection(), "Inspection Photographs");
    const colW = (USABLE_W - 12) / 2;
    const imgBoxH = 200;
    for (let i = 0; i < photos.length; i += 2) {
      ensureSpace(imgBoxH + 44);
      const rowPhotos = photos.slice(i, i + 2);
      const rowStartY = y;
      for (let pi = 0; pi < rowPhotos.length; pi += 1) {
        const p = rowPhotos[pi];
        const x = MARGIN + pi * (colW + 12);
        const buf = await loadPhoto(p.id);
        doc.rect(x, rowStartY, colW, imgBoxH).stroke(HEAD_STROKE);
        if (buf) {
          try {
            const dims = imageSize(buf, doc);
            const [dw, dh] = fitInside(dims.w, dims.h, colW - 8, imgBoxH - 8);
            doc.image(buf, x + (colW - dw) / 2, rowStartY + (imgBoxH - dh) / 2, { width: dw, height: dh });
          } catch {
            /* skip broken image */
          }
        }
        doc.font(FONT_BOLD).fontSize(FONT_SIZE_TABLE).fillColor("#000");
        doc.text(`Photo ${i + pi + 1}${p.caption ? `: ${p.caption}` : ""}`, x, rowStartY + imgBoxH + 4, {
          width: colW, align: "center",
        });
        doc.fillColor("#000");
      }
      y = rowStartY + imgBoxH + 24;
    }
    y += 8;
  }

  // ═══ 8. CALIBRATION CERTIFICATES ═══
  const certs = photosIn("CERTIFICATE");
  if (certs.length > 0) {
    sectionHeading(nextSection(), "Calibration Certificates");
    for (let i = 0; i < certs.length; i += 1) {
      const p = certs[i];
      ensureSpace(360);
      const buf = await loadPhoto(p.id);
      doc.rect(MARGIN, y, USABLE_W, 320).stroke(HEAD_STROKE);
      if (buf) {
        try {
          const dims = imageSize(buf, doc);
          const [dw, dh] = fitInside(dims.w, dims.h, USABLE_W - 8, 312);
          doc.image(buf, MARGIN + (USABLE_W - dw) / 2, y + (320 - dh) / 2, { width: dw, height: dh });
        } catch {
          /* skip broken image */
        }
      }
      doc.font(FONT_BOLD).fontSize(FONT_SIZE_TABLE).fillColor("#000");
      doc.text(`Certificate ${i + 1}${p.caption ? `: ${p.caption}` : ""}`, MARGIN, y + 324, {
        width: USABLE_W, align: "center",
      });
      doc.fillColor("#000");
      y += 350;
    }
    y += 8;
  }

  // ═══ Sign-Off ═══
  {
    const signPreparedScan = photosIn("SIGN_PREPARED")[0] ?? null;
    const signReviewedScan = photosIn("SIGN_REVIEWED")[0] ?? null;
    const signApprovedScan = photosIn("SIGN_APPROVED")[0] ?? null;
    /** Sign-off dates may come as ISO yyyy-mm-dd from the date input —
        print them in the family's dd/mm/yyyy format. */
    const sigDate = (v: string, fallback: string): string => {
      const s = v.trim();
      if (s !== "" && /^\d{4}-\d{2}-\d{2}$/.test(s)) {
        try {
          const dmy = fmtReportDateDMY(s);
          if (dmy && dmy !== "-") return dmy;
        } catch { /* keep ISO */ }
        return s;
      }
      return s !== "" ? s : fallback;
    };
    const roles: SignOffRole[] = [
      {
        label: "Inspected By",
        name: state.signPrepared.name.trim() || report.inspectorName || REVIEWED_BY_NAME,
        designation: state.signPrepared.designation.trim() || "NDT Level II",
        date: sigDate(state.signPrepared.date, report.inspectionDate ? fmtReportDateDMY(report.inspectionDate) : "—"),
        signature: signPreparedScan ? await loadPhoto(signPreparedScan.id) : null,
      },
      {
        label: "Reviewed By",
        name: state.signReviewed.name.trim() || REVIEWED_BY_NAME,
        designation: state.signReviewed.designation.trim() || REVIEWED_BY_DESIGNATION || "ASNT NDT Level 3",
        date: sigDate(state.signReviewed.date, "—"),
        signature: signReviewedScan ? await loadPhoto(signReviewedScan.id) : null,
      },
      {
        label: "Approved By",
        name: state.signApproved.name.trim() || report.approvedByName || REVIEWED_BY_NAME,
        designation: state.signApproved.designation.trim() || "General Manager",
        date: sigDate(state.signApproved.date, report.approvedAt ? fmtReportDateDMY(report.approvedAt) : "—"),
        signature: signApprovedScan ? await loadPhoto(signApprovedScan.id) : null,
      },
    ];
    const need = commonSignOffHeight(roles);
    ensureSpace(need + 20);
    drawCommonSignOff(doc, {
      marginX: MARGIN,
      pageW: PAGE_W,
      y,
      roles,
      fontRegular: FONT_REGULAR,
      fontBold: FONT_BOLD,
      fontSize: FONT_SIZE_TABLE,
    });
  }

  doc.end();
  await new Promise<void>((resolve, reject) => {
    writable.on("finish", () => resolve());
    writable.on("error", reject);
  });
}

// ─── Public entry — the standard multi-pass TOC render ───
// Passes 1..N record section page numbers with placeholder TOC pages so the
// numbering matches the final pass; the final pass prints the finished TOC.
export async function generatePectReportPdf(
  writable: import("stream").Writable,
  reportId: string,
): Promise<void> {
  let tocPages = 1;
  let finalEntries: PectTocEntry[] = [];
  for (let iter = 0; iter < 3; iter += 1) {
    const sink = new PassThrough();
    sink.resume();
    const collected: PectTocEntry[] = [];
    await new Promise<void>((resolve, reject) => {
      sink.on("finish", () => resolve());
      sink.on("error", reject);
      renderPectPdf(sink, reportId, null, collected, tocPages).catch(reject);
    });
    const needed = tocPagesNeeded(collected);
    finalEntries = collected;
    if (needed === tocPages) break;
    tocPages = needed;
  }
  await renderPectPdf(writable, reportId, finalEntries, [], tocPages);
}
