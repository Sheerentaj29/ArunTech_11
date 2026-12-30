// ─── PECT Report — WORD (.docx) generator ───
// The Word counterpart of generatePectReportPdf (src/lib/pdf/pect-report.ts).
// Same section order, same page furniture (logo band header, "Page N"
// footer), same table geometry and same sign-off. Built through the SHARED
// docx toolkit (word/docx-kit.ts) — the IR block model, the
// validation-and-correction pass and the materialiser — so the .docx never
// ships an unvalidated layout. Only the PECT module is touched.
import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  ImageRun,
  LineRuleType,
  Packer,
  PageNumber,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} from "docx";
import { existsSync } from "fs";
import { join } from "path";
import { db } from "@/lib/db";
import {
  loadEmbeddableImage,
  findServiceLogo,
  imageSize,
} from "@/lib/pdf/pipeline-report";
import { CLIENT_LOGO_DIR, resolveClientLogo } from "@/lib/client-logo-mapping";
import {
  REPORT_COMPANY_NAME,
  REPORT_COMPANY_BLUE,
  REPORT_COMPANY_FONT_PT,
  REPORT_TITLE_FONT_PT,
} from "@/lib/report-frontpage";
// The SHARED layout definition (page geometry, type scale, table mechanics)
// — the same source every other Word generator reads.
import { PAGE, HEADER, FONTS, HEADING, TABLE, fitBox, ptToTwip, ptToPx, DOCX } from "@/lib/hardness-layout";
// The SHARED docx toolkit — IR block model, validation/correction pass and
// the docx materialiser (used by every report's Word generator).
import {
  materialise,
  par,
  spacer,
  sectionHeading,
  keepWhole,
  textParCell,
  commonSignOffWordBlocks,
  validateAndCorrectBlocks,
  FONT_FAMILY,
  NO_BORDER,
  noBorders,
  safeParse,
  imageFormat,
  type Block,
  type ParBlock,
  type CellSpec,
  type RowSpec,
  type TableBlock,
  type WordSignOffRole,
  type DocImage,
} from "../word/docx-kit";
import { REVIEWED_BY_NAME, REVIEWED_BY_DESIGNATION } from "../reviewed-by";
import {
  normalizePectFormState,
  PECT_REPORT_TITLE,
  type PectFormState,
  type PectResultRow,
} from "@/lib/pect-form";

const REPORT_TITLE = PECT_REPORT_TITLE.toUpperCase();

function fmtDMY(d: Date | string | null | undefined): string {
  if (!d) return "";
  try {
    const dt = typeof d === "string" ? new Date(d) : d;
    if (Number.isNaN(dt.getTime())) return String(d);
    const dd = String(dt.getDate()).padStart(2, "0");
    const mm = String(dt.getMonth() + 1).padStart(2, "0");
    return `${dd}/${mm}/${dt.getFullYear()}`;
  } catch {
    return String(d);
  }
}

function dash(v: string | null | undefined): string {
  const s = String(v ?? "").trim();
  return s !== "" ? s : "-";
}

export async function generatePectReportDocx(reportId: string): Promise<Buffer> {
  const report = await db.pectInspection.findUnique({
    where: { id: reportId },
    include: {
      client: { select: { id: true, name: true, logoPath: true } },
      plant: { select: { id: true, name: true, location: true } },
      photos: { orderBy: [{ category: "asc" }, { sortOrder: "asc" }] },
    },
  });
  if (!report) throw new Error(`PECT report not found: ${reportId}`);
  const state: PectFormState = normalizePectFormState(safeParse(report.formState));
  const hidden = new Set(state.hiddenSections ?? []);
  const show = (key: string) => !hidden.has(key);

  const loadDocImage = async (filePath: string): Promise<DocImage | null> => {
    const buf = await loadEmbeddableImage(filePath);
    if (!buf) return null;
    const fmt = imageFormat(buf);
    if (!fmt) return null;
    const dims = imageSize(buf, null as never);
    if (!dims || dims.w <= 0 || dims.h <= 0) return null;
    return { buf, fmt, w: dims.w, h: dims.h };
  };
  const loadPhotoById = async (id: string): Promise<DocImage | null> => {
    const rec = report.photos.find((p) => p.id === id);
    if (!rec) return null;
    try { return await loadDocImage(rec.filePath); } catch { return null; }
  };
  const photosIn = (category: string) =>
    report.photos.filter((p) => p.category === category).sort((a, b) => a.sortOrder - b.sortOrder);

  const serviceLogo = await (async (): Promise<DocImage | null> => {
    const p = findServiceLogo();
    return p ? loadDocImage(p) : null;
  })();
  let clientLogoPath = report.client.logoPath ?? null;
  if (!clientLogoPath || !existsSync(clientLogoPath)) {
    const mapped = resolveClientLogo(report.client.name);
    clientLogoPath = mapped ? join(CLIENT_LOGO_DIR, mapped) : null;
    if (clientLogoPath && !existsSync(clientLogoPath)) clientLogoPath = null;
  }
  const clientLogo = clientLogoPath ? await loadDocImage(clientLogoPath) : null;

  // ── SHARED geometry ──
  const usableWPt = PAGE.w - 2 * PAGE.margin;
  const headerTop = HEADER.contentTop;
  const logoBoxWPt = HEADER.logoBoxW;
  const logoBoxHPt = HEADER.logoBoxH;
  const logoBoxWPx = ptToPx(logoBoxWPt) - 8;
  const logoBoxHPx = ptToPx(logoBoxHPt) - 8;

  // ═══ PAGE HEADER — logo | company + title | logo, NO borders ═══
  const logoPar = (img: DocImage | null, fallback: string): Paragraph => {
    if (!img) {
      return new Paragraph({
        children: [new TextRun({ text: fallback, font: FONT_FAMILY, size: 14, color: "999999" })],
        alignment: AlignmentType.CENTER, spacing: { after: 0, line: 240, lineRule: LineRuleType.AT_LEAST },
      });
    }
    const fit = fitBox(img.w, img.h, logoBoxWPx, logoBoxHPx);
    return new Paragraph({
      children: [new ImageRun({ data: img.buf, type: img.fmt, transformation: { width: Math.round(fit.w), height: Math.round(fit.h) } })],
      alignment: AlignmentType.CENTER, spacing: { after: 0, line: 240, lineRule: LineRuleType.AT_LEAST },
    });
  };
  const logoBand = new Table({
    width: { size: DOCX.contentWTwip, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    columnWidths: [ptToTwip(logoBoxWPt), DOCX.contentWTwip - 2 * ptToTwip(logoBoxWPt), ptToTwip(logoBoxWPt)],
    borders: {
      top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER,
      insideHorizontal: NO_BORDER, insideVertical: NO_BORDER,
    },
    rows: [new TableRow({
      height: { value: ptToTwip(logoBoxHPt), rule: "exact" as never },
      cantSplit: true,
      children: [
        new TableCell({
          children: [logoPar(serviceLogo, "ARUNTECH\nLogo")],
          verticalAlign: VerticalAlign.CENTER,
          width: { size: ptToTwip(logoBoxWPt), type: WidthType.DXA },
          borders: serviceLogo ? noBorders : { top: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" }, bottom: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" }, left: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" }, right: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" } },
          margins: { top: 20, bottom: 20, left: 40, right: 40 },
        }),
        new TableCell({
          children: [
            new Paragraph({
              children: [new TextRun({ text: REPORT_COMPANY_NAME, font: FONT_FAMILY, size: Math.round(REPORT_COMPANY_FONT_PT * 2), bold: true, color: REPORT_COMPANY_BLUE.replace("#", "").toUpperCase() })],
              alignment: AlignmentType.CENTER,
              spacing: { after: ptToTwip(4), line: ptToTwip(REPORT_COMPANY_FONT_PT + 2), lineRule: LineRuleType.EXACT },
            }),
            new Paragraph({
              children: [new TextRun({ text: REPORT_TITLE, font: FONT_FAMILY, size: Math.round(REPORT_TITLE_FONT_PT * 2), bold: true })],
              alignment: AlignmentType.CENTER,
              spacing: { after: 0, line: ptToTwip(REPORT_TITLE_FONT_PT + 2), lineRule: LineRuleType.EXACT },
            }),
          ],
          verticalAlign: VerticalAlign.CENTER,
          width: { size: DOCX.contentWTwip - 2 * ptToTwip(logoBoxWPt), type: WidthType.DXA },
          borders: noBorders,
          margins: { top: 20, bottom: 20, left: 40, right: 40 },
        }),
        new TableCell({
          children: [logoPar(clientLogo, `${report.client.name.slice(0, 24)}\nClient Logo`)],
          verticalAlign: VerticalAlign.CENTER,
          width: { size: ptToTwip(logoBoxWPt), type: WidthType.DXA },
          borders: clientLogo ? noBorders : { top: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" }, bottom: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" }, left: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" }, right: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" } },
          margins: { top: 20, bottom: 20, left: 40, right: 40 },
        }),
      ],
    })],
  });
  const pageHeader = new Header({ children: [logoBand] });
  const pageFooter = new Footer({
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 0, line: ptToTwip(PAGE.footerFontSize + 2), lineRule: LineRuleType.EXACT },
      children: [
        new TextRun({ text: "Page ", font: FONT_FAMILY, size: Math.round(PAGE.footerFontSize * 2), color: "333333" }),
        new TextRun({ children: [PageNumber.CURRENT], font: FONT_FAMILY, size: Math.round(PAGE.footerFontSize * 2), color: "333333" }),
      ],
    })],
  });

  // ═══ BODY — block list, then validate & correct, then materialise ═══
  const body: Block[] = [];

  // ── identification block ──
  {
    const plantLocation = [report.plant?.name, report.plant?.location]
      .map((s) => (s ?? "").trim())
      .filter(Boolean)
      .join(" · ");
    const rows: Array<[string, string]> = [
      ["Report No.", dash(report.reportNumber)],
      ["Date", report.inspectionDate ? fmtDMY(report.inspectionDate) : "-"],
      ["Client", dash(report.client?.name)],
      ["Plant Location", dash(plantLocation || report.location)],
      ["Inspector Name", dash(report.inspectorName)],
    ];
    const labelW = 150;
    const rowsSpec: RowSpec[] = rows.map(([l, v]) => ({
      exactHeightTwip: ptToTwip(24),
      cantSplit: true,
      cells: [
        textParCell(l, { wTwip: ptToTwip(labelW), fill: "F1F4F9", bold: true }),
        textParCell(v, { wTwip: DOCX.contentWTwip - ptToTwip(labelW) }),
      ],
    }));
    body.push({
      kind: "table",
      colWidths: [ptToTwip(labelW), DOCX.contentWTwip - ptToTwip(labelW)],
      rows: keepWhole(rowsSpec),
      borders: "grid",
    } as TableBlock);
    body.push(spacer(10));
  }

  let sectionNo = 0;
  const nextSection = () => `${++sectionNo}.`;

  // ── generic data table (light-blue header row) ──
  const dataTable = (
    headers: string[],
    widthsPt: number[],
    rowsData: Array<{ cells: string[]; bold?: boolean }>,
    opts: { align?: ("left" | "center")[] } = {},
  ): TableBlock => {
    const widths = widthsPt.map(ptToTwip);
    widths[widths.length - 1] += DOCX.contentWTwip - widths.reduce((a, b) => a + b, 0);
    const headLines = headers.map((h, c) => Math.max(1, Math.ceil((h.length * FONTS.matrixHead * 0.62) / Math.max(10, widthsPt[c] - 2 * TABLE.cellPad))));
    const headH = Math.max(TABLE.minRowH, Math.max(...headLines) * FONTS.matrixHeadLineH + 2 * TABLE.cellPad);
    const rows: RowSpec[] = [{
      header: true,
      exactHeightTwip: ptToTwip(headH),
      cells: headers.map((h, c) => textParCell(h, {
        wTwip: widths[c], fill: "F1F4F9", bold: true, align: opts.align?.[c] ?? "center",
        sizeHalfPt: Math.round(FONTS.matrixHead * 2),
      })),
    }];
    for (const r of rowsData) {
      const lines = Math.max(...r.cells.map((cell, c) => Math.max(1, Math.ceil((String(cell ?? "").length * FONTS.table * 0.55) / Math.max(10, widthsPt[c] - 2 * TABLE.cellPad)))));
      const h = Math.max(TABLE.minRowH, lines * FONTS.cellLineH + 2 * TABLE.cellPad);
      rows.push({
        exactHeightTwip: ptToTwip(h),
        cantSplit: true,
        cells: r.cells.map((cell, c) => textParCell(cell, {
          wTwip: widths[c],
          align: opts.align?.[c] ?? "center",
        })),
      });
    }
    return { kind: "table", colWidths: widths, rows: keepWhole(rows), borders: "grid" } as TableBlock;
  };

  // ── a two-column label/value grid (Equipment Data, Parameters) ──
  const infoGrid = (pairs: Array<[string, string]>): void => {
    const labelW = (usableWPt - 12) / 4;
    const valueW = labelW;
    for (let i = 0; i < pairs.length; i += 2) {
      const chunk = pairs.slice(i, i + 2);
      while (chunk.length < 2) chunk.push(["", ""]);
      const rows: RowSpec[] = chunk.flatMap(([l, v]) => [
        {
          exactHeightTwip: ptToTwip(22),
          cantSplit: true,
          cells: [
            textParCell(l, { wTwip: ptToTwip(labelW), fill: "F1F4F9", bold: true }),
            textParCell(dash(v), { wTwip: ptToTwip(valueW) }),
          ],
        },
      ]);
      body.push({
        kind: "table",
        colWidths: [ptToTwip(labelW), ptToTwip(valueW), ptToTwip(labelW), ptToTwip(valueW)],
        rows,
        borders: "grid",
      } as TableBlock);
    }
    body.push(spacer(8));
  };

  // ═══ 1. EQUIPMENT TECHNICAL DATA ═══
  if (show("equipment")) {
    body.push(sectionHeading(`${nextSection()} Equipment Technical Data`));
    infoGrid([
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
    body.push(sectionHeading(`${nextSection()} Reference Standard & Scope of Inspection`));
    body.push(dataTable(
      ["Reference Standard", "Edition"],
      [usableWPt / 2, usableWPt / 2],
      [{ cells: [dash(state.applicableStandard), dash(state.standardEdition)] }],
      { align: ["center", "center"] },
    ));
    body.push(spacer(6));
    const scope = state.scopeOfInspection.trim() || "-";
    const scopeRows: RowSpec[] = [{
      exactHeightTwip: ptToTwip(Math.max(40, Math.ceil(scope.length / 90) * FONTS.cellLineH + 2 * TABLE.cellPad)),
      cantSplit: true,
      cells: [textParCell(scope, { wTwip: DOCX.contentWTwip, align: "left" })],
    }];
    body.push({
      kind: "table",
      colWidths: [DOCX.contentWTwip],
      rows: keepWhole(scopeRows),
      borders: "grid",
    } as TableBlock);
    body.push(spacer(8));
  }

  // ═══ 3. PECT TESTING PARAMETERS ═══
  if (show("parameters")) {
    body.push(sectionHeading(`${nextSection()} PECT Testing Parameters`));
    infoGrid([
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
    body.push(sectionHeading(`${nextSection()} PECT Results`));
    const hasData = state.results.some((r) =>
      Object.entries(r).some(([k, v]) => k !== "id" && String(v ?? "").trim() !== ""),
    );
    const rowsData = hasData
      ? state.results.map((r: PectResultRow, i: number) => ({
          cells: [
            String(i + 1),
            dash(r.location),
            dash(r.component),
            dash(r.gridSize),
            dash(r.nominalThk),
            dash(r.pectReading),
            dash(r.minRemaining),
            dash(r.liftOff),
            dash(r.remark),
          ],
        }))
      : [{ cells: ["-", "", "", "", "", "", "", "", ""] }];
    body.push(dataTable(
      ["S. No.", "Location", "Component / Item", "Grid Size (mm)", "Nominal Thk (mm)", "PECT Reading (mm)", "Min. Remaining Thk (mm)", "Lift-off (mm)", "Remark"],
      [30, 74, 90, 44, 44, 46, 46, 38, 38],
      rowsData,
      { align: ["center", "left", "left", "center", "center", "center", "center", "center", "left"] },
    ));
    body.push(spacer(8));
  }

  // ═══ 5. OBSERVATIONS & SUMMARY ═══
  if (show("observations") && state.observations.trim() !== "") {
    body.push(sectionHeading(`${nextSection()} Observations & Summary`));
    for (const rawLine of state.observations.split("\n")) {
      body.push(par([{ text: rawLine, sizeHalfPt: Math.round(FONTS.body * 2) }], { afterTwip: ptToTwip(2) }));
    }
    body.push(par([{ text: "" }], { afterTwip: ptToTwip(4) }));
  }

  // ═══ 6. CONCLUSION & RECOMMENDATION ═══
  if (show("conclusion") && (state.conclusion.trim() !== "" || state.recommendation.trim() !== "")) {
    body.push(sectionHeading(`${nextSection()} Conclusion & Recommendation`));
    if (state.conclusion.trim() !== "") {
      for (const rawLine of state.conclusion.split("\n")) {
        body.push(par([{ text: rawLine, sizeHalfPt: Math.round(FONTS.body * 2) }], { afterTwip: ptToTwip(2) }));
      }
    }
    if (state.recommendation.trim() !== "") {
      body.push(par([{ text: "Recommendation:", bold: true, sizeHalfPt: Math.round(FONTS.body * 2) }], { afterTwip: ptToTwip(2), keepNext: true }));
      for (const rawLine of state.recommendation.split("\n")) {
        body.push(par([{ text: rawLine, sizeHalfPt: Math.round(FONTS.body * 2) }], { afterTwip: ptToTwip(2) }));
      }
    }
    body.push(par([{ text: "" }], { afterTwip: ptToTwip(4) }));
  }

  // ═══ 7. INSPECTION PHOTOGRAPHS ═══
  const inspectionPhotos = photosIn("PHOTO");
  if (inspectionPhotos.length > 0) {
    body.push(sectionHeading(`${nextSection()} Inspection Photographs`));
    const cols = 2;
    const gapTwip = ptToTwip(10);
    const cellWTwip = Math.floor((DOCX.contentWTwip - (cols - 1) * gapTwip) / cols);
    const cellWPt = cellWTwip / DOCX.ptToTwip;
    const imgHPt = 150;
    for (let i = 0; i < inspectionPhotos.length; i++) {
      const rec = inspectionPhotos[i];
      const img = await loadPhotoById(rec.id);
      const caption = (rec.caption ?? "").trim();
      const kids: (ParBlock | { kind: "image"; img: DocImage; maxWPt: number; maxHPt: number; align: "center"; afterTwip: number })[] = [];
      kids.push(par([{ text: `Photograph ${i + 1}`, bold: true, sizeHalfPt: Math.round((FONTS.body - 1) * 2) }], { align: "center", afterTwip: ptToTwip(2), keepNext: true }));
      if (img) {
        kids.push({ kind: "image", img, maxWPt: cellWPt - 8, maxHPt: imgHPt, align: "center", afterTwip: ptToTwip(2) } as never);
      }
      if (caption) {
        kids.push(par([{ text: caption, sizeHalfPt: 16, color: "333333" }], { align: "center", afterTwip: ptToTwip(2) }));
      }
      const gapCell: CellSpec = { wTwip: gapTwip, children: [par([{ text: "" }], { afterTwip: 0 })] };
      const cells: CellSpec[] = [];
      for (let c = 0; c < cols; c++) {
        if (c > 0) cells.push(gapCell);
        const idx = Math.floor(i / cols) * cols + c;
        if (idx < inspectionPhotos.length) {
          const r2 = inspectionPhotos[idx];
          const img2 = await loadPhotoById(r2.id);
          const cap2 = (r2.caption ?? "").trim();
          const kids2: never[] = [];
          kids2.push(par([{ text: `Photograph ${idx + 1}`, bold: true, sizeHalfPt: Math.round((FONTS.body - 1) * 2) }], { align: "center", afterTwip: ptToTwip(2), keepNext: true }) as never);
          if (img2) kids2.push({ kind: "image", img: img2, maxWPt: cellWPt - 8, maxHPt: imgHPt, align: "center", afterTwip: ptToTwip(2) } as never);
          if (cap2) kids2.push(par([{ text: cap2, sizeHalfPt: 16, color: "333333" }], { align: "center", afterTwip: ptToTwip(2) }) as never);
          cells.push({ wTwip: cellWTwip, borderHex: "CBD5E1", children: kids2 } as CellSpec);
        } else {
          cells.push({ wTwip: cellWTwip, children: [par([{ text: "" }], { afterTwip: 0 })] } as CellSpec);
        }
      }
      body.push({
        kind: "table",
        colWidths: [cellWTwip, gapTwip, cellWTwip],
        borders: "none",
        rows: [{ exactHeightTwip: ptToTwip(imgHPt + 40), cantSplit: true, cells }],
      } as TableBlock);
      body.push(spacer(6));
      i += cols - 1; // the inner loop consumed the whole row of two
    }
  }

  // ═══ 8. CALIBRATION CERTIFICATES ═══
  const certPhotos = photosIn("CERTIFICATE");
  if (certPhotos.length > 0) {
    body.push(sectionHeading(`${nextSection()} Calibration Certificates`));
    for (let i = 0; i < certPhotos.length; i++) {
      const rec = certPhotos[i];
      const img = await loadPhotoById(rec.id);
      const kids: never[] = [];
      kids.push(par([{ text: `Certificate ${i + 1}`, bold: true, sizeHalfPt: Math.round((FONTS.body - 1) * 2) }], { align: "center", afterTwip: ptToTwip(2), keepNext: true }) as never);
      if (img) kids.push({ kind: "image", img, maxWPt: usableWPt - 16, maxHPt: 420, align: "center", afterTwip: ptToTwip(2) } as never);
      body.push({
        kind: "table",
        colWidths: [DOCX.contentWTwip],
        borders: "grid",
        rows: [{ cantSplit: true, cells: [{ wTwip: DOCX.contentWTwip, borderHex: "CBD5E1", children: kids }] }],
      } as TableBlock);
      body.push(spacer(8));
    }
  }

  // ═══ SIGN-OFF — Inspected / Reviewed / Approved (the family layout) ═══
  {
    const signScans = [
      { cat: "SIGN_PREPARED", label: "Inspected By", name: state.signPrepared.name || report.inspectorName || "", designation: state.signPrepared.designation || "NDT Level II", dateVal: state.signPrepared.date ? fmtDMY(state.signPrepared.date) : (report.inspectionDate ? fmtDMY(report.inspectionDate) : "") },
      { cat: "SIGN_REVIEWED", label: "Reviewed By", name: state.signReviewed.name || REVIEWED_BY_NAME, designation: state.signReviewed.designation || REVIEWED_BY_DESIGNATION, dateVal: state.signReviewed.date ? fmtDMY(state.signReviewed.date) : "" },
      { cat: "SIGN_APPROVED", label: "Approved By", name: (state.signApproved.name || report.approvedByName) ?? "", designation: state.signApproved.designation || "General Manager", dateVal: state.signApproved.date ? fmtDMY(state.signApproved.date) : (report.approvedAt ? fmtDMY(report.approvedAt) : "") },
    ];
    const roles: WordSignOffRole[] = [];
    for (const s of signScans) {
      const rec = photosIn(s.cat)[0];
      const img = rec ? await loadDocImage(rec.filePath) : null;
      roles.push({ label: s.label, name: s.name || "-", designation: s.designation || "-", date: s.dateVal || "-", scan: img });
    }
    body.push(spacer(10));
    body.push(...commonSignOffWordBlocks({
      roles,
      contentWTwip: DOCX.contentWTwip,
      sizeHalfPt: Math.round(FONTS.body * 2),
    }));
  }

  // ═══ VALIDATION + CORRECTION — before the document is packed ═══
  const validation = validateAndCorrectBlocks(body);
  if (validation.corrections.length > 0) {
    console.warn("[pect-docx] layout corrections applied:", validation.corrections);
  }

  const doc = new Document({
    styles: {
      default: { document: { run: { font: FONT_FAMILY, size: Math.round(FONTS.body * 2) } } },
    },
    sections: [{
      properties: {
        page: {
          size: { width: DOCX.pageWTwip, height: DOCX.pageHTwip },
          margin: {
            top: ptToTwip(headerTop),
            right: DOCX.marginTwip,
            bottom: DOCX.bottomMarginTwip,
            left: DOCX.marginTwip,
            header: ptToTwip(PAGE.margin),
            footer: DOCX.footerTwip,
          },
        },
      },
      headers: { default: pageHeader },
      footers: { default: pageFooter },
      children: materialise(body),
    }],
  });

  return Buffer.from(await Packer.toBuffer(doc));
}
