// ─── Pect report status transitions ───
// Submit / Approve / Return / Revise — the shared workflow factory
// (same approval flow as the Hardness / ECT / RFET modules).
import { createReportActionsHandler } from "@/lib/report-actions";
import { generatePectReportPdf } from "@/lib/pdf/pect-report";

const handlers = createReportActionsHandler({
  delegate: "pectInspection",
  entity: "PectInspection",
  label: "PECT",
  generatePdf: generatePectReportPdf,
  pdfFilePrefix: "pect",
});

export const POST = handlers.POST;
