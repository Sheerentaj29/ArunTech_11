-- PECT Report module (Pulsed Eddy Current Testing) — independent report
-- family placed after Scorpion. Purely additive: the two new tables and
-- their indexes; no existing table or row is touched.
CREATE TABLE IF NOT EXISTS "PectInspection" (
    "id" TEXT NOT NULL PRIMARY KEY,
    "reportNumber" TEXT NOT NULL,
    "reportType" TEXT NOT NULL DEFAULT 'PECT',
    "clientId" TEXT NOT NULL,
    "plantId" TEXT,
    "location" TEXT,
    "inspectionDate" DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    "status" TEXT NOT NULL DEFAULT 'Draft',
    "submittedAt" DATETIME,
    "revisionNumber" INTEGER NOT NULL DEFAULT 1,
    "inspectorId" TEXT NOT NULL,
    "inspectorName" TEXT NOT NULL,
    "formState" TEXT,
    "pdfPath" TEXT,
    "approvedById" TEXT,
    "approvedAt" DATETIME,
    "approvedByName" TEXT,
    "approvalNotes" TEXT,
    "returnedById" TEXT,
    "returnedAt" DATETIME,
    "reviewComments" TEXT,
    "createdAt" DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    "updatedAt" DATETIME NOT NULL,
    CONSTRAINT "PectInspection_clientId_fkey" FOREIGN KEY ("clientId") REFERENCES "Client" ("id") ON DELETE CASCADE ON UPDATE CASCADE,
    CONSTRAINT "PectInspection_plantId_fkey" FOREIGN KEY ("plantId") REFERENCES "Plant" ("id") ON DELETE CASCADE ON UPDATE CASCADE,
    CONSTRAINT "PectInspection_inspectorId_fkey" FOREIGN KEY ("inspectorId") REFERENCES "User" ("id") ON DELETE CASCADE ON UPDATE CASCADE,
    CONSTRAINT "PectInspection_approvedById_fkey" FOREIGN KEY ("approvedById") REFERENCES "User" ("id") ON DELETE SET NULL ON UPDATE CASCADE,
    CONSTRAINT "PectInspection_returnedById_fkey" FOREIGN KEY ("returnedById") REFERENCES "User" ("id") ON DELETE SET NULL ON UPDATE CASCADE
);
CREATE UNIQUE INDEX IF NOT EXISTS "PectInspection_clientId_reportNumber_key" ON "PectInspection"("clientId", "reportNumber");
CREATE INDEX IF NOT EXISTS "PectInspection_status_idx" ON "PectInspection"("status");
CREATE TABLE IF NOT EXISTS "PectPhoto" (
    "id" TEXT NOT NULL PRIMARY KEY,
    "pectInspectionId" TEXT NOT NULL,
    "fileName" TEXT NOT NULL,
    "filePath" TEXT NOT NULL,
    "fileSize" INTEGER NOT NULL,
    "mimeType" TEXT NOT NULL,
    "caption" TEXT,
    "sortOrder" INTEGER NOT NULL DEFAULT 0,
    "category" TEXT NOT NULL DEFAULT 'PHOTO',
    "uploadedById" TEXT,
    "uploadedByName" TEXT,
    "createdAt" DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT "PectPhoto_pectInspectionId_fkey" FOREIGN KEY ("pectInspectionId") REFERENCES "PectInspection" ("id") ON DELETE CASCADE ON UPDATE CASCADE
);
CREATE INDEX IF NOT EXISTS "PectPhoto_pectInspectionId_idx" ON "PectPhoto"("pectInspectionId");
CREATE INDEX IF NOT EXISTS "PectPhoto_category_idx" ON "PectPhoto"("category");
