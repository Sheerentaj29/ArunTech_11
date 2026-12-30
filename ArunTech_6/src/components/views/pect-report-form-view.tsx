"use client";

// ─── PECT Report (Pulsed Eddy Current Testing) — editor ───
// Independent module (own storage at /api/pect; no other module touched).
// The workflow replicates the report family: the same orange circular step
// indicator, FOUR grouped steps and the standard bottom action bar:
//   Step 1 — Report Details (header + client/plant pickers + sign-off)
//   Step 2 — Equipment & Test Setup (Equipment Technical Data, Reference
//            Standard & Scope, PECT Testing Parameters)
//   Step 3 — PECT Results (editable scan-results table, dynamic rows)
//   Step 4 — Findings & Photos (Observations & Summary, Conclusion &
//            Recommendation, inspection photographs + calibration
//            certificates) → the standard bottom action bar.
// Everything saves through POST/PUT /api/pect and reopens normalized, so
// values survive navigating between steps, refreshing, reopening, the
// review screen and the generated PDF.
import { ClickableSteps } from "@/components/step-indicator";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowLeft,
  ArrowRight,
  Loader2,
  Plus,
  Trash2,
  Camera,
  X,
} from "lucide-react";
import { toast } from "sonner";
import { useAutosave, readAutosaveBackup } from "@/hooks/use-autosave";
import { AutosaveStatus } from "@/components/autosave-status";
import { ReportBottomActions } from "@/components/report-bottom-actions";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Textarea } from "@/components/ui/textarea";
import { MocSelect } from "@/components/moc-select";
import { extractUploadableFiles, pasteZoneHandlers, BrowseFilesButton } from "@/components/paste-upload";
import { Label } from "@/components/ui/label";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { AuthImage } from "@/components/auth-image";
import { useAppStore } from "@/lib/store";
import { apiFetch } from "@/lib/api-client";
import { resolveClientLogo } from "@/lib/client-logo-mapping";
import {
  defaultPectFormState,
  normalizePectFormState,
  newPectResultRow,
  PECT_REMOVABLE_SECTIONS,
  type PectFormState,
  type PectResultRow,
} from "@/lib/pect-form";

interface PectPhotoRow {
  id: string;
  fileName: string;
  category: string;
  caption: string;
  fileSize?: number;
}

interface PectReportRecord {
  id: string;
  reportNumber: string;
  clientId: string;
  plantId: string | null;
  location: string | null;
  inspectionDate: string;
  status: string;
  revisionNumber: number;
  inspectorName: string;
  formState: string | null;
  approvedAt?: string | null;
  approvedByName?: string | null;
  client?: { id: string; name: string };
  plant?: { id: string; name: string; location: string | null } | null;
  photos?: PectPhotoRow[];
}

interface ClientOption {
  id: string;
  name: string;
  logoPath?: string | null;
  metro?: boolean;
  plants: Array<{ id: string; name: string; location: string | null }>;
}

// ─── Navigation — maximum FOUR steps, grouped like the report family ───
const PECT_STEPS = [
  "Report Details",
  "Equipment & Test Setup",
  "PECT Results",
  "Findings & Photos",
];

const PECT_SECTION_LABELS: Record<string, string> = Object.fromEntries(
  PECT_REMOVABLE_SECTIONS.map((s) => [s.key, s.label]),
);

// ─── Remove-section control (same presentation as the family) ───
function RemoveSectionButton({ onClick, label }: { onClick: () => void; label: string }) {
  return (
    <Button
      size="sm"
      variant="ghost"
      className="h-7 w-7 shrink-0 p-0 text-zinc-400 hover:bg-red-50 hover:text-red-600"
      title={`Remove "${label}" from the report — its content is kept and can be restored`}
      aria-label={`Remove section ${label}`}
      onClick={onClick}
    >
      <X className="h-4 w-4" />
    </Button>
  );
}

// ─── Image pool section — the same upload UX as the family ───
function PectImagePoolSection({ title, description, itemNoun, photos, reportId, onFiles, onRemove, onReplace, onCaption, figureWord }: {
  title: string;
  description: string;
  itemNoun: string;
  photos: PectPhotoRow[];
  reportId: string | null;
  onFiles: (files: FileList | File[]) => void;
  onRemove: (photoId: string) => void;
  onReplace: (photoId: string, file: File) => void;
  onCaption: (photoId: string, caption: string) => void;
  figureWord: string;
}) {
  return (
    <div className="space-y-3">
      <div>
        <Label className="text-sm font-semibold">{title}</Label>
        <p className="text-[11px] text-muted-foreground">{description}</p>
      </div>
      <div
        {...pasteZoneHandlers((files) => onFiles(files))}
        className="border-2 border-dashed border-zinc-300 rounded-md p-6 text-center cursor-pointer hover:border-amber-400 transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-amber-500/50"
        onDragOver={(e) => { e.preventDefault(); }}
        onDrop={(e) => {
          e.preventDefault();
          if (e.dataTransfer.files) onFiles(e.dataTransfer.files);
        }}
      >
        <Camera className="mx-auto h-8 w-8 text-muted-foreground mb-2" />
        <p className="text-sm text-muted-foreground">
          Click here, then press Ctrl+V / ⌘V to paste — or drag and drop {itemNoun.toLowerCase()} here
        </p>
        <p className="text-xs text-muted-foreground mt-1">
          JPEG, PNG, WebP, GIF — max 10 MB each — as many as required
        </p>
        <div className="mt-2 flex items-center justify-center gap-2">
          <BrowseFilesButton
            onPick={(btn) =>
              btn
                .closest("[data-paste-zone]")
                ?.querySelector<HTMLInputElement>("input[data-zone-picker]")
                ?.click()
            }
          />
        </div>
        <input
          data-zone-picker="1"
          type="file"
          accept="image/jpeg,image/png,image/webp,image/gif"
          multiple
          className="hidden"
          onChange={(e) => {
            if (e.target.files) onFiles(e.target.files);
            e.target.value = "";
          }}
        />
      </div>

      {photos.length > 0 && (
        <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-4">
          {photos.map((photo, idx) => (
            <div key={photo.id} className="border rounded-md overflow-hidden">
              <div className="relative aspect-video bg-zinc-100">
                <AuthImage
                  src={reportId ? `/api/pect/${reportId}/photos/${photo.id}` : ""}
                  alt={photo.caption || photo.fileName}
                  className="w-full h-full object-contain"
                />
                <button
                  onClick={() => onRemove(photo.id)}
                  className="absolute top-1 right-1 bg-red-600 text-white rounded-full p-1 hover:bg-red-700 z-10"
                  title={`Remove ${itemNoun.toLowerCase()}`}
                >
                  <X className="h-3 w-3" />
                </button>
              </div>
              <div className="p-2 space-y-1">
                <p className="text-[11px] font-semibold text-zinc-700">
                  {figureWord} {idx + 1}
                </p>
                <Input
                  type="text"
                  className="text-xs h-7"
                  value={photo.caption}
                  onChange={(e) => onCaption(photo.id, e.target.value)}
                  placeholder="Caption (optional)"
                  onBlur={() => void persistCaption(reportId, photo.id, photo.caption)}
                />
                <div className="flex items-center justify-between">
                  <span className="text-[10px] text-muted-foreground truncate max-w-[55%]" title={photo.fileName}>
                    {photo.fileName}
                  </span>
                  <label className="cursor-pointer" tabIndex={0}
                    onPaste={(e) => {
                      const files = extractUploadableFiles(e.clipboardData);
                      if (!files.length) return;
                      e.preventDefault();
                      e.stopPropagation();
                      const f = files[0];
                      if (f) onReplace(photo.id, f);
                    }}>
                    <input
                      type="file"
                      accept="image/jpeg,image/png,image/webp,image/gif"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        if (f) onReplace(photo.id, f);
                        e.currentTarget.value = "";
                      }}
                    />
                    <span className="inline-flex h-6 cursor-pointer items-center rounded border bg-background px-2 text-[10px] font-medium hover:bg-muted">
                      Replace
                    </span>
                  </label>
                </div>
              </div>
            </div>
          ))}
        </div>
      )}
      <div className="flex justify-end gap-2 pt-2">
        <label className="cursor-pointer" tabIndex={0}
          onPaste={(e) => {
            const files = extractUploadableFiles(e.clipboardData);
            if (!files.length) return;
            e.preventDefault();
            e.stopPropagation();
            onFiles(files);
          }}>
          <input
            type="file"
            accept="image/jpeg,image/png,image/webp,image/gif"
            multiple
            className="hidden"
            onChange={(e) => {
              if (e.target.files) onFiles(e.target.files);
              e.target.value = "";
            }}
          />
          <Button size="sm" asChild>
            <span>
              <Camera className="mr-2 h-4 w-4" /> Add {itemNoun} (+)
            </span>
          </Button>
        </label>
      </div>
    </div>
  );
}

// Caption persistence — PATCHed immediately on blur (the photo record owns
// the caption; the PDF reads the same field).
async function persistCaption(reportId: string | null, photoId: string, caption: string) {
  if (!reportId) return;
  try {
    await apiFetch(`/api/pect/${reportId}/photos/${photoId}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ caption }),
    });
  } catch {
    // non-fatal — the caption is still in the editor state
  }
}

function validateUploadFile(file: File): string | null {
  const ok = ["image/jpeg", "image/png", "image/webp", "image/gif"].includes(file.type);
  if (!ok) return "Only JPEG, PNG, WebP and GIF images can be uploaded";
  if (file.size > 10 * 1024 * 1024) return "Each image must be 10 MB or smaller";
  return null;
}

// ─── One labelled field row (label above the control, family layout) ───
function Field({ label, children, hint }: { label: string; children: React.ReactNode; hint?: string }) {
  return (
    <div className="space-y-1">
      <Label className="text-xs font-medium text-zinc-600">{label}</Label>
      {children}
      {hint ? <p className="text-[10px] text-muted-foreground">{hint}</p> : null}
    </div>
  );
}

export function PectReportFormView() {
  const { openPectReport, setView, goToMyDashboard, refresh, user } = useAppStore();
  const { editingPectReportId: editingPectId, setEditingPectReportId } = useAppStore();
  const isAdmin = user?.role === "ADMIN" || user?.dashboardRole === "ADMIN";

  const [report, setReport] = useState<PectReportRecord | null>(null);
  const [form, setForm] = useState<PectFormState>(defaultPectFormState());
  const [photos, setPhotos] = useState<Record<string, PectPhotoRow[]>>({
    PHOTO: [],
    CERTIFICATE: [],
    SIGN_PREPARED: [],
    SIGN_REVIEWED: [],
    SIGN_APPROVED: [],
  });

  // header fields
  const [reportNumber, setReportNumber] = useState("");
  const [clientId, setClientId] = useState("");
  const [plantId, setPlantId] = useState("");
  const [location, setLocation] = useState("");
  const [inspectionDate, setInspectionDate] = useState("");
  const [inspectorName, setInspectorName] = useState("");
  const [approvedAt, setApprovedAt] = useState<string | null>(null);

  // ── wizard + saves ──
  const [step, setStep] = useState(1);
  const [saving, setSaving] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [clients, setClients] = useState<ClientOption[]>([]);
  const pendingUploads = useRef<Array<{ category: string; file: File }>>([]);

  const updateForm = useCallback((patch: Partial<PectFormState>) => {
    setForm((f) => ({ ...f, ...patch }));
  }, []);

  useEffect(() => {
    void (async () => {
      try {
        const res = await apiFetch<{ items: ClientOption[] }>("/api/clients");
        setClients(res.items ?? []);
      } catch { /* dropdown stays empty */ }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const selectableClients = useMemo(() => {
    const standard = clients.filter((c) => !c.metro);
    const saved = clientId ? clients.find((c) => c.id === clientId) : undefined;
    if (saved && saved.metro && !standard.some((c) => c.id === saved.id)) {
      return [saved, ...standard];
    }
    return standard;
  }, [clients, clientId]);

  const plantsForClient = useMemo(
    () => clients.find((c) => c.id === clientId)?.plants ?? [],
    [clients, clientId],
  );

  function onClientChange(nextClientId: string) {
    const c = clients.find((cl) => cl.id === nextClientId);
    setClientId(nextClientId);
    const firstPlant = c?.plants[0];
    setPlantId(firstPlant?.id ?? "");
    setLocation(firstPlant?.location ?? "");
  }

  function onPlantChange(nextPlantId: string) {
    setPlantId(nextPlantId);
    const p = plantsForClient.find((pl) => pl.id === nextPlantId);
    setLocation(p?.location ?? "");
  }

  // ── load an existing report ──
  useEffect(() => {
    if (!editingPectId) {
      // New report — seed the header date with today (editable).
      setInspectionDate((d) => d || new Date().toISOString().slice(0, 10));
      return;
    }
    void (async () => {
      setLoading(true);
      setError("");
      try {
        const r = await apiFetch<PectReportRecord>(`/api/pect/${editingPectId}`);
        setReport(r);
        setReportNumber(r.reportNumber);
        setClientId(r.clientId);
        setPlantId(r.plantId ?? "");
        setLocation(r.location ?? "");
        setInspectionDate((r.inspectionDate ?? "").slice(0, 10));
        setInspectorName(r.inspectorName ?? "");
        setApprovedAt(r.approvedAt ?? null);
        const loadedForm = normalizePectFormState(r.formState ? JSON.parse(r.formState) : {});
        setForm(loadedForm);
        setReportStatus(r.status ?? null);
        const serverSnap = JSON.stringify({ form: loadedForm, reportNumber: r.reportNumber, location: r.location ?? "", inspectionDate: (r.inspectionDate ?? "").slice(0, 10), inspectorName: r.inspectorName ?? "" });
        autosave.setBaseline(serverSnap);
        const backup = readAutosaveBackup(`aruntech:autosave:pect:${r.id}`);
        if (backup && backup.ts > Date.parse((r as { updatedAt?: string }).updatedAt ?? "") && backup.snapshot !== serverSnap) {
          try {
            const parsed = JSON.parse(backup.snapshot) as { form?: unknown; reportNumber?: string; location?: string; inspectionDate?: string; inspectorName?: string };
            if (parsed.reportNumber !== undefined) setReportNumber(parsed.reportNumber);
            if (parsed.location !== undefined) setLocation(parsed.location);
            if (parsed.inspectionDate !== undefined) setInspectionDate(parsed.inspectionDate.slice(0, 10));
            if (parsed.inspectorName !== undefined) setInspectorName(parsed.inspectorName);
            setForm(normalizePectFormState((parsed.form ?? {}) as Parameters<typeof normalizePectFormState>[0]));
            toast.success(`Recovered unsaved changes from ${new Date(backup.ts).toLocaleTimeString()} — saved automatically.`);
          } catch { /* corrupted backup — ignore */ }
        }
        const pools: Record<string, PectPhotoRow[]> = {
          PHOTO: [], CERTIFICATE: [], SIGN_PREPARED: [], SIGN_REVIEWED: [], SIGN_APPROVED: [],
        };
        for (const p of r.photos ?? []) {
          if (p.category in pools) {
            pools[p.category].push({ id: p.id, fileName: p.fileName, category: p.category, caption: p.caption ?? "", fileSize: p.fileSize });
          }
        }
        setPhotos(pools);
      } catch (e) {
        setError(e instanceof Error ? e.message : "Failed to load report");
      } finally {
        setLoading(false);
      }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editingPectId]);

  // ── save the header: POST creates, PUT updates ──
  async function saveHeader(opts?: { silent?: boolean }): Promise<string | null> {
    const quiet = opts?.silent === true;
    if (!reportNumber.trim()) { if (!quiet) toast.error("Report number is required — please enter a report number"); return null; }
    if (!clientId) { if (!quiet) toast.error("Client is required"); return null; }
    if (!plantId) { if (!quiet) toast.error("Plant Location is required"); return null; }
    setSaving(true);
    try {
      let id = editingPectId;
      const payload = {
        reportNumber: reportNumber.trim(),
        clientId,
        plantId: plantId || null,
        location: location.trim(),
        inspectionDate,
        inspectorName: inspectorName.trim() || "",
        formState: form,
      };
      if (!id) {
        const created = await apiFetch<PectReportRecord>("/api/pect", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        id = created.id;
        setReportNumber(created.reportNumber);
        setEditingPectReportId(id);
        setReport(created);
        if (!quiet) toast.success("PECT report created");
      } else {
        await apiFetch(`/api/pect/${id}`, {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
      }
      if (pendingUploads.current.length > 0 && id) {
        const queued = pendingUploads.current;
        pendingUploads.current = [];
        for (const u of queued) await uploadOne(u.category, u.file, id);
      }
      return id;
    } catch (e) {
      if (!quiet) toast.error((e as Error).message ?? "Save failed");
      return null;
    } finally {
      setSaving(false);
    }
  }

  // ── application-wide autosave (debounced silent saves with a
  //    localStorage crash backup and an unobtrusive status pill) ──
  const [reportStatus, setReportStatus] = useState<string | null>(null);
  const AUTOSAVE_EDITABLE = ["Draft", "Returned for Revision", "Changes Pending Review"];
  const autosaveSnapshot = useMemo(
    () => JSON.stringify({ form, reportNumber, location, inspectionDate, inspectorName }),
    [form, reportNumber, location, inspectionDate, inspectorName],
  );
  const autosave = useAutosave({
    enabled:
      Boolean(editingPectId) &&
      (!reportStatus || AUTOSAVE_EDITABLE.includes(reportStatus)) &&
      Boolean(reportNumber.trim()) && Boolean(clientId) && Boolean(plantId),
    snapshot: autosaveSnapshot,
    save: () => saveHeader({ silent: true }).then((savedId) => Boolean(savedId)),
    storageKey: editingPectId ? `aruntech:autosave:pect:${editingPectId}` : null,
    debounceMs: 1200,
  });

  // ── per-table save: persist the current form without navigating ──
  const [savingTable, setSavingTable] = useState<string | null>(null);
  async function saveTableNow(table: string) {
    setSavingTable(table);
    try {
      const id = await saveHeader({ silent: true });
      if (id) toast.success("Saved");
    } finally {
      setSavingTable(null);
    }
  }

  // ── uploads ──
  async function uploadOne(category: string, file: File, reportId: string, replacePhotoId?: string): Promise<void> {
    const problem = validateUploadFile(file);
    if (problem) { toast.error(problem); return; }
    try {
      const fd = new FormData();
      fd.append("file", file);
      fd.append("caption", "");
      fd.append("category", category);
      if (replacePhotoId) fd.append("replacePhotoId", replacePhotoId);
      const token = typeof window !== "undefined" ? window.localStorage.getItem("ira_session_token") : null;
      const res = await fetch(`/api/pect/${reportId}/photos`, {
        method: "POST",
        body: fd,
        credentials: "include",
        headers: token ? { Authorization: `Bearer ${token}` } : {},
      });
      if (!res.ok) {
        const body = await res.json().catch(() => ({}));
        throw new Error(body?.error ?? "Upload failed");
      }
      const photo = await res.json();
      setPhotos((ps) => {
        const pool = ps[category] ?? [];
        return {
          ...ps,
          [category]: replacePhotoId
            ? pool.map((p) => p.id === replacePhotoId
                ? { id: photo.id, fileName: photo.fileName, category, caption: photo.caption ?? "" }
                : p)
            : [...pool, { id: photo.id, fileName: photo.fileName, category, caption: photo.caption ?? "" }],
        };
      });
    } catch (e) {
      toast.error((e as Error).message ?? "Upload failed");
    }
  }

  async function deletePhoto(category: string, photoId: string) {
    if (!editingPectId) {
      pendingUploads.current = pendingUploads.current.filter((u) => !(u.category === category && u.file.name === photoId));
      setPhotos((ps) => ({ ...ps, [category]: (ps[category] ?? []).filter((p) => p.id !== photoId) }));
      return;
    }
    try {
      await apiFetch(`/api/pect/${editingPectId}/photos/${photoId}`, { method: "DELETE" });
      setPhotos((ps) => ({ ...ps, [category]: (ps[category] ?? []).filter((p) => p.id !== photoId) }));
    } catch (e) {
      toast.error((e as Error).message ?? "Delete failed");
    }
  }

  function handleFiles(category: string, files: FileList | File[]) {
    const list = Array.from(files);
    for (const f of list) {
      const problem = validateUploadFile(f);
      if (problem) { toast.error(`${f.name}: ${problem}`); continue; }
      if (editingPectId) void uploadOne(category, f, editingPectId);
      else {
        pendingUploads.current.push({ category, file: f });
        // A temporary row shows the queued upload until the first save.
        setPhotos((ps) => ({
          ...ps,
          [category]: [...(ps[category] ?? []), { id: `pending-${f.name}-${f.size}`, fileName: f.name, category, caption: "" }],
        }));
      }
    }
  }

  async function replacePhoto(category: string, photoId: string, file: File) {
    if (!editingPectId) { toast.error("Save the report first, then replace images"); return; }
    await uploadOne(category, file, editingPectId, photoId);
  }

  // ── results table ──
  function updateResult(rowId: string, patch: Partial<PectResultRow>) {
    setForm((f) => ({
      ...f,
      results: f.results.map((r) => (r.id === rowId ? { ...r, ...patch } : r)),
    }));
  }
  function addResultRow(afterRowId?: string) {
    setForm((f) => {
      const row = newPectResultRow();
      if (!afterRowId) return { ...f, results: [...f.results, row] };
      const idx = f.results.findIndex((r) => r.id === afterRowId);
      const next = [...f.results];
      next.splice(idx + 1, 0, row);
      return { ...f, results: next };
    });
  }
  function removeResultRow(rowId: string) {
    setForm((f) => {
      const rows = f.results.filter((r) => r.id !== rowId);
      return { ...f, results: rows.length > 0 ? rows : [newPectResultRow()] };
    });
  }

  // ── hidden sections (display-only removal + restore) ──
  function hideSection(key: string) {
    setForm((f) => ({ ...f, hiddenSections: [...f.hiddenSections, key] }));
  }
  function restoreSection(key: string) {
    setForm((f) => ({ ...f, hiddenSections: f.hiddenSections.filter((k) => k !== key) }));
  }

  // ── review navigation ──
  async function openReview() {
    const id = await saveHeader();
    if (!id) return;
    await refresh();
    openPectReport(id);
    setView("pect-report-detail");
  }

  const statusEditable = !reportStatus || ["Draft", "Returned for Revision", "Changes Pending Review"].includes(reportStatus);
  const readOnly = !statusEditable && !isAdmin;

  if (loading) {
    return (
      <div className="flex h-64 items-center justify-center">
        <Loader2 className="h-8 w-8 animate-spin text-muted-foreground" />
      </div>
    );
  }

  // ── STEP RENDERERS ──
  const renderStep1 = () => (
    <div className="space-y-4">
      <Card>
        <CardContent className="grid gap-4 pt-6 sm:grid-cols-2 lg:grid-cols-3">
          <Field label="Report Number *">
            <Input value={reportNumber} onChange={(e) => setReportNumber(e.target.value.toUpperCase())} placeholder="PECT-001" />
          </Field>
          <Field label="Client *">
            <Select value={clientId} onValueChange={onClientChange}>
              <SelectTrigger><SelectValue placeholder="Select client" /></SelectTrigger>
              <SelectContent>
                {selectableClients.map((c) => (
                  <SelectItem key={c.id} value={c.id}>{c.name}</SelectItem>
                ))}
              </SelectContent>
            </Select>
          </Field>
          <Field label="Plant / Location *">
            <Select value={plantId} onValueChange={onPlantChange}>
              <SelectTrigger><SelectValue placeholder="Select plant" /></SelectTrigger>
              <SelectContent>
                {plantsForClient.map((p) => (
                  <SelectItem key={p.id} value={p.id}>{p.name}</SelectItem>
                ))}
              </SelectContent>
            </Select>
          </Field>
          <Field label="Inspection Location">
            <Input value={location} onChange={(e) => setLocation(e.target.value)} placeholder="Location / site" />
          </Field>
          <Field label="Date of Inspection">
            <Input type="date" value={inspectionDate} onChange={(e) => setInspectionDate(e.target.value)} />
          </Field>
          <Field label="Inspector Name">
            <Input value={inspectorName} onChange={(e) => setInspectorName(e.target.value)} placeholder="Inspector name" />
          </Field>
        </CardContent>
      </Card>

      {/* ── Sign-off — name / designation / date + signature scan upload ── */}
      <Card>
        <CardContent className="pt-6">
          <div className="grid gap-4 sm:grid-cols-3">
            {([
              ["signPrepared", "Inspected By", "SIGN_PREPARED", "NDT Level II"],
              ["signReviewed", "Reviewed By", "SIGN_REVIEWED", "ASNT NDT Level 3"],
              ["signApproved", "Approved By", "SIGN_APPROVED", "General Manager"],
            ] as const).map(([key, label, category, fallback]) => {
              const sig = form[key];
              const scan = (photos[category] ?? [])[0];
              return (
                <div key={key} className="space-y-2 rounded-md border p-3">
                  <Label className="text-sm font-semibold">{label}</Label>
                  <Input
                    value={sig.name}
                    onChange={(e) => updateForm({ [key]: { ...sig, name: e.target.value } } as Partial<PectFormState>)}
                    placeholder="Name"
                  />
                  <Input
                    value={sig.designation}
                    onChange={(e) => updateForm({ [key]: { ...sig, designation: e.target.value } } as Partial<PectFormState>)}
                    placeholder={fallback}
                  />
                  <Input
                    type="date"
                    value={sig.date}
                    onChange={(e) => updateForm({ [key]: { ...sig, date: e.target.value } } as Partial<PectFormState>)}
                  />
                  {scan ? (
                    <div className="flex items-center gap-2">
                      <div className="h-12 w-24 overflow-hidden rounded border bg-white">
                        <AuthImage
                          src={editingPectId ? `/api/pect/${editingPectId}/photos/${scan.id}` : ""}
                          alt="signature"
                          className="h-full w-full object-contain"
                        />
                      </div>
                      <Button size="sm" variant="outline" onClick={() => deletePhoto(category, scan.id)}>Remove</Button>
                    </div>
                  ) : (
                    <label className="inline-flex cursor-pointer items-center rounded border bg-background px-2 py-1 text-xs hover:bg-muted">
                      <input
                        type="file"
                        accept="image/jpeg,image/png,image/webp,image/gif"
                        className="hidden"
                        onChange={(e) => {
                          const f = e.target.files?.[0];
                          if (f) handleFiles(category, [f]);
                          e.currentTarget.value = "";
                        }}
                      />
                      Upload signature scan
                    </label>
                  )}
                </div>
              );
            })}
          </div>
        </CardContent>
      </Card>
    </div>
  );

  const renderStep2 = () => (
    <div className="space-y-4">
      {/* ── Equipment Technical Data ── */}
      {form.hiddenSections.includes("equipment") ? null : (
        <Card>
          <CardHeader className="flex-row items-center justify-between space-y-0 pb-2">
            <CardTitle className="text-base">Equipment Technical Data</CardTitle>
            <RemoveSectionButton onClick={() => hideSection("equipment")} label="Equipment Technical Data" />
          </CardHeader>
          <CardContent className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
            <Field label="Unit / Area"><Input value={form.unitName} onChange={(e) => updateForm({ unitName: e.target.value })} /></Field>
            <Field label="Equipment Name"><Input value={form.equipmentName} onChange={(e) => updateForm({ equipmentName: e.target.value })} /></Field>
            <Field label="Equipment ID No."><Input value={form.equipmentIdNo} onChange={(e) => updateForm({ equipmentIdNo: e.target.value })} /></Field>
            <Field label="Drawing Number"><Input value={form.drawingNumber} onChange={(e) => updateForm({ drawingNumber: e.target.value })} /></Field>
            <Field label="Material of Construction"><MocSelect value={form.materialOfConstruction} onChange={(v) => updateForm({ materialOfConstruction: v })} /></Field>
            <Field label="Insulation Type"><Input value={form.insulationType} onChange={(e) => updateForm({ insulationType: e.target.value })} placeholder="e.g. Mineral wool + cladding" /></Field>
            <Field label="Outer Diameter (mm)"><Input value={form.outerDiameter} onChange={(e) => updateForm({ outerDiameter: e.target.value })} /></Field>
            <Field label="Service Medium"><Input value={form.serviceMedium} onChange={(e) => updateForm({ serviceMedium: e.target.value })} /></Field>
            <Field label="Nominal Thickness (mm)"><Input value={form.nominalThickness} onChange={(e) => updateForm({ nominalThickness: e.target.value })} /></Field>
            <Field label="Design Temperature"><Input value={form.designTemperature} onChange={(e) => updateForm({ designTemperature: e.target.value })} /></Field>
            <Field label="Design Pressure"><Input value={form.designPressure} onChange={(e) => updateForm({ designPressure: e.target.value })} /></Field>
            <Field label="Operating Temperature"><Input value={form.operatingTemperature} onChange={(e) => updateForm({ operatingTemperature: e.target.value })} /></Field>
            <Field label="Operating Pressure"><Input value={form.operatingPressure} onChange={(e) => updateForm({ operatingPressure: e.target.value })} /></Field>
          </CardContent>
        </Card>
      )}

      {/* ── Reference Standard & Scope ── */}
      {form.hiddenSections.includes("standard") ? null : (
        <Card>
          <CardHeader className="flex-row items-center justify-between space-y-0 pb-2">
            <CardTitle className="text-base">Reference Standard &amp; Scope of Inspection</CardTitle>
            <RemoveSectionButton onClick={() => hideSection("standard")} label="Reference Standard & Scope of Inspection" />
          </CardHeader>
          <CardContent className="grid gap-4 sm:grid-cols-2">
            <Field label="Applicable Standard"><Input value={form.applicableStandard} onChange={(e) => updateForm({ applicableStandard: e.target.value })} placeholder="e.g. ASTM E3052 / ISO 27187" /></Field>
            <Field label="Standard Edition"><Input value={form.standardEdition} onChange={(e) => updateForm({ standardEdition: e.target.value })} /></Field>
            <div className="sm:col-span-2">
              <Field label="Scope of Inspection">
                <Textarea rows={4} value={form.scopeOfInspection} onChange={(e) => updateForm({ scopeOfInspection: e.target.value })} placeholder="Scope of the pulsed eddy current inspection…" />
              </Field>
            </div>
          </CardContent>
        </Card>
      )}

      {/* ── PECT Testing Parameters ── */}
      {form.hiddenSections.includes("parameters") ? null : (
        <Card>
          <CardHeader className="flex-row items-center justify-between space-y-0 pb-2">
            <CardTitle className="text-base">PECT Testing Parameters</CardTitle>
            <RemoveSectionButton onClick={() => hideSection("parameters")} label="PECT Testing Parameters" />
          </CardHeader>
          <CardContent className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
            <Field label="Instrument Model"><Input value={form.instrumentModel} onChange={(e) => updateForm({ instrumentModel: e.target.value })} /></Field>
            <Field label="Instrument Serial No."><Input value={form.instrumentSerialNo} onChange={(e) => updateForm({ instrumentSerialNo: e.target.value })} /></Field>
            <Field label="Probe Type"><Input value={form.probeType} onChange={(e) => updateForm({ probeType: e.target.value })} /></Field>
            <Field label="Probe Size"><Input value={form.probeSize} onChange={(e) => updateForm({ probeSize: e.target.value })} /></Field>
            <Field label="Frequency Range"><Input value={form.frequencyRange} onChange={(e) => updateForm({ frequencyRange: e.target.value })} /></Field>
            <Field label="Scan Pattern"><Input value={form.scanPattern} onChange={(e) => updateForm({ scanPattern: e.target.value })} placeholder="e.g. Manual grid scan" /></Field>
            <Field label="Scan Grid Size"><Input value={form.gridSize} onChange={(e) => updateForm({ gridSize: e.target.value })} placeholder="e.g. 20 × 20 mm" /></Field>
            <Field label="Lift-off Range (mm)"><Input value={form.liftOffRange} onChange={(e) => updateForm({ liftOffRange: e.target.value })} /></Field>
            <Field label="Calibration Standard"><Input value={form.calibrationStandard} onChange={(e) => updateForm({ calibrationStandard: e.target.value })} /></Field>
            <Field label="Calibration Block Ref."><Input value={form.calibrationBlockRef} onChange={(e) => updateForm({ calibrationBlockRef: e.target.value })} /></Field>
            <Field label="Calibration Due Date"><Input type="date" value={form.calibrationDueDate} onChange={(e) => updateForm({ calibrationDueDate: e.target.value })} /></Field>
          </CardContent>
        </Card>
      )}

      {/* ── Hidden-section restore chips ── */}
      {form.hiddenSections.length > 0 && (
        <div className="flex flex-wrap items-center gap-2 rounded-md border border-dashed px-3 py-2">
          <span className="text-xs text-muted-foreground">Removed sections:</span>
          {form.hiddenSections.map((k) => (
            <Button key={k} size="sm" variant="outline" className="h-7" onClick={() => restoreSection(k)}>
              Restore {PECT_SECTION_LABELS[k] ?? k}
            </Button>
          ))}
        </div>
      )}
    </div>
  );

  const renderStep3 = () => (
    <div className="space-y-4">
      <Card>
        <CardHeader className="flex-row items-center justify-between space-y-0 pb-2">
          <CardTitle className="text-base">PECT Results</CardTitle>
          <div className="flex items-center gap-2">
            {report && (
              <Button size="sm" variant="outline" onClick={() => void saveTableNow("results")} disabled={savingTable === "results"}>
                {savingTable === "results" ? <Loader2 className="mr-2 h-4 w-4 animate-spin" /> : null} Save
              </Button>
            )}
            <RemoveSectionButton onClick={() => hideSection("results")} label="PECT Results" />
          </div>
        </CardHeader>
        <CardContent className="overflow-x-auto">
          <table className="w-full min-w-[980px] border-collapse text-sm">
            <thead>
              <tr className="bg-muted/60">
                <th className="w-12 border px-2 py-2 text-center">S. No.</th>
                <th className="border px-2 py-2">Location</th>
                <th className="border px-2 py-2">Component / Item</th>
                <th className="w-24 border px-2 py-2">Grid Size (mm)</th>
                <th className="w-28 border px-2 py-2">Nominal Thk (mm)</th>
                <th className="w-28 border px-2 py-2">PECT Reading (mm)</th>
                <th className="w-28 border px-2 py-2">Min. Remaining Thk (mm)</th>
                <th className="w-24 border px-2 py-2">Lift-off (mm)</th>
                <th className="border px-2 py-2">Remark</th>
                <th className="w-14 border px-2 py-2 text-center">−</th>
              </tr>
            </thead>
            <tbody>
              {form.results.map((r, ri) => (
                <tr key={r.id} className="bg-white">
                  <td className="border px-2 py-1 text-center text-zinc-500">{ri + 1}</td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0" value={r.location} onChange={(e) => updateResult(r.id, { location: e.target.value })} /></td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0" value={r.component} onChange={(e) => updateResult(r.id, { component: e.target.value })} /></td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0 text-center" value={r.gridSize} onChange={(e) => updateResult(r.id, { gridSize: e.target.value })} /></td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0 text-center" value={r.nominalThk} onChange={(e) => updateResult(r.id, { nominalThk: e.target.value })} /></td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0 text-center" value={r.pectReading} onChange={(e) => updateResult(r.id, { pectReading: e.target.value })} /></td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0 text-center" value={r.minRemaining} onChange={(e) => updateResult(r.id, { minRemaining: e.target.value })} /></td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0 text-center" value={r.liftOff} onChange={(e) => updateResult(r.id, { liftOff: e.target.value })} /></td>
                  <td className="border p-0"><Input className="h-8 rounded-none border-0" value={r.remark} onChange={(e) => updateResult(r.id, { remark: e.target.value })} /></td>
                  <td className="border p-0 text-center">
                    <Button size="sm" variant="ghost" className="h-7 w-7 p-0 text-zinc-400 hover:bg-red-50 hover:text-red-600" title="Remove row" onClick={() => removeResultRow(r.id)}>
                      <Trash2 className="h-3.5 w-3.5" />
                    </Button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="mt-2 flex items-center gap-2">
            <Button size="sm" variant="outline" onClick={() => addResultRow()}>
              <Plus className="mr-1 h-4 w-4" /> Add Row
            </Button>
            <span className="text-xs text-muted-foreground">Serial numbers renumber automatically.</span>
          </div>
        </CardContent>
      </Card>
      {form.hiddenSections.includes("results") && (
        <Button size="sm" variant="outline" onClick={() => restoreSection("results")}>Restore PECT Results section</Button>
      )}
    </div>
  );

  const renderStep4 = () => (
    <div className="space-y-4">
      {/* ── Observations & Summary ── */}
      {form.hiddenSections.includes("observations") ? null : (
        <Card>
          <CardHeader className="flex-row items-center justify-between space-y-0 pb-2">
            <CardTitle className="text-base">Observations &amp; Summary</CardTitle>
            <RemoveSectionButton onClick={() => hideSection("observations")} label="Observations & Summary" />
          </CardHeader>
          <CardContent>
            <Textarea rows={5} value={form.observations} onChange={(e) => updateForm({ observations: e.target.value })} placeholder="Observations and summary of the PECT inspection…" />
          </CardContent>
        </Card>
      )}

      {/* ── Conclusion & Recommendation ── */}
      {form.hiddenSections.includes("conclusion") ? null : (
        <Card>
          <CardHeader className="flex-row items-center justify-between space-y-0 pb-2">
            <CardTitle className="text-base">Conclusion &amp; Recommendation</CardTitle>
            <RemoveSectionButton onClick={() => hideSection("conclusion")} label="Conclusion & Recommendation" />
          </CardHeader>
          <CardContent className="space-y-3">
            <Field label="Conclusion">
              <Textarea rows={4} value={form.conclusion} onChange={(e) => updateForm({ conclusion: e.target.value })} placeholder="Conclusion of the inspection…" />
            </Field>
            <Field label="Recommendation">
              <Textarea rows={3} value={form.recommendation} onChange={(e) => updateForm({ recommendation: e.target.value })} placeholder="Recommendations / follow-up actions…" />
            </Field>
          </CardContent>
        </Card>
      )}

      {/* ── Inspection photographs + calibration certificates ── */}
      <Card>
        <CardContent className="space-y-6 pt-6">
          <PectImagePoolSection
            title="Inspection Photographs"
            description="Photographs appear in the review screen and the generated PDF / Word report."
            itemNoun="photographs"
            figureWord="Photo"
            photos={photos.PHOTO ?? []}
            reportId={editingPectId}
            onFiles={(files) => handleFiles("PHOTO", files)}
            onRemove={(id) => deletePhoto("PHOTO", id)}
            onReplace={(id, file) => replacePhoto("PHOTO", id, file)}
            onCaption={(id, caption) => setPhotos((ps) => ({
              ...ps,
              PHOTO: (ps.PHOTO ?? []).map((p) => (p.id === id ? { ...p, caption } : p)),
            }))}
          />
          <PectImagePoolSection
            title="Calibration Certificates"
            description="Instrument calibration certificate scans — each prints full-width in the report."
            itemNoun="certificates"
            figureWord="Certificate"
            photos={photos.CERTIFICATE ?? []}
            reportId={editingPectId}
            onFiles={(files) => handleFiles("CERTIFICATE", files)}
            onRemove={(id) => deletePhoto("CERTIFICATE", id)}
            onReplace={(id, file) => replacePhoto("CERTIFICATE", id, file)}
            onCaption={(id, caption) => setPhotos((ps) => ({
              ...ps,
              CERTIFICATE: (ps.CERTIFICATE ?? []).map((p) => (p.id === id ? { ...p, caption } : p)),
            }))}
          />
        </CardContent>
      </Card>
    </div>
  );

  return (
    <div className="mx-auto max-w-6xl space-y-4 p-4">
      {/* ── top banner — logos + title ── */}
      <div className="flex items-center gap-4 rounded-md border bg-white p-4">
        <div className="flex h-14 w-28 items-center justify-center overflow-hidden rounded border bg-muted/30">
          <AuthImage src="/api/settings/service-logo" alt="ArunTech" className="max-h-full max-w-full object-contain p-1" />
        </div>
        <div className="flex-1 text-center">
          <p className="text-lg font-bold tracking-tight text-[#0072bc]">ARUN TECH INDUSTRIAL SERVICES PVT LTD</p>
          <p className="text-sm font-semibold text-zinc-700">Pulsed Eddy Current (PECT) Inspection Report</p>
        </div>
        <div className="flex h-14 w-28 items-center justify-center overflow-hidden rounded border bg-muted/30">
          {clientId ? (
            <AuthImage
              src={resolveClientLogo(clients.find((c) => c.id === clientId)?.name ?? "")
                ? `/client-logos/${resolveClientLogo(clients.find((c) => c.id === clientId)?.name ?? "")}`
                : `/api/clients/${clientId}/logo`}
              alt="Client"
              className="max-h-full max-w-full object-contain p-1"
            />
          ) : (
            <span className="text-[10px] text-zinc-400">Client Logo</span>
          )}
        </div>
      </div>

      {error && (
        <div className="rounded-md border border-red-300 bg-red-50 px-4 py-3 text-sm text-red-800">{error}</div>
      )}

      {/* ── steps ── */}
      <div className="flex items-center justify-between">
        <ClickableSteps
          steps={PECT_STEPS.map((label, i) => ({ num: i + 1, label }))}
          step={step}
          onSelect={(s) => setStep(s)}
        />
        <div className="flex items-center gap-3">
          {reportStatus && (
            <span className="rounded-full border bg-white px-3 py-1 text-xs font-medium text-zinc-600">{reportStatus}</span>
          )}
          <AutosaveStatus status={autosave.status} />
        </div>
      </div>

      <p className="text-right text-xs text-muted-foreground">Step {step} of {PECT_STEPS.length}</p>

      {step === 1 && renderStep1()}
      {step === 2 && renderStep2()}
      {step === 3 && renderStep3()}
      {step === 4 && renderStep4()}

      {/* ── step navigation ── */}
      <div className="flex items-center justify-between pt-2">
        <Button variant="outline" onClick={() => setStep((s) => Math.max(1, s - 1))} disabled={step === 1}>
          <ArrowLeft className="mr-2 h-4 w-4" /> Previous
        </Button>
        {step < PECT_STEPS.length ? (
          <Button onClick={() => setStep((s) => Math.min(PECT_STEPS.length, s + 1))}>
            Next <ArrowRight className="ml-2 h-4 w-4" />
          </Button>
        ) : (
          <div />
        )}
      </div>

      {/* ── the standard bottom action bar on the final step ── */}
      {step === PECT_STEPS.length && (
        <ReportBottomActions
          saving={saving}
          isEdit={Boolean(editingPectId)}
          onUpdate={() => void saveTableNow("bottom")}
          onSaveDraft={async () => {
            const id = await saveHeader();
            if (id) {
              await refresh();
              toast.success("Draft saved");
              goToMyDashboard();
            }
          }}
          onOpenPreview={openReview}
          onReview={async () => {
            const id = await saveHeader();
            if (id) {
              await refresh();
              openPectReport(id);
              setView("pect-report-detail");
            }
          }}
          leftSlot={
            <span className="text-xs text-muted-foreground">
              {readOnly ? "This report is in an approval workflow state." : "All steps save automatically; use Open Preview to review the report."}
            </span>
          }
        />
      )}
    </div>
  );
}
