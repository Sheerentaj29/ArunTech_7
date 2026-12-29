"use client";

// ─── PMI Report (Positive Material Identification) — report editor ───
// COMPLETE REBUILD #2 (client request: remove the previous PMI report
// implementation entirely and build the new paged PMI workflow in the same
// place). The editor mirrors the final exported PDF page by page:
//
//   PAGE 1 — the STANDARD report header shared by the existing reports
//     (Piping UT / Vessel UT / Tank RLA): ArunTech logo LEFT, client logo
//     RIGHT, company name + report title centred — the same header design,
//     typography, alignment and logo placement the other reports use —
//     followed by the report information grid and a clearly visible
//     NEXT PAGE button.
//
//   PAGE 2 — the PMI Alloy Content table with the reference-image column
//     arrangement: Sl. No. | Job No. | Alloy Content (%) spanning the
//     individual element columns Cr Ni Mo Mn Fe V Cu Co and the Alloy
//     identification column. Above the table: Upload Excel (header-name
//     mapping into the existing editable table), Add Row, and the restore
//     chips for removed columns. Below it: the sign-off block.
//
// Column controls: every alloy ELEMENT column header carries a small × —
// removing it removes the heading and the cells from every row and the
// remaining columns re-distribute the width (no gaps). Sl. No. and Job No.
// are permanent; Alloy stays available. Restoring a removed column brings
// its previously typed values back untouched.
//
// Rows: add below / delete, automatic serial renumbering, decimal readings
// typed manually — nothing is prefilled with fabricated values.
//
// All functionality preserved: record strip, autosave with crash backup,
// save / draft, and "Open Preview & Review" showing the ACTUAL exported
// PDF (pdf.js). Navigating between the pages never loses entered data —
// both pages render from the same live state.
import { AuthImage } from "@/components/auth-image";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowLeft,
  ArrowRight,
  Loader2,
  Minus,
  Plus,
  FileUp,
  X,
} from "lucide-react";
import { toast } from "sonner";
import { useAutosave, readAutosaveBackup } from "@/hooks/use-autosave";
import { AutosaveStatus } from "@/components/autosave-status";
import { ReportBottomActions } from "@/components/report-bottom-actions";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { useAppStore } from "@/lib/store";
import { apiFetch } from "@/lib/api-client";
import {
  defaultPmiFormState,
  normalizePmiFormState,
  newPmiGroup,
  newPmiRow,
  newPmiRowId,
  pmiGroupElements,
  isPmiLocationGroup,
  PMI_GROUP_LABELS,
  PMI_EXTRA_COLUMN_LABELS,
  type PmiFormState,
  type PmiGroup,
  type PmiGroupKey,
  type PmiHideableColumn,
  type PmiRow,
} from "@/lib/pmi-form";
import {
  importPmiExcelFile,
  PmiExcelError,
  type PmiExcelSummary,
} from "@/lib/pmi-excel";
// The report title source — the SAME constants the other reports' headers
// render from.
import {
  reportTitleFor,
} from "@/lib/report-frontpage";
// Metro report branding — the PMI final report header follows the Metro
// report's structure (company name + address above the report title).
import { METRO_COMPANY_NAME, METRO_COMPANY_ADDRESS } from "@/lib/metro-form";

const PMI_REPORT_TITLE = reportTitleFor("PMI");
const INSPECTED_ORG = "Arun Tech Industrial Services Pvt. Ltd.";

// ── Report-header form field wrapper — label above a normal input box,
//    the multi-column form-filling layout the client requested. ──
// MODULE SCOPE ON PURPOSE (the single-character typing fix): a component
// defined INSIDE the render body gets a new type on every keystroke, so
// React unmounts/remounts its subtree and every input loses focus after ONE
// character. A module-scope component keeps a stable identity — typing,
// Backspace, selection and paste all run continuously.
function HeaderField({ label, children }: { label: string; children: React.ReactNode }) {
  return (
    <div className="space-y-1.5">
      <label className="block text-xs font-semibold text-zinc-600">{label}</label>
      {children}
    </div>
  );
}

// ── THE REPORT HEADER — the Metro report's branding structure (client
//    request): ArunTech logo LEFT spanning the company-name / address /
//    title rows, the company name and its address stacked to the right of
//    the logo and the PMI report title below them. ONLY the ArunTech
//    company logo is shown — no client logo box — and there is no
//    standalone "PMI" line: the full report title is the single heading.
//    Module scope for the same stable-identity reason as HeaderField. ──
function ReportHeader() {
  return (
    <div className="border border-[#555555]" style={{ display: "flex" }}>
      <div
        className="flex shrink-0 items-center justify-center border-r border-[#555555] bg-white"
        style={{ width: "110pt", minHeight: "62pt" }}
      >
        <AuthImage
          src="/api/settings/service-logo"
          alt="Arun Tech Logo"
          className="max-w-[90%] max-h-[88%] w-auto h-auto object-contain"
        />
      </div>
      <div className="min-w-0 flex-1">
        <div
          className="border-b border-[#555555] px-3 font-bold text-black"
          style={{ fontSize: "11pt", lineHeight: 1.3, paddingTop: "4pt", paddingBottom: "4pt" }}
        >
          {METRO_COMPANY_NAME}
        </div>
        <div
          className="border-b border-[#555555] px-3 text-black"
          style={{ fontSize: "10pt", lineHeight: 1.3, paddingTop: "3pt", paddingBottom: "3pt" }}
        >
          {METRO_COMPANY_ADDRESS}
        </div>
        <div
          className="px-3 font-bold text-black"
          style={{ fontSize: "10.5pt", lineHeight: 1.3, paddingTop: "4pt", paddingBottom: "4pt" }}
        >
          {PMI_REPORT_TITLE}
        </div>
      </div>
    </div>
  );
}

interface ClientOption {
  id: string;
  name: string;
  metro?: boolean;
  logoPath?: string | null;
  plants: Array<{ id: string; name: string; location?: string | null }>;
}

interface PmiReportRecord {
  id: string;
  reportNumber: string;
  reportType: string;
  updatedAt?: string;
  status: string;
  revisionNumber: number;
  inspectionDate: string;
  inspectorName: string;
  location?: string | null;
  formState: string | null;
  clientId: string;
  plantId?: string | null;
  client?: { id: string; name: string; address?: string | null };
}

export function PmiReportFormView() {
  const {
    selectedPmiReportId,
    editingPmiReportId,
    setEditingPmiReportId,
    goToMyDashboard,
    setView,
    openPmiReport,
  } = useAppStore();
  const editingId = editingPmiReportId ?? null;
  const isEdit = Boolean(editingId);

  const [page, setPage] = useState<1 | 2>(1);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [saving, setSaving] = useState(false);
  const [report, setReport] = useState<PmiReportRecord | null>(null);
  const [reportStatus, setReportStatus] = useState<string | null>(null);

  // ── record-level fields ──
  const [reportNumber, setReportNumber] = useState("");
  const [clientId, setClientId] = useState("");
  const [plantId, setPlantId] = useState("");
  const [location, setLocation] = useState("");
  const [inspectionDate, setInspectionDate] = useState("");
  const [inspectorName, setInspectorName] = useState("");

  // ── the editor state ──
  const [form, setForm] = useState<PmiFormState>(defaultPmiFormState());

  // ── Excel import state ──
  const excelInputRef = useRef<HTMLInputElement>(null);
  const [excelBusy, setExcelBusy] = useState(false);
  const [excelSummary, setExcelSummary] = useState<PmiExcelSummary | null>(null);
  const [excelError, setExcelError] = useState("");

  const [clients, setClients] = useState<ClientOption[]>([]);
  useEffect(() => {
    void (async () => {
      try {
        const res = await apiFetch<{ items: ClientOption[] }>("/api/clients");
        setClients(res.items ?? []);
      } catch { /* dropdown stays empty */ }
    })();
  }, []);

  const plantsForClient = useMemo(
    () => clients.find((c) => c.id === clientId)?.plants ?? [],
    [clients, clientId],
  );
  const selectedClient = useMemo(
    () => clients.find((c) => c.id === clientId) ?? null,
    [clients, clientId],
  );

  function onClientChange(nextClientId: string) {
    const c = clients.find((cl) => cl.id === nextClientId);
    setClientId(nextClientId);
    const firstPlant = c?.plants[0];
    setPlantId(firstPlant?.id ?? "");
    setLocation(firstPlant?.location ?? "");
    // Seed the customer details from the client master ONCE per selection —
    // the fields stay fully editable afterwards.
    setForm((f) => ({
      ...f,
      customerName: f.customerName.trim() !== "" ? f.customerName : (c?.name ?? ""),
    }));
  }

  function onPlantChange(nextPlantId: string) {
    setPlantId(nextPlantId);
    const p = plantsForClient.find((pl) => pl.id === nextPlantId);
    setLocation(p?.location ?? "");
  }

  const updateForm = useCallback((patch: Partial<PmiFormState>) => {
    setForm((f) => ({ ...f, ...patch }));
  }, []);

  // ── Group-aware row handlers — every alloy group is an INDEPENDENT table
  //    with its own rows, Add / Delete controls and removable columns. ──
  const updateRow = useCallback((groupKey: PmiGroupKey, rowId: string, patch: Partial<PmiRow>) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) => (g.key !== groupKey ? g : {
        ...g,
        rows: g.rows.map((r) => (r.id === rowId ? { ...r, ...patch } : r)),
      })),
    }));
  }, []);

  /** One element reading of one row — values stay keyed by element so a
      removed + restored column brings its typed values back. */
  const updateRowValue = useCallback((groupKey: PmiGroupKey, rowId: string, element: string, value: string) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) => (g.key !== groupKey ? g : {
        ...g,
        rows: g.rows.map((r) => (r.id === rowId ? { ...r, values: { ...r.values, [element]: value } } : r)),
      })),
    }));
  }, []);

  const addRow = useCallback((groupKey: PmiGroupKey, afterRowId?: string) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) => {
        if (g.key !== groupKey) return g;
        const row = newPmiRow();
        if (!afterRowId) return { ...g, rows: [...g.rows, row] };
        const rows = [...g.rows];
        const i = rows.findIndex((r) => r.id === afterRowId);
        rows.splice(i >= 0 ? i + 1 : rows.length, 0, row);
        return { ...g, rows };
      }),
    }));
  }, []);

  const removeRow = useCallback((groupKey: PmiGroupKey, rowId: string) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) => (g.key !== groupKey ? g : { ...g, rows: g.rows.filter((r) => r.id !== rowId) })),
    }));
  }, []);

  /** Remove one element column of ONE group — the heading and the cells
      leave that group's table and the remaining columns re-distribute the
      freed width; the stored values are kept (restoring the column brings
      them back untouched). */
  const removeColumn = useCallback((groupKey: PmiGroupKey, element: string) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) => (g.key !== groupKey ? g : { ...g, activeElements: g.activeElements.filter((e) => e !== element) })),
    }));
  }, []);

  /** Restore a previously removed element column — same reference print
      position, values re-appear untouched. */
  const restoreColumn = useCallback((groupKey: PmiGroupKey, element: string) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) => {
        if (g.key !== groupKey || g.activeElements.includes(element)) return g;
        const next = pmiGroupElements(groupKey).filter((e) => e === element || g.activeElements.includes(e));
        return { ...g, activeElements: next };
      }),
    }));
  }, []);

  // ── REBUILD #4: per-table Location, hidden non-element columns and the
  //    Add Table control. ──
  const updateGroupLocation = useCallback((groupKey: PmiGroupKey, value: string) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) => (g.key !== groupKey ? g : { ...g, location: value })),
    }));
  }, []);

  /** Add Table — appends one INDEPENDENT location-based table (own empty
      Location box, exactly one header, one empty data row). Existing
      tables and their data are untouched. */
  const addTable = useCallback(() => {
    setForm((f) => ({ ...f, groups: [...f.groups, newPmiGroup()] }));
  }, []);

  /** × on the Heat Number / Description column header — hides the column
      from this table only (display-only; the stored values are kept). */
  const removeExtraColumn = useCallback((groupKey: PmiGroupKey, column: PmiHideableColumn) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) =>
        g.key !== groupKey || g.hiddenColumns.includes(column)
          ? g
          : { ...g, hiddenColumns: [...g.hiddenColumns, column] },
      ),
    }));
  }, []);

  /** Restore a hidden Heat Number / Description column — values re-appear
      untouched. */
  const restoreExtraColumn = useCallback((groupKey: PmiGroupKey, column: PmiHideableColumn) => {
    setForm((f) => ({
      ...f,
      groups: f.groups.map((g) =>
        g.key !== groupKey ? g : { ...g, hiddenColumns: g.hiddenColumns.filter((c) => c !== column) },
      ),
    }));
  }, []);

  // ── Excel import — parse on choose, then REPLACE only on confirmation.
  //     The target group is chosen beside the upload button (Work Shop by
  //     default); the importer maps bearing sheets (Sn / Sb / Pb) as well. ──
  const [excelTargetGroup, setExcelTargetGroup] = useState<PmiGroupKey>("workshop");
  async function onExcelFileChosen(file: File | undefined) {
    if (!file) return;
    setExcelError("");
    setExcelSummary(null);
    setExcelBusy(true);
    try {
      const targetGroup = form.groups.find((g) => g.key === excelTargetGroup);
      const summary = await importPmiExcelFile(file, targetGroup?.activeElements ?? []);
      setExcelSummary(summary);
    } catch (e) {
      const msg =
        e instanceof PmiExcelError
          ? e.message
          : "The Excel file could not be imported — please check the sheet and try again.";
      setExcelError(msg);
      toast.error(msg);
    } finally {
      setExcelBusy(false);
      // Allow choosing the SAME file again (input value is not reset by
      // React when the user re-picks it to replace the previous import).
      if (excelInputRef.current) excelInputRef.current.value = "";
    }
  }

  /** Human label of a group for messages and the import-target picker. */
  const groupDisplayLabel = useCallback(
    (g: PmiGroup, index: number) =>
      g.key === "bearing"
        ? PMI_GROUP_LABELS.bearing
        : g.location.trim() !== ""
          ? `Location: ${g.location.trim()}`
          : `Table ${index + 1}${g.key === "workshop" ? " (Work Shop)" : ""}`,
    [],
  );

  /** The explicit REPLACE action — the only way imported rows enter the
      tables, so a new upload can never silently duplicate the previous
      import. Job Number, Heat Number, Description and every alloy value in
      the file are imported; Serial Number never is (it is generated from
      the row order). When the file carried a Location column, each row is
      routed into the location table whose Location box matches the row's
      value (a matching table is created when none exists); rows without a
      location go to the chosen target table. */
  function confirmExcelReplace() {
    if (!excelSummary) return;
    const makeRow = (r: PmiExcelSummary["rows"][number]): PmiRow => ({
      id: newPmiRowId(),
      jobNo: r.jobNo,
      heatNo: r.heatNo,
      description: r.description,
      values: { ...r.values },
      alloy: r.alloy,
    });
    setForm((f) => {
      let groups = [...f.groups];
      // ── Rows WITH a location → the matching location table (create when
      //    none exists). Matching is case-insensitive on the trimmed value.
      const byLocation = new Map<string, PmiRow[]>();
      const plain: PmiRow[] = [];
      for (const r of excelSummary.rows) {
        const loc = r.location.trim();
        if (loc !== "") {
          const k = loc.toLowerCase();
          byLocation.set(k, [...(byLocation.get(k) ?? []), makeRow(r)]);
        } else {
          plain.push(makeRow(r));
        }
      }
      for (const [k, rows] of byLocation) {
        const idx = groups.findIndex(
          (g) => isPmiLocationGroup(g.key) && g.location.trim().toLowerCase() === k,
        );
        if (idx >= 0) {
          groups[idx] = { ...groups[idx], rows };
        } else {
          const fresh = newPmiGroup();
          // keep the user's original casing from the first matching row
          fresh.location =
            excelSummary.rows.find((r) => r.location.trim().toLowerCase() === k)?.location.trim() ?? k;
          fresh.rows = rows;
          groups.push(fresh);
        }
      }
      // ── Rows WITHOUT a location → the chosen target table. ──
      if (plain.length > 0) {
        groups = groups.map((g) => (g.key === excelTargetGroup ? { ...g, rows: plain } : g));
      }
      return { ...f, groups };
    });
    setExcelSummary(null);
    const routed = excelSummary.locationMapped
      ? ` — rows were routed to their location tables${excelSummary.rows.some((r) => r.location.trim() === "") ? " (rows without a location went to the chosen table)" : ""}`
      : "";
    toast.success(
      `Imported ${excelSummary.rows.length} row${excelSummary.rows.length === 1 ? "" : "s"} from ${excelSummary.fileName}${routed}`,
    );
  }

  function dismissExcelSummary() {
    setExcelSummary(null);
    setExcelError("");
  }

  // ── load an existing report ──
  useEffect(() => {
    if (!editingId) {
      // New report — seed the header date with today (editable).
      setForm((f) => ({ ...f, date: f.date || new Date().toISOString().slice(0, 10) }));
      setInspectionDate(new Date().toISOString().slice(0, 10));
      return;
    }
    void (async () => {
      setLoading(true);
      setError("");
      try {
        const r = await apiFetch<PmiReportRecord>(`/api/pmi/${editingId}`);
        setReport(r);
        setReportNumber(r.reportNumber);
        setClientId(r.clientId);
        setPlantId(r.plantId ?? "");
        setLocation(r.location ?? "");
        setInspectionDate((r.inspectionDate ?? "").slice(0, 10));
        setInspectorName(r.inspectorName ?? "");
        setReportStatus(r.status ?? null);
        const loadedForm = normalizePmiFormState(r.formState ? JSON.parse(r.formState) : {});
        // The header report number follows the record.
        loadedForm.reportNumber = r.reportNumber;
        setForm(loadedForm);
        const serverSnap = JSON.stringify({
          form: loadedForm,
          reportNumber: r.reportNumber,
          location: r.location ?? "",
          inspectionDate: (r.inspectionDate ?? "").slice(0, 10),
          inspectorName: r.inspectorName ?? "",
        });
        autosave.setBaseline(serverSnap);
        const backup = readAutosaveBackup(`aruntech:autosave:pmi:${r.id}`);
        if (backup && backup.ts > Date.parse((r as { updatedAt?: string }).updatedAt ?? "") && backup.snapshot !== serverSnap) {
          try {
            const parsed = JSON.parse(backup.snapshot) as {
              form?: unknown;
              reportNumber?: string;
              location?: string;
              inspectionDate?: string;
              inspectorName?: string;
            };
            if (parsed.reportNumber !== undefined) setReportNumber(parsed.reportNumber);
            if (parsed.location !== undefined) setLocation(parsed.location);
            if (parsed.inspectionDate !== undefined) setInspectionDate(parsed.inspectionDate.slice(0, 10));
            if (parsed.inspectorName !== undefined) setInspectorName(parsed.inspectorName);
            setForm(normalizePmiFormState((parsed.form ?? {}) as Parameters<typeof normalizePmiFormState>[0]));
            toast.success(`Recovered unsaved changes from ${new Date(backup.ts).toLocaleTimeString()} — saved automatically.`);
          } catch { /* corrupted backup — ignore */ }
        }
      } catch (e) {
        setError(e instanceof Error ? e.message : "Failed to load report");
      } finally {
        setLoading(false);
      }
    })();
  }, [editingId]);

  // Keep the record's report number and the header field in step (either
  // edit updates both).
  function onHeaderReportNumber(v: string) {
    setReportNumber(v);
    setForm((f) => ({ ...f, reportNumber: v }));
  }

  // ── save the record: POST creates, PUT updates ──
  async function saveReport(opts?: { silent?: boolean }): Promise<string | null> {
    const quiet = opts?.silent === true;
    if (!reportNumber.trim()) { if (!quiet) toast.error("Report number is required — please enter a report number"); return null; }
    if (!clientId) { if (!quiet) toast.error("Client is required"); return null; }
    setSaving(true);
    try {
      const payload = {
        reportNumber: reportNumber.trim(),
        clientId,
        plantId: plantId || null,
        location: location.trim(),
        inspectionDate,
        inspectorName: inspectorName.trim() || "",
        formState: { ...form, reportNumber: reportNumber.trim() },
      };
      let id = editingId;
      if (!id) {
        const created = await apiFetch<PmiReportRecord>("/api/pmi", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        id = created.id;
        setReportNumber(created.reportNumber);
        setEditingPmiReportId(id);
        setReportStatus(created.status);
        if (!quiet) toast.success("PMI report created");
      } else {
        const updated = await apiFetch<PmiReportRecord>(`/api/pmi/${id}`, {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        setReportStatus(updated.status);
      }
      return id;
    } catch (e) {
      if (!quiet) toast.error((e as Error).message ?? "Save failed");
      return null;
    } finally {
      setSaving(false);
    }
  }

  // ── application-wide autosave (same as the other modules): debounced
  //    silent saves with a localStorage crash backup and a status pill. ──
  const AUTOSAVE_EDITABLE = ["Draft", "Returned for Revision", "Changes Pending Review"];
  const autosaveSnapshot = useMemo(
    () => JSON.stringify({ form, reportNumber, location, inspectionDate, inspectorName }),
    [form, reportNumber, location, inspectionDate, inspectorName],
  );
  const autosave = useAutosave({
    enabled:
      Boolean(editingId) &&
      (!reportStatus || AUTOSAVE_EDITABLE.includes(reportStatus)) &&
      Boolean(reportNumber.trim()) &&
      Boolean(clientId),
    snapshot: autosaveSnapshot,
    save: () => saveReport({ silent: true }).then((savedId) => Boolean(savedId)),
    storageKey: editingId ? `aruntech:autosave:pmi:${editingId}` : null,
    debounceMs: 1200,
  });

  async function saveNow(): Promise<string | null> {
    return saveReport();
  }

  async function saveAndReview() {
    const id = editingId ?? (await saveNow());
    if (id) openPmiReport(id);
  }

  function openReview() {
    if (report) openPmiReport(report.id);
    else if (editingId) openPmiReport(editingId);
  }

  if (loading) {
    return <div className="flex items-center justify-center p-16 text-sm text-muted-foreground"><Loader2 className="mr-2 h-4 w-4 animate-spin" /> Loading…</div>;
  }

  // ── The approval block — identical to the printed PDF sign-off, with the
  //    two approver fields editable in place. NOTE: rendered via a FUNCTION
  //    call ({ApprovalBlock()}) in the page markup — never as a JSX element
  //    — because it closes over the editor state and would otherwise get a
  //    new component type on every keystroke (the single-character typing
  //    bug; see HeaderField above). ──
  const ApprovalBlock = () => (
    <div className="mt-8 grid grid-cols-1 gap-0 border border-zinc-400 md:grid-cols-2">
      <div className="border-b border-zinc-400 p-3 md:border-b-0 md:border-r" style={{ minHeight: "118px" }}>
        <p className="font-semibold" style={{ fontSize: "12pt" }}>Inspected By</p>
        <p className="text-[#333333]" style={{ fontSize: "11pt" }}>{INSPECTED_ORG}</p>
        <div className="mt-1 text-[11pt] font-semibold text-[#333333]">{inspectorName.trim() || "—"}</div>
        <div className="mt-6 flex items-end gap-3">
          <div className="w-[55%] border-t border-zinc-500 pt-1 text-center text-xs text-zinc-500">Signature</div>
          <div className="flex h-[52px] w-[40%] items-center justify-center rounded-none border border-zinc-400 text-[10px] text-zinc-400">Company Stamp / Logo</div>
        </div>
      </div>
      <div className="p-3" style={{ minHeight: "118px" }}>
        <p className="font-semibold" style={{ fontSize: "12pt" }}>Approved By</p>
        <p className="text-[#333333]" style={{ fontSize: "11pt" }}>{form.customerName || "Customer / Client"}</p>
        <div className="mt-1 grid grid-cols-2 gap-2">
          <Input
            className="h-8 rounded-none border-zinc-300 text-[11pt]"
            value={form.approverName}
            placeholder="Approver name"
            aria-label="Approver name"
            onChange={(e) => updateForm({ approverName: e.target.value })}
          />
          <Input
            className="h-8 rounded-none border-zinc-300 text-[11pt]"
            value={form.approverDesignation}
            placeholder="Designation"
            aria-label="Approver designation"
            onChange={(e) => updateForm({ approverDesignation: e.target.value })}
          />
        </div>
        <div className="mt-6 w-[55%] border-t border-zinc-500 pt-1 text-center text-xs text-zinc-500">Signature</div>
      </div>
    </div>
  );

  // ── Column width math — the element columns share the width left after
  //    the fixed columns; removing any column re-distributes it. ──
  const SL_PCT = 6;
  const JOB_PCT = 12;
  const HEAT_PCT = 12;
  const DESC_PCT = 16;
  const ALLOY_PCT = 9;
  const ACTIONS_PCT = 7;
  const headCell = "border border-zinc-400 bg-[#e8eef3] px-0.5 py-1 text-center font-semibold text-[11pt]";

  // ═══ THE ALLOY CONTENT TABLE — one per group. CRITICAL: this is called as
  //     a plain FUNCTION in the page markup ({alloyContentTable(group)}),
  //     NEVER used as a JSX element (<AlloyContentTable />). A component
  //     defined inside the render body gets a NEW type on every keystroke,
  //     so React unmounts and remounts the whole subtree — every input
  //     loses focus after ONE character (the single-character typing bug).
  //     Called as a function, the returned elements stay part of the page's
  //     own tree and keep their identity: inputs keep focus and accept
  //     continuous multi-character typing, Backspace, selection and paste.
  //     (ReportHeader / ApprovalBlock below follow the same pattern.) ═══
  const alloyContentTable = (group: PmiGroup) => {
    const activeElements = group.activeElements;
    const showHeat = !group.hiddenColumns.includes("heatNo");
    const showDesc = !group.hiddenColumns.includes("description");
    const fixedPct = SL_PCT + JOB_PCT + (showHeat ? HEAT_PCT : 0) + (showDesc ? DESC_PCT : 0) + ALLOY_PCT + ACTIONS_PCT;
    const elementPct = (100 - fixedPct) / Math.max(1, activeElements.length);
    const colCount = 2 + (showHeat ? 1 : 0) + (showDesc ? 1 : 0) + activeElements.length + 1 + 1;
    // The small × control under a removable column header.
    const headerX = (label: string, onRemove: () => void) => (
      <button
        type="button"
        aria-label={`Remove ${label} column`}
        title={`Remove the ${label} column (its entered values are kept and come back when restored)`}
        className="mt-0.5 flex h-4 w-4 items-center justify-center rounded-sm bg-white/70 text-zinc-500 ring-1 ring-zinc-300 hover:bg-red-50 hover:text-red-600"
        onClick={onRemove}
      >
        <X className="h-2.5 w-2.5" />
      </button>
    );
    return (
    <div className="min-w-[900px]">
      <table className="w-full border-collapse" style={{ tableLayout: "fixed" }}>
        <colgroup>
          <col style={{ width: `${SL_PCT}%` }} />
          <col style={{ width: `${JOB_PCT}%` }} />
          {showHeat && <col style={{ width: `${HEAT_PCT}%` }} />}
          {showDesc && <col style={{ width: `${DESC_PCT}%` }} />}
          {activeElements.map((el) => <col key={el} style={{ width: `${elementPct}%` }} />)}
          <col style={{ width: `${ALLOY_PCT}%` }} />
          <col style={{ width: `${ACTIONS_PCT}%` }} />
        </colgroup>
        <thead>
          <tr>
            <th rowSpan={2} className={headCell}>Sl. No.</th>
            <th rowSpan={2} className={headCell}>Job Number</th>
            {/* Heat Number and Description are the only non-element columns
                with an × removal control — removal is display-only. */}
            {showHeat && (
              <th rowSpan={2} className={headCell}>
                <div className="flex flex-col items-center justify-center leading-none">
                  <span>Heat Number</span>
                  {headerX("Heat Number", () => removeExtraColumn(group.key, "heatNo"))}
                </div>
              </th>
            )}
            {showDesc && (
              <th rowSpan={2} className={headCell}>
                <div className="flex flex-col items-center justify-center leading-none">
                  <span>Description</span>
                  {headerX("Description", () => removeExtraColumn(group.key, "description"))}
                </div>
              </th>
            )}
            {/* THE merged Alloy Content heading — spans every element
                column AND the Alloy identification column, exactly as the
                reference image arranges them. Rendered ONCE per table. */}
            <th colSpan={activeElements.length + 1} className={headCell}>
              ALLOY CONTENT (%)
            </th>
            <th rowSpan={2} className="border border-zinc-400 bg-white px-0.5 text-center text-[9px] font-medium text-zinc-400">Actions</th>
          </tr>
          <tr>
            {activeElements.map((el) => (
              <th key={el} className="border border-zinc-400 bg-[#e8eef3] p-0">
                <div className="flex flex-col items-center justify-center py-0.5 leading-none">
                  <span className="text-[11pt] font-semibold">{el}</span>
                  {/* The × control — removes THIS element column from the
                      table (values are kept for restore). */}
                  <button
                    type="button"
                    aria-label={`Remove ${el} column`}
                    title={`Remove the ${el} column`}
                    className="mt-0.5 flex h-4 w-4 items-center justify-center rounded-sm bg-white/70 text-zinc-500 ring-1 ring-zinc-300 hover:bg-red-50 hover:text-red-600"
                    onClick={() => removeColumn(group.key, el)}
                  >
                    <X className="h-2.5 w-2.5" />
                  </button>
                </div>
              </th>
            ))}
            <th className="border border-zinc-400 bg-[#e8eef3] p-0">
              <div className="flex flex-col items-center justify-center py-0.5 leading-none">
                <span className="text-[11pt] font-semibold">Alloy</span>
              </div>
            </th>
          </tr>
        </thead>
        <tbody>
          {group.rows.map((row, ri) => (
            <tr key={row.id}>
              {/* Serial number — automatic, always correct after any row
                  addition or deletion. Never imported from Excel. */}
              <td className="border border-zinc-400 bg-white text-center text-[11pt] text-[#333333]">{ri + 1}</td>
              <td className="border border-zinc-400 p-0">
                <Input
                  className="h-8 w-full rounded-none border-0 bg-white px-1 text-center text-[11pt] text-[#333333] shadow-none focus-visible:ring-1 focus-visible:ring-[#1F91BA]"
                  value={row.jobNo}
                  placeholder="Job number"
                  aria-label={`Job Number of row ${ri + 1}, ${group.label}`}
                  onChange={(e) => updateRow(group.key, row.id, { jobNo: e.target.value })}
                />
              </td>
              {showHeat && (
                <td className="border border-zinc-400 p-0">
                  <Input
                    className="h-8 w-full rounded-none border-0 bg-white px-1 text-center text-[11pt] text-[#333333] shadow-none focus-visible:ring-1 focus-visible:ring-[#1F91BA]"
                    value={row.heatNo}
                    placeholder="Heat no."
                    aria-label={`Heat Number of row ${ri + 1}, ${group.label}`}
                    onChange={(e) => updateRow(group.key, row.id, { heatNo: e.target.value })}
                  />
                </td>
              )}
              {showDesc && (
                <td className="border border-zinc-400 p-0">
                  <Input
                    className="h-8 w-full rounded-none border-0 bg-white px-1 text-[11pt] text-[#333333] shadow-none focus-visible:ring-1 focus-visible:ring-[#1F91BA]"
                    value={row.description}
                    placeholder="Description"
                    aria-label={`Description of row ${ri + 1}, ${group.label}`}
                    onChange={(e) => updateRow(group.key, row.id, { description: e.target.value })}
                  />
                </td>
              )}
              {activeElements.map((el) => (
                <td key={el} className="border border-zinc-400 p-0">
                  <Input
                    className="h-8 w-full rounded-none border-0 bg-white text-center text-[11pt] text-[#333333] shadow-none focus-visible:ring-1 focus-visible:ring-[#1F91BA]"
                    inputMode="decimal"
                    value={row.values[el] ?? ""}
                    placeholder="—"
                    aria-label={`${el} value of row ${ri + 1}, ${group.label}`}
                    onChange={(e) => updateRowValue(group.key, row.id, el, e.target.value)}
                  />
                </td>
              ))}
              <td className="border border-zinc-400 p-0">
                <Input
                  className="h-8 w-full rounded-none border-0 bg-white text-center text-[11pt] text-[#333333] shadow-none focus-visible:ring-1 focus-visible:ring-[#1F91BA]"
                  value={row.alloy}
                  placeholder="—"
                  aria-label={`Alloy of row ${ri + 1}, ${group.label}`}
                  onChange={(e) => updateRow(group.key, row.id, { alloy: e.target.value })}
                />
              </td>
              <td className="border border-zinc-400 bg-zinc-50/50 text-center">
                <div className="flex items-center justify-center gap-0.5">
                  <Button
                    variant="ghost" size="sm" className="h-7 w-7 p-0 text-emerald-700 hover:text-emerald-800"
                    title="Add a row directly below"
                    aria-label={`Add row below row ${ri + 1}, ${group.label}`}
                    onClick={() => addRow(group.key, row.id)}
                  ><Plus className="h-3.5 w-3.5" /></Button>
                  <Button
                    variant="ghost" size="sm" className="h-7 w-7 p-0 text-red-600 hover:text-red-700"
                    title="Delete this row"
                    aria-label={`Delete row ${ri + 1}, ${group.label}`}
                    onClick={() => removeRow(group.key, row.id)}
                  ><Minus className="h-3.5 w-3.5" /></Button>
                </div>
              </td>
            </tr>
          ))}
          {group.rows.length === 0 && (
            <tr>
              <td
                colSpan={colCount}
                className="border border-zinc-400 bg-white px-3 py-4 text-center text-[11pt] text-zinc-400"
              >
                No rows — add rows with the Add Row button or import an Excel file.
              </td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
  };

  return (
    <div className="space-y-4">
      {/* ── application-wide autosave status ── */}
      <div className="fixed right-4 top-16 z-50">
        <AutosaveStatus status={autosave.status} lastSavedAt={autosave.lastSavedAt} onRetry={autosave.retry} />
      </div>
      <div>
        <Button variant="ghost" size="sm" onClick={() => { goToMyDashboard(); setView("pipeline-reports"); }}>
          <ArrowLeft className="mr-2 h-4 w-4" /> Back
        </Button>
        <div className="mt-2 flex items-center gap-3 flex-wrap">
          <h1 className="text-2xl font-bold tracking-tight">
            {isEdit ? "Edit PMI Report" : "New PMI Report"}
          </h1>
          <span className="rounded-md border border-violet-500 px-2 py-0.5 text-xs text-violet-700">
            PMI Report — Positive Material Identification
          </span>
          <span className="rounded-md border border-zinc-300 bg-zinc-50 px-2 py-0.5 text-xs text-zinc-600">
            Page {page} of 2
          </span>
        </div>
        <p className="text-sm text-muted-foreground">
          Page 1 carries the standard report header and the required report information; Next Page opens the PMI Alloy
          Content tables — each with its own editable Location box, exactly one header, one empty starting row and its
          own Add Row control (Add Table creates further independent location tables). Element columns, Heat Number and
          Description can be removed (×) and restored per table; serial numbers renumber automatically; Excel imports
          map by header name and fill Job Number, Heat Number, Description and every alloy column.
        </p>
      </div>

      {error && page !== 1 && <div className="rounded-md border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-700">{error}</div>}

      {/* ═══ THE DOCUMENT — every page renders the same report sheet ═══ */}
      <div className="rounded-md border border-zinc-300 bg-white shadow-sm">
        {/* Record-level selection strip */}
        <div className="flex flex-wrap items-end gap-3 border-b border-zinc-200 bg-zinc-50/60 px-4 py-3">
          <div className="min-w-[220px] flex-1">
            <label className="mb-1 block text-xs font-medium text-zinc-500">Client *</label>
            <Select value={clientId} onValueChange={onClientChange}>
              <SelectTrigger className="h-9 bg-white"><SelectValue placeholder="Select a client" /></SelectTrigger>
              <SelectContent>
                {clients.map((c) => (
                  <SelectItem key={c.id} value={c.id}>{c.name}</SelectItem>
                ))}
              </SelectContent>
            </Select>
          </div>
          <div className="min-w-[180px] flex-1">
            <label className="mb-1 block text-xs font-medium text-zinc-500">Plant Location</label>
            <Select value={plantId} onValueChange={onPlantChange}>
              <SelectTrigger className="h-9 bg-white"><SelectValue placeholder="Select a plant" /></SelectTrigger>
              <SelectContent>
                {plantsForClient.map((p) => (
                  <SelectItem key={p.id} value={p.id}>{p.name}</SelectItem>
                ))}
              </SelectContent>
            </Select>
          </div>
          <div className="min-w-[180px] flex-1">
            <label className="mb-1 block text-xs font-medium text-zinc-500">Inspector Name (signatory)</label>
            <Input className="h-9 bg-white" value={inspectorName} placeholder="Inspected by" onChange={(e) => setInspectorName(e.target.value)} />
          </div>
          {/* Top action buttons removed — the standard action bar lives at
              the bottom of the last page (see ReportBottomActions below). */}
        </div>

        {/* ── The report sheet — Calibri throughout, PDF proportions ── */}
        <div
          className="report-table-font overflow-x-auto px-6 py-5"
          style={{ fontFamily: "Calibri, Carlito, 'Segoe UI', sans-serif" }}
        >
          {/* ── The common report header — identical on both pages, the
              same design the other reports print on page 1 (the PDF
              repeats it on every page as well). ── */}
          {ReportHeader()}

          {/* ═══ PAGE 1 — the Report Header FORM + Next Page ═══ */}
          {page === 1 && (
            <div className="pt-5" style={{ marginTop: "10pt" }}>
              {/* ── CLIENT REQUEST: the Report Header is a PROPER
                  form-filling layout — clearly visible labels above
                  individual input boxes in a clean multi-column grid, NOT a
                  table structure. Every field is a normal editable input /
                  date picker and accepts normal multi-character typing. All
                  existing report-header fields are present; the values feed
                  the final report header table unchanged. ── */}
              <div className="grid grid-cols-1 gap-x-8 gap-y-4 md:grid-cols-2 xl:grid-cols-3">
                <HeaderField label="Report Number">
                  <Input
                    className="h-10 w-full"
                    value={reportNumber}
                    placeholder="e.g. PMI/2026/001"
                    onChange={(e) => onHeaderReportNumber(e.target.value)}
                  />
                </HeaderField>
                {/* ── CLIENT REQUEST: ONLY the required PMI report details
                    remain on this page — Customer, Customer Address, Date,
                    Report Number, Instrument Model, Serial Number,
                    Calibration Due Date and Location / Work Shop. The
                    earlier equipment / standard / job fields are no longer
                    part of the form (their previously saved values stay in
                    the stored blob, nothing is lost on disk). ── */}
                <HeaderField label="Customer">
                  <Input
                    className="h-10 w-full"
                    value={form.customerName}
                    placeholder="Customer name"
                    onChange={(e) => updateForm({ customerName: e.target.value })}
                  />
                </HeaderField>
                <HeaderField label="Customer Address">
                  <Input
                    className="h-10 w-full"
                    value={form.customerAddress}
                    placeholder="Customer address"
                    onChange={(e) => updateForm({ customerAddress: e.target.value })}
                  />
                </HeaderField>
                <HeaderField label="Date">
                  <Input
                    className="h-10 w-full"
                    type="date"
                    value={inspectionDate}
                    onChange={(e) => { setInspectionDate(e.target.value); updateForm({ date: e.target.value }); }}
                  />
                </HeaderField>
                <HeaderField label="Location / Work Shop">
                  <Input
                    className="h-10 w-full"
                    value={location}
                    placeholder="Location / work shop"
                    onChange={(e) => setLocation(e.target.value)}
                  />
                </HeaderField>
                <HeaderField label="Instrument Model">
                  <Input
                    className="h-10 w-full"
                    value={form.instrumentModel}
                    placeholder="e.g. Oxford X-Met8000 Expert"
                    onChange={(e) => updateForm({ instrumentModel: e.target.value })}
                  />
                </HeaderField>
                <HeaderField label="Serial Number">
                  <Input
                    className="h-10 w-full"
                    value={form.serialNumber}
                    placeholder="Instrument serial number"
                    onChange={(e) => updateForm({ serialNumber: e.target.value })}
                  />
                </HeaderField>
                <HeaderField label="Calibration Due Date">
                  <Input
                    className="h-10 w-full"
                    type="date"
                    value={form.calibrationDueDate}
                    onChange={(e) => updateForm({ calibrationDueDate: e.target.value })}
                  />
                </HeaderField>
              </div>

              {/* ── The Next Page navigation — clearly visible, opens the
                  PMI Alloy Content page. All entered data is kept in the
                  shared editor state, so going back and forth never loses
                  anything. ── */}
              <div className="mt-8 flex flex-wrap items-center justify-center gap-3">
                <Button
                  size="lg"
                  className="h-11 px-8 text-base"
                  onClick={() => setPage(2)}
                  disabled={saving || !clientId}
                  title={clientId ? "Open the PMI Alloy Content page" : "Select a client first"}
                >
                  Next Page <ArrowRight className="ml-2 h-5 w-5" />
                </Button>
                <span className="text-xs text-muted-foreground">
                  Report number and client are required — everything else is optional.
                </span>
              </div>
            </div>
          )}

          {/* ═══ PAGE 2 — Excel import + the THREE Alloy Content groups ═══ */}
          {page === 2 && (
            <div className="pt-5" style={{ marginTop: "10pt" }}>
              {/* ── Import toolbar: Upload Excel with a target-group picker
                  (each group is an independent table — the import replaces
                  the CHOSEN group's rows only). ── */}
              <div className="mb-3 flex flex-wrap items-center gap-2">
                <input
                  ref={excelInputRef}
                  type="file"
                  accept=".xlsx,.xls"
                  className="hidden"
                  onChange={(e) => void onExcelFileChosen(e.target.files?.[0])}
                />
                <Button
                  variant="outline"
                  className="h-9 border-[#1F91BA] text-[#1F91BA] hover:bg-[#1F91BA]/5"
                  disabled={excelBusy}
                  onClick={() => excelInputRef.current?.click()}
                  title="Upload an Excel sheet (.xlsx / .xls) — columns are matched by their header names and the chosen group's table is filled automatically"
                >
                  {excelBusy ? <Loader2 className="mr-2 h-4 w-4 animate-spin" /> : <FileUp className="mr-2 h-4 w-4" />}
                  Upload Excel
                </Button>
                <div className="flex items-center gap-2">
                  <span className="text-xs text-zinc-500">Import into</span>
                  <Select value={excelTargetGroup} onValueChange={(v) => setExcelTargetGroup(v as PmiGroupKey)}>
                    <SelectTrigger className="h-9 w-[220px] bg-white"><SelectValue /></SelectTrigger>
                    <SelectContent>
                      {form.groups.map((g, i) => (
                        <SelectItem key={g.key} value={g.key}>{groupDisplayLabel(g, i)}</SelectItem>
                      ))}
                    </SelectContent>
                  </Select>
                </div>
                <span className="text-[10px] text-zinc-400">
                  Job Number, Heat Number, Description and every alloy value are imported; serial numbers are generated
                  automatically. A Location column in the file routes rows into their location tables.
                </span>
              </div>

              {/* ── Excel import summary — REPLACE happens ONLY here, so a
                  new upload never silently duplicates previous rows ── */}
              {excelSummary && (
                <div className="mb-3 rounded-md border border-emerald-300 bg-emerald-50/60 px-4 py-3 text-sm">
                  <div className="font-semibold text-emerald-900">
                    Excel parsed — {excelSummary.rows.length} row{excelSummary.rows.length === 1 ? "" : "s"} found in
                    &ldquo;{excelSummary.sheetName}&rdquo; (header row {excelSummary.headerRow}).
                  </div>
                  <div className="mt-1 text-emerald-900/90">
                    Mapped columns: {excelSummary.mappedColumns.length > 0 ? excelSummary.mappedColumns.join(", ") : "—"}
                  </div>
                  {excelSummary.missingColumns.length > 0 && (
                    <div className="mt-1 text-amber-800">
                      Not found in the file (these stay empty — nothing is fabricated):
                      {" "}{excelSummary.missingColumns.join(", ")}
                    </div>
                  )}
                  {excelSummary.unknownColumns.length > 0 && (
                    <div className="mt-1 text-zinc-600">
                      Skipped — not part of the PMI table: {excelSummary.unknownColumns.join(", ")}
                    </div>
                  )}
                  {excelSummary.removedColumnHits.length > 0 && (
                    <div className="mt-1 text-sky-800">
                      Values imported for currently removed columns:
                      {" "}{excelSummary.removedColumnHits.join(", ")} — restore the column to see them.
                    </div>
                  )}
                  <div className="mt-2 flex flex-wrap items-center gap-2">
                    <Button className="h-8 bg-emerald-700 text-white hover:bg-emerald-800" onClick={confirmExcelReplace}>
                      Replace Table Content
                    </Button>
                    <Button variant="outline" className="h-8" onClick={dismissExcelSummary}>Cancel</Button>
                    <span className="text-xs text-zinc-500">
                      Replacing overwrites the current table rows; you can keep editing, adding and deleting rows afterwards.
                    </span>
                  </div>
                </div>
              )}
              {excelError && (
                <div className="mb-3 rounded-md border border-red-300 bg-red-50 px-4 py-3 text-sm text-red-800">
                  {excelError}
                </div>
              )}

              {/* ── THE ALLOY CONTENT TABLES — three fixed tables to start
                  (Location tables + Bearing) plus every table the user adds
                  with Add Table. Each is an INDEPENDENT section: its own
                  editable Location box (location tables), exactly ONE
                  column header, its own rows and Add Row control, and its
                  own removable columns. Rendered via FUNCTION CALLS
                  (alloyContentTable(group)) so no input is ever remounted
                  while typing. ── */}
              {form.groups.map((group, gi) => {
                const removedElements = pmiGroupElements(group.key).filter((el) => !group.activeElements.includes(el));
                const hiddenExtra = group.hiddenColumns;
                const nothingRemoved = removedElements.length === 0 && hiddenExtra.length === 0;
                return (
                  <div key={group.key} className="mt-7 first:mt-2">
                    {/* The Location line — an editable box above each
                        location-based table; nothing is hardcoded. */}
                    {isPmiLocationGroup(group.key) ? (
                      <div className="mb-2 flex flex-wrap items-center gap-2">
                        <span className="font-bold text-black" style={{ fontSize: "12pt" }}>Location:</span>
                        <Input
                          className="h-9 w-[320px] rounded-none border-zinc-400 text-[11pt]"
                          value={group.location}
                          placeholder="Type the location for this table"
                          aria-label={`Location of ${groupDisplayLabel(group, gi)}`}
                          onChange={(e) => updateGroupLocation(group.key, e.target.value)}
                        />
                      </div>
                    ) : (
                      <p className="mb-2 text-center font-bold text-black" style={{ fontSize: "12pt" }}>
                        {group.label}
                      </p>
                    )}
                    {alloyContentTable(group)}
                    {/* Add Row — directly below its table, adds one empty
                        row to THIS table without repeating the header. */}
                    <div className="mt-2 flex flex-wrap items-center gap-2">
                      <Button variant="outline" className="h-8" onClick={() => addRow(group.key)}>
                        <Plus className="mr-1.5 h-4 w-4" /> Add Row
                      </Button>
                      {nothingRemoved ? (
                        <span className="text-[10px] text-zinc-400">
                          Click the × under an element, Heat Number or Description header to remove that column.
                        </span>
                      ) : (
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="text-[10px] font-medium text-zinc-500">Removed columns — click to restore:</span>
                          {hiddenExtra.map((col) => (
                            <button
                              key={col}
                              type="button"
                              title={`Restore the ${PMI_EXTRA_COLUMN_LABELS[col]} column (previously typed values come back)`}
                              className="inline-flex h-6 items-center gap-1 rounded-md border border-dashed border-zinc-400 bg-white px-2 text-[11px] font-medium text-zinc-600 hover:border-emerald-500 hover:text-emerald-700"
                              onClick={() => restoreExtraColumn(group.key, col)}
                            >
                              <Plus className="h-3 w-3" /> {PMI_EXTRA_COLUMN_LABELS[col]}
                            </button>
                          ))}
                          {removedElements.map((el) => (
                            <button
                              key={el}
                              type="button"
                              title={`Restore the ${el} column (previously typed values come back)`}
                              className="inline-flex h-6 items-center gap-1 rounded-md border border-dashed border-zinc-400 bg-white px-2 text-[11px] font-medium text-zinc-600 hover:border-emerald-500 hover:text-emerald-700"
                              onClick={() => restoreColumn(group.key, el)}
                            >
                              <Plus className="h-3 w-3" /> {el}
                            </button>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                );
              })}

              {/* ── Add Table — one control below the tables; every click
                  appends an INDEPENDENT location table (own Location box,
                  one header, one empty row) without touching the others. ── */}
              <div className="mt-5 flex flex-wrap items-center gap-3">
                <Button
                  variant="outline"
                  className="h-9 border-emerald-600 text-emerald-700 hover:bg-emerald-50"
                  onClick={addTable}
                >
                  <Plus className="mr-1.5 h-4 w-4" /> Add Table
                </Button>
                <span className="text-xs text-zinc-500">
                  Creates a new independent location table — its own Location box, exactly one header and one empty row.
                </span>
              </div>

              {/* Approval block — printed at the bottom of the report */}
              {ApprovalBlock()}

              {/* ── Standard bottom action bar — same section as every other report ── */}
              <div className="mt-6 border-t pt-4">
                <ReportBottomActions
                  saving={saving}
                  isEdit={isEdit}
                  onUpdate={() => void saveNow()}
                  onSaveDraft={() => void saveNow()}
                  onOpenPreview={() => void saveAndReview()}
                  onReview={editingId || report ? () => openReview() : undefined}
                  leftSlot={
                    <Button variant="ghost" onClick={() => setPage(1)} disabled={saving}>
                      <ArrowLeft className="mr-2 h-4 w-4" /> Back to First Page
                    </Button>
                  }
                />
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
