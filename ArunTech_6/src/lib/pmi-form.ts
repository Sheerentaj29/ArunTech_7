// ─── PMI Report (Positive Material Identification) — form state library ───
// REBUILD #4 (client request): the second step is now a set of INDEPENDENT
// location-based tables. Every table:
//
//   · carries its own EDITABLE "Location:" text box above it (nothing is
//     hardcoded — the user types each location; new tables start empty),
//   · shows exactly ONE two-level column header:
//       Sl. No. | Job Number | Heat Number | Description |
//       ALLOY CONTENT (%) → Cr Ni Mo Mn Fe V Cu Co | Alloy
//   · starts with ONE empty data row; rows are added with Add Row,
//   · exposes × removal on the Heat Number and Description column headers
//     (in addition to the alloy element columns) — removal is DISPLAY-only:
//     the stored values are kept, restoring the column brings them back.
//
// The Bearing (White Metal) group keeps its own element set (Sn Sb Pb …) and
// its static section title — it is not a location table and is unchanged.
//
// Column rules:
//   · Sl. No. and Job Number are PERMANENT columns.
//   · every alloy ELEMENT column keeps its small × control and can be
//     removed individually and restored later — removal only changes what
//     is DISPLAYED / PRINTED; the stored readings are kept, so re-adding a
//     column restores its values untouched.
//   · the same display-only rule applies to Heat Number and Description.
//
// Serial numbers are never stored — they are derived from the row order on
// every surface (editor, review, PDF, Word) so add / delete always renumbers.
//
// Nothing is prefilled: every reading starts EMPTY (no fabricated values).
// The only default is the column configuration and the initial blank row.

export const PMI_REPORT_TYPE = "PMI" as const;
export type PmiReportType = typeof PMI_REPORT_TYPE;

// ── The alloy element columns per group, in their reference print order. ──
export const PMI_WORKSHOP_ELEMENTS = ["Cr", "Ni", "Mo", "Mn", "Fe", "V", "Cu", "Co"] as const;
export const PMI_BEARING_ELEMENTS = ["Sn", "Sb", "Mo", "Pb", "Fe", "V", "Cu", "Co"] as const;
export const PMI_STORES_ELEMENTS = PMI_WORKSHOP_ELEMENTS;

/** The union of every element any group can carry — the key space of a
    row's `values` map, so a row is group-agnostic on disk. */
export const ALL_PMI_ELEMENTS = [
  ...PMI_WORKSHOP_ELEMENTS,
  "Sn",
  "Sb",
  "Pb",
] as const;
export type PmiElement = (typeof ALL_PMI_ELEMENTS)[number];

/** Human-readable labels used by the Excel-import messages. */
export const PMI_ELEMENT_LABELS: readonly string[] = ALL_PMI_ELEMENTS;

// ── The alloy content groups. The three FIXED groups keep their stable
//    keys (legacy data maps onto them); tables added with "Add Table" get
//    generated keys, so the key space is a plain string. ──
export type PmiGroupKey = string;
export type PmiFixedGroupKey = "workshop" | "bearing" | "stores";
export const PMI_GROUP_ORDER: readonly PmiFixedGroupKey[] = ["workshop", "bearing", "stores"];

/** Display labels of the FIXED groups. Only the Bearing group still prints
    a static heading — the location tables render "Location:" + the user's
    own editable value instead of any hardcoded label. */
export const PMI_GROUP_LABELS: Record<PmiFixedGroupKey, string> = {
  workshop: "Location: Work Shop",
  bearing: "Bearing White Metal",
  stores: "Location: Stores",
};

/** A non-element column whose HEADER can carry an × removal control.
    Removal is display-only (values stay stored, restore brings them back). */
export type PmiHideableColumn = "heatNo" | "description";
export const PMI_HIDEABLE_COLUMNS: readonly PmiHideableColumn[] = ["heatNo", "description"];

export const PMI_EXTRA_COLUMN_LABELS: Record<PmiHideableColumn, string> = {
  heatNo: "Heat Number",
  description: "Description",
};

export function pmiGroupElements(key: PmiGroupKey): readonly string[] {
  if (key === "bearing") return PMI_BEARING_ELEMENTS;
  return PMI_WORKSHOP_ELEMENTS;
}

/** True when the group prints an editable "Location:" input above it (the
    Bearing group keeps its static section title instead). */
export function isPmiLocationGroup(key: PmiGroupKey): boolean {
  return key !== "bearing";
}

/** Stable key for a table added through "Add Table". */
export function newPmiGroupKey(): string {
  return `table-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/** One data row of a PMI Alloy Content table. `values` is keyed by the
    ELEMENT LABEL ("Cr", "Sn"…) so a removed + re-added column restores its
    readings; `alloy` is the alloy-identification column (permanent). Every
    value is a plain editable string (decimals as typed); empty stays empty
    in the PDF — nothing is fabricated. */
export interface PmiRow {
  id: string;
  /** Job Number — permanent table column. */
  jobNo: string;
  /** Heat Number — removable column (display-only removal). */
  heatNo: string;
  /** Description — removable column (display-only removal). */
  description: string;
  /** Element readings keyed by element label — decimals as typed. */
  values: Record<string, string>;
  /** Alloy identification value (permanent column). */
  alloy: string;
}

/** One alloy content group — an independent table with its own rows, its
    own typed location (location tables), its own shown-element
    configuration and its own hidden-column configuration. */
export interface PmiGroup {
  key: PmiGroupKey;
  /** Static section title (only the Bearing group prints it). */
  label: string;
  /** The user-typed location shown in the "Location:" box above a
      location-based table. Empty until the user types it — nothing is
      hardcoded. */
  location: string;
  /** The element columns currently shown (subset of the group's elements,
      in the reference order). Removal never deletes stored values. */
  activeElements: string[];
  /** Non-element columns currently hidden via their × control — display
      only, the stored values are kept. */
  hiddenColumns: PmiHideableColumn[];
  rows: PmiRow[];
}

/** The complete PMI editor state — stored as JSON in PmiInspection.formState
    and normalized on every load so legacy / partial blobs open cleanly. */
export interface PmiFormState {
  // ── Report information block (the ONLY report fields the client asks
  //    for; everything else the earlier builds carried stays in the type
  //    purely so previously saved blobs keep loading without data loss). ──
  customerName: string;
  /** Customer address (client request — added in rebuild #3). */
  customerAddress: string;
  /** Inspection date — ISO yyyy-mm-dd from the date input. */
  date: string;
  /** Report number as printed in the header (kept in step with the
      record's reportNumber — editing either one updates the other). */
  reportNumber: string;
  location: string;
  instrumentModel: string;
  serialNumber: string;
  calibrationDueDate: string;
  // ── Legacy fields (earlier builds) — normalized from old blobs so no
  //    entered value is ever lost on disk, but no longer shown in the form
  //    or printed in the report. ──
  jobNumber: string;
  plantLocation: string;
  unitName: string;
  equipmentDescription: string;
  equipmentIdNo: string;
  moc: string;
  applicableStandard: string;
  standardEdition: string;
  fromDate: string;
  toDate: string;
  approverName: string;
  approverDesignation: string;
  // ── The three Alloy Content groups (print order preserved) ──
  groups: PmiGroup[];
}

/** Stable row ids (client-generated, never renumbered). */
export function newPmiRowId(): string {
  return `pmr-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/** One new EMPTY row — no sample readings, no fabricated values, no
    pre-filled description text. */
export function newPmiRow(): PmiRow {
  const values: Record<string, string> = {};
  for (const el of ALL_PMI_ELEMENTS) values[el] = "";
  return { id: newPmiRowId(), jobNo: "", heatNo: "", description: "", values, alloy: "" };
}

/** Number of blank rows each brand-new group starts with — exactly ONE
    empty data row below the single header (client requirement). */
const INITIAL_BLANK_ROWS = 1;

function blankGroup(key: PmiFixedGroupKey): PmiGroup {
  return {
    key,
    label: PMI_GROUP_LABELS[key],
    location: "",
    activeElements: [...pmiGroupElements(key)],
    hiddenColumns: [],
    rows: Array.from({ length: INITIAL_BLANK_ROWS }, () => newPmiRow()),
  };
}

export function defaultPmiGroups(): PmiGroup[] {
  return PMI_GROUP_ORDER.map(blankGroup);
}

/** One brand-new table from the "Add Table" button — an independent
    location-based table with its own (empty) Location box, exactly one
    header and one empty data row. It never touches the other tables. */
export function newPmiGroup(): PmiGroup {
  return {
    key: newPmiGroupKey(),
    label: "Location",
    location: "",
    activeElements: [...PMI_WORKSHOP_ELEMENTS],
    hiddenColumns: [],
    rows: [newPmiRow()],
  };
}

export function defaultPmiFormState(): PmiFormState {
  return {
    customerName: "",
    customerAddress: "",
    date: "",
    reportNumber: "",
    location: "",
    instrumentModel: "",
    serialNumber: "",
    calibrationDueDate: "",
    jobNumber: "",
    plantLocation: "",
    unitName: "",
    equipmentDescription: "",
    equipmentIdNo: "",
    moc: "",
    applicableStandard: "",
    standardEdition: "",
    fromDate: "",
    toDate: "",
    approverName: "",
    approverDesignation: "",
    groups: defaultPmiGroups(),
  };
}

const MAX_ROWS = 500;
const MAX_TEXT = 200;
const MAX_VALUE = 40;

function str(v: unknown, cap = MAX_TEXT): string {
  return String(v ?? "").slice(0, cap);
}

const ALL_ELEMENT_STRINGS: readonly string[] = ALL_PMI_ELEMENTS;

/** Ordered active elements of ONE group — always a subset of that group's
    reference elements in the reference order. */
function orderGroupElements(key: PmiGroupKey, active: unknown): string[] {
  const set = new Set(
    Array.isArray(active) ? active.filter((e): e is string => typeof e === "string") : [],
  );
  return pmiGroupElements(key).filter((e) => set.has(e));
}

/** Normalize one row of ANY historical shape into the typed row:
    · current: { id, jobNo, heatNo, description, values: {Cr:…, Sn:…}, alloy }
    · rebuild #3: { id, jobNo (combined "job — description"), values, alloy }
      — the combined text stays in jobNo (no invented split); heatNo and
      description start empty
    · the oldest flat shape: { cr, ni, mo, mn, fe, v, cu, co, al } */
function normRow(r: unknown): PmiRow {
  const ro = (r ?? {}) as Record<string, unknown>;
  const values: Record<string, string> = {};
  for (const el of ALL_ELEMENT_STRINGS) values[el] = "";

  const rawValues = (ro.values ?? null) as Record<string, unknown> | null;
  if (rawValues && typeof rawValues === "object") {
    for (const el of ALL_ELEMENT_STRINGS) {
      const v = rawValues[el];
      if (typeof v === "string" || typeof v === "number") values[el] = str(v, MAX_VALUE);
    }
  } else {
    // Oldest flat row: cr / ni / mo / mn / fe / v / cu / co (+ sn / sb / pb
    // for bearing sheets, + al → alloy).
    for (const el of ALL_ELEMENT_STRINGS) {
      const legacy = ro[el.toLowerCase()];
      if (typeof legacy === "string" || typeof legacy === "number") {
        values[el] = str(legacy, MAX_VALUE);
      }
    }
  }
  const jobNoRaw =
    typeof ro.jobNo === "string" || typeof ro.jobNo === "number"
      ? str(ro.jobNo, 120)
      : typeof ro.jobNumber === "string" || typeof ro.jobNumber === "number"
        ? str(ro.jobNumber, 120)
        : "";
  // Rebuild #4 keeps Heat Number and Description as their own columns.
  // A legacy `description` field (rebuild #2) folded into jobNo before —
  // a blob that carries BOTH a combined jobNo and a separate description
  // keeps the description in its own column from now on.
  const heatNo = typeof ro.heatNo === "string" || typeof ro.heatNo === "number" ? str(ro.heatNo, 120) : "";
  const descRaw = typeof ro.description === "string" ? ro.description.trim() : "";
  const alloyLegacy = typeof ro.alloy === "string" ? ro.alloy : typeof ro.al === "string" ? ro.al : "";
  return {
    id: str(ro.id, 60) || newPmiRowId(),
    jobNo: jobNoRaw,
    heatNo,
    description: str(descRaw, 200),
    values,
    alloy: str(alloyLegacy, MAX_VALUE),
  };
}

/** Groups saved by an earlier build — mapped back onto the three FIXED
    groups BY LABEL (bearing/white-metal sheets → Bearing White Metal,
    stores → Stores, everything else → Work Shop) so previously entered
    readings return to the group they belong to. Rebuild #4 adds the typed
    `location` value and the hidden-column configuration per group; older
    blobs without them keep the location empty (the old labels were
    hardcoded decoration, never user data). */
function groupsFromLegacyGroups(groups: unknown): PmiGroup[] | null {
  if (!Array.isArray(groups)) return null;
  const out = defaultPmiGroups();
  let workshopSeen = false;
  let matched = false;
  for (const g of groups) {
    const go = (g ?? {}) as Record<string, unknown>;
    const label = str(go.label ?? go.title ?? go.name ?? go.key ?? "", 120);
    const rows = Array.isArray(go.rows) ? (go.rows as unknown[]).map(normRow) : [];
    const activeRaw = go.activeElements ?? go.elements;
    let target: PmiFixedGroupKey = "workshop";
    if (/white|metal|bearing|sn|sb/i.test(label)) target = "bearing";
    else if (/store/i.test(label)) target = "stores";
    else if (workshopSeen) target = "workshop";
    const tgt = out.find((x) => x.key === target)!;
    tgt.rows = tgt.rows.filter((r) => {
      const empty =
        Object.values(r.values).every((v) => v === "") &&
        r.jobNo === "" &&
        r.heatNo === "" &&
        r.description === "" &&
        r.alloy === "";
      return !empty;
    });
    tgt.rows.push(...rows);
    const ordered = orderGroupElements(target, activeRaw);
    if (ordered.length > 0) tgt.activeElements = ordered;
    if (typeof go.location === "string") tgt.location = str(go.location, 200);
    if (Array.isArray(go.hiddenColumns)) {
      tgt.hiddenColumns = (go.hiddenColumns as unknown[]).filter(
        (c): c is PmiHideableColumn =>
          c === "heatNo" || c === "description",
      );
    }
    if (target === "workshop") workshopSeen = true;
    if (rows.length > 0) matched = true;
  }
  return matched || groups.length > 0 ? out : null;
}

/** Groups saved by the CURRENT (rebuild #4) build — mapped 1:1, keys and
    order preserved, so user-created "Add Table" tables reopen exactly as
    saved (the legacy label-based re-merge would fold them into the fixed
    groups). Detected by the rebuild #4-only fields: a `location` string or
    a `hiddenColumns` array on any group, or a non-fixed group key. */
function groupsFromCurrentShape(groups: unknown[]): PmiGroup[] | null {
  const isCurrent = groups.some((g) => {
    const go = (g ?? {}) as Record<string, unknown>;
    const key = typeof go.key === "string" ? go.key : "";
    return (
      Array.isArray(go.hiddenColumns) ||
      typeof go.location === "string" ||
      !PMI_GROUP_ORDER.includes(key as PmiFixedGroupKey)
    );
  });
  if (!isCurrent) return null;
  const out: PmiGroup[] = [];
  for (const g of groups) {
    const go = (g ?? {}) as Record<string, unknown>;
    const rawKey = typeof go.key === "string" && go.key.trim() !== "" ? go.key : newPmiGroupKey();
    const label = str(go.label ?? go.title ?? go.name ?? "", 120);
    const rows = Array.isArray(go.rows)
      ? (go.rows as unknown[]).slice(0, MAX_ROWS).map(normRow)
      : [];
    const ordered = orderGroupElements(rawKey, go.activeElements);
    out.push({
      key: rawKey,
      label: label || (rawKey === "bearing" ? PMI_GROUP_LABELS.bearing : "Location"),
      location: typeof go.location === "string" ? str(go.location, 200) : "",
      activeElements:
        ordered.length > 0
          ? ordered
          : Array.isArray(go.activeElements)
            ? [] // an explicitly emptied group stays empty — never a parse accident
            : [...pmiGroupElements(rawKey)],
      hiddenColumns: Array.isArray(go.hiddenColumns)
        ? (go.hiddenColumns as unknown[]).filter((c): c is PmiHideableColumn => c === "heatNo" || c === "description")
        : [],
      rows,
    });
  }
  return out.length > 0 ? out : null;
}

/** Normalize a saved formState JSON (or object) into the typed shape.
    Accepts the CURRENT shape AND every earlier historical shape, so
    existing saved reports open cleanly after the rebuild. Rows are never
    invented here: an empty table stays empty. */
export function normalizePmiFormState(input: unknown): PmiFormState {
  let o: Record<string, unknown> = {};
  let hadSavedState = false;
  if (typeof input === "string") {
    if (input.trim() === "") return defaultPmiFormState();
    try {
      o = (JSON.parse(input) ?? {}) as Record<string, unknown>;
      hadSavedState = true;
    } catch {
      return defaultPmiFormState();
    }
  } else if (input && typeof input === "object") {
    o = input as Record<string, unknown>;
    hadSavedState = true;
  }
  // A saved state only counts as "the user emptied the tables" when it
  // actually carries row/group/section keys — a bare {} (an API-created
  // report whose formState was never touched) is a BRAND-NEW report and
  // gets the blank starter rows, exactly like the editor's own default.
  const hasRowKeys = Array.isArray(o.rows) || Array.isArray(o.groups) || Array.isArray(o.sections);
  const base = defaultPmiFormState();

  base.customerName = str(o.customerName, 200);
  base.customerAddress = str(o.customerAddress, 300);
  base.date = str(o.date, 10);
  base.reportNumber = str(o.reportNumber, 100);
  base.location = str(o.location, 200);
  base.instrumentModel = str(o.instrumentModel, 120);
  base.serialNumber = str(o.serialNumber, 120);
  base.calibrationDueDate = str(o.calibrationDueDate, 10);
  // Legacy fields — loaded so no previously saved value is lost on disk.
  base.jobNumber = str(o.jobNumber, 100);
  base.plantLocation = str(o.plantLocation, 200);
  base.unitName = str(o.unitName, 200);
  base.equipmentDescription = str(o.equipmentDescription, 200);
  base.equipmentIdNo = str(o.equipmentIdNo, 120);
  base.moc = str(o.moc, 200);
  base.applicableStandard = str(o.applicableStandard, 200);
  base.standardEdition = str(o.standardEdition, 100);
  base.fromDate = str(o.fromDate, 10);
  base.toDate = str(o.toDate, 10);
  base.approverName = str(o.approverName, 120);
  base.approverDesignation = str(o.approverDesignation, 120);

  // ── Groups — rebuild #4 shape first (1:1, dynamic tables preserved),
  //    then the historical label-based migrations ──
  let groups: PmiGroup[] | null = null;
  if (Array.isArray(o.groups) && o.groups.length > 0) {
    groups = groupsFromCurrentShape(o.groups) ?? groupsFromLegacyGroups(o.groups);
  }
  if (!groups && Array.isArray(o.rows)) {
    // REBUILD #2 single-table shape — its rows (and column configuration)
    // become the Location: Work Shop group; the other groups stay blank.
    groups = defaultPmiGroups();
    const workshop = groups.find((g) => g.key === "workshop")!;
    const savedRows = (o.rows as unknown[]).slice(0, MAX_ROWS).map(normRow);
    if (savedRows.length > 0 || hadSavedState) workshop.rows = savedRows;
    const ordered = orderGroupElements("workshop", o.activeElements);
    if (ordered.length > 0) workshop.activeElements = ordered;
    else if (hadSavedState && Array.isArray(o.activeElements)) workshop.activeElements = [];
  }
  if (!groups && Array.isArray(o.sections)) {
    // The OLDEST section-based build — every section's rows flow into the
    // Work Shop group in order (values preserved; nothing invented).
    groups = defaultPmiGroups();
    const workshop = groups.find((g) => g.key === "workshop")!;
    const rows: PmiRow[] = [];
    for (const s of o.sections as unknown[]) {
      const so = (s ?? {}) as Record<string, unknown>;
      if (Array.isArray(so.rows)) for (const r of so.rows) rows.push(normRow(r));
    }
    workshop.rows = rows;
  }
  if (!groups) {
    // No row data at all in the blob: a brand-new report gets the blank
    // starter rows (layout only — never fabricated readings). A blob that
    // carries explicit row keys we could not map opens with empty groups.
    groups = hasRowKeys
      ? PMI_GROUP_ORDER.map((key) => ({
          key,
          label: PMI_GROUP_LABELS[key],
          location: "",
          activeElements: [...pmiGroupElements(key)],
          hiddenColumns: [],
          rows: [],
        }))
      : defaultPmiGroups();
  }
  // An explicitly emptied group (activeElements: []) stays empty — never a
  // parse accident: only a saved-all-removed configuration collapses here.
  for (const g of groups) {
    if (g.activeElements.length === 0) {
      const raw = o.groups && Array.isArray(o.groups)
        ? (o.groups as Array<Record<string, unknown>>).find((x) => {
            const k = String(x?.key ?? x?.label ?? "");
            return /white|metal|bearing/i.test(k) ? g.key === "bearing" : /store/i.test(k) ? g.key === "stores" : g.key === "workshop";
          })
        : null;
      if (!raw || !Array.isArray(raw.activeElements)) {
        g.activeElements = [...pmiGroupElements(g.key)];
      }
    }
    g.rows = g.rows.slice(0, MAX_ROWS);
  }
  base.groups = groups;
  return base;
}
