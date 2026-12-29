// ─── PMI Alloy Content table — Excel import (header-name mapping) ───
// Reads an uploaded .xlsx / .xls workbook and maps its columns onto the PMI
// table columns BY HEADER NAME (never by position), so a spreadsheet whose
// columns appear in a different order still fills the correct cells.
//
// Behaviour contract (rebuild spec):
//   · the mapped columns are Sl. No. / Job No. / Cr / Ni / Mo / Mn / Fe / V /
//     Cu / Co / Alloy — matched case-, dot-, space-, underscore- and
//     percent-insensitive ("Sl. No", "SL NO.", "sr no" → Sl. No.; "job no"
//     → Job No.; "cr %" → Cr);
//   · the header row is LOCATED, not assumed: the first ~15 rows are scored
//     and the row matching the most known headers wins (this also handles
//     sheets with a merged "Alloy Content (%)" band above the element names);
//   · Sl. No. is never imported — serial numbers are generated from the row
//     order on every surface, so the column is recognized only to locate
//     the header row;
//   · an optional element column that is currently REMOVED from the table
//     still imports into the row's stored values (never into another
//     element) — the values re-appear if the column is restored;
//   · file columns that are not part of the PMI table are NEVER inserted
//     into another column — they are reported as skipped;
//   · decimal and text values are preserved exactly as stored in the sheet
//     (numbers print via the shortest round-tripping representation, so
//     0.25 stays "0.25" and 84.19 stays "84.19");
//   · nothing is fabricated: a column the file does not contain stays empty
//     in the imported rows;
//   · the caller decides what happens to the table — the import returns the
//     parsed rows + a full mapping summary, and the editor shows the
//     summary with an explicit REPLACE confirmation (no silent duplication
//     of previously imported rows).
//
// The xlsx package is loaded lazily so it stays out of the initial client
// bundle — it is only fetched when the user actually uploads a file.
import type { PmiElement } from "./pmi-form";

export interface PmiExcelRow {
  jobNo: string;
  /** Heat Number — imported from the file when the column exists. */
  heatNo: string;
  /** Description — imported from the file when the column exists. */
  description: string;
  /** Row-level location when the file carries a Location column — used by
      the editor to route rows into the matching location table (rows
      without a location go to the chosen target table). */
  location: string;
  /** Element readings keyed by element label — ALL elements are present
      (missing values are ""), so the result can replace the table rows
      wholesale without touching any other column's data. */
  values: Record<PmiElement | string, string>;
  alloy: string;
}

export interface PmiExcelSummary {
  fileName: string;
  sheetName: string;
  /** 1-based sheet row number where the header row was found. */
  headerRow: number;
  /** Mapped PMI columns actually found in the file (display labels). */
  mappedColumns: string[];
  /** Known PMI columns (excluding auto-numbered Sl. No.) that the file
      does not contain — reported to the user, never fabricated. */
  missingColumns: string[];
  /** File headers that map to no PMI column — reported as skipped. */
  unknownColumns: string[];
  /** Element columns whose values were imported while the column is
      currently removed from the table (values kept, hidden until restore). */
  removedColumnHits: string[];
  /** True when the file carried a Location column and the rows are routed
      per location by the editor. */
  locationMapped: boolean;
  rows: PmiExcelRow[];
}

/** User-facing parse failure (shown verbatim in the editor). */
export class PmiExcelError extends Error {}

// ── Header recognition ────────────────────────────────────────────────────
// Normalized key: lowercase, dots / spaces / underscores / hyphens /
// percent signs / parentheses stripped. Aliases map onto the table fields.
const ELEMENTS = ["Cr", "Ni", "Mo", "Mn", "Fe", "V", "Cu", "Co", "Sn", "Sb", "Pb"] as const;

function normHeader(h: unknown): string {
  return String(h ?? "")
    .trim()
    .toLowerCase()
    .replace(/[\s._\-()%]/g, "");
}

const SLNO_ALIASES = new Set(["slno", "sno", "srno", "serialno", "sl", "sln"]);
const JOBNO_ALIASES = new Set(["jobno", "job", "jobnumber", "jobcardno", "jobno1"]);
const HEATNO_ALIASES = new Set(["heatno", "heat", "heatnumber", "heatno1", "heatcodes"]);
const DESC_ALIASES = new Set([
  "description",
  "desc",
  "componentdescription",
  "componentdesc",
  "itemdescription",
  "descriptionofcomponent",
  "descriptionofitem",
]);
const LOCATION_ALIASES = new Set(["location", "loc", "locationofcomponent", "tablelocation"]);
const ALLOY_ALIASES = new Set(["alloy", "al", "alloytype", "alloyidentification", "alloygrade"]);

/** One known table field the sheet header can match. */
type FieldKey =
  | "slno"
  | "jobno"
  | "heatno"
  | "description"
  | "location"
  | "alloy"
  | (typeof ELEMENTS)[number];

function matchField(header: unknown): FieldKey | null {
  const n = normHeader(header);
  if (n === "") return null;
  if (SLNO_ALIASES.has(n)) return "slno";
  if (JOBNO_ALIASES.has(n)) return "jobno";
  if (HEATNO_ALIASES.has(n)) return "heatno";
  if (DESC_ALIASES.has(n)) return "description";
  if (LOCATION_ALIASES.has(n)) return "location";
  if (ALLOY_ALIASES.has(n)) return "alloy";
  for (const el of ELEMENTS) if (n === el.toLowerCase()) return el;
  return null;
}

/** Human-readable display labels for the summary messages. */
const FIELD_LABEL: Record<FieldKey, string> = {
  slno: "Sl. No.",
  jobno: "Job Number",
  heatno: "Heat Number",
  description: "Description",
  location: "Location",
  alloy: "Alloy",
  Cr: "Cr",
  Ni: "Ni",
  Mo: "Mo",
  Mn: "Mn",
  Fe: "Fe",
  V: "V",
  Cu: "Cu",
  Co: "Co",
  Sn: "Sn",
  Sb: "Sb",
  Pb: "Pb",
};

/** Number → string with the shortest round-tripping representation
    (0.25 → "0.25", 84.19 → "84.19", 2 → "2") — no float noise, no
    scientific notation for the magnitudes PMI readings use. */
function numToStr(n: number): string {
  if (!Number.isFinite(n)) return "";
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  if (Math.abs(n) >= 1e-6 && Math.abs(n) < 1e15) return String(n);
  return n.toExponential(6).replace(/\.?0+e/, "e");
}

function cellToStr(v: unknown): string {
  if (v === null || v === undefined) return "";
  if (typeof v === "number") return numToStr(v);
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  return String(v).trim();
}

const HEADER_SCAN_ROWS = 15;

/** Parse an uploaded Excel file into mapped PMI rows + a full summary.
    Throws PmiExcelError with a user-facing message when nothing can be
    imported correctly (unreadable file, no header row, no mappable
    columns). */
export async function importPmiExcelFile(
  file: File,
  /** The element columns currently shown — used only to report which
      imported columns are hidden (removed) in the table. */
  activeElements: string[],
): Promise<PmiExcelSummary> {
  // Lazy-load SheetJS — the parser only travels to the browser when an
  // import actually happens.
  const XLSX = await import("xlsx");

  let wb: ReturnType<typeof XLSX.read>;
  try {
    const buf = await file.arrayBuffer();
    wb = XLSX.read(buf, { type: "array" });
  } catch {
    throw new PmiExcelError(
      "The file could not be read as an Excel workbook. Please upload a valid .xlsx or .xls file.",
    );
  }
  const sheetName = wb.SheetNames[0];
  if (!sheetName) {
    throw new PmiExcelError("The workbook contains no sheets — there is nothing to import.");
  }
  const sheet = wb.Sheets[sheetName];
  const grid = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: "",
    blankrows: false,
  });

  // ── Locate the header row: score the first rows by known-header hits. ──
  let headerIdx = -1;
  let bestScore = 0;
  let bestMap: Map<number, FieldKey> | null = null;
  const scanLimit = Math.min(HEADER_SCAN_ROWS, grid.length);
  for (let r = 0; r < scanLimit; r++) {
    const row = grid[r] ?? [];
    const map = new Map<number, FieldKey>();
    for (let c = 0; c < row.length; c++) {
      const f = matchField(row[c]);
      // First occurrence of each field wins (a repeated header is ignored).
      if (f && ![...map.values()].includes(f)) map.set(c, f);
    }
    const score = [...map.values()].filter((f) => f !== "slno").length;
    if (score > bestScore) {
      bestScore = score;
      bestMap = map;
      headerIdx = r;
    }
  }
  // A header row must map at least Job No., Alloy or ONE element column —
  // otherwise nothing can be placed correctly and the import is refused
  // instead of importing incorrect data.
  if (!bestMap || bestScore < 1) {
    throw new PmiExcelError(
      "No PMI header row could be found in the file. Expected column headers: " +
        "Sl. No., Job Number, Heat Number, Description, Cr, Ni, Mo, Mn, Fe, V, Cu, Co, Alloy" +
        " (a Location column is optional and routes rows into the matching location table). " +
        "Please check the sheet and try again.",
    );
  }

  // ── Column map + reporting lists ──
  const colByField = new Map<FieldKey, number>();
  for (const [c, f] of bestMap) if (!colByField.has(f)) colByField.set(f, c);

  const mappedColumns: string[] = [];
  for (const el of ELEMENTS) if (colByField.has(el)) mappedColumns.push(FIELD_LABEL[el]);
  if (colByField.has("jobno")) mappedColumns.unshift("Job Number");
  if (colByField.has("heatno")) mappedColumns.splice(1, 0, "Heat Number");
  if (colByField.has("description")) mappedColumns.push("Description");
  if (colByField.has("location")) mappedColumns.push("Location");
  if (colByField.has("alloy")) mappedColumns.push("Alloy");

  const missingColumns: string[] = [];
  if (!colByField.has("jobno")) missingColumns.push("Job Number");
  if (!colByField.has("heatno")) missingColumns.push("Heat Number");
  if (!colByField.has("description")) missingColumns.push("Description");
  for (const el of ELEMENTS) if (!colByField.has(el)) missingColumns.push(FIELD_LABEL[el]);
  if (!colByField.has("alloy")) missingColumns.push("Alloy");

  // File headers at the chosen header row that map to no PMI column.
  const headerRowArr = grid[headerIdx] ?? [];
  const unknownColumns: string[] = [];
  for (let c = 0; c < headerRowArr.length; c++) {
    const raw = String(headerRowArr[c] ?? "").trim();
    if (raw === "") continue;
    if (!bestMap.has(c)) unknownColumns.push(raw);
  }

  // Element columns whose values will be stored while the column is
  // currently removed (never shown until the user restores it).
  const removedColumnHits = [...colByField.keys()].filter(
    (f) => (ELEMENTS as readonly string[]).includes(f) && !activeElements.includes(f),
  );

  // ── Data rows below the header ──
  const rows: PmiExcelRow[] = [];
  for (let r = headerIdx + 1; r < grid.length; r++) {
    const row = grid[r] ?? [];
    const jobNo = colByField.has("jobno") ? cellToStr(row[colByField.get("jobno") as number]) : "";
    const heatNo = colByField.has("heatno") ? cellToStr(row[colByField.get("heatno") as number]) : "";
    const description =
      colByField.has("description") ? cellToStr(row[colByField.get("description") as number]) : "";
    const location =
      colByField.has("location") ? cellToStr(row[colByField.get("location") as number]) : "";
    const alloy = colByField.has("alloy") ? cellToStr(row[colByField.get("alloy") as number]) : "";
    const values: Record<string, string> = {};
    for (const el of ELEMENTS) {
      values[el] = colByField.has(el) ? cellToStr(row[colByField.get(el) as number]) : "";
    }
    // Skip rows with no data at all in the mapped columns (blank / spacer
    // rows) — they must not become empty table rows.
    const hasData =
      jobNo !== "" ||
      heatNo !== "" ||
      description !== "" ||
      alloy !== "" ||
      Object.values(values).some((v) => v !== "");
    if (!hasData) continue;
    rows.push({ jobNo, heatNo, description, location, values, alloy });
  }

  if (rows.length === 0) {
    throw new PmiExcelError(
      "The header row was found, but no data rows were detected below it — there is nothing to import.",
    );
  }

  return {
    fileName: file.name,
    sheetName,
    headerRow: headerIdx + 1,
    mappedColumns,
    missingColumns,
    unknownColumns,
    removedColumnHits,
    locationMapped: colByField.has("location"),
    rows,
  };
}
