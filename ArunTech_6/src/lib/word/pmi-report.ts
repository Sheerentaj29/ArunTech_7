// ─── PMI Report (Positive Material Identification) — WORD (.docx) generator ───
// The editable counterpart of generatePmiReportPdf (src/lib/pdf/pmi-report.ts),
// built directly on the docx package. It mirrors the PDF structure exactly:
//
//   · the Metro-style header block (company name + address + report title),
//   · the report information grid (Customer · Customer Address · Date ·
//     Report Number · Instrument Model · Serial Number · Calibration Due
//     Date · Location / Work Shop),
//   · EVERY alloy-content table in its saved order — each with its own
//     "Location: <typed value>" heading (the Bearing group keeps its static
//     title), exactly ONE two-level column header (Sl. No. | Job Number |
//     Heat Number | Description | ALLOY CONTENT (%) over the element
//     columns + Alloy) and its data rows with automatic serial numbers,
//   · hidden (× removed) columns are omitted consistently with the PDF —
//     the stored values are untouched,
//   · the common sign-off block (Inspected By | Approved By).
//
// No values are invented: an empty reading prints an empty cell.
import { db } from "@/lib/db";
import {
  AlignmentType,
  Document,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import { fmtReportDateDMY } from "@/lib/report-frontpage";
import { METRO_COMPANY_NAME, METRO_COMPANY_ADDRESS } from "@/lib/metro-form";
import { reportTitleFor } from "@/lib/report-frontpage";
import {
  normalizePmiFormState,
  PMI_GROUP_LABELS,
  type PmiFormState,
  type PmiGroup,
} from "@/lib/pmi-form";

const INSPECTED_ORG = "Arun Tech Industrial Services Pvt. Ltd.";
const BORDER = { style: "single" as const, size: 4, color: "555555" };
const HEAD_FILL = "E8EEF3";

const cellMargins = { top: 40, bottom: 40, left: 60, right: 60 };

function textCell(opts: {
  text: string;
  bold?: boolean;
  size?: number;
  fill?: string;
  rowSpan?: number;
  columnSpan?: number;
  align?: (typeof AlignmentType)[keyof typeof AlignmentType];
  widthPct?: number;
}): TableCell {
  return new TableCell({
    rowSpan: opts.rowSpan,
    columnSpan: opts.columnSpan,
    shading: opts.fill ? { fill: opts.fill } : undefined,
    margins: cellMargins,
    verticalAlign: "center" as never,
    width: opts.widthPct
      ? { size: opts.widthPct, type: WidthType.PERCENTAGE }
      : undefined,
    children: [
      new Paragraph({
        alignment: opts.align ?? AlignmentType.CENTER,
        children: [
          new TextRun({
            text: opts.text,
            bold: opts.bold ?? false,
            size: opts.size ?? 18, // half-points → 9 pt
          }),
        ],
      }),
    ],
  });
}

function infoCell(text: string, isLabel: boolean, widthPct: number): TableCell {
  return new TableCell({
    margins: cellMargins,
    width: { size: widthPct, type: WidthType.PERCENTAGE },
    children: [
      new Paragraph({
        alignment: AlignmentType.LEFT,
        children: [new TextRun({ text, bold: isLabel, size: 21 })],
      }),
    ],
  });
}

/** One complete alloy-content table — heading, ONE two-level header, rows. */
function groupTable(group: PmiGroup): (Paragraph | Table)[] {
  const out: (Paragraph | Table)[] = [];
  const headingText =
    group.key === "bearing"
      ? PMI_GROUP_LABELS.bearing
      : `Location: ${group.location.trim() || ""}`;
  out.push(
    new Paragraph({
      spacing: { before: 240, after: 80 },
      children: [new TextRun({ text: headingText, bold: true, size: 22 })],
    }),
  );

  const showHeat = !group.hiddenColumns.includes("heatNo");
  const showDesc = !group.hiddenColumns.includes("description");
  const active = group.activeElements;
  const headerRow1 = new TableRow({
    tableHeader: true,
    children: [
      textCell({ text: "Sl. No.", bold: true, fill: HEAD_FILL, rowSpan: 2, widthPct: 6 }),
      textCell({ text: "Job Number", bold: true, fill: HEAD_FILL, rowSpan: 2, widthPct: 12 }),
      ...(showHeat
        ? [textCell({ text: "Heat Number", bold: true, fill: HEAD_FILL, rowSpan: 2, widthPct: 12 })]
        : []),
      ...(showDesc
        ? [textCell({ text: "Description", bold: true, fill: HEAD_FILL, rowSpan: 2, widthPct: 16 })]
        : []),
      textCell({
        text: "ALLOY CONTENT (%)",
        bold: true,
        fill: HEAD_FILL,
        columnSpan: active.length + 1,
      }),
    ],
  });
  const headerRow2 = new TableRow({
    tableHeader: true,
    children: [
      ...active.map((el) => textCell({ text: el, bold: true, fill: HEAD_FILL })),
      textCell({ text: "Alloy", bold: true, fill: HEAD_FILL, widthPct: 10 }),
    ],
  });

  const dataRows = group.rows.map((row, ri) => {
    const cells = [
      textCell({ text: String(ri + 1) }),
      textCell({ text: row.jobNo }),
      ...(showHeat ? [textCell({ text: row.heatNo })] : []),
      ...(showDesc ? [textCell({ text: row.description, align: AlignmentType.LEFT })] : []),
      ...active.map((el) => textCell({ text: row.values[el] ?? "" })),
      textCell({ text: row.alloy }),
    ];
    return new TableRow({ children: cells });
  });

  out.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: BORDER, bottom: BORDER, left: BORDER, right: BORDER,
        insideHorizontal: BORDER, insideVertical: BORDER,
      },
      rows: [headerRow1, headerRow2, ...dataRows],
    }),
  );
  return out;
}

export async function generatePmiReportWord(reportId: string): Promise<Buffer> {
  const report = await db.pmiInspection.findUnique({
    where: { id: reportId },
    include: {
      client: { select: { name: true } },
      inspector: { select: { name: true } },
    },
  });
  if (!report) throw new Error("PMI report not found");

  const form: PmiFormState = normalizePmiFormState(report.formState);
  form.reportNumber = report.reportNumber;
  const customerName = form.customerName || report.client?.name || "";
  const inspectorName = report.inspectorName || report.inspector?.name || "";

  const children: (Paragraph | Table)[] = [];

  // ── Header block — the Metro structure the PDF prints ──
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [new TextRun({ text: METRO_COMPANY_NAME, bold: true, size: 24 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [new TextRun({ text: METRO_COMPANY_ADDRESS, size: 20 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 160 },
      children: [new TextRun({ text: reportTitleFor("PMI"), bold: true, size: 22 })],
    }),
  );

  // ── Report information grid — label | value × 2 columns, like the PDF ──
  const infoRows: Array<[string, string]> = [
    ["Customer", customerName || ""],
    ["Customer Address", form.customerAddress || ""],
    ["Date", fmtReportDateDMY(form.date || report.inspectionDate)],
    ["Report No.", form.reportNumber || ""],
    ["Instrument Model", form.instrumentModel || ""],
    ["Serial Number", form.serialNumber || ""],
    ["Calibration Due Date", form.calibrationDueDate ? fmtReportDateDMY(form.calibrationDueDate) : ""],
    ["Location / Work Shop", form.location || report.location || ""],
  ];
  for (let i = 0; i < infoRows.length; i += 2) {
    const left = infoRows[i];
    const right = infoRows[i + 1] ?? ["", ""];
    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          top: BORDER, bottom: BORDER, left: BORDER, right: BORDER,
          insideHorizontal: BORDER, insideVertical: BORDER,
        },
        rows: [
          new TableRow({
            children: [
              infoCell(left[0], true, 20),
              infoCell(left[1], false, 30),
              infoCell(right[0], true, 20),
              infoCell(right[1], false, 30),
            ],
          }),
        ],
      }),
    );
  }

  // ── Every alloy-content table in its saved order ──
  for (const group of form.groups) {
    children.push(...groupTable(group));
  }

  // ── Sign-off block ──
  children.push(
    new Paragraph({ spacing: { before: 400 }, children: [] }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: BORDER, bottom: BORDER, left: BORDER, right: BORDER,
        insideHorizontal: BORDER, insideVertical: BORDER,
      },
      rows: [
        new TableRow({
          children: [
            textCell({ text: "Inspected By", bold: true, align: AlignmentType.LEFT }),
            textCell({ text: "Approved By", bold: true, align: AlignmentType.LEFT }),
          ],
        }),
        new TableRow({
          children: [
            textCell({ text: `${inspectorName || ""} — ${INSPECTED_ORG}`, align: AlignmentType.LEFT }),
            textCell({
              text: `${form.approverName || ""}${form.approverDesignation ? `, ${form.approverDesignation}` : ""} — ${customerName || "Customer / Client"}`,
              align: AlignmentType.LEFT,
            }),
          ],
        }),
        new TableRow({
          children: [
            textCell({ text: `Date: ${fmtReportDateDMY(form.date || report.inspectionDate)}`, align: AlignmentType.LEFT }),
            textCell({ text: "Signature: ______________________", align: AlignmentType.LEFT }),
          ],
        }),
      ],
    }),
  );

  const doc = new Document({
    sections: [{ children }],
  });
  return Packer.toBuffer(doc);
}
