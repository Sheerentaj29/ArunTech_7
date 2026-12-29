// ─── PMI Report (Positive Material Identification) PDF generator ───
// COMPLETE REBUILD #2 (client request: remove the previous single-page
// three-group implementation and generate the NEW paged PMI report).
//
// The PDF mirrors the rebuilt editor exactly:
//
//   PAGE 1 — the STANDARD report header of the existing reports (Piping UT /
//     Vessel UT / Tank RLA), rendered from the SAME shared front-page source
//     (report-frontpage.ts): ArunTech logo LEFT in the standard 100 × 75 pt
//     box, the selected client's logo RIGHT, the company name (14 pt bold,
//     blue #1F91BA sampled from the logo), the PMI equipment heading and the
//     report title (13 pt bold) centred between the two logo boxes — the
//     identical header design, alignment, typography and spacing the other
//     reports print. Below it the report information grid in the standard
//     four-column label | value style (12.5 pt, 22 pt rows, #888 borders).
//
//   PAGE 2+ — the PMI Alloy Content table with the reference-image column
//     arrangement: Sl. No. | Job No. | "ALLOY CONTENT (%)" merged heading
//     spanning the element columns Cr Ni Mo Mn Fe V Cu Co and the Alloy
//     identification column. Removed element columns disappear completely
//     (no gaps, no broken borders) and the remaining columns re-distribute
//     the freed width. Long tables paginate: every new page repeats the
//     shared header and the two-level table header, serial numbers continue
//     automatically. The report ends with the COMMON sign-off block (the
//     same renderer every other report uses).
//
// No values are invented: every empty reading prints blank, "—" only marks
// an empty report-information cell (the standard reports' convention).
import PDFDocument from "pdfkit";
import type { Writable } from "stream";
import { existsSync, readFileSync } from "fs";
import { join } from "path";
import { db } from "@/lib/db";
import {
  FONT_BOLD,
  FONT_REGULAR,
  CALIBRI_REGULAR,
  CALIBRI_BOLD,
  MARGIN,
  findServiceLogo,
  loadEmbeddableImage,
  imageSize,
} from "./pipeline-report";
import { drawCommonSignOff, commonSignOffHeight, type SignOffRole } from "./signoff";
import {
  METRO_COMPANY_NAME,
  METRO_COMPANY_ADDRESS,
} from "@/lib/metro-form";
import {
  reportTitleFor,
  fmtReportDateDMY,
} from "@/lib/report-frontpage";
import { WORKSPACE_ROOT } from "@/lib/workspace-root";
import {
  normalizePmiFormState,
  PMI_GROUP_LABELS,
  type PmiFormState,
  type PmiGroup,
} from "@/lib/pmi-form";

// ── A4 portrait geometry (the standard reports' page setup) ──
const PAGE_W = 595.28;
const PAGE_H = 841.89;
const USABLE_W = PAGE_W - 2 * MARGIN;
const PAGE_MAX_Y = PAGE_H - 62;        // content never crosses the page number
const PAGE_HEADER_GAP_BELOW = 10;      // same gap below the header band as the standard reports

// ── Front-page header geometry — the METRO report's header block: a logo
//    cell spanning the company-name / address / heading rows (client
//    request: the PMI report uses the Metro report's branding). ──
const HDR_LOGO_W = 92;
const HDR_NAME_H = 22;
const HDR_ADDR_H = 20;
const HDR_HEAD_H = 20;
const HDR_BORDER = "#555555";

// ── Typography (Calibri / Carlito — the standard reports' faces) ──
const FONT_SIZE_INFO = 12.5;     // standard front-page information grid
const SZ_TABLE = 8.5;            // alloy content table text

const BORDER = "#000000";
const HEAD_FILL = "#E8EEF3";     // table header fill
const GRID_BORDER = "#888888";   // information grid border (standard)
const LINE_W = 0.6;
const MIN_INFO_ROW_H = 22;
const INFO_PAD = 5;
const SIGNOFF_FONTSIZE = 12.5;   // the common sign-off at body size

const INSPECTED_ORG = "Arun Tech Industrial Services Pvt. Ltd.";

type Doc = PDFDocument.PDFDocument;

const GEIST_REGULAR = `${WORKSPACE_ROOT}/node_modules/geist/dist/fonts/geist-sans/Geist-Regular.ttf`;
const GEIST_BOLD = `${WORKSPACE_ROOT}/node_modules/geist/dist/fonts/geist-sans/Geist-Bold.ttf`;

/** Register the same embedded faces the standard reports use (Carlito as
    "Calibri" — metric-compatible — with Geist as the secondary fallback). */
function registerPmiFonts(doc: Doc): void {
  if (existsSync(GEIST_REGULAR)) doc.registerFont("GeistSans", GEIST_REGULAR);
  if (existsSync(GEIST_BOLD)) doc.registerFont("GeistSans-Bold", GEIST_BOLD);
  if (existsSync(CALIBRI_REGULAR)) doc.registerFont("Calibri", CALIBRI_REGULAR);
  if (existsSync(CALIBRI_BOLD)) doc.registerFont("Calibri-Bold", CALIBRI_BOLD);
}

export async function generatePmiReportPdf(stream: Writable, reportId: string): Promise<void> {
  const report = await db.pmiInspection.findUnique({
    where: { id: reportId },
    include: {
      client: { select: { name: true, logoPath: true } },
      inspector: { select: { name: true } },
    },
  });
  if (!report) throw new Error("PMI report not found");

  const form: PmiFormState = normalizePmiFormState(report.formState);
  form.reportNumber = report.reportNumber;
  const customerName = form.customerName || report.client?.name || "";
  const inspectorName = report.inspectorName || report.inspector?.name || "";

  const doc = new PDFDocument({
    size: [PAGE_W, PAGE_H],
    margins: { top: 0, bottom: 0, left: 0, right: 0 },
    bufferPages: true,
    autoFirstPage: true,
  });
  doc.pipe(stream);
  registerPmiFonts(doc);

  const titleText = reportTitleFor("PMI");

  // ── Logo asset — ONLY the ArunTech service logo (client request: the PMI
  //    header displays the company logo, never the client's logo). ──
  let serviceLogoBuf: Buffer | null = null;
  let serviceLogoDims: { w: number; h: number } | null = null;
  const serviceLogoPath = findServiceLogo();
  if (serviceLogoPath) {
    try {
      serviceLogoBuf = await loadEmbeddableImage(serviceLogoPath);
      if (serviceLogoBuf) serviceLogoDims = imageSize(serviceLogoBuf, doc);
    } catch { serviceLogoBuf = null; }
  }

  const stroke = (x: number, y: number, w: number, h: number, color = BORDER, fill?: string): void => {
    doc.save();
    doc.lineWidth(LINE_W).strokeColor(color);
    doc.rect(x, y, w, h);
    if (fill) doc.fill(fill);
    doc.rect(x, y, w, h).stroke();
    doc.restore();
  };

  /** One logo fitted inside the Metro header's logo cell (object-fit:
      contain, centred, never stretched or cropped). A missing logo leaves
      the cell empty — no placeholder text, no other company's logo. */
  const drawHeaderLogo = (
    buf: Buffer | null,
    dims: { w: number; h: number } | null,
    boxX: number,
    boxY: number,
    boxW: number,
    boxH: number,
  ): void => {
    if (buf && dims && dims.w > 0 && dims.h > 0) {
      const availW = boxW * 0.9;
      const availH = boxH * 0.86;
      const ratio = Math.min(availW / dims.w, availH / dims.h);
      const drawW = dims.w * ratio;
      const drawH = dims.h * ratio;
      doc.image(buf, boxX + (boxW - drawW) / 2, boxY + (boxH - drawH) / 2, {
        width: drawW,
        height: drawH,
      });
    }
  };

  // ── Footer — the standard "Page N" (drawn WITHOUT a width so pdfkit's
  //    line wrapper can never push it onto a phantom page). ──
  let pageNo = 0;
  const drawFooter = (): void => {
    pageNo += 1;
    doc.font(FONT_REGULAR).fontSize(7).fillColor("#666666");
    const footerText = `Page ${pageNo}`;
    const footerW = doc.widthOfString(footerText);
    const footerX = MARGIN + (USABLE_W - footerW) / 2;
    doc.text(footerText, footerX, PAGE_H - 18, { lineBreak: false });
    doc.fillColor("#000");
  };

  // ── THE SHARED PAGE HEADER — the METRO report's branding structure
  //    (client request): the ArunTech logo cell on the LEFT spanning the
  //    company-name / address / report-title rows, ONLY the ArunTech logo
  //    (no client logo), NO standalone "PMI" line — the report title is the
  //    single heading below the company details. Same cell borders,
  //    alignment, spacing and typography as the Metro reports' headerBlock.
  //    Returns the content top. ──
  const drawPageHeader = (topY: number): number => {
    const totalH = HDR_NAME_H + HDR_ADDR_H + HDR_HEAD_H;
    // Logo cell — spans all three rows.
    stroke(MARGIN, topY, HDR_LOGO_W, totalH, HDR_BORDER);
    drawHeaderLogo(serviceLogoBuf, serviceLogoDims, MARGIN, topY, HDR_LOGO_W, totalH);
    // Company name row.
    stroke(MARGIN + HDR_LOGO_W, topY, USABLE_W - HDR_LOGO_W, HDR_NAME_H, HDR_BORDER);
    doc.font(FONT_BOLD).fontSize(11).fillColor("#000");
    doc.text(METRO_COMPANY_NAME, MARGIN + HDR_LOGO_W + 5, topY + (HDR_NAME_H - 11) / 2 + 0.5, {
      width: USABLE_W - HDR_LOGO_W - 10,
      align: "left",
      lineBreak: false,
    });
    // Address row.
    stroke(MARGIN + HDR_LOGO_W, topY + HDR_NAME_H, USABLE_W - HDR_LOGO_W, HDR_ADDR_H, HDR_BORDER);
    doc.font(FONT_REGULAR).fontSize(10).fillColor("#000");
    doc.text(METRO_COMPANY_ADDRESS, MARGIN + HDR_LOGO_W + 5, topY + HDR_NAME_H + (HDR_ADDR_H - 10) / 2 + 0.5, {
      width: USABLE_W - HDR_LOGO_W - 10,
      align: "left",
      lineBreak: false,
    });
    // Report title row — the single heading (no standalone "PMI" line).
    stroke(MARGIN + HDR_LOGO_W, topY + HDR_NAME_H + HDR_ADDR_H, USABLE_W - HDR_LOGO_W, HDR_HEAD_H, HDR_BORDER);
    doc.font(FONT_BOLD).fontSize(10.5).fillColor("#000");
    doc.text(titleText, MARGIN + HDR_LOGO_W + 5, topY + HDR_NAME_H + HDR_ADDR_H + (HDR_HEAD_H - 10.5) / 2 + 0.5, {
      width: USABLE_W - HDR_LOGO_W - 10,
      align: "left",
      lineBreak: false,
    });
    doc.fillColor("#000");
    return topY + totalH + PAGE_HEADER_GAP_BELOW;
  };

  // ═══ PAGE 1 — header + report information grid ═══
  drawFooter();
  let y = drawPageHeader(MARGIN);

  const labelW = 120;
  const valueW = (USABLE_W - 2 * labelW) / 2;
  // The report information grid — ONLY the details the client requires for
  // the PMI report (Customer · Customer Address · Date · Report Number ·
  // Instrument Model · Serial Number · Calibration Due Date · Location /
  // Work Shop), in the standard four-column label | value style. The grid
  // is deliberately COMPACT so the first alloy table starts on THIS page,
  // directly below the report header (no forced page break anywhere).
  const infoRows: Array<[string, string]> = [
    ["Customer", customerName || "—"],
    ["Customer Address", form.customerAddress || "—"],
    ["Date", fmtReportDateDMY(form.date || report.inspectionDate)],
    ["Report No.", form.reportNumber || "—"],
    ["Instrument Model", form.instrumentModel || "—"],
    ["Serial Number", form.serialNumber || "—"],
    ["Calibration Due Date", form.calibrationDueDate ? fmtReportDateDMY(form.calibrationDueDate) : "—"],
    ["Location / Work Shop", form.location || report.location || "—"],
  ];
  for (let i = 0; i < infoRows.length; i += 2) {
    const left = infoRows[i];
    const right = infoRows[i + 1] ?? ["", "—"];
    doc.font(FONT_BOLD).fontSize(FONT_SIZE_INFO);
    const leftLabelH = doc.heightOfString(left[0], { width: labelW - 2 * INFO_PAD });
    const rightLabelH = doc.heightOfString(right[0], { width: labelW - 2 * INFO_PAD });
    doc.font(FONT_REGULAR).fontSize(FONT_SIZE_INFO);
    const leftValH = doc.heightOfString(left[1], { width: valueW - 2 * INFO_PAD });
    const rightValH = doc.heightOfString(right[1], { width: valueW - 2 * INFO_PAD });
    const rowH = Math.max(MIN_INFO_ROW_H, leftLabelH, rightLabelH, leftValH, rightValH) + INFO_PAD;

    // Left label | left value | right label | right value — the standard
    // front-page grid (bold labels, regular values, #888 borders).
    let x = MARGIN;
    for (const [txt, w, isLabel] of [
      [left[0], labelW, true],
      [left[1], valueW, false],
      [right[0], labelW, true],
      [right[1], valueW, false],
    ] as Array<[string, number, boolean]>) {
      doc.font(isLabel ? FONT_BOLD : FONT_REGULAR).fontSize(FONT_SIZE_INFO).fillColor("#000");
      stroke(x, y, w, rowH, GRID_BORDER);
      doc.text(txt, x + INFO_PAD, y + INFO_PAD / 2, {
        width: w - 2 * INFO_PAD,
        align: "left",
        height: rowH - INFO_PAD,
        ellipsis: true,
      });
      x += w;
    }
    y += rowH;
  }

  // ═══ THE ALLOY CONTENT TABLES — flowing DIRECTLY below the report header
  //     and the report information grid on the SAME page. Every group in
  //     its SAVED order (fixed tables + every user-created "Add Table"
  //     table): its own heading line — "Location: <typed value>" for the
  //     location tables, the static title for the Bearing group — its own
  //     ONE two-level column header (Sl. No. | Job Number | Heat Number |
  //     Description | ALLOY CONTENT (%) spanning the element columns +
  //     Alloy) and its own rows. Hidden (× removed) columns disappear
  //     completely and the remaining columns re-distribute the width; the
  //     stored values are untouched. A group that outgrows the page
  //     continues with the shared header, its heading and the column header
  //     repeated — never breaking column alignment. Serial numbers continue
  //     automatically and are generated from the row order. ═══
  const GROUP_HEAD_SZ = 10.5;
  const GROUP_HEAD_H = 16;
  const HEAD_TOP_H = 14;
  const HEAD_BOT_H = 14;
  const ROW_H = 17;
  const slW = USABLE_W * 0.06;
  const jobW = USABLE_W * 0.12;
  const heatW = USABLE_W * 0.12;
  const descW = USABLE_W * 0.16;
  const alloyW = USABLE_W * 0.1;

  const drawGroupHeading = (group: PmiGroup): void => {
    // Location tables print the label with the USER-TYPED location; only
    // the Bearing group keeps its static section title. An empty location
    // prints the standard empty marker — nothing is invented.
    const headingText =
      group.key === "bearing"
        ? PMI_GROUP_LABELS.bearing
        : `Location: ${group.location.trim() || "—"}`;
    doc.font(FONT_BOLD).fontSize(GROUP_HEAD_SZ).fillColor("#000");
    doc.text(headingText, MARGIN, y + (GROUP_HEAD_H - GROUP_HEAD_SZ - 1.5) / 2, {
      width: USABLE_W,
      align: "left",
      lineBreak: false,
    });
    y += GROUP_HEAD_H;
  };

  /** The two-level column header of ONE group: row 1 = Sl. No. | Job
      Number | Heat Number | Description (each spanning both rows) |
      ALLOY CONTENT (%) merged over the element columns + Alloy; row 2 =
      element labels + Alloy. Hidden (× removed) columns are omitted and
      the freed width flows back to the element columns. Repeated on every
      page the group occupies — never per row. */
  const drawTableHeader = (group: PmiGroup): void => {
    const active = group.activeElements;
    const showHeat = !group.hiddenColumns.includes("heatNo");
    const showDesc = !group.hiddenColumns.includes("description");
    const fixedW = slW + jobW + (showHeat ? heatW : 0) + (showDesc ? descW : 0) + alloyW;
    const elemW = (USABLE_W - fixedW) / Math.max(1, active.length);
    let x = MARGIN;
    const tableSize = SZ_TABLE;
    const spannedHead = (w: number, label: string): void => {
      stroke(x, y, w, HEAD_TOP_H + HEAD_BOT_H, BORDER, HEAD_FILL);
      doc.font(FONT_BOLD).fontSize(tableSize).fillColor("#000");
      doc.text(label, x, y + HEAD_TOP_H + (HEAD_BOT_H - tableSize - 1.5) / 2, { width: w, align: "center", lineBreak: false });
      x += w;
    };
    stroke(x, y, slW, HEAD_TOP_H + HEAD_BOT_H, BORDER, HEAD_FILL);
    doc.font(FONT_BOLD).fontSize(tableSize).fillColor("#000");
    doc.text("Sl. No.", x, y + HEAD_TOP_H + (HEAD_BOT_H - tableSize - 1.5) / 2, { width: slW, align: "center", lineBreak: false });
    x += slW;
    spannedHead(jobW, "Job Number");
    if (showHeat) spannedHead(heatW, "Heat Number");
    if (showDesc) {
      stroke(x, y, descW, HEAD_TOP_H + HEAD_BOT_H, BORDER, HEAD_FILL);
      doc.font(FONT_BOLD).fontSize(7);
      doc.text("Description", x + 2, y + HEAD_TOP_H + (HEAD_BOT_H - 7 - 1.5) / 2, {
        width: descW - 4,
        align: "center",
        lineBreak: true,
      });
      doc.font(FONT_BOLD).fontSize(tableSize);
      x += descW;
    }
    const spanW = elemW * Math.max(1, active.length) + alloyW;
    stroke(x, y, spanW, HEAD_TOP_H, BORDER, HEAD_FILL);
    doc.font(FONT_BOLD).fontSize(tableSize).fillColor("#000");
    doc.text("ALLOY CONTENT (%)", x, y + (HEAD_TOP_H - tableSize - 1.5) / 2, { width: spanW, align: "center", lineBreak: false });
    let ex = x;
    for (let i = 0; i < active.length; i++) {
      stroke(ex, y + HEAD_TOP_H, elemW, HEAD_BOT_H, BORDER, HEAD_FILL);
      doc.font(FONT_BOLD).fontSize(tableSize).fillColor("#000");
      doc.text(active[i], ex, y + HEAD_TOP_H + (HEAD_BOT_H - tableSize - 1.5) / 2, { width: elemW, align: "center", lineBreak: false });
      ex += elemW;
    }
    stroke(ex, y + HEAD_TOP_H, alloyW, HEAD_BOT_H, BORDER, HEAD_FILL);
    doc.font(FONT_BOLD).fontSize(tableSize).fillColor("#000");
    doc.text("Alloy", ex, y + HEAD_TOP_H + (HEAD_BOT_H - tableSize - 1.5) / 2, { width: alloyW, align: "center", lineBreak: false });
    doc.fillColor("#000");
    y += HEAD_TOP_H + HEAD_BOT_H;
  };

  /** One complete group — heading, column header, rows — starting on the
      current page and paginating cleanly (header + group heading + column
      header repeated) when the rows outgrow the page. */
  const drawGroup = (group: PmiGroup): void => {
    const showHeat = !group.hiddenColumns.includes("heatNo");
    const showDesc = !group.hiddenColumns.includes("description");
    const fixedW = slW + jobW + (showHeat ? heatW : 0) + (showDesc ? descW : 0) + alloyW;
    const elemW = (USABLE_W - fixedW) / Math.max(1, group.activeElements.length);
    const startFreshPage = (): void => {
      doc.addPage({ size: [PAGE_W, PAGE_H], margins: { top: 0, bottom: 0, left: 0, right: 0 } });
      drawFooter();
      y = drawPageHeader(MARGIN);
      drawGroupHeading(group);
      drawTableHeader(group);
    };
    // Keep the group heading together with at least the column header and
    // the first row — never orphan a heading at a page bottom.
    if (y + GROUP_HEAD_H + HEAD_TOP_H + HEAD_BOT_H + ROW_H > PAGE_MAX_Y) startFreshPage();
    else {
      drawGroupHeading(group);
      drawTableHeader(group);
    }

    if (group.rows.length === 0) {
      // An explicitly emptied group prints one dashed placeholder row —
      // never an invented reading.
      if (y + ROW_H > PAGE_MAX_Y) startFreshPage();
      stroke(MARGIN, y, USABLE_W, ROW_H);
      doc.font(FONT_REGULAR).fontSize(SZ_TABLE).fillColor("#999999");
      doc.text("—", MARGIN, y + (ROW_H - SZ_TABLE - 1.5) / 2, { width: USABLE_W, align: "center", lineBreak: false });
      doc.fillColor("#000");
      y += ROW_H;
      return;
    }
    group.rows.forEach((row, ri) => {
      // Paginate: a row that would cross the page ceiling moves to a fresh
      // page (shared header + group heading + column header repeated).
      if (y + ROW_H > PAGE_MAX_Y) startFreshPage();
      let x = MARGIN;
      const h = ROW_H;
      const cell = (txt: string, w: number, align: "center" | "left" = "center"): void => {
        doc.font(FONT_REGULAR).fontSize(SZ_TABLE).fillColor("#000");
        doc.text(txt, x + (align === "left" ? 2 : 0), y + (h - SZ_TABLE - 1.5) / 2, {
          width: w - (align === "left" ? 4 : 0),
          align,
          lineBreak: false,
          ellipsis: true,
        });
        stroke(x, y, w, h);
        x += w;
      };
      // Sl. No. — automatic numbering (correct after any add / delete).
      cell(String(ri + 1), slW);
      cell(row.jobNo, jobW);
      if (showHeat) cell(row.heatNo, heatW);
      if (showDesc) cell(row.description, descW, "left");
      for (let i = 0; i < group.activeElements.length; i++) {
        cell(row.values[group.activeElements[i]] ?? "", elemW);
      }
      cell(row.alloy, alloyW);
      y += h;
    });
    y += 6; // small gap between groups
  };
  for (const group of form.groups) {
    drawGroup(group);
  }
  doc.fillColor("#000");

  // ── Sign-off — the COMMON block every report ends with (Inspected By |
  //     Approved By), on the last page when it fits, else on a fresh page. ──
  const signRoles: SignOffRole[] = [
    {
      label: "Inspected By",
      name: inspectorName || "—",
      designation: "",
      date: fmtReportDateDMY(form.date || report.inspectionDate),
      subline: INSPECTED_ORG,
    },
    {
      label: "Approved By",
      name: form.approverName || "—",
      designation: form.approverDesignation || "—",
      date: "—",
      subline: customerName || "Customer / Client",
    },
  ];
  const signH = commonSignOffHeight(signRoles);
  if (y + 24 + signH > PAGE_MAX_Y) {
    doc.addPage({ size: [PAGE_W, PAGE_H], margins: { top: 0, bottom: 0, left: 0, right: 0 } });
    drawFooter();
    y = drawPageHeader(MARGIN);
  }
  drawCommonSignOff(doc, {
    marginX: MARGIN,
    pageW: PAGE_W,
    y: y + 24,
    roles: signRoles,
    fontRegular: FONT_REGULAR,
    fontBold: FONT_BOLD,
    fontSize: SIGNOFF_FONTSIZE,
    contentText: "#2b2b2b",
    borderColor: "#999999",
  });

  doc.end();
  await new Promise<void>((resolve) => {
    doc.on("end", () => resolve());
  });
}
