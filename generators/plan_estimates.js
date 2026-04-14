'use strict';
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, LevelFormat, TableOfContents
} = require('docx');
const fs = require('fs');

// ── Palette ───────────────────────────────────────────────────────────────────
const NAVY   = "1F4E79", BLUE  = "2E75B6", LB   = "D6E4F0";
const TEAL   = "1F6B75", LT    = "D6EDF0";
const GREEN  = "375623", LG    = "E2EFDA";
const ORANGE = "C75B00", LO    = "FFF2CC";
const RED    = "DC3545", LR    = "FCE4D6";
const PURPLE = "6554C0", LP    = "EAE6FF";
const GREY   = "F2F2F2", GREY2 = "595959", WHITE = "FFFFFF";

// ── Borders ───────────────────────────────────────────────────────────────────
const b1   = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const bAll = { top: b1, bottom: b1, left: b1, right: b1 };
const bNone = { style: BorderStyle.NONE, size: 0, color: WHITE };
const bNoneAll = { top: bNone, bottom: bNone, left: bNone, right: bNone };

// ── Typography ────────────────────────────────────────────────────────────────
const H1 = t => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text: t, bold: true, color: NAVY, size: 32, font: "Arial" })],
  spacing: { before: 400, after: 120 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: BLUE, space: 4 } },
});
const H2 = t => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  children: [new TextRun({ text: t, bold: true, color: BLUE, size: 26, font: "Arial" })],
  spacing: { before: 280, after: 80 },
});
const H3 = t => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  children: [new TextRun({ text: t, bold: true, color: TEAL, size: 22, font: "Arial" })],
  spacing: { before: 180, after: 60 },
});
const BODY = t => new Paragraph({
  children: [new TextRun({ text: t, font: "Arial", size: 22 })],
  spacing: { before: 60, after: 60 },
});
const NOTE = t => new Paragraph({
  children: [new TextRun({ text: t, font: "Arial", size: 20, italics: true, color: GREY2 })],
  spacing: { before: 40, after: 60 },
});
const BUL = t => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  children: [new TextRun({ text: t, font: "Arial", size: 22 })],
  spacing: { before: 40, after: 40 },
});
const GAP = () => new Paragraph({ children: [new TextRun({ text: "", font: "Arial", size: 16 })], spacing: { before: 60, after: 60 } });
const PB  = () => new Paragraph({ children: [new PageBreak()] });

// ── Cell helpers ──────────────────────────────────────────────────────────────
const hCell = (t, w, fill = NAVY) => new TableCell({
  borders: bAll, width: { size: w, type: WidthType.DXA },
  shading: { fill, type: ShadingType.CLEAR },
  margins: { top: 100, bottom: 100, left: 150, right: 150 },
  children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, color: WHITE, font: "Arial", size: 20 })] })],
});
const dCell = (t, w, fill = WHITE, bold = false, color = "000000") => new TableCell({
  borders: bAll, width: { size: w, type: WidthType.DXA },
  shading: { fill, type: ShadingType.CLEAR },
  margins: { top: 80, bottom: 80, left: 150, right: 150 },
  children: [new Paragraph({ children: [new TextRun({ text: t, font: "Arial", size: 20, bold, color })] })],
});
const lCell = (t, w) => new TableCell({
  borders: bAll, width: { size: w, type: WidthType.DXA },
  shading: { fill: LB, type: ShadingType.CLEAR },
  margins: { top: 80, bottom: 80, left: 150, right: 150 },
  children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, font: "Arial", size: 20, color: NAVY })] })],
});

const AF = i => i % 2 === 0 ? WHITE : GREY;
const hRow = (labels, widths, fill = NAVY) =>
  new TableRow({ tableHeader: true, children: labels.map((l, i) => hCell(l, widths[i], fill)) });
const dRow = (cells, widths, idx = 0, options = []) =>
  new TableRow({ children: cells.map((c, i) => {
    const opt = options[i] || {};
    return dCell(c, widths[i], opt.fill || AF(idx), opt.bold || false, opt.color || "000000");
  })});

// ── Banner ────────────────────────────────────────────────────────────────────
const banner = (t, fill = NAVY) => new Table({
  width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
  rows: [new TableRow({ children: [new TableCell({
    borders: bAll, width: { size: 9360, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 100, bottom: 100, left: 180, right: 180 },
    children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, color: WHITE, font: "Arial", size: 22 })] })],
  })] })],
});

// ── Two-column label/value meta row ───────────────────────────────────────────
const metaRow = (label, value, shade = false) =>
  new TableRow({ children: [lCell(label, 3000), dCell(value, 6360, shade ? GREY : WHITE)] });

// ── Totals row (bold, coloured background) ────────────────────────────────────
const totalRow = (cells, widths, fill = LB, textColor = NAVY) =>
  new TableRow({ children: cells.map((c, i) => new TableCell({
    borders: bAll, width: { size: widths[i], type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 100, bottom: 100, left: 150, right: 150 },
    children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, font: "Arial", size: 20, color: textColor })] })],
  }))});

// ═════════════════════════════════════════════════════════════════════════════
// COVER PAGE
// ═════════════════════════════════════════════════════════════════════════════
function cover() {
  return [
    GAP(), GAP(), GAP(),
    new Paragraph({ alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: "PROJECT PLAN & ESTIMATES", bold: true, font: "Arial", size: 52, color: NAVY })],
      spacing: { before: 200, after: 160 } }),
    new Paragraph({ alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: "High-Level Effort  \u00B7  FTE Allocation  \u00B7  Cost  \u00B7  Timeline", font: "Arial", size: 32, color: BLUE })],
      spacing: { after: 60 } }),
    new Paragraph({ alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: "Hybrid / Flexible Methodology  \u00B7  PMBOK  \u00B7  PRINCE2  \u00B7  SAFe  \u00B7  PERT", font: "Arial", size: 20, italics: true, color: GREY2 })],
      spacing: { after: 400 } }),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3000, 6360],
      rows: [
        metaRow("Project Name",        "[Project Name]"),
        metaRow("Project ID",          "[ORG]-PROJ-[YYYY]-[NNN]", true),
        metaRow("Document ID",         "[ORG]-PLAN-[PROJECT]-v1.0"),
        metaRow("Charter Reference",   "[ORG]-CHARTER-[PROJECT]-v1.0", true),
        metaRow("SRS Reference",       "[ORG]-SRS-[PROJECT]-v1.0"),
        metaRow("Estimation Date",     "[YYYY-MM-DD]", true),
        metaRow("Prepared By",         "[Name, Title]"),
        metaRow("Estimation Method",   "\u2610 Analogous    \u2610 Parametric (COCOMO II)    \u2610 Bottom-Up    \u2610 Three-Point (PERT)    \u2610 Velocity-Based", true),
        metaRow("Confidence Level",    "\u2610 \u00B130% ROM    \u2610 \u00B120% Budget    \u2610 \u00B110% Definitive"),
        metaRow("Version / Status",    "1.0  \u2014  \u2610 Draft    \u2610 In Review    \u2610 Approved    \u2610 Baselined", true),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// DOCUMENT CONTROL
// ═════════════════════════════════════════════════════════════════════════════
function docControl() {
  const vW = [900, 1600, 2200, 2520, 2140];
  return [
    H1("Document Control"),
    H2("Version History"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: vW,
      rows: [
        hRow(["Version", "Date", "Author", "Change Summary", "Status"], vW),
        dRow(["1.0", "[YYYY-MM-DD]", "[Author]", "Initial estimate", "Draft"], vW, 0),
        dRow(["",    "",             "",           "",                ""],      vW, 1),
      ],
    }),
    GAP(),
    H2("Approvals"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3120, 3120, 3120],
      rows: [
        hRow(["Name  /  Title", "Role", "Signature  /  Date"], [3120, 3120, 3120]),
        dRow(["[Name]", "Project Sponsor",   "________________    ____________"], [3120, 3120, 3120], 0),
        dRow(["[Name]", "Project Manager",   "________________    ____________"], [3120, 3120, 3120], 1),
        dRow(["[Name]", "Finance Controller","________________    ____________"], [3120, 3120, 3120], 0),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 1 — EXECUTIVE SUMMARY
// ═════════════════════════════════════════════════════════════════════════════
function section1() {
  const W = [3600, 2880, 2880];
  return [
    H1("1.  Executive Summary"),
    NOTE("At-a-glance baseline. All figures are estimates at the stated confidence level. Actuals will be tracked against this baseline throughout delivery."),
    GAP(),
    banner("ESTIMATE BASELINE  \u2014  All figures subject to stated confidence range", NAVY),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3960, 2700, 2700],
      rows: [
        hRow(["Metric", "Estimate", "Confidence Range"], [3960, 2700, 2700], TEAL),
        dRow(["Total Effort",           "[XX] person-months",       "\u00B1[20]%"],   [3960, 2700, 2700], 0),
        dRow(["Total Cost (Baseline)",  "$[XXX,XXX]",                "\u00B1[20]%"],   [3960, 2700, 2700], 1),
        dRow(["Management Reserve",     "$[XX,XXX]  (10% of base)",  "Sponsor-controlled"], [3960, 2700, 2700], 0),
        dRow(["Total Budget",           "$[XXX,XXX]",                "\u00B1[20]%"],   [3960, 2700, 2700], 1),
        dRow(["Project Duration",       "[N] months  ([Start] \u2013 [End])", "\u00B1[1] month"], [3960, 2700, 2700], 0),
        dRow(["Team Peak Size",         "[N] FTE (Phase 1 plateau)", "Resource-dependent"],  [3960, 2700, 2700], 1),
        dRow(["Number of Sprints / PIs","[N] sprints  ([N] PIs)",    "Velocity-dependent"],  [3960, 2700, 2700], 0),
        dRow(["Recommended Confidence", "P85 for external commitments; P50 for internal planning", "See Section 7"], [3960, 2700, 2700], 1),
      ],
    }),
    GAP(),
    H2("1.1  Key Milestone Dates"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1200, 3360, 2400, 2400],
      rows: [
        hRow(["ID", "Milestone", "Target Date", "Status"], [1200, 3360, 2400, 2400], TEAL),
        dRow(["MS-001", "Project kick-off — charter approved; team onboarded",    "[YYYY-MM-DD]", "\u2610 Pending    \u2610 Done"], [1200, 3360, 2400, 2400], 0),
        dRow(["MS-002", "Architecture review — design approved",                  "[YYYY-MM-DD]", "\u2610 Pending    \u2610 Done"], [1200, 3360, 2400, 2400], 1),
        dRow(["MS-003", "Phase 1 complete — core features implemented and tested","[YYYY-MM-DD]", "\u2610 Pending    \u2610 Done"], [1200, 3360, 2400, 2400], 0),
        dRow(["MS-004", "UAT sign-off — business owner acceptance",               "[YYYY-MM-DD]", "\u2610 Pending    \u2610 Done"], [1200, 3360, 2400, 2400], 1),
        dRow(["MS-005", "Production go-live — sponsor approval granted",          "[YYYY-MM-DD]", "\u2610 Pending    \u2610 Done"], [1200, 3360, 2400, 2400], 0),
        dRow(["MS-006", "Project closure — lessons learned; benefits baseline set","[YYYY-MM-DD]", "\u2610 Pending    \u2610 Done"], [1200, 3360, 2400, 2400], 1),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 2 — ESTIMATION METHODOLOGY
// ═════════════════════════════════════════════════════════════════════════════
function section2() {
  return [
    H1("2.  Estimation Methodology"),
    BODY("This section describes the techniques used to derive the estimates in this document, the inputs used, and the rationale for the chosen approach. Documenting methodology enables reviewers to validate assumptions and allows re-estimation as scope is refined."),
    GAP(),
    H2("2.1  Techniques Applied"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 2160, 2400, 2400],
      rows: [
        hRow(["Technique", "Applied To", "Accuracy", "Rationale"], [2400, 2160, 2400, 2400]),
        dRow(["Analogous (Top-Down)",           "Overall project size",          "\u00B130%  (ROM)",     "Early-stage planning; similar prior projects referenced"], [2400, 2160, 2400, 2400], 0),
        dRow(["Three-Point / PERT  E=(O+4M+P)/6","High-uncertainty work packages","Varies by \u03C3",    "Quantifies uncertainty; produces P50/P70/P85 ranges"],     [2400, 2160, 2400, 2400], 1),
        dRow(["Bottom-Up (Work Package)",        "WBS phases and epics",          "\u00B110\u201315%",   "Aggregates task-level effort; best accuracy achievable"],   [2400, 2160, 2400, 2400], 0),
        dRow(["Velocity-Based (Agile)",          "Sprint / PI delivery forecast", "Velocity-dependent",  "Historical velocity ([N] SP/sprint) converted to duration"],[2400, 2160, 2400, 2400], 1),
        dRow(["Expert Judgment",                 "Novel / uncharted work items",  "Subjective; \u00B120%","Supplements quantitative techniques; documented per item"], [2400, 2160, 2400, 2400], 0),
      ],
    }),
    GAP(),
    H2("2.2  Estimation Inputs"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3600, 5760],
      rows: [
        hRow(["Input", "Value / Reference"], [3600, 5760]),
        dRow(["SRS Requirements baseline",          "SRS [ORG]-SRS-[PROJECT]-v1.0  \u2014  [N] FRs  +  [N] NFRs  +  [N] User Stories"], [3600, 5760], 0),
        dRow(["Epic / Story Point estimate",        "[N] total story points across [N] Epics (see Section 3 WBS)"], [3600, 5760], 1),
        dRow(["Historical velocity baseline",       "[N] SP/sprint  (average of prior [N] sprints; or benchmark if first project)"], [3600, 5760], 0),
        dRow(["Team experience level",              "[ ] Junior  [ ] Mixed  [ ] Senior  \u2014  impacts COCOMO EAF and PERT pessimistic"],   [3600, 5760], 1),
        dRow(["Technology risk level",              "[ ] Low (proven stack)  [ ] Medium  [ ] High (new technology)"],                          [3600, 5760], 0),
        dRow(["Requirements stability",             "[ ] Stable (SRS approved)  [ ] Partially defined  [ ] Volatile"],                         [3600, 5760], 1),
        dRow(["Similar past project reference",     "[Project Name]  \u2014  [N] months  \u00B7  [N] FTE  \u00B7  $[X] cost (analogous basis)"], [3600, 5760], 0),
        dRow(["PERT formula",                       "E = (O + 4M + P) \u00F7 6  \u00B7  \u03C3 = (P \u2212 O) \u00F7 6  \u00B7  P85 \u2248 E + 1.04\u03C3"], [3600, 5760], 1),
        dRow(["FTE loaded monthly cost (blended)",  "$[X,XXX] / month / FTE (salary + benefits + overhead at [150]% load factor)"],              [3600, 5760], 0),
        dRow(["Contractor day rate",                "$[XXX] / day  ([N] working days/month  \u2014  [N] contractor roles)"],                     [3600, 5760], 1),
      ],
    }),
    GAP(),
    H2("2.3  Estimation Confidence Progression"),
    NOTE("PMBOK standard: estimate accuracy tightens as planning matures and scope is defined. This document reflects the current planning stage."),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2800, 2200, 2160, 2200],
      rows: [
        hRow(["Planning Stage", "Estimate Type", "Typical Range", "This Document"], [2800, 2200, 2160, 2200]),
        dRow(["Initiation (concept only)",    "Rough Order of Magnitude (ROM)", "\u00B150%",  "\u2610"],  [2800, 2200, 2160, 2200], 0),
        dRow(["Planning (SRS draft)",          "Budget Estimate",                "\u00B130%",  "\u2610"],  [2800, 2200, 2160, 2200], 1),
        dRow(["Planning (SRS approved)",       "Budget Estimate",                "\u00B120%",  "\u2611"],  [2800, 2200, 2160, 2200], 0),
        dRow(["Design complete",               "Definitive Estimate",            "\u00B110%",  "\u2610"],  [2800, 2200, 2160, 2200], 1),
        dRow(["Sprint 1 complete (Agile)",     "Refined Estimate",               "\u00B15%",   "\u2610"],  [2800, 2200, 2160, 2200], 0),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 3 — WORK BREAKDOWN STRUCTURE
// ═════════════════════════════════════════════════════════════════════════════
function section3() {
  const W = [1200, 3960, 1200, 1200, 1800];
  return [
    H1("3.  Work Breakdown Structure (WBS)"),
    BODY("The WBS decomposes the project into phases and work packages. Each row links to an Epic or feature in the SRS, showing estimated story points and effort. This is the basis for FTE allocation (Section 4) and cost calculation (Section 5)."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
      rows: [
        hRow(["WBS ID", "Work Package / Deliverable", "Story Pts", "Est. Effort (PM)", "SRS / Epic Ref"], W, TEAL),

        // Phase 0
        new TableRow({ children: [
          new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
            shading: { fill: LB, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "PHASE 0  \u2014  Initiation & Planning", bold: true, font: "Arial", size: 22, color: NAVY })] })] }) ] }),
        dRow(["1.1", "Project charter finalisation & stakeholder alignment",  "\u2014", "[X.X] PM", "[ORG]-CHARTER-v1.0"], W, 0),
        dRow(["1.2", "SRS review, sign-off & requirements baseline",          "\u2014", "[X.X] PM", "[ORG]-SRS-v1.0"], W, 1),
        dRow(["1.3", "Architecture & technical design (HLD / LLD)",           "\u2014", "[X.X] PM", "HLD / LLD docs"], W, 0),
        dRow(["1.4", "Environment setup & CI/CD pipeline provisioning",       "\u2014", "[X.X] PM", "DevOps runbook"], W, 1),
        totalRow(["Phase 0 Total", "", "", "[X.X] PM", ""], W, LB, NAVY),

        // Phase 1
        new TableRow({ children: [
          new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
            shading: { fill: LT, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "PHASE 1  \u2014  Development (Sprints 1\u2013N)", bold: true, font: "Arial", size: 22, color: TEAL })] })] }) ] }),
        dRow(["2.1", "EP-001  User Identity & Account Management",            "[N] SP", "[X.X] PM", "EP-001 / FR-001"], W, 0),
        dRow(["2.2", "EP-002  Product Catalogue & Inventory Management",      "[N] SP", "[X.X] PM", "EP-002 / FR-002"], W, 1),
        dRow(["2.3", "EP-003  [Epic Title]",                                  "[N] SP", "[X.X] PM", "EP-003 / FR-00N"], W, 0),
        dRow(["2.4", "Integration & API layer (cross-cutting)",               "[N] SP", "[X.X] PM", "NFR-TECH / NFR-OBS"], W, 1),
        dRow(["2.5", "Security hardening (NFR-SEC implementation)",           "[N] SP", "[X.X] PM", "NFR-SEC-001+"], W, 0),
        totalRow(["Phase 1 Total", "", "[N] SP", "[X.X] PM", ""], W, LT, TEAL),

        // Phase 2
        new TableRow({ children: [
          new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
            shading: { fill: LG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "PHASE 2  \u2014  Testing & QA", bold: true, font: "Arial", size: 22, color: GREEN })] })] }) ] }),
        dRow(["3.1", "System & integration testing",          "\u2014", "[X.X] PM", "RTM test cases"], W, 0),
        dRow(["3.2", "Security audit & penetration testing",  "\u2014", "[X.X] PM", "NFR-SEC sign-off"], W, 1),
        dRow(["3.3", "Performance & load testing",            "\u2014", "[X.X] PM", "NFR-PERF-001+"], W, 0),
        dRow(["3.4", "User Acceptance Testing (UAT)",         "\u2014", "[X.X] PM", "US-101 through US-1NN"], W, 1),
        dRow(["3.5", "Defect remediation sprint",             "[N] SP", "[X.X] PM", "JIRA bug backlog"], W, 0),
        totalRow(["Phase 2 Total", "", "", "[X.X] PM", ""], W, LG, GREEN),

        // Phase 3
        new TableRow({ children: [
          new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
            shading: { fill: LO, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "PHASE 3  \u2014  Deployment & Closure", bold: true, font: "Arial", size: 22, color: ORANGE })] })] }) ] }),
        dRow(["4.1", "Production deployment & cutover",              "\u2014", "[X.X] PM", "Deployment runbook"], W, 0),
        dRow(["4.2", "Hypercare / post-go-live support (2 weeks)",   "\u2014", "[X.X] PM", "MS-005 + 14 days"],  W, 1),
        dRow(["4.3", "Documentation, runbooks & knowledge transfer", "\u2014", "[X.X] PM", "Ops runbook"],       W, 0),
        dRow(["4.4", "Lessons learned & project closure",            "\u2014", "[X.X] PM", "MS-006"],            W, 1),
        totalRow(["Phase 3 Total", "", "", "[X.X] PM", ""], W, LO, ORANGE),

        // Grand total
        totalRow(["TOTAL PROJECT EFFORT", "", "[N] SP", "[XX] PM", ""], W, LB, NAVY),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 4 — FTE ALLOCATION
// ═════════════════════════════════════════════════════════════════════════════
function section4() {
  // Columns: Role | Ph0 | Ph1 | Ph2 | Ph3 | Total PM | Type
  const W = [2520, 900, 900, 900, 900, 1440, 1800];
  return [
    H1("4.  FTE Allocation & Resource Plan"),
    BODY("FTE allocation follows the standard ramp-up / plateau / ramp-down pattern. Values in the phase columns represent FTE as a decimal (e.g., 0.5 = half-time). Total person-months (PM) = sum of (FTE \u00D7 phase duration in months). Internal FTE and contractors are distinguished for cost calculation in Section 5."),
    GAP(),
    NOTE("Phase durations (fill in per project): Phase 0 = [N] months  \u00B7  Phase 1 = [N] months  \u00B7  Phase 2 = [N] months  \u00B7  Phase 3 = [N] months"),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
      rows: [
        hRow(["Role", "Ph 0\nPlan", "Ph 1\nBuild", "Ph 2\nTest", "Ph 3\nDeploy", "Total PM", "Type"], W, INDIGO || NAVY),

        dRow(["Project Manager",             "1.0", "1.0", "1.0", "0.5", "[X.X]", "Internal"], W, 0),
        dRow(["Solution Architect",          "0.5", "0.5", "0.2", "0.2", "[X.X]", "Internal"], W, 1),
        dRow(["Senior Developer",            "0.2", "1.0", "0.8", "0.5", "[X.X]", "Internal"], W, 0),
        dRow(["Developer (×[N])",            "0.0", "1.0", "0.8", "0.3", "[X.X]", "Internal / Contractor"], W, 1),
        dRow(["QA / Test Engineer",          "0.1", "0.5", "1.0", "0.3", "[X.X]", "Internal"], W, 0),
        dRow(["DevOps / Platform Engineer",  "0.5", "0.3", "0.3", "0.5", "[X.X]", "Internal"], W, 1),
        dRow(["Security Engineer",           "0.1", "0.2", "0.5", "0.1", "[X.X]", "Internal / Part-time"], W, 0),
        dRow(["Business Analyst",            "0.5", "0.3", "0.2", "0.0", "[X.X]", "Internal"], W, 1),
        dRow(["Product Owner",               "0.3", "0.3", "0.3", "0.1", "[X.X]", "Internal"], W, 0),
        dRow(["[Additional Role]",           "[X]", "[X]", "[X]", "[X]", "[X.X]", "[ ]"],      W, 1),

        totalRow(["Total FTE (headcount)", "[N]", "[N]", "[N]", "[N]", "[XX] PM", ""], W, LB, NAVY),
      ],
    }),
    GAP(),
    NOTE("1 FTE = 2,080 hours/year \u00B7 0.5 FTE = half-time (20 hrs/week) \u00B7 Person-month (PM) = FTE \u00D7 duration in months. Plan only 80% of team capacity per sprint (reserve 20% for unplanned work, ceremonies, and contingency)."),
    GAP(),
    H2("4.1  Staffing Notes"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 6960],
      rows: [
        hRow(["Role", "Notes / Constraints"], [2400, 6960]),
        dRow(["Project Manager",       "Full-time throughout. Responsible for plan baseline, risk tracking, and stakeholder reporting."],                            [2400, 6960], 0),
        dRow(["Solution Architect",    "Peaks in Phase 0. Reduces to advisory (0.2 FTE) during test and deployment phases."],                                        [2400, 6960], 1),
        dRow(["Security Engineer",     "Part-time consultant embedded in Phase 0 for threat modelling; peaks in Phase 2 for security audit."],                       [2400, 6960], 0),
        dRow(["Contractors",           "Maximum [N] contractors. Procurement lead time: [N] weeks. Must be initiated by [Date] to avoid Phase 1 delay (DEP-004)."],  [2400, 6960], 1),
        dRow(["Resource Constraint",   "[Describe any known resource constraints, e.g., shared roles, limited availability, competing projects.]"],                   [2400, 6960], 0),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 5 — COST BREAKDOWN
// ═════════════════════════════════════════════════════════════════════════════
function section5() {
  const W = [3240, 1530, 1530, 1530, 1530];
  return [
    H1("5.  Cost Breakdown & Budget"),
    NOTE("All figures are estimates at the stated confidence level. Contingency Reserve is included in the cost baseline. Management Reserve is held by the Sponsor outside the baseline and is not released to the PM without formal approval."),
    GAP(),
    banner("COST BASELINE  =  Subtotal  +  Contingency Reserve  (Sponsor-approved)", TEAL),
    GAP(),
    banner("TOTAL BUDGET  =  Cost Baseline  +  Management Reserve  (Board-approved)", NAVY),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
      rows: [
        hRow(["Cost Category", "Phase 0", "Phase 1", "Phase 2 & 3", "TOTAL"], W, ORANGE),

        // Personnel header
        new TableRow({ children: [new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
          shading: { fill: LB, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
          children: [new Paragraph({ children: [new TextRun({ text: "A.  PERSONNEL", bold: true, font: "Arial", size: 21, color: NAVY })] })] }) ] }),
        dRow(["Internal FTE  (\u00D7 [N] roles @ $[X,XXX]/PM loaded)", "$[XX,XXX]", "$[XX,XXX]", "$[XX,XXX]", "$[XXX,XXX]"], W, 0),
        dRow(["Contractors  ([N] contractors @ $[XXX]/day \u00D7 [N] days)", "$[X,XXX]", "$[XX,XXX]", "$[X,XXX]",  "$[XX,XXX]"],  W, 1),
        totalRow(["Personnel Subtotal", "$[XX,XXX]", "$[XX,XXX]", "$[XX,XXX]", "$[XXX,XXX]"], W, LB, NAVY),

        // Infrastructure header
        new TableRow({ children: [new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
          shading: { fill: LB, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
          children: [new Paragraph({ children: [new TextRun({ text: "B.  INFRASTRUCTURE & LICENCES  (OPEX / CAPEX)", bold: true, font: "Arial", size: 21, color: NAVY })] })] }) ] }),
        dRow(["Cloud services  ([AWS / Azure / GCP]  \u2014  OPEX)", "$[X,XXX]", "$[X,XXX]", "$[X,XXX]", "$[XX,XXX]"], W, 0),
        dRow(["Software licences & SaaS subscriptions  \u2014  OPEX",  "$[X,XXX]", "$[X,XXX]", "$[X,XXX]", "$[XX,XXX]"], W, 1),
        dRow(["Hardware / on-premise  \u2014  CAPEX (if applicable)",  "$[X,XXX]", "\u2014",    "\u2014",    "$[X,XXX]"],  W, 0),
        totalRow(["Infrastructure Subtotal", "$[X,XXX]", "$[X,XXX]", "$[X,XXX]", "$[XX,XXX]"], W, LB, NAVY),

        // Professional services header
        new TableRow({ children: [new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
          shading: { fill: LB, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
          children: [new Paragraph({ children: [new TextRun({ text: "C.  PROFESSIONAL SERVICES", bold: true, font: "Arial", size: 21, color: NAVY })] })] }) ] }),
        dRow(["Security audit & penetration testing",  "\u2014",    "$[XX,XXX]", "\u2014",    "$[XX,XXX]"], W, 0),
        dRow(["Training & knowledge transfer",         "$[X,XXX]",  "$[X,XXX]",  "$[X,XXX]", "$[XX,XXX]"], W, 1),
        dRow(["Legal / compliance review",             "$[X,XXX]",  "\u2014",    "\u2014",    "$[X,XXX]"],  W, 0),
        dRow(["[Other professional services]",         "$[X,XXX]",  "$[X,XXX]",  "$[X,XXX]", "$[XX,XXX]"], W, 1),
        totalRow(["Professional Services Subtotal", "$[X,XXX]", "$[XX,XXX]", "$[X,XXX]", "$[XX,XXX]"], W, LB, NAVY),

        // Summary
        GAP && new TableRow({ children: [new TableCell({ columnSpan: 5, borders: bAll, width: { size: 9360, type: WidthType.DXA },
          shading: { fill: LB, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
          children: [new Paragraph({ children: [new TextRun({ text: "SUMMARY", bold: true, font: "Arial", size: 21, color: NAVY })] })] }) ] }),
        totalRow(["BASE COST  (A + B + C)",            "$[XX,XXX]", "$[XXX,XXX]", "$[XX,XXX]", "$[XXX,XXX]"],  W, LB,  NAVY),
        totalRow(["CONTINGENCY RESERVE  ([15]%)",      "$[X,XXX]",  "$[XX,XXX]",  "$[X,XXX]",  "$[XX,XXX]"],   W, LO,  ORANGE),
        totalRow(["COST BASELINE  (Base + Contingency)","$[XX,XXX]","$[XXX,XXX]", "$[XX,XXX]", "$[XXX,XXX]"],  W, LT,  TEAL),
        totalRow(["MANAGEMENT RESERVE  ([10]%)",       "\u2014",    "\u2014",     "\u2014",     "$[XX,XXX]"],    W, LR,  RED),
        totalRow(["TOTAL PROJECT BUDGET",              "\u2014",    "\u2014",     "\u2014",     "$[XXX,XXX]"],   W, LB,  NAVY),
      ],
    }),
    GAP(),
    NOTE("Contingency Reserve (included in baseline) covers identified risks (Section 8). Management Reserve (outside baseline) covers unknown unknowns; requires Sponsor approval to release."),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 6 — SCHEDULE & TIMELINE
// ═════════════════════════════════════════════════════════════════════════════
function section6() {
  const W = [840, 2760, 1200, 1200, 960, 2400];
  return [
    H1("6.  Schedule & Timeline"),
    BODY("The schedule is presented as a phase-based table with sprint/PI details for Agile delivery. Critical path tasks have zero float; any delay directly impacts the go-live date. Float is shown in weeks."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
      rows: [
        hRow(["Phase", "Description", "Start", "End", "Float", "Key Deliverable / Gate"], W, TEAL),
        dRow(["0", "Initiation & Planning  \u2014  Charter \u2192 SRS sign-off \u2192 architecture \u2192 env setup",      "[Date]", "[Date]", "0 wks",  "SRS approved; env ready"],        W, 0),
        dRow(["1a", "Sprint 1  \u2014  [Epic / feature focus]",                                                            "[Date]", "[Date]", "1 wk",   "Sprint 1 demo; core APIs green"],  W, 1),
        dRow(["1b", "Sprint 2  \u2014  [Epic / feature focus]",                                                            "[Date]", "[Date]", "1 wk",   "Sprint 2 demo; FR-001 done"],      W, 0),
        dRow(["1c", "Sprint 3  \u2014  [Epic / feature focus]",                                                            "[Date]", "[Date]", "0 wks",  "Phase 1 complete; code freeze"],   W, 1),
        dRow(["2a", "System & integration testing  +  performance testing",                                                "[Date]", "[Date]", "1 wk",   "All test cases passed"],           W, 0),
        dRow(["2b", "Security audit  +  UAT",                                                                              "[Date]", "[Date]", "0 wks",  "UAT sign-off; security cleared"], W, 1),
        dRow(["3a", "Production deployment  +  hypercare ([N] days)",                                                      "[Date]", "[Date]", "0 wks",  "Go-live approval (MS-005)"],       W, 0),
        dRow(["3b", "Project closure  \u2014  lessons learned; benefits baseline",                                         "[Date]", "[Date]", "\u2014", "Closure report (MS-006)"],         W, 1),
        totalRow(["Total Duration", "", "[Start]", "[End]", "[N] wks", "[N] months total"], W, LB, NAVY),
      ],
    }),
    GAP(),
    H2("6.1  Critical Path"),
    NOTE("Critical Path: Phase 0 \u2192 Sprint 1 \u2192 Sprint 2 \u2192 Sprint 3 \u2192 UAT \u2192 Deployment. Total [N] weeks with zero float. Any delay on critical path tasks delays go-live by the same duration."),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1440, 4320, 1800, 1800],
      rows: [
        hRow(["ID", "Critical Task", "Duration", "Float"], [1440, 4320, 1800, 1800], RED),
        dRow(["CP-01", "SRS sign-off (dependency for all Phase 1 work)",                "[N] days", "0 days"], [1440, 4320, 1800, 1800], 0),
        dRow(["CP-02", "Architecture design approval (gates development start)",         "[N] days", "0 days"], [1440, 4320, 1800, 1800], 1),
        dRow(["CP-03", "Sprint 3 code freeze (gates QA entry)",                         "[N] days", "0 days"], [1440, 4320, 1800, 1800], 0),
        dRow(["CP-04", "UAT sign-off (gates production deployment)",                    "[N] days", "0 days"], [1440, 4320, 1800, 1800], 1),
        dRow(["CP-05", "Security audit clearance (required before go-live approval)",   "[N] days", "0 days"], [1440, 4320, 1800, 1800], 0),
      ],
    }),
    GAP(),
    H2("6.2  Schedule Assumptions & Buffers"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [600, 4560, 4200],
      rows: [
        hRow(["#", "Assumption", "If False — Impact"], [600, 4560, 4200]),
        dRow(["1", "SRS is approved and stable before Phase 1 begins",      "+[N] weeks if late changes required"], [600, 4560, 4200], 0),
        dRow(["2", "Cloud environment provisioned by [Date] (DEP-001)",     "+[N] weeks; Sprint 1 cannot start"],   [600, 4560, 4200], 1),
        dRow(["3", "UAT participants available in Phase 2 window",          "+[N] weeks to reschedule UAT"],        [600, 4560, 4200], 0),
        dRow(["4", "Security audit booked for Phase 2 slot ([Date])",       "+[N] weeks; go-live delayed"],         [600, 4560, 4200], 1),
        dRow(["5", "Sprint velocity \u2265 [N] SP/sprint (historical baseline)", "+[N] sprints if velocity drops"], [600, 4560, 4200], 0),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 7 — CONFIDENCE LEVELS
// ═════════════════════════════════════════════════════════════════════════════
function section7() {
  const W = [2400, 1440, 1440, 1440, 2640];
  return [
    H1("7.  Confidence Levels & Estimation Ranges"),
    BODY("Confidence levels use the Three-Point / PERT model: E = (O + 4M + P) \u00F7 6 (expected value) and \u03C3 = (P \u2212 O) \u00F7 6 (standard deviation). P85 is the recommended level for external stakeholder commitments. P50 is median (50% chance of meeting or exceeding)."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
      rows: [
        hRow(["Phase / Item", "P50 (Median)", "P70", "P85 \u2605", "Uncertainty Driver"], W, PURPLE),
        dRow(["Phase 0 — Initiation & Planning",        "[N] wks",  "[N] wks",  "[N] wks",  "SRS stability; stakeholder availability"],       W, 0),
        dRow(["Phase 1 — Development (all sprints)",    "[N] wks",  "[N] wks",  "[N] wks",  "Velocity variance; technical risk; scope changes"], W, 1),
        dRow(["Phase 2 — Testing & QA",                 "[N] wks",  "[N] wks",  "[N] wks",  "Defect density unknown; UAT participant availability"], W, 0),
        dRow(["Phase 3 — Deployment & Closure",         "[N] wks",  "[N] wks",  "[N] wks",  "Infrastructure readiness; cutover complexity"],   W, 1),
        totalRow(["OVERALL PROJECT DURATION", "[N] mos", "[N] mos", "[N] mos", "\u2605 Recommend P85 for sponsor commitment"], W, LB, NAVY),
        GAP && dRow(["", "", "", "", ""], W, 0),
        dRow(["Total Cost (P50)",  "$[XXX,XXX]", "\u2014",      "\u2014",      "50% probability of delivery at or below this cost"], W, 0),
        dRow(["Total Cost (P70)",  "\u2014",     "$[XXX,XXX]",  "\u2014",      "70% probability"],                                    W, 1),
        dRow(["Total Cost (P85)",  "\u2014",     "\u2014",      "$[XXX,XXX]",  "85% probability \u2014 recommended budget baseline"], W, 0),
      ],
    }),
    GAP(),
    NOTE("\u2605 P85 recommended for external stakeholder commitments (charter approval, contract negotiations, board presentations). Use P50 for internal sprint planning. P95 only for high-consequence fixed deadlines (e.g., regulatory compliance, market launch windows)."),
    GAP(),
    H2("7.1  Factors Affecting Confidence"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3600, 1800, 3960],
      rows: [
        hRow(["Factor", "Current State", "Impact on Confidence"], [3600, 1800, 3960]),
        dRow(["Requirements stability (SRS approved?)",          "[ ] Yes  [ ] No",     "Single largest driver of estimate variance. Unapproved SRS = \u00B130%."],       [3600, 1800, 3960], 0),
        dRow(["Team experience with technology stack",           "[ ] High  [ ] Med  [ ] Low", "High experience reduces PERT pessimistic; low adds 20\u201330% to P."],   [3600, 1800, 3960], 1),
        dRow(["Third-party / integration dependencies",          "[N] external deps",   "Each unresolved dependency adds risk to schedule; quantify per DEP register."],  [3600, 1800, 3960], 0),
        dRow(["Historical velocity data available",              "[ ] Yes  [ ] No",     "Velocity-based forecast impossible without 6+ sprint history; use PERT instead."], [3600, 1800, 3960], 1),
        dRow(["Security audit scope defined",                    "[ ] Yes  [ ] No",     "Undefined scope risks expanding Phase 2 by 2\u20133 weeks."],                     [3600, 1800, 3960], 0),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 8 — RISK REGISTER
// ═════════════════════════════════════════════════════════════════════════════
function section8() {
  const W = [840, 2760, 720, 720, 1320, 3000];
  return [
    H1("8.  Risk Register"),
    NOTE("Risks listed here directly affect schedule or cost. Mitigation costs are included in the Contingency Reserve (Section 5). Probability: H >60%  \u00B7  M 30\u201360%  \u00B7  L <30%."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
      rows: [
        hRow(["ID", "Risk Description", "Prob.", "Impact", "Reserve", "Mitigation Strategy"], W, RED),
        new TableRow({ children: [
          dCell("RISK-001", W[0], AF(0)),
          dCell("Requirements change after baseline \u2014 scope growth adds unplanned stories", W[1], AF(0)),
          new TableCell({ borders: bAll, width: { size: W[2], type: WidthType.DXA }, shading: { fill: LO, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "High", bold: true, font: "Arial", size: 20, color: ORANGE })] })] }),
          new TableCell({ borders: bAll, width: { size: W[3], type: WidthType.DXA }, shading: { fill: LR, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "High", bold: true, font: "Arial", size: 20, color: RED })] })] }),
          dCell("$[XX,XXX]", W[4], AF(0)),
          dCell("Enforce Change Request (CR) process; freeze requirements at sprint start; re-estimate at each PI boundary", W[5], AF(0)),
        ]}),
        new TableRow({ children: [
          dCell("RISK-002", W[0], AF(1)),
          dCell("Key team member unavailable or departs mid-project (architect or lead dev)", W[1], AF(1)),
          new TableCell({ borders: bAll, width: { size: W[2], type: WidthType.DXA }, shading: { fill: AF(1), type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "Med", font: "Arial", size: 20, color: ORANGE })] })] }),
          new TableCell({ borders: bAll, width: { size: W[3], type: WidthType.DXA }, shading: { fill: LR, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "High", bold: true, font: "Arial", size: 20, color: RED })] })] }),
          dCell("$[X,XXX]", W[4], AF(1)),
          dCell("Cross-train 2 backup team members; maintain living design docs; retain contractor agency on standby", W[5], AF(1)),
        ]}),
        dRow(["RISK-003", "Velocity lower than baseline \u2014 sprint throughput <[N] SP/sprint extends timeline", "Med", "Med", "$[X,XXX]", "Track velocity from Sprint 1; flag if drops >15%; re-estimate at Sprint 3 gate; de-scope non-critical stories"], W, 0),
        dRow(["RISK-004", "Cloud cost overrun \u2014 infrastructure spend exceeds $[XX,XXX] allocation",           "Med", "Med", "$[X,XXX]", "Implement cloud cost alerting at 80% threshold; monthly right-sizing review; architect to approve resource changes"], W, 1),
        dRow(["RISK-005", "Security audit findings require significant rework (Critical / High severity)",          "Med", "High","$[X,XXX]", "Embed security engineer from Phase 0; threat model in Sprint 1; pre-audit in Phase 2 before formal audit"],          W, 0),
        dRow(["RISK-00N", "[Add additional risk]",                                                                 "[H/M/L]","[H/M/L]","$[X,XXX]","[Mitigation strategy and contingency plan]"], W, 1),
        totalRow(["", "TOTAL CONTINGENCY RESERVE", "", "", "$[XX,XXX]", "Included in cost baseline (Section 5)"], W, LB, NAVY),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// SECTION 9 — TRACEABILITY TO CHARTER & SRS
// ═════════════════════════════════════════════════════════════════════════════
function section9() {
  return [
    H1("9.  Traceability to Charter & SRS"),
    BODY("Each WBS work package and cost item traces back to a Charter Objective and/or SRS requirement. This section ensures that every dollar and person-month is justified by a documented business need and can be validated during delivery."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1200, 1560, 1800, 1800, 2400, 600],
      rows: [
        hRow(["WBS ID", "Charter Obj.", "SRS Epic / FR", "Effort (PM)", "Acceptance Criterion", "Status"], [1200, 1560, 1800, 1800, 2400, 600]),
        dRow(["1.2", "OBJ-001", "SRS baseline \u2014 all FRs", "[X.X]", "SRS approved by Product Owner before Phase 1 start", "\u2610"], [1200, 1560, 1800, 1800, 2400, 600], 0),
        dRow(["2.1", "OBJ-001 / OBJ-003", "EP-001 / FR-001 / US-101\u2013103", "[X.X]", "All EP-001 stories reach Done; FR-001 acceptance tests pass in RTM", "\u2610"], [1200, 1560, 1800, 1800, 2400, 600], 1),
        dRow(["2.2", "OBJ-001 / OBJ-002", "EP-002 / FR-002 / US-201\u2013205", "[X.X]", "All EP-002 stories reach Done; cache invalidation and Kafka event verified", "\u2610"], [1200, 1560, 1800, 1800, 2400, 600], 0),
        dRow(["2.5", "OBJ-002", "NFR-SEC-001 through NFR-SEC-0NN", "[X.X]", "Security audit sign-off; zero critical / high open findings", "\u2610"],    [1200, 1560, 1800, 1800, 2400, 600], 1),
        dRow(["3.1\u20133.4", "OBJ-001 through OBJ-00N", "RTM-[PROJECT]-v1.0 (all test cases)", "[X.X]", "All RTM test cases pass; UAT sign-off by Business Owner", "\u2610"], [1200, 1560, 1800, 1800, 2400, 600], 0),
        dRow(["4.1", "OBJ-00N", "MS-005 Go-live gate", "[X.X]", "Sponsor production approval granted; monitoring active; runbooks reviewed", "\u2610"], [1200, 1560, 1800, 1800, 2400, 600], 1),
      ],
    }),
    GAP(),
    H2("9.1  Supporting Document Register"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 3360, 1800, 2400],
      rows: [
        hRow(["Document ID", "Title", "Version", "Location"], [1800, 3360, 1800, 2400]),
        dRow(["[ORG]-CHARTER-[PROJ]-[VER]", "Project Charter",                     "[v1.0]", "[URL]"], [1800, 3360, 1800, 2400], 0),
        dRow(["[ORG]-SRS-[PROJ]-[VER]",     "Software Requirements Specification",  "[v1.0]", "[URL]"], [1800, 3360, 1800, 2400], 1),
        dRow(["[ORG]-RTM-[PROJ]-[VER]",     "Requirements Traceability Matrix",     "[v1.0]", "[URL]"], [1800, 3360, 1800, 2400], 0),
        dRow(["[ORG]-HLD-[PROJ]-[VER]",     "High-Level Design",                    "[v1.0]", "[URL]"], [1800, 3360, 1800, 2400], 1),
        dRow(["[Finance REF-XXXX]",          "Budget Approval Document",             "[Date]", "[URL]"], [1800, 3360, 1800, 2400], 0),
      ],
    }),
    PB(),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// APPENDIX — RATE CARD & AI METADATA SCHEMA
// ═════════════════════════════════════════════════════════════════════════════
function appendices() {
  return [
    H1("Appendix A  \u2014  Role Rate Card"),
    NOTE("Loaded monthly cost = base salary \u00D7 load factor (typically 1.5\u20132.0 to account for benefits, overhead, and facilities). Contractor rates are day rates; convert using [N] working days/month."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2760, 1440, 1440, 1440, 2280],
      rows: [
        hRow(["Role", "Loaded Cost/Month (Internal)", "Contractor Day Rate", "Type", "Notes"], [2760, 1440, 1440, 1440, 2280]),
        dRow(["Project Manager",           "$[XX,XXX]", "$[XXX]", "Internal FTE", "Full-time; adjust if part-time"],       [2760, 1440, 1440, 1440, 2280], 0),
        dRow(["Solution Architect",        "$[XX,XXX]", "$[XXX]", "Internal FTE", "Peak in Phase 0; tapers off"],          [2760, 1440, 1440, 1440, 2280], 1),
        dRow(["Senior Developer",          "$[XX,XXX]", "$[XXX]", "Internal FTE", "Core delivery role"],                   [2760, 1440, 1440, 1440, 2280], 0),
        dRow(["Developer (mid-level)",     "$[XX,XXX]", "$[XXX]", "Internal / Contractor", "Scale count per scope"],       [2760, 1440, 1440, 1440, 2280], 1),
        dRow(["QA / Test Engineer",        "$[XX,XXX]", "$[XXX]", "Internal FTE", "Peaks in Phase 2"],                     [2760, 1440, 1440, 1440, 2280], 0),
        dRow(["DevOps / Platform Eng.",    "$[XX,XXX]", "$[XXX]", "Internal FTE", "Consistent across all phases"],         [2760, 1440, 1440, 1440, 2280], 1),
        dRow(["Security Engineer",         "$[XX,XXX]", "$[XXX]", "Internal / Part-time", "Embedded; not dedicated"],      [2760, 1440, 1440, 1440, 2280], 0),
        dRow(["Business Analyst",          "$[XX,XXX]", "$[XXX]", "Internal FTE", "Peaks in Phase 0"],                     [2760, 1440, 1440, 1440, 2280], 1),
        dRow(["[Additional Role]",         "$[XX,XXX]", "$[XXX]", "[ ]",          "[Notes]"],                              [2760, 1440, 1440, 1440, 2280], 0),
      ],
    }),
    GAP(), PB(),

    H1("Appendix B  \u2014  AI Agent Metadata Schema"),
    BODY("For machine-readable processing by an AI requirements agent, maintain a companion plan-metadata.json alongside this document. The agent uses these fields to track estimate status, flag budget drift, and cross-reference the Charter and SRS."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 1400, 2160, 3400],
      rows: [
        hRow(["Field", "Type", "Example Value", "Purpose for AI Agent"], [2400, 1400, 2160, 3400], PURPLE),
        dRow(["plan_id",              "String",   "[ORG]-PLAN-[PROJ]-v1.0",         "Unique ID; links to Charter and SRS"], [2400, 1400, 2160, 3400], 0),
        dRow(["version",              "String",   "1.0",                            "Version tracking; agent detects stale estimates"], [2400, 1400, 2160, 3400], 1),
        dRow(["status",               "Enum",     "draft|approved|baselined|closed","Agent blocks resource allocation until baselined"], [2400, 1400, 2160, 3400], 0),
        dRow(["estimation_method",    "Enum",     "pert|bottom-up|velocity|analogy","Agent validates method vs. planning stage"], [2400, 1400, 2160, 3400], 1),
        dRow(["confidence_level",     "Enum",     "rom|budget|definitive",          "Agent warns if ROM estimate used for approved project"], [2400, 1400, 2160, 3400], 0),
        dRow(["confidence_pct",       "Number",   "85",                             "P-level used for baseline (P50/P70/P85/P95)"], [2400, 1400, 2160, 3400], 1),
        dRow(["total_effort_pm",      "Number",   "14.5",                           "Total person-months; agent tracks actuals vs. plan"], [2400, 1400, 2160, 3400], 0),
        dRow(["total_cost_usd",       "Number",   "435000",                         "Baseline cost; agent alerts at 80% spend threshold"], [2400, 1400, 2160, 3400], 1),
        dRow(["contingency_usd",      "Number",   "52000",                          "Agent tracks contingency draw-down vs. reserve"], [2400, 1400, 2160, 3400], 0),
        dRow(["management_reserve_usd","Number",  "43500",                          "Sponsor-controlled; agent flags if PM requests release"], [2400, 1400, 2160, 3400], 1),
        dRow(["start_date",           "ISO 8601", "2026-05-01",                     "Agent monitors elapsed vs. planned schedule"], [2400, 1400, 2160, 3400], 0),
        dRow(["end_date",             "ISO 8601", "2026-10-31",                     "Agent triggers go-live checklist 2 weeks prior"], [2400, 1400, 2160, 3400], 1),
        dRow(["charter_ref_id",       "String",   "[ORG]-CHARTER-[PROJ]-v1.0",      "Cross-reference; agent retrieves objectives"], [2400, 1400, 2160, 3400], 0),
        dRow(["srs_ref_id",           "String",   "[ORG]-SRS-[PROJ]-v1.0",          "Cross-reference; agent retrieves FR/epic list"], [2400, 1400, 2160, 3400], 1),
      ],
    }),
  ];
}

// ═════════════════════════════════════════════════════════════════════════════
// DOCUMENT ASSEMBLY
// ═════════════════════════════════════════════════════════════════════════════
const INDIGO = "4338CA";  // reuse from palette for FTE table header

const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
      ]},
    ],
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: NAVY },
        paragraph: { spacing: { before: 400, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: BLUE },
        paragraph: { spacing: { before: 280, after: 80 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, font: "Arial", color: TEAL },
        paragraph: { spacing: { before: 180, after: 60 }, outlineLevel: 2 } },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
      },
    },
    headers: {
      default: new Header({ children: [new Paragraph({
        children: [
          new TextRun({ text: "PROJECT PLAN & ESTIMATES  \u00B7  [Project Name]", font: "Arial", size: 18, color: GREY2 }),
          new TextRun({ text: "\t[ORG]-PLAN-[PROJECT]-v1.0", font: "Arial", size: 18, color: GREY2 }),
        ],
        tabStops: [{ type: "right", position: 9360 }],
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: BLUE, space: 2 } },
      })] }),
    },
    footers: {
      default: new Footer({ children: [new Paragraph({
        children: [
          new TextRun({ text: "CONFIDENTIAL  \u00B7  Internal Use Only", font: "Arial", size: 16, color: GREY2 }),
          new TextRun({ text: "\tPage ", font: "Arial", size: 16, color: GREY2 }),
          new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 16, color: GREY2 }),
          new TextRun({ text: " of ", font: "Arial", size: 16, color: GREY2 }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], font: "Arial", size: 16, color: GREY2 }),
        ],
        tabStops: [{ type: "right", position: 9360 }],
        border: { top: { style: BorderStyle.SINGLE, size: 4, color: BLUE, space: 2 } },
      })] }),
    },
    children: [
      ...cover(),
      ...docControl(),
      new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-2" }),
      PB(),
      ...section1(),
      ...section2(),
      ...section3(),
      ...section4(),
      ...section5(),
      ...section6(),
      ...section7(),
      ...section8(),
      ...section9(),
      ...appendices(),
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync('../mnt/outputs/Plan_and_Estimates.docx', buf);
  console.log('Done');
});
