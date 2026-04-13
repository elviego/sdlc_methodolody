const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, LevelFormat, TableOfContents
} = require('docx');
const fs = require('fs');

// ── Palette ───────────────────────────────────────────────────────────────────
const NAVY    = "1F4E79", BLUE   = "2E75B6", LB    = "D6E4F0";
const TEAL    = "1F6B75", LT     = "D6EDF0";
const INDIGO  = "4338CA", LI     = "EEF2FF";
const RED     = "DC3545", LR     = "FCE4D6";
const ORANGE  = "C75B00", LO     = "FFF2CC";
const PURPLE  = "6554C0", LP     = "EAE6FF";
const GREEN   = "375623", LGREEN = "E2EFDA";
const GREY    = "F2F2F2", GREY2  = "595959", WHITE = "FFFFFF";

// ── Borders ───────────────────────────────────────────────────────────────────
const b1  = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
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
const BODY = (t, opts = {}) => new Paragraph({
  children: [new TextRun({ text: t, font: "Arial", size: 22, ...opts })],
  spacing: { before: 60, after: 60 },
});
const ITALIC = t => new Paragraph({
  children: [new TextRun({ text: t, font: "Arial", size: 20, italics: true, color: GREY2 })],
  spacing: { before: 40, after: 40 },
});
const BUL = (t, lvl = 0) => new Paragraph({
  numbering: { reference: "bullets", level: lvl },
  children: [new TextRun({ text: t, font: "Arial", size: 22 })],
  spacing: { before: 40, after: 40 },
});
const GAP = () => new Paragraph({ children: [new TextRun("")], spacing: { before: 80, after: 80 } });
const PB  = () => new Paragraph({ children: [new PageBreak()] });

// ── Cell factories ────────────────────────────────────────────────────────────
const hCell = (t, w, fill = NAVY) => new TableCell({
  borders: bAll, width: { size: w, type: WidthType.DXA },
  shading: { fill, type: ShadingType.CLEAR },
  margins: { top: 100, bottom: 100, left: 150, right: 150 },
  children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, color: WHITE, font: "Arial", size: 20 })] })],
});
const dCell = (t, w, fill = WHITE, bold = false) => new TableCell({
  borders: bAll, width: { size: w, type: WidthType.DXA },
  shading: { fill, type: ShadingType.CLEAR },
  margins: { top: 80, bottom: 80, left: 150, right: 150 },
  children: [new Paragraph({ children: [new TextRun({ text: t, font: "Arial", size: 20, bold })] })],
});
const lCell = (t, w) => new TableCell({
  borders: bAll, width: { size: w, type: WidthType.DXA },
  shading: { fill: LB, type: ShadingType.CLEAR },
  margins: { top: 80, bottom: 80, left: 150, right: 150 },
  children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, font: "Arial", size: 20, color: NAVY })] })],
});
const mCell = (paras, w, fill = WHITE) => new TableCell({
  borders: bAll, width: { size: w, type: WidthType.DXA },
  shading: { fill, type: ShadingType.CLEAR },
  margins: { top: 80, bottom: 80, left: 150, right: 150 },
  children: paras,
});

const AF = i => i % 2 === 0 ? WHITE : GREY;
const hRow = (labels, widths, fill = NAVY) =>
  new TableRow({ tableHeader: true, children: labels.map((l, i) => hCell(l, widths[i], fill)) });
const dRow = (cells, widths, idx = 0) =>
  new TableRow({ children: cells.map((c, i) => dCell(c, widths[i], AF(idx))) });

// ── Info box ──────────────────────────────────────────────────────────────────
const infoBox = (label, ph, fill = LB, lc = NAVY) => new Table({
  width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
  rows: [new TableRow({ children: [new TableCell({
    borders: bAll, width: { size: 9360, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 120, bottom: 120, left: 180, right: 180 },
    children: [
      new Paragraph({ children: [new TextRun({ text: label, bold: true, font: "Arial", size: 20, color: lc })] }),
      new Paragraph({ children: [new TextRun({ text: ph, font: "Arial", size: 20, italics: true, color: GREY2 })] }),
    ],
  })] })],
});

// ── NFR table (coloured header) ───────────────────────────────────────────────
const W_NFR = [1500, 3660, 900, 900, 2400];
const nfrTable = (rows, headerColor = TEAL) => new Table({
  width: { size: 9360, type: WidthType.DXA }, columnWidths: W_NFR,
  rows: [
    hRow(["NFR-ID", "Requirement Statement (EARS)", "Priority", "Status", "Fit Criterion / Measurement"], W_NFR, headerColor),
    ...rows.map((r, i) => dRow(r, W_NFR, i)),
  ],
});

// ── Badge helper ──────────────────────────────────────────────────────────────
const badge = (t, color = GREY2) =>
  new TextRun({ text: ` [${t}] `, font: "Arial", size: 18, color, bold: true });

// ── BDD block (nested table) ──────────────────────────────────────────────────
function bddBlock(scenario, given, when, then, andLine, fill = LGREEN, labelColor = GREEN) {
  const lines = [
    new Paragraph({ children: [new TextRun({ text: scenario, bold: true, font: "Arial", size: 20, color: labelColor })] }),
    new Paragraph({ children: [new TextRun({ text: "GIVEN  " + given, font: "Courier New", size: 18, color: GREEN })] }),
    new Paragraph({ children: [new TextRun({ text: "WHEN   " + when, font: "Courier New", size: 18, color: INDIGO })] }),
    new Paragraph({ children: [new TextRun({ text: "THEN   " + then, font: "Courier New", size: 18, color: RED })] }),
  ];
  if (andLine) lines.push(new Paragraph({ children: [new TextRun({ text: "AND    " + andLine, font: "Courier New", size: 18, color: GREY2 })] }));
  return new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
    rows: [new TableRow({ children: [new TableCell({
      borders: bAll, width: { size: 9360, type: WidthType.DXA },
      shading: { fill, type: ShadingType.CLEAR },
      margins: { top: 100, bottom: 100, left: 160, right: 160 },
      children: lines,
    })] })],
  });
}

// ── FR card ───────────────────────────────────────────────────────────────────
function frCard(id) {
  const LW = 2200, VW = 7160;
  const row = (label, val, shade = false) => new TableRow({ children: [lCell(label, LW), dCell(val, VW, shade ? GREY : WHITE)] });
  return new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [LW, VW],
    rows: [
      new TableRow({ children: [new TableCell({
        columnSpan: 2, borders: bAll, width: { size: 9360, type: WidthType.DXA },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
        children: [new Paragraph({ children: [new TextRun({ text: id + "  —  Functional Requirement", bold: true, color: WHITE, font: "Arial", size: 22 })] })],
      })] }),
      row("EARS Statement", "WHEN / WHILE [trigger or state], the system SHALL [action]. (See Appendix A.2)"),
      row("Feature / Module", "[Feature area, e.g., User Management]", true),
      row("Priority", "[ ] Critical    [ ] High    [ ] Medium    [ ] Low"),
      row("Status", "[ ] Draft    [ ] Approved    [ ] In Development    [ ] Implemented    [ ] Deprecated", true),
      row("Source", "[Stakeholder / Business Rule / Regulation reference]"),
      row("Owner", "[Product Owner or BA name]", true),
      row("Preconditions", "[State or conditions that must be true before this requirement applies]"),
      new TableRow({ children: [lCell("Primary Flow", LW), mCell([
        new Paragraph({ numbering: { reference: "numA", level: 0 }, children: [new TextRun({ text: "[Step 1]", font: "Arial", size: 20 })] }),
        new Paragraph({ numbering: { reference: "numB", level: 0 }, children: [new TextRun({ text: "[Step 2]", font: "Arial", size: 20 })] }),
        new Paragraph({ numbering: { reference: "numC", level: 0 }, children: [new TextRun({ text: "[Step 3 — outcome]", font: "Arial", size: 20 })] }),
      ], VW, GREY)] }),
      row("Alternative Flows", "[Edge cases, error conditions, or alternative paths]"),
      new TableRow({ children: [lCell("Acceptance Criteria (BDD)", LW), mCell([
        new Paragraph({ children: [new TextRun({ text: "Scenario 1 — Happy path", bold: true, font: "Arial", size: 20, color: GREEN })] }),
        new Paragraph({ children: [new TextRun({ text: "GIVEN  [initial context]", font: "Courier New", size: 18, color: GREEN })] }),
        new Paragraph({ children: [new TextRun({ text: "WHEN   [action or event]", font: "Courier New", size: 18, color: INDIGO })] }),
        new Paragraph({ children: [new TextRun({ text: "THEN   [expected measurable outcome]", font: "Courier New", size: 18, color: RED })] }),
        new Paragraph({ children: [new TextRun({ text: "AND    [additional outcome if needed]", font: "Courier New", size: 18, color: GREY2 })] }),
        GAP(),
        new Paragraph({ children: [new TextRun({ text: "Scenario 2 — Error / edge case", bold: true, font: "Arial", size: 20, color: RED })] }),
        new Paragraph({ children: [new TextRun({ text: "GIVEN  [condition leading to error]", font: "Courier New", size: 18, color: RED })] }),
        new Paragraph({ children: [new TextRun({ text: "WHEN   [action or event]", font: "Courier New", size: 18, color: RED })] }),
        new Paragraph({ children: [new TextRun({ text: "THEN   [system response / error handling]", font: "Courier New", size: 18, color: RED })] }),
      ], VW, LGREEN)] }),
      row("Related Requirements", "[FR-xxx, NFR-xxx — IDs of linked items]", true),
      row("Tags / Labels", "[authentication, api, security, critical-path, ...]"),
      row("Linked Test Cases", "[TC-xxx — filled during test planning]", true),
      row("Version / Dates", "v1.0  ·  Created: [Date]  ·  Modified: [Date]"),
    ],
  });
}

// ── JIRA Story card (2-column: main + details panel) ─────────────────────────
function jiraCard(id, epicId) {
  const LW = 5880, RW = 3480;  // must sum to 9360

  // Sub-tasks mini-table (fits inside left cell content ~5600)
  const stW = [800, 2700, 1400, 700];
  const subTaskTable = new Table({
    width: { size: 5600, type: WidthType.DXA }, columnWidths: stW,
    rows: [
      hRow(["Sub-task", "Summary", "Assignee", "Status"], stW, TEAL),
      dRow(["SUB-001", "[Backend API implementation]", "[Name]", "To Do"], stW, 0),
      dRow(["SUB-002", "[Frontend UI component]", "[Name]", "To Do"], stW, 1),
      dRow(["SUB-003", "[Unit & integration tests]", "[Name]", "To Do"], stW, 0),
    ],
  });

  // Left column content
  const leftContent = [
    new Paragraph({ children: [new TextRun({ text: "DESCRIPTION", bold: true, font: "Arial", size: 18, color: GREY2 })], spacing: { before: 0, after: 60 } }),
    new Table({
      width: { size: 5600, type: WidthType.DXA }, columnWidths: [5600],
      rows: [new TableRow({ children: [new TableCell({
        borders: bAll, width: { size: 5600, type: WidthType.DXA },
        shading: { fill: LB, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 140, right: 140 },
        children: [
          new Paragraph({ children: [new TextRun({ text: "As a  ", bold: true, font: "Arial", size: 20, color: NAVY }), new TextRun({ text: "[type of user / persona]", font: "Arial", size: 20 })] }),
          new Paragraph({ children: [new TextRun({ text: "I want  ", bold: true, font: "Arial", size: 20, color: NAVY }), new TextRun({ text: "[goal or desired action]", font: "Arial", size: 20 })] }),
          new Paragraph({ children: [new TextRun({ text: "So that  ", bold: true, font: "Arial", size: 20, color: NAVY }), new TextRun({ text: "[business value or benefit]", font: "Arial", size: 20 })] }),
        ],
      })] })],
    }),
    GAP(),
    new Paragraph({ children: [new TextRun({ text: "ACCEPTANCE CRITERIA", bold: true, font: "Arial", size: 18, color: GREY2 })], spacing: { before: 0, after: 60 } }),
    // Happy path BDD (inline, no nested table — avoids deep nesting issues)
    new Table({
      width: { size: 5600, type: WidthType.DXA }, columnWidths: [5600],
      rows: [new TableRow({ children: [new TableCell({
        borders: bAll, width: { size: 5600, type: WidthType.DXA },
        shading: { fill: LGREEN, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 140, right: 140 },
        children: [
          new Paragraph({ children: [new TextRun({ text: "Scenario 1 — Happy path", bold: true, font: "Arial", size: 20, color: GREEN })] }),
          new Paragraph({ children: [new TextRun({ text: "GIVEN  [initial context / precondition]", font: "Courier New", size: 18, color: GREEN })] }),
          new Paragraph({ children: [new TextRun({ text: "WHEN   [action or event]", font: "Courier New", size: 18, color: INDIGO })] }),
          new Paragraph({ children: [new TextRun({ text: "THEN   [expected measurable outcome]", font: "Courier New", size: 18, color: "7C2D12" })] }),
          new Paragraph({ children: [new TextRun({ text: "AND    [additional outcome if needed]", font: "Courier New", size: 18, color: GREY2 })] }),
        ],
      })] })],
    }),
    new Table({
      width: { size: 5600, type: WidthType.DXA }, columnWidths: [5600],
      rows: [new TableRow({ children: [new TableCell({
        borders: bAll, width: { size: 5600, type: WidthType.DXA },
        shading: { fill: "FFF5F5", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 140, right: 140 },
        children: [
          new Paragraph({ children: [new TextRun({ text: "Scenario 2 — Error / edge case", bold: true, font: "Arial", size: 20, color: RED })] }),
          new Paragraph({ children: [new TextRun({ text: "GIVEN  [condition leading to error]", font: "Courier New", size: 18, color: RED })] }),
          new Paragraph({ children: [new TextRun({ text: "WHEN   [action or event]", font: "Courier New", size: 18, color: RED })] }),
          new Paragraph({ children: [new TextRun({ text: "THEN   [system response / error handling]", font: "Courier New", size: 18, color: RED })] }),
        ],
      })] })],
    }),
    GAP(),
    new Paragraph({ children: [new TextRun({ text: "CHILD ISSUES / SUB-TASKS", bold: true, font: "Arial", size: 18, color: GREY2 })], spacing: { before: 0, after: 60 } }),
    subTaskTable,
    GAP(),
    new Paragraph({ children: [new TextRun({ text: "LINKED ISSUES", bold: true, font: "Arial", size: 18, color: GREY2 })], spacing: { before: 0, after: 60 } }),
    new Paragraph({ children: [new TextRun({ text: "depends on  ", italics: true, font: "Arial", size: 18, color: GREY2 }), new TextRun({ text: "FR-001", font: "Courier New", size: 18, color: BLUE }), new TextRun({ text: "  — [FR title]", font: "Arial", size: 18 })] }),
    new Paragraph({ children: [new TextRun({ text: "relates to  ", italics: true, font: "Arial", size: 18, color: GREY2 }), new TextRun({ text: "NFR-SEC-001", font: "Courier New", size: 18, color: BLUE }), new TextRun({ text: "  — [NFR title]", font: "Arial", size: 18 })] }),
    new Paragraph({ children: [new TextRun({ text: "blocked by  ", italics: true, font: "Arial", size: 18, color: GREY2 }), new TextRun({ text: "US-00X", font: "Courier New", size: 18, color: BLUE }), new TextRun({ text: "  — [blocking story]", font: "Arial", size: 18 })] }),
    GAP(),
    new Paragraph({ children: [new TextRun({ text: "INVEST VALIDATION", bold: true, font: "Arial", size: 18, color: GREY2 })], spacing: { before: 0, after: 60 } }),
    new Table({
      width: { size: 5600, type: WidthType.DXA }, columnWidths: [933, 933, 934, 933, 933, 934],
      rows: [new TableRow({ children: ["Independent","Negotiable","Valuable","Estimable","Small","Testable"].map((c, i) =>
        new TableCell({
          borders: bAll, width: { size: i < 3 ? 933 : (i===2||i===5 ? 934 : 933), type: WidthType.DXA },
          shading: { fill: "FFF5CC", type: ShadingType.CLEAR },
          margins: { top: 60, bottom: 60, left: 80, right: 80 },
          children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "☐ " + c, font: "Arial", size: 18 })] })],
        })
      )})]
    }),
  ];

  // Right column: details panel
  const rightLabel = (t) => new Paragraph({ children: [new TextRun({ text: t, bold: true, font: "Arial", size: 18, color: GREY2 })], spacing: { before: 100, after: 40 }, border: { top: { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC", space: 2 } } });
  const rightVal = (label, val) => new Paragraph({ children: [new TextRun({ text: label + "  ", bold: true, font: "Arial", size: 18, color: GREY2 }), new TextRun({ text: val, font: "Arial", size: 18 })] });

  const rightContent = [
    rightLabel("ASSIGNEE"),
    new Paragraph({ children: [new TextRun({ text: "[Assignee Name]", font: "Arial", size: 20 })] }),
    rightLabel("DETAILS"),
    rightVal("Reporter:", "[Reporter Name]"),
    rightVal("Priority:", "[ ] Highest  [ ] High  [ ] Medium  [ ] Low"),
    new Paragraph({ children: [new TextRun({ text: "Story Points:  ", bold: true, font: "Arial", size: 18, color: GREY2 }), new TextRun({ text: "[ ] 1  [ ] 2  [ ] 3  [ ] 5  [ ] 8  [ ] 13", font: "Arial", size: 18 })] }),
    rightVal("Epic Link:", epicId + " — [Epic Title]"),
    rightVal("Sprint:", "Sprint [N]"),
    rightVal("Fix Version/s:", "v[X.Y.Z]"),
    rightVal("Components:", "[Component Name]"),
    rightVal("Labels:", "[label]  [label]"),
    rightVal("Created:", "[Date]"),
    rightVal("Updated:", "[Date]"),
    rightVal("Due Date:", "[Date]"),
    rightLabel("DEFINITION OF READY"),
    ...[
      "Story written (As a / I want / So that)",
      "Acceptance criteria in BDD format",
      "INVEST criteria met",
      "Dependencies identified",
      "Story estimated by team",
      "Linked to \u2265 1 FR or NFR",
    ].map(t => new Paragraph({ children: [new TextRun({ text: "\u2610 " + t, font: "Arial", size: 18 })] })),
    rightLabel("DEFINITION OF DONE"),
    ...[
      "All acceptance criteria pass",
      "Code reviewed by \u2265 1 peer",
      "Unit tests \u2265 80% coverage",
      "No open Critical / High bugs",
      "Docs & API contracts updated",
      "Traceability matrix updated",
    ].map(t => new Paragraph({ children: [new TextRun({ text: "\u2610 " + t, font: "Arial", size: 18 })] })),
  ];

  return new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [LW, RW],
    rows: [
      // Top-bar row (spans 2)
      new TableRow({ children: [new TableCell({
        columnSpan: 2, borders: bAll, width: { size: 9360, type: WidthType.DXA },
        shading: { fill: GREY, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 150, right: 150 },
        children: [new Paragraph({ children: [
          new TextRun({ text: "\u25B6 STORY  ", bold: true, font: "Arial", size: 18, color: PURPLE }),
          new TextRun({ text: id, bold: true, font: "Courier New", size: 18, color: BLUE }),
          new TextRun({ text: "  /  " + epicId + " / [Epic Title]", font: "Arial", size: 18, color: GREY2 }),
          new TextRun({ text: "        Status: [ ] To Do  [ ] In Progress  [ ] In Review  [ ] Done", font: "Arial", size: 18, color: GREY2 }),
        ]})]
      })] }),
      // Summary row (spans 2)
      new TableRow({ children: [new TableCell({
        columnSpan: 2, borders: bAll, width: { size: 9360, type: WidthType.DXA },
        shading: { fill: WHITE, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 80, left: 150, right: 150 },
        children: [new Paragraph({ children: [new TextRun({ text: "[Story Title — concise, 5\u201310 words]", bold: true, font: "Arial", size: 28, color: "212529" })] })],
      })] }),
      // Body row: left main + right details
      new TableRow({ children: [
        mCell(leftContent, LW, WHITE),
        mCell(rightContent, RW, GREY),
      ]}),
    ],
  });
}

// ═══════════════════════════════════════════════════════════════════════════════
// COVER PAGE
// ═══════════════════════════════════════════════════════════════════════════════
function cover() {
  return [
    GAP(), GAP(), GAP(),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "SOFTWARE REQUIREMENTS SPECIFICATION", bold: true, font: "Arial", size: 52, color: NAVY })], spacing: { before: 200, after: 160 } }),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "SRS Template  \u2014  Hybrid / Flexible Methodology", font: "Arial", size: 32, color: BLUE })], spacing: { after: 60 } }),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Aligned with ISO/IEC/IEEE 29148:2018  \u00B7  EARS  \u00B7  BDD  \u00B7  Volere  \u00B7  JIRA", font: "Arial", size: 20, italics: true, color: GREY2 })], spacing: { after: 400 } }),
    new Table({
      width: { size: 7200, type: WidthType.DXA }, columnWidths: [3000, 4200],
      rows: [
        new TableRow({ children: [lCell("Project Name", 3000), dCell("[Project Name]", 4200)] }),
        new TableRow({ children: [lCell("System / Product", 3000), dCell("[System Name]", 4200, GREY)] }),
        new TableRow({ children: [lCell("Document ID", 3000), dCell("[ORG]-SRS-[PROJECT]-001", 4200)] }),
        new TableRow({ children: [lCell("Version", 3000), dCell("0.1 \u2014 Draft", 4200, GREY)] }),
        new TableRow({ children: [lCell("Date", 3000), dCell("[Date]", 4200)] }),
        new TableRow({ children: [lCell("Author", 3000), dCell("[Business Analyst / Product Owner]", 4200, GREY)] }),
        new TableRow({ children: [lCell("Status", 3000), dCell("\u2610 Draft    \u2610 In Review    \u2610 Approved    \u2610 Superseded", 4200)] }),
        new TableRow({ children: [lCell("Classification", 3000), dCell("\u2610 Public    \u2610 Internal    \u2610 Confidential    \u2610 Restricted", 4200, GREY)] }),
      ],
    }),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// DOCUMENT CONTROL
// ═══════════════════════════════════════════════════════════════════════════════
function docControl() {
  const vW = [900, 1800, 2360, 2160, 2140];
  return [
    H1("Document Control"),
    H2("Version History"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: vW,
      rows: [
        hRow(["Version", "Date", "Author", "Change Summary", "Status"], vW),
        dRow(["0.1", "[Date]", "[Author]", "Initial draft", "Draft"], vW, 0),
        dRow(["", "", "", "", ""], vW, 1),
      ],
    }),
    GAP(),
    H2("Approvals"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3120, 3120, 3120],
      rows: [
        hRow(["Approver", "Role", "Signature / Date"], [3120, 3120, 3120]),
        ...["Product Owner", "Technical Lead", "Security Officer", "Business Stakeholder"].map((r, i) =>
          dRow(["[Name]", r, "________________"], [3120, 3120, 3120], i)
        ),
      ],
    }),
    GAP(),
    H2("Distribution List"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3120, 3120, 3120],
      rows: [
        hRow(["Name", "Role", "Distribution Type"], [3120, 3120, 3120]),
        dRow(["[Name]", "[Role]", "\u2610 For Approval    \u2610 For Information"], [3120, 3120, 3120], 0),
        dRow(["[Name]", "[Role]", "\u2610 For Approval    \u2610 For Information"], [3120, 3120, 3120], 1),
      ],
    }),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// SECTION 1 — INTRODUCTION
// ═══════════════════════════════════════════════════════════════════════════════
function section1() {
  return [
    H1("1.  Introduction"),
    H2("1.1  Purpose"),
    BODY("This Software Requirements Specification (SRS) defines the functional and non-functional requirements for [System Name]. It serves as the agreed baseline between business stakeholders and the development team and is the primary input for design, development, and acceptance testing."),
    BODY("The document conforms to ISO/IEC/IEEE 29148:2018 and is structured to support transposition to an AI requirements-management agent (Appendix C). User stories are formatted for direct import into JIRA (Section 5 and Appendix C.4)."),
    GAP(),
    H2("1.2  Scope"),
    infoBox("System Name", "[Enter system or product name]"),
    GAP(), infoBox("In Scope", "[Features, modules, and capabilities covered]"),
    GAP(), infoBox("Out of Scope", "[Explicitly list what is NOT covered]", "FCE4D6", RED),
    GAP(),
    H2("1.3  Intended Audience"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3120, 6240],
      rows: [
        hRow(["Audience", "How This Document Is Used"], [3120, 6240]),
        ...[ ["Product Owner / BA", "Defines and owns requirements; approves changes"],
          ["Software Architects", "Derives system design from requirements"],
          ["Developers", "Implements requirements; references acceptance criteria"],
          ["QA / Testers", "Derives test cases from FRs and user stories"],
          ["Security Team", "Reviews security NFRs; validates compliance controls"],
          ["Business Stakeholders", "Validates requirements reflect business needs"],
          ["AI Requirements Agent", "Parses structured fields for traceability and test generation"],
        ].map(([a, u], i) => dRow([a, u], [3120, 6240], i)),
      ],
    }),
    GAP(),
    H2("1.4  Document Conventions"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1600, 4060, 3700],
      rows: [
        hRow(["Keyword", "Meaning", "Example"], [1600, 4060, 3700]),
        dRow(["SHALL", "Mandatory \u2014 must be implemented and verified", "The system SHALL encrypt all passwords using bcrypt, cost factor \u2265 12."], [1600, 4060, 3700], 0),
        dRow(["SHALL NOT", "Prohibited \u2014 must never occur", "The system SHALL NOT store passwords in plain text."], [1600, 4060, 3700], 1),
        dRow(["SHOULD", "Strongly recommended; deviation must be justified", "The system SHOULD cache API responses for up to 60 seconds."], [1600, 4060, 3700], 0),
        dRow(["MAY", "Optional \u2014 permitted but not required", "The system MAY support dark mode."], [1600, 4060, 3700], 1),
      ],
    }),
    GAP(),
    H2("1.5  Requirement ID Naming Convention"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2800, 2560, 4000],
      rows: [
        hRow(["Type", "Format", "Example"], [2800, 2560, 4000]),
        ...[ ["Functional Requirement", "FR-[NNN]", "FR-001"],
          ["NFR \u2014 Technical / Architecture", "NFR-TECH-[NNN]", "NFR-TECH-003"],
          ["NFR \u2014 Observability", "NFR-OBS-[NNN]", "NFR-OBS-001"],
          ["NFR \u2014 Cybersecurity", "NFR-SEC-[NNN]", "NFR-SEC-005"],
          ["NFR \u2014 Performance", "NFR-PERF-[NNN]", "NFR-PERF-002"],
          ["NFR \u2014 Scalability", "NFR-SCALE-[NNN]", "NFR-SCALE-001"],
          ["User Story", "US-[NNN]", "US-007"],
          ["Acceptance Criterion", "AC-[PARENT]-[N]", "AC-FR-001-1"],
        ].map((r, i) => dRow(r, [2800, 2560, 4000], i)),
      ],
    }),
    GAP(),
    H2("1.6  References"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1400, 4560, 1600, 1800],
      rows: [
        hRow(["Ref ID", "Document / Standard", "Version", "Location"], [1400, 4560, 1600, 1800]),
        dRow(["REF-01", "ISO/IEC/IEEE 29148:2018 \u2014 Systems and Software Requirements Engineering", "2018", "[URL]"], [1400, 4560, 1600, 1800], 0),
        dRow(["REF-02", "Project Charter", "[v]", "[URL]"], [1400, 4560, 1600, 1800], 1),
        dRow(["REF-03", "High-Level Design Document", "[v]", "[URL]"], [1400, 4560, 1600, 1800], 0),
        dRow(["REF-04", "Security Policy", "[v]", "[URL]"], [1400, 4560, 1600, 1800], 1),
      ],
    }),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// SECTION 2 — PRODUCT OVERVIEW
// ═══════════════════════════════════════════════════════════════════════════════
function section2() {
  return [
    H1("2.  Product Overview"),
    H2("2.1  System Context"),
    infoBox("System Context Diagram", "[Insert context diagram \u2014 system boundary, external actors, integrations, data flows]"),
    GAP(),
    H2("2.2  User Classes & Personas"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2000, 2500, 2500, 2360],
      rows: [
        hRow(["Persona / Role", "Description", "Goals", "Tech Proficiency"], [2000, 2500, 2500, 2360]),
        dRow(["[Persona 1]", "[Who they are]", "[What they want]", "\u2610 Low \u2610 Med \u2610 High"], [2000, 2500, 2500, 2360], 0),
        dRow(["[Persona 2]", "[Who they are]", "[What they want]", "\u2610 Low \u2610 Med \u2610 High"], [2000, 2500, 2500, 2360], 1),
        dRow(["Admin", "System administrator", "Manage users and configuration", "\u2610 Low \u2610 Med \u2610 High"], [2000, 2500, 2500, 2360], 0),
      ],
    }),
    GAP(),
    H2("2.3  Assumptions & Dependencies"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1400, 5360, 2600],
      rows: [
        hRow(["ID", "Assumption / Dependency", "Impact if Invalid"], [1400, 5360, 2600]),
        dRow(["ASM-001", "[State an assumption, e.g., users will have internet access]", "[What breaks if wrong]"], [1400, 5360, 2600], 0),
        dRow(["DEP-001", "[External system / API this system depends on]", "[Impact if unavailable]"], [1400, 5360, 2600], 1),
        dRow(["DEP-002", "[e.g., depends on identity provider for authentication]", "Authentication cannot function"], [1400, 5360, 2600], 0),
      ],
    }),
    GAP(),
    H2("2.4  Constraints"),
    BUL("Technical: [e.g., must run on existing AWS infrastructure]"),
    BUL("Budget: [e.g., solution within approved budget]"),
    BUL("Timeline: [e.g., MVP by Q3 YYYY]"),
    BUL("Regulatory: [e.g., GDPR, HIPAA, PCI-DSS as applicable]"),
    BUL("Integration: [e.g., must integrate with existing ERP via REST API]"),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// SECTION 3 — FUNCTIONAL REQUIREMENTS
// ═══════════════════════════════════════════════════════════════════════════════
function section3() {
  const sW = [1200, 1900, 3260, 1000, 1000, 1000];
  return [
    H1("3.  Functional Requirements"),
    BODY("Functional requirements define observable system behaviours. Each is written using EARS syntax (see Appendix A.2) and includes BDD acceptance criteria. Requirements are summarised in Section 3.1 then detailed in Section 3.2 cards."),
    GAP(),
    H2("3.1  Functional Requirements Summary"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: sW,
      rows: [
        hRow(["REQ-ID", "Title", "EARS Statement (summary)", "Priority", "Status", "Linked US"], sW),
        dRow(["FR-001", "[Title]", "WHEN [trigger], the system SHALL [action].", "High", "Draft", "US-001"], sW, 0),
        dRow(["FR-002", "[Title]", "WHILE [state], the system SHALL [action].", "High", "Draft", "US-002"], sW, 1),
        dRow(["FR-003", "[Title]", "The system SHALL [always-on behaviour].", "Med", "Draft", "\u2014"], sW, 0),
        dRow(["FR-004", "[Title]", "IF [error], THEN the system SHALL [response].", "High", "Draft", "US-003"], sW, 1),
      ],
    }),
    GAP(),
    H2("3.2  Functional Requirement Cards"),
    BODY("Each card provides the full specification for one requirement. Duplicate for each additional requirement."),
    GAP(),
    frCard("FR-001"),
    GAP(),
    frCard("FR-002"),
    GAP(),
    ITALIC("[ Duplicate the card above for each additional functional requirement ]"),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// SECTION 4 — NON-FUNCTIONAL REQUIREMENTS
// ═══════════════════════════════════════════════════════════════════════════════
function section4() {
  return [
    H1("4.  Non-Functional Requirements"),
    BODY("NFRs define quality attributes and constraints. Every NFR includes a measurable fit criterion (Volere) for objective verification. Headers are colour-coded by category."),
    GAP(),

    H2("4.1  Technical & Architecture"),
    BODY("Constrain technology choices, architecture patterns, and integration interfaces."),
    nfrTable([
      ["NFR-TECH-001", "The system SHALL be deployed on [cloud provider] using containerised microservices.", "High", "Draft", "All services run as Docker containers orchestrated by Kubernetes; verified by manifest review."],
      ["NFR-TECH-002", "The system SHALL expose a RESTful API conforming to OpenAPI Specification 3.x.", "High", "Draft", "API documentation auto-generated from spec; 100% of endpoints schema-validated."],
      ["NFR-TECH-003", "The system SHALL support backwards-compatible API versioning (minimum one prior major version).", "Med", "Draft", "Previous API version remains functional for 6 months after new major version release."],
      ["NFR-TECH-004", "[Add row]", "", "", ""],
    ], TEAL),
    GAP(),

    H2("4.2  Observability"),
    BODY("Ensures the system can be monitored, debugged, and operated in production \u2014 covering structured logging, metrics, distributed tracing, and alerting."),
    GAP(),
    H3("4.2.1  Logging"),
    nfrTable([
      ["NFR-OBS-001", "The system SHALL emit structured logs in JSON format with mandatory fields: timestamp (ISO 8601), log level, service name, trace ID, span ID, user ID, and message.", "High", "Draft", "Log parser rejects non-JSON entries; schema validation passes for 100% of sampled records."],
      ["NFR-OBS-002", "The system SHALL log all authentication events (success, failure, logout) including client IP and user agent.", "High", "Draft", "Audit log query returns entry for every test authentication event."],
      ["NFR-OBS-003", "The system SHALL retain logs for \u2265 [90] days hot and \u2265 [365] days cold.", "Med", "Draft", "Retention policy verified via log management platform config and spot audit."],
      ["NFR-OBS-004", "The system SHALL support log levels DEBUG, INFO, WARN, ERROR, FATAL; default production level SHALL be INFO.", "Med", "Draft", "Level configurable at runtime without restart; verified by config change test."],
    ], INDIGO),
    GAP(),
    H3("4.2.2  Monitoring & Metrics"),
    nfrTable([
      ["NFR-OBS-010", "The system SHALL expose metrics in Prometheus-compatible format via a /metrics endpoint.", "High", "Draft", "Prometheus scrapes endpoint every [30]s without error; metrics schema-validated."],
      ["NFR-OBS-011", "The system SHALL track: request rate, error rate, P50/P95/P99 latencies, CPU, memory, disk, and active connections.", "High", "Draft", "All named metrics visible in monitoring dashboard; verified by dashboard-as-code review."],
      ["NFR-OBS-012", "Business-level metrics SHALL be captured and retained for \u2265 [2] years.", "Med", "Draft", "Business metric store queryable; data available for defined retention window."],
    ], INDIGO),
    GAP(),
    H3("4.2.3  Distributed Tracing"),
    nfrTable([
      ["NFR-OBS-020", "The system SHALL propagate W3C-compliant trace context (trace ID, span ID) across all service boundaries.", "High", "Draft", "End-to-end trace reconstructed for 100% of sampled cross-service requests."],
      ["NFR-OBS-021", "Trace IDs SHALL be included in all log entries and error responses.", "High", "Draft", "Log correlation verified by searching trace ID across logging and tracing platforms."],
      ["NFR-OBS-022", "The system SHALL integrate with [Jaeger / Tempo / X-Ray] and sample \u2265 [10]% of requests.", "Med", "Draft", "Tracing backend shows complete traces for sampled requests."],
    ], INDIGO),
    GAP(),
    H3("4.2.4  Alerting"),
    nfrTable([
      ["NFR-OBS-030", "The system SHALL trigger a P1 alert when error rate exceeds [1]% over a [5]-minute rolling window.", "Critical", "Draft", "Alert fires within 2 minutes of threshold breach in synthetic fault injection test."],
      ["NFR-OBS-031", "The system SHALL trigger a P2 alert when P99 latency exceeds [3]s for > [5] minutes.", "High", "Draft", "Alert fires as specified; verified by load test."],
      ["NFR-OBS-032", "Alerts SHALL be routed via [PagerDuty / OpsGenie] with: severity, service name, runbook link, and dashboard link.", "High", "Draft", "Alert payload contains all required fields; verified by test alert in staging."],
      ["NFR-OBS-033", "Alert rules SHALL be managed as code, version-controlled, and reviewed each release.", "Med", "Draft", "Alert rule files in repository; change review evidenced in PR history."],
    ], INDIGO),
    GAP(),

    H2("4.3  Cybersecurity"),
    BODY("Controls protecting the system, its data, and users from threats."),
    GAP(),
    H3("4.3.1  Authentication & Authorisation"),
    nfrTable([
      ["NFR-SEC-001", "The system SHALL support multi-factor authentication (MFA) for all user accounts.", "Critical", "Draft", "Login without second factor rejected; verified by automated auth test suite."],
      ["NFR-SEC-002", "The system SHALL enforce RBAC; every endpoint SHALL verify the caller\u2019s role before processing.", "Critical", "Draft", "Insufficient-role token returns HTTP 403; verified by security test."],
      ["NFR-SEC-003", "User sessions SHALL expire after [30] minutes of inactivity and require re-authentication.", "High", "Draft", "Request after idle period returns HTTP 401; verified by test."],
      ["NFR-SEC-004", "Passwords SHALL meet: \u2265 12 characters, mixed case, number, symbol; common passwords SHALL be rejected.", "High", "Draft", "Weak password registration returns HTTP 400 with policy error."],
      ["NFR-SEC-005", "The system SHALL rate-limit authentication: max [5] failed attempts per [15] min per account.", "High", "Draft", "Rate-limit triggers after 5th failed attempt; verified by penetration test."],
    ], RED),
    GAP(),
    H3("4.3.2  Data Protection & Encryption"),
    nfrTable([
      ["NFR-SEC-010", "All data in transit SHALL be encrypted using TLS 1.2 or higher; TLS 1.0/1.1 SHALL be disabled.", "Critical", "Draft", "SSL Labs scan returns minimum grade A; TLS 1.0/1.1 connections rejected."],
      ["NFR-SEC-011", "All data at rest SHALL be encrypted using AES-256; database encryption SHALL be enabled by default.", "Critical", "Draft", "Encryption-at-rest confirmed via cloud provider config audit."],
      ["NFR-SEC-012", "PII SHALL NOT be logged in plain text; PII fields SHALL be masked or tokenised in all log outputs.", "Critical", "Draft", "Log scanning tool reports zero plain-text PII across sampled log corpus."],
      ["NFR-SEC-013", "Secrets and credentials SHALL be stored in a secrets manager and SHALL NOT be committed to source control.", "Critical", "Draft", "Secret scanning CI check passes on all commits; no secrets in repository history."],
    ], RED),
    GAP(),
    H3("4.3.3  Vulnerability Management"),
    nfrTable([
      ["NFR-SEC-020", "All third-party dependencies SHALL be scanned for CVEs in CI; Critical/High CVEs SHALL block the build.", "High", "Draft", "CI pipeline shows zero unmitigated Critical/High CVEs at release."],
      ["NFR-SEC-021", "The system SHALL undergo penetration testing annually and before each major release.", "High", "Draft", "Pentest report provided; all Critical/High findings remediated before go-live."],
      ["NFR-SEC-022", "Container images SHALL be scanned before deployment; Critical-CVE images SHALL NOT be deployed.", "High", "Draft", "Registry policy blocks Critical-CVE images; verified by policy-as-code audit."],
    ], RED),
    GAP(),
    H3("4.3.4  Compliance & Audit"),
    nfrTable([
      ["NFR-SEC-030", "The system SHALL maintain an immutable audit log of all create, update, and delete operations on sensitive data recording: who, what, when, from where.", "Critical", "Draft", "Audit entries verified for all test CRUD operations; cannot be deleted."],
      ["NFR-SEC-031", "The system SHALL comply with [GDPR / HIPAA / PCI DSS / SOC 2 \u2014 select applicable]; controls SHALL be documented.", "Critical", "Draft", "Compliance assessment completed; controls mapped and evidenced prior to go-live."],
      ["NFR-SEC-032", "The system SHALL support DSAR and right to erasure within [30] calendar days.", "High", "Draft", "DSAR workflow tested end-to-end; erasure confirmed within SLA."],
    ], RED),
    GAP(),

    H2("4.4  Performance & Reliability"),
    nfrTable([
      ["NFR-PERF-001", "The system SHALL respond to [X]% of API requests within [200]ms at P95 under normal load.", "High", "Draft", "Load test shows P95 < 200ms; report retained."],
      ["NFR-PERF-002", "The system SHALL sustain [1,000] requests/second without degradation.", "High", "Draft", "Load test at 1,000 TPS for 30 minutes; P99 remains below threshold."],
      ["NFR-PERF-003", "RTO: the system SHALL recover from a single service failure within [4] hours.", "High", "Draft", "Chaos engineering test verifies automatic recovery within RTO."],
      ["NFR-PERF-004", "RPO: data loss on failure SHALL NOT exceed [1] hour.", "High", "Draft", "Backup frequency and restore test confirm RPO is met."],
      ["NFR-PERF-005", "The system SHALL achieve availability SLA of [99.9]% calculated monthly.", "High", "Draft", "Uptime monitored monthly; SLA breach triggers incident process."],
    ], ORANGE),
    GAP(),

    H2("4.5  Scalability & Availability"),
    nfrTable([
      ["NFR-SCALE-001", "The system SHALL auto-scale horizontally to handle up to [10,000] concurrent users without manual intervention.", "High", "Draft", "Load ramps to 10,000 concurrent users; new instances provisioned within [3] min."],
      ["NFR-SCALE-002", "The system SHALL support zero-downtime deployments using blue/green or rolling update.", "High", "Draft", "Deployment test under load confirms zero requests dropped during rollout."],
      ["NFR-SCALE-003", "The system SHALL be deployed across \u2265 [2] availability zones to eliminate single points of failure.", "High", "Draft", "Architecture review confirms multi-AZ; AZ failover test passes."],
    ], TEAL),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// SECTION 5 — USER STORIES
// ═══════════════════════════════════════════════════════════════════════════════
function section5() {
  const eW = [1200, 2600, 3560, 1000, 1000];
  return [
    H1("5.  User Stories"),
    BODY("User stories capture requirements from an end-user perspective. Cards are formatted to align with JIRA Story issue fields for direct import. See Appendix C.4 for the full JIRA field mapping and Appendix B for writing guidelines."),
    GAP(),
    H2("5.1  Epic Overview"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: eW,
      rows: [
        hRow(["Epic ID", "Epic Name", "Goal", "Stories", "Status"], eW, PURPLE),
        dRow(["EP-001", "[Epic Title]", "[Business goal this epic achieves]", "US-001, US-002", "Draft"], eW, 0),
        dRow(["EP-002", "[Epic Title]", "[Business goal this epic achieves]", "US-003, US-004", "Draft"], eW, 1),
      ],
    }),
    GAP(),
    H2("5.2  User Story Cards \u2014 JIRA Aligned"),
    BODY("Each card mirrors a JIRA Story issue. Fields use JIRA\u2019s exact names. See Appendix C.4 for the complete field-mapping table."),
    GAP(),
    jiraCard("US-001", "EP-001"),
    GAP(),
    jiraCard("US-002", "EP-001"),
    GAP(),
    ITALIC("[ Duplicate the card above for each additional user story ]"),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// SECTION 6 — TRACEABILITY MATRIX
// ═══════════════════════════════════════════════════════════════════════════════
function section6() {
  const tW = [1200, 1800, 1800, 1560, 1500, 1500];
  return [
    H1("6.  Requirements Traceability Matrix"),
    BODY("Maps every requirement to its source, user story, design artefact, and test case(s). Target: 100% of FRs linked to \u2265 1 user story and \u2265 1 test case before a release is approved."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: tW,
      rows: [
        hRow(["Req ID", "Title", "User Story", "Design Artefact", "Test Case(s)", "Status"], tW, "374151"),
        dRow(["FR-001", "[Title]", "US-001", "DESIGN-001", "TC-001, TC-002", "Draft"], tW, 0),
        dRow(["FR-002", "[Title]", "US-002", "DESIGN-001", "TC-003", "Draft"], tW, 1),
        dRow(["NFR-SEC-001", "[Title]", "\u2014", "DESIGN-SEC-001", "TC-SEC-001", "Draft"], tW, 0),
        dRow(["NFR-OBS-001", "[Title]", "\u2014", "DESIGN-OPS-001", "TC-OPS-001", "Draft"], tW, 1),
        dRow(["NFR-TECH-001", "[Title]", "\u2014", "DESIGN-ARCH-001", "TC-ARCH-001", "Draft"], tW, 0),
      ],
    }),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// APPENDIX A — REQUIREMENTS WRITING GUIDE
// ═══════════════════════════════════════════════════════════════════════════════
function appendixA() {
  const eW = [1400, 1500, 3030, 3430];
  return [
    H1("Appendix A \u2014 Requirements Writing Guide"),
    H2("A.1  Language Conventions (shall / should / may)"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1500, 3060, 4800],
      rows: [
        hRow(["Keyword", "When to Use", "Example"], [1500, 3060, 4800]),
        dRow(["SHALL", "Mandatory \u2014 must be implemented and verified", "The system SHALL encrypt all passwords using bcrypt, cost factor \u2265 12."], [1500, 3060, 4800], 0),
        dRow(["SHALL NOT", "Prohibited \u2014 must never occur", "The system SHALL NOT store passwords in plain text."], [1500, 3060, 4800], 1),
        dRow(["SHOULD", "Strongly recommended; deviation must be justified", "The system SHOULD cache API responses for up to 60 seconds."], [1500, 3060, 4800], 0),
        dRow(["MAY", "Optional \u2014 permitted but not required", "The system MAY support dark mode."], [1500, 3060, 4800], 1),
      ],
    }),
    GAP(),
    H2("A.2  EARS Syntax Patterns"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: eW,
      rows: [
        hRow(["Pattern", "Keyword", "Template", "Example"], eW, "374151"),
        dRow(["Ubiquitous", "(none)", "The [system] SHALL [action].", "The system SHALL validate all input before persisting data."], eW, 0),
        dRow(["State-Driven", "WHILE", "WHILE [precondition], the [system] SHALL [action].", "WHILE unauthenticated, the system SHALL redirect to login."], eW, 1),
        dRow(["Event-Driven", "WHEN", "WHEN [trigger], the [system] SHALL [action].", "WHEN a user submits the form, the system SHALL send a verification email."], eW, 0),
        dRow(["Optional Feature", "WHERE", "WHERE [feature], the [system] SHALL [action].", "WHERE premium tier is enabled, the system SHALL provide advanced analytics."], eW, 1),
        dRow(["Unwanted Behaviour", "IF\u2026THEN", "IF [error], THEN the [system] SHALL [response].", "IF rate limit exceeded, THEN the system SHALL return HTTP 429 with Retry-After."], eW, 0),
      ],
    }),
    GAP(),
    H2("A.3  Volere Fit Criteria"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3120, 3120, 3120],
      rows: [
        hRow(["Vague (Bad)", "Improved", "With Fit Criterion (Best)"], [3120, 3120, 3120]),
        dRow(["\u201cThe system shall be fast.\u201d", "The system SHALL respond quickly to queries.", "WHEN a user submits a search, the system SHALL return results within 500ms at P95 under 500 concurrent users."], [3120, 3120, 3120], 0),
        dRow(["\u201cThe system shall be secure.\u201d", "The system SHALL protect user data.", "The system SHALL pass an OWASP Top 10 pentest with zero Critical or High findings."], [3120, 3120, 3120], 1),
        dRow(["\u201cThe UI shall be easy to use.\u201d", "The UI SHALL be intuitive for non-technical users.", "95% of test participants SHALL complete the core task flow within 3 minutes during usability testing."], [3120, 3120, 3120], 0),
      ],
    }),
    GAP(),
    H2("A.4  Requirements Quality Checklist"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1500, 4000, 3860],
      rows: [
        hRow(["Quality", "Definition", "Check Question"], [1500, 4000, 3860]),
        ...[ ["Correct", "Accurately represents a stakeholder need", "Validated with the relevant stakeholder?"],
          ["Unambiguous", "Only one interpretation possible", "Could a developer and tester read it differently?"],
          ["Complete", "Includes all necessary information", "Covers normal, alternative, and error flows?"],
          ["Verifiable", "Can be tested or demonstrated", "Is there a fit criterion or BDD scenario that proves it?"],
          ["Consistent", "Does not conflict with other requirements", "Does it contradict any existing requirement?"],
          ["Feasible", "Achievable within constraints", "Confirmed implementable by the dev team?"],
          ["Traceable", "Linked to source and downstream artefacts", "In the traceability matrix with \u2265 1 test case?"],
          ["Atomic", "Expresses a single need", "Does it contain AND/OR implying two requirements?"],
        ].map((r, i) => dRow(r, [1500, 4000, 3860], i)),
      ],
    }),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// APPENDIX B — USER STORY WRITING GUIDE
// ═══════════════════════════════════════════════════════════════════════════════
function appendixB() {
  return [
    H1("Appendix B \u2014 User Story Writing Guide"),
    H2("B.1  Story Format"),
    infoBox("Standard Format", "As a  [type of user / persona],\nI want  [goal or desired action],\nSo that  [business value or benefit]."),
    GAP(),
    H2("B.2  INVEST Criteria"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1300, 2500, 3000, 2560],
      rows: [
        hRow(["Criterion", "Meaning", "Test Question", "If It Fails"], [1300, 2500, 3000, 2560]),
        ...[ ["Independent", "Developable without depending on another story", "Can this be built and released in isolation?", "Reorder or decouple the backlog"],
          ["Negotiable", "Details open for team discussion", "Has the team discussed implementation options?", "Revisit in refinement"],
          ["Valuable", "Delivers clear value to user or business", "Who benefits, and how?", "Reconsider if worth building"],
          ["Estimable", "Team can estimate size/complexity", "Has the team estimated this story?", "Add detail or split"],
          ["Small", "Deliverable within one sprint (3\u20135 days)", "Can one developer complete this in a sprint?", "Split into smaller stories"],
          ["Testable", "Objectively verifiable against acceptance criteria", "Does every AC have a measurable pass/fail?", "Rewrite ACs to be specific"],
        ].map((r, i) => dRow(r, [1300, 2500, 3000, 2560], i)),
      ],
    }),
    GAP(),
    H2("B.3  Given / When / Then (BDD)"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1500, 4000, 3860],
      rows: [
        hRow(["Keyword", "Purpose", "Guidance"], [1500, 4000, 3860]),
        dRow(["GIVEN", "Precondition \u2014 initial state", "Describe context in enough detail to set up the test."], [1500, 4000, 3860], 0),
        dRow(["WHEN", "Trigger \u2014 action or system event", "One action per WHEN clause; use AND for multiple."], [1500, 4000, 3860], 1),
        dRow(["THEN", "Expected outcome \u2014 observable result", "Must be specific and measurable."], [1500, 4000, 3860], 0),
        dRow(["AND", "Continues GIVEN, WHEN, or THEN", "Chain multiple conditions or outcomes logically."], [1500, 4000, 3860], 1),
        dRow(["BUT", "Exception to a THEN clause", "Use sparingly for genuine exceptions."], [1500, 4000, 3860], 0),
      ],
    }),
    GAP(),
    H2("B.4  Definition of Ready & Definition of Done"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [4680, 4680],
      rows: [
        hRow(["Definition of Ready (before sprint entry)", "Definition of Done (before marking complete)"], [4680, 4680]),
        new TableRow({ children: [
          mCell([
            ...[
              "Story written in As a / I want / So that format",
              "Acceptance criteria defined in BDD format",
              "INVEST criteria reviewed and met",
              "Dependencies identified and resolved",
              "Story estimated by the team",
              "Linked to \u2265 1 FR or NFR",
            ].map(t => new Paragraph({ numbering: { reference: "bullets", level: 0 }, children: [new TextRun({ text: t, font: "Arial", size: 20 })] })),
          ], 4680, WHITE),
          mCell([
            ...[
              "All acceptance criteria pass (automated + manual)",
              "Code reviewed and approved by \u2265 1 peer",
              "Unit tests written; coverage threshold met",
              "No open Critical or High defects",
              "Documentation and API contracts updated",
              "Traceability matrix updated",
            ].map(t => new Paragraph({ numbering: { reference: "bullets", level: 0 }, children: [new TextRun({ text: t, font: "Arial", size: 20 })] })),
          ], 4680, GREY),
        ]}),
      ],
    }),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// APPENDIX C — AI AGENT TRANSPOSITION GUIDE
// ═══════════════════════════════════════════════════════════════════════════════
function appendixC() {
  const schW = [1800, 1800, 1200, 4560];
  const jiraW = [2200, 2200, 1560, 3400];
  return [
    H1("Appendix C \u2014 AI Agent Transposition Guide"),
    H2("C.1  Core Principles"),
    BUL("Treat every requirement as a structured data record \u2014 not narrative prose."),
    BUL("Assign stable, immutable IDs. Never reuse an ID even if a requirement is deleted."),
    BUL("All relationships (depends-on, traces-to, blocks) must be explicit, not implied."),
    BUL("Every acceptance criterion must be discrete and testable \u2014 one outcome per criterion."),
    BUL("Use controlled vocabulary for status, priority, and type (no free-text in enumerable fields)."),
    BUL("Version every change: date, author, and reason must be recorded."),
    GAP(),
    H2("C.2  Field Schema"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: schW,
      rows: [
        hRow(["Field Name", "JSON Key", "Type", "Description & Allowed Values"], schW),
        ...[ ["Requirement ID", "id", "String", "Stable unique ID per Section 1.5. Never reused."],
          ["Type", "type", "Enum", "functional | non-functional | constraint | assumption"],
          ["NFR Category", "nfr_category", "Enum", "technical | observability | security | performance | scalability | (null for FRs)"],
          ["Title", "title", "String", "Max 80 characters"],
          ["Description", "description", "String", "Full EARS-formatted requirement statement"],
          ["Priority", "priority", "Enum", "critical | high | medium | low"],
          ["Status", "status", "Enum", "draft | approved | in-development | implemented | deprecated | superseded"],
          ["Acceptance Criteria", "acceptance_criteria", "Array<Object>", "Each: { id, scenario, given, when, then }"],
          ["Fit Criterion", "fit_criterion", "String", "Measurable validation statement (NFRs only)"],
          ["Related Requirements", "related", "Array<Object>", "Each: { id, relationship } \u2014 relationship: depends-on | blocks | traces-to | related-to"],
          ["Tags", "tags", "Array<String>", "Controlled vocabulary \u2014 see C.4"],
          ["Version", "version", "String", "Semantic version, e.g., \"1.2\""],
          ["Created / Updated", "created_at / updated_at", "ISO 8601", "Timestamps of creation and last modification"],
          ["Change History", "changelog", "Array<Object>", "Each: { version, date, author, summary }"],
        ].map((r, i) => dRow(r, schW, i)),
      ],
    }),
    GAP(),
    H2("C.3  JSON Example"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
      rows: [new TableRow({ children: [new TableCell({
        borders: bAll, width: { size: 9360, type: WidthType.DXA },
        shading: { fill: "1E1E1E", type: ShadingType.CLEAR },
        margins: { top: 140, bottom: 140, left: 180, right: 180 },
        children: [
          ...[
            '{ "id": "FR-001",',
            '  "type": "functional",',
            '  "title": "User Authentication",',
            '  "description": "WHEN a user submits valid credentials, the system SHALL authenticate and issue a session token within 2 seconds.",',
            '  "priority": "critical",  "status": "approved",',
            '  "acceptance_criteria": [',
            '    { "id": "AC-FR-001-1", "scenario": "Happy path",',
            '      "given": "User has valid account",',
            '      "when": "User submits correct email and password",',
            '      "then": "HTTP 200 with JWT token; user redirected within 2s" }',
            '  ],',
            '  "tags": ["authentication", "security", "critical-path"],',
            '  "related": [{ "id": "NFR-SEC-001", "relationship": "depends-on" }],',
            '  "version": "1.0",  "created_at": "2026-01-15T09:00:00Z"',
            '}',
          ].map(line => new Paragraph({ children: [new TextRun({ text: line, font: "Courier New", size: 18, color: "D4D4D4" })] })),
        ],
      })] })],
    }),
    GAP(),
    H2("C.4  JIRA Field Mapping"),
    BODY("Use this table when importing or syncing this SRS with JIRA. Fields marked Custom require a custom field in your JIRA project schema."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: jiraW,
      rows: [
        hRow(["SRS Field", "JIRA Field", "JIRA Type", "Notes"], jiraW, PURPLE),
        ...[ ["Story ID (US-xxx)", "Issue Key", "System", "Auto-generated by JIRA; store SRS ID in a custom field or label"],
          ["Title", "Summary", "Text (required)", "Max 255 chars in JIRA"],
          ["As a / I want / So that", "Description", "Rich text", "Use Atlassian format; paste narrative directly"],
          ["Acceptance Criteria (BDD)", "Acceptance Criteria", "Custom (Text)", "Custom field; many teams add via Xray or Zephyr"],
          ["Priority", "Priority", "System", "Map: Critical\u2192Highest, High\u2192High, Medium\u2192Medium, Low\u2192Low"],
          ["Story Points", "Story Points", "Number", "Available in Scrum projects; use Fibonacci scale"],
          ["Status", "Status", "System (workflow)", "Map: Backlog\u2192To Do, In Progress\u2192In Progress, Done\u2192Done"],
          ["Epic / Feature", "Epic Link", "Epic Link", "Link to Epic issue key; required for sprint planning"],
          ["Sprint / Release", "Sprint + Fix Version/s", "System", "Sprint: active sprint; Fix Version: release tag"],
          ["Assigned To", "Assignee", "User", "JIRA user account"],
          ["Author / Creator", "Reporter", "User", "Defaults to story creator; can be set to BA or PO"],
          ["Components", "Components", "Component", "Define components in project settings first"],
          ["Tags", "Labels", "Label", "Comma-separated; use controlled vocabulary from C.4"],
          ["Related Requirements", "Linked Issues", "Issue Link", "Relationship types: depends on / blocks / relates to"],
          ["Related FRs / NFRs", "Linked Issues (relates to)", "Issue Link", "Create corresponding FR/NFR issues; link bidirectionally"],
          ["Sub-tasks", "Child Issues / Sub-tasks", "Issue (child)", "Create as sub-tasks; use for frontend/backend/test split"],
          ["Definition of Ready", "Custom (Checkbox)", "Custom", "Use JIRA Automation or Xray checklist plugin"],
          ["Definition of Done", "Custom (Checkbox)", "Custom", "Configure in project workflow conditions"],
          ["INVEST Validation", "Custom field", "Custom (Labels)", "Optional; useful for refinement tracking"],
          ["SRS Requirement ID", "Custom: SRS ID", "Custom (Text)", "Store FR-xxx or NFR-xxx for bidirectional traceability"],
        ].map((r, i) => dRow(r, jiraW, i)),
      ],
    }),
    PB(),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// APPENDIX D — GLOSSARY & ACRONYMS
// ═══════════════════════════════════════════════════════════════════════════════
function appendixD() {
  return [
    H1("Appendix D \u2014 Glossary & Acronyms"),
    H2("D.1  Glossary"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2500, 6860],
      rows: [
        hRow(["Term", "Definition"], [2500, 6860]),
        ...[ ["Acceptance Criterion", "A specific, testable condition that a requirement or story must meet to be considered complete."],
          ["BDD", "Behaviour-Driven Development \u2014 requirements expressed as executable Given/When/Then scenarios."],
          ["EARS", "Easy Approach to Requirements Syntax \u2014 five structured patterns for unambiguous requirements."],
          ["Epic", "A large body of work grouping related user stories under a common business objective."],
          ["Fit Criterion", "A measurable statement (Volere) defining when an NFR is satisfied."],
          ["Functional Requirement", "A requirement describing what the system must do \u2014 its observable behaviours."],
          ["INVEST", "Criteria for user stories: Independent, Negotiable, Valuable, Estimable, Small, Testable."],
          ["NFR", "Non-Functional Requirement \u2014 a quality attribute such as performance, security, or reliability."],
          ["Traceability Matrix", "A document mapping requirements to sources, design artefacts, test cases, and status."],
          ["User Story", "A short, plain-language description of a feature from an end user\u2019s perspective."],
        ].map((r, i) => dRow(r, [2500, 6860], i)),
      ],
    }),
    GAP(),
    H2("D.2  Acronyms"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2000, 7360],
      rows: [
        hRow(["Acronym", "Expansion"], [2000, 7360]),
        ...[ ["AC","Acceptance Criterion"],["API","Application Programming Interface"],["BDD","Behaviour-Driven Development"],
          ["CVE","Common Vulnerabilities and Exposures"],["DSAR","Data Subject Access Request"],
          ["EARS","Easy Approach to Requirements Syntax"],["GDPR","General Data Protection Regulation"],
          ["INVEST","Independent, Negotiable, Valuable, Estimable, Small, Testable"],
          ["JWT","JSON Web Token"],["MFA","Multi-Factor Authentication"],
          ["NFR","Non-Functional Requirement"],["OWASP","Open Web Application Security Project"],
          ["PII","Personally Identifiable Information"],["RBAC","Role-Based Access Control"],
          ["RPO","Recovery Point Objective"],["RTO","Recovery Time Objective"],
          ["SLA","Service Level Agreement"],["SRS","Software Requirements Specification"],
          ["TLS","Transport Layer Security"],["UAT","User Acceptance Testing"],
        ].map((r, i) => dRow(r, [2000, 7360], i)),
      ],
    }),
  ];
}

// ═══════════════════════════════════════════════════════════════════════════════
// ASSEMBLE & WRITE
// ═══════════════════════════════════════════════════════════════════════════════
const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numA", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numB", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numC", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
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
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1260, bottom: 1440, left: 1260 } } },
    headers: { default: new Header({ children: [new Paragraph({
      children: [
        new TextRun({ text: "Software Requirements Specification", font: "Arial", size: 18, color: GREY2 }),
        new TextRun({ text: "\t[Project Name]  |  [Document ID]", font: "Arial", size: 18, color: GREY2 }),
      ],
      tabStops: [{ type: "right", position: 9360 }],
      border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 4 } },
    })] }) },
    footers: { default: new Footer({ children: [new Paragraph({
      children: [
        new TextRun({ text: "Confidential \u2014 Internal Use Only\t", font: "Arial", size: 18, color: GREY2 }),
        new TextRun({ text: "Page ", font: "Arial", size: 18, color: GREY2 }),
        new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 18, color: GREY2 }),
      ],
      tabStops: [{ type: "right", position: 9360 }],
      border: { top: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 4 } },
    })] }) },
    children: [
      ...cover(),
      ...docControl(),
      new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-3" }),
      PB(),
      ...section1(),
      ...section2(),
      ...section3(),
      ...section4(),
      ...section5(),
      ...section6(),
      ...appendixA(),
      ...appendixB(),
      ...appendixC(),
      ...appendixD(),
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("/sessions/nice-wonderful-darwin/mnt/outputs/SRS_Template_v2.docx", buf);
  console.log("Done");
}).catch(err => { console.error(err); process.exit(1); });
