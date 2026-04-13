'use strict';
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, LevelFormat, TableOfContents
} = require('docx');
const fs = require('fs');

// ── Palette (identical to SRS template) ──────────────────────────────────────
const NAVY   = "1F4E79", BLUE   = "2E75B6", LB    = "D6E4F0";
const TEAL   = "1F6B75", LT     = "D6EDF0";
const INDIGO = "4338CA", LI     = "EEF2FF";
const RED    = "DC3545", LR     = "FCE4D6";
const ORANGE = "C75B00", LO     = "FFF2CC";
const PURPLE = "6554C0", LP     = "EAE6FF";
const GREEN  = "375623", LGREEN = "E2EFDA";
const GREY   = "F2F2F2", GREY2  = "595959", WHITE = "FFFFFF";

// ── Borders ────────────────────────────────────────────────────────────────────
const b1     = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const bAll   = { top: b1, bottom: b1, left: b1, right: b1 };
const bNone  = { style: BorderStyle.NONE, size: 0, color: WHITE };
const bNoneA = { top: bNone, bottom: bNone, left: bNone, right: bNone };

// ── Typography ─────────────────────────────────────────────────────────────────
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
const NUM = (t, ref = "numA", lvl = 0) => new Paragraph({
  numbering: { reference: ref, level: lvl },
  children: [new TextRun({ text: t, font: "Arial", size: 22 })],
  spacing: { before: 40, after: 40 },
});
const GAP = () => new Paragraph({ children: [new TextRun({ text: "", font: "Arial", size: 20 })], spacing: { before: 60, after: 60 } });
const PB  = () => new Paragraph({ children: [new PageBreak()] });

// ── Cell factories ─────────────────────────────────────────────────────────────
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

// ── Info box ───────────────────────────────────────────────────────────────────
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

// ── Coloured section-header banner ────────────────────────────────────────────
const sectionBanner = (t, fill = NAVY) => new Table({
  width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
  rows: [new TableRow({ children: [new TableCell({
    borders: bAll, width: { size: 9360, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 100, bottom: 100, left: 180, right: 180 },
    children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, color: WHITE, font: "Arial", size: 22 })] })],
  })] })],
});

// ── Two-column label/value row (for cover metadata) ───────────────────────────
const metaRow = (label, value, shade = false) =>
  new TableRow({ children: [lCell(label, 3000), dCell(value, 6360, shade ? GREY : WHITE)] });

// ── Objective card ─────────────────────────────────────────────────────────────
function objectiveCard(id, statement, metric, target, srsLink) {
  const LW = 2200, VW = 7160;
  const row = (l, v, s = false) => new TableRow({ children: [lCell(l, LW), dCell(v, VW, s ? GREY : WHITE)] });
  return new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [LW, VW],
    rows: [
      new TableRow({ children: [new TableCell({
        columnSpan: 2, borders: bAll, width: { size: 9360, type: WidthType.DXA },
        shading: { fill: BLUE, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
        children: [new Paragraph({ children: [new TextRun({ text: id + "  \u2014  Project Objective", bold: true, color: WHITE, font: "Arial", size: 22 })] })],
      })] }),
      row("Objective Statement (SMART)", statement),
      row("Success Metric / KPI", metric, true),
      row("Target Completion", target),
      row("Status", "[ ] Not Started    [ ] In Progress    [ ] Achieved    [ ] Deferred", true),
      row("SRS Reference", srsLink),
      row("Charter Owner", "[Name, Title]", true),
    ],
  });
}

// ── Sign-off block ─────────────────────────────────────────────────────────────
function signOffTable(roles) {
  const W = [3120, 3120, 3120];
  return new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
    rows: [
      hRow(["Name & Title", "Role", "Signature  /  Date"], W, NAVY),
      ...roles.map((r, i) => dRow(["[Name]", r, "________________    ____________"], W, i)),
    ],
  });
}

// ── Risk row builder ───────────────────────────────────────────────────────────
function riskRow(id, title, impact, prob, owner, mitigation, idx) {
  const W = [900, 2200, 800, 800, 1860, 2800];
  const impFill = impact === "High" ? LR : impact === "Medium" ? LO : LGREEN;
  return new TableRow({ children: [
    dCell(id,         W[0], AF(idx)),
    dCell(title,      W[1], AF(idx)),
    new TableCell({ borders: bAll, width: { size: W[2], type: WidthType.DXA },
      shading: { fill: impFill, type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 150, right: 150 },
      children: [new Paragraph({ children: [new TextRun({ text: impact, font: "Arial", size: 20, bold: true, color: impact === "High" ? RED : impact === "Medium" ? ORANGE : GREEN })] })] }),
    dCell(prob,       W[3], AF(idx)),
    dCell(owner,      W[4], AF(idx)),
    dCell(mitigation, W[5], AF(idx)),
  ]});
}

// ── Milestone row ──────────────────────────────────────────────────────────────
function milestoneRow(id, name, date, dep, idx) {
  const W = [900, 2760, 1400, 1200, 3100];
  return new TableRow({ children: [
    dCell(id,   W[0], AF(idx)),
    dCell(name, W[1], AF(idx)),
    dCell(date, W[2], AF(idx)),
    new TableCell({ borders: bAll, width: { size: W[3], type: WidthType.DXA },
      shading: { fill: AF(idx), type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 150, right: 150 },
      children: [new Paragraph({ children: [new TextRun({ text: "[ ] Pending    [ ] On Track    [ ] At Risk", font: "Arial", size: 18 })] })] }),
    dCell(dep,  W[4], AF(idx)),
  ]});
}

// ─────────────────────────────────────────────────────────────────────────────
// COVER PAGE
// ─────────────────────────────────────────────────────────────────────────────
function cover() {
  return [
    GAP(), GAP(), GAP(),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "PROJECT CHARTER", bold: true, font: "Arial", size: 52, color: NAVY })], spacing: { before: 200, after: 160 } }),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Hybrid / Flexible Delivery Methodology", font: "Arial", size: 32, color: BLUE })], spacing: { after: 60 } }),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Aligned with PMI PMBOK  \u00B7  PRINCE2  \u00B7  ISO 21500  \u00B7  SAFe  \u00B7  BABOK", font: "Arial", size: 20, italics: true, color: GREY2 })], spacing: { after: 400 } }),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3000, 6360],
      rows: [
        metaRow("Project Name",          "[Project Name]"),
        metaRow("Project ID",            "[ORG]-PROJ-[YYYY]-[NNN]", true),
        metaRow("System / Product",      "[System or Product Name]"),
        metaRow("Business Unit",         "[Business Unit / Division]", true),
        metaRow("Charter Version",       "1.0  \u2014  Draft"),
        metaRow("Document Date",         "[YYYY-MM-DD]", true),
        metaRow("Project Manager",       "[Name, Title]"),
        metaRow("Project Sponsor",       "[Name, Title]", true),
        metaRow("Status",                "\u2610 Draft    \u2610 In Review    \u2610 Approved    \u2610 Active    \u2610 Closed"),
        metaRow("Classification",        "\u2610 Public    \u2610 Internal    \u2610 Confidential    \u2610 Restricted", true),
        metaRow("SRS Reference",         "[ORG]-SRS-[PROJECT]-[VERSION]"),
        metaRow("Traceability Matrix",   "[ORG]-RTM-[PROJECT]-[VERSION]", true),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// DOCUMENT CONTROL
// ─────────────────────────────────────────────────────────────────────────────
function docControl() {
  const vW = [900, 1600, 2200, 2520, 2140];
  return [
    H1("Document Control"),
    H2("Version History"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: vW,
      rows: [
        hRow(["Version", "Date", "Author", "Change Summary", "Status"], vW),
        dRow(["1.0", "[Date]", "[Author]", "Initial draft", "Draft"], vW, 0),
        dRow(["", "", "", "", ""], vW, 1),
      ],
    }),
    GAP(),
    H2("Approval Sign-Off"),
    signOffTable([
      "Project Sponsor",
      "Project Manager",
      "Steering Committee Chair",
      "Technical Lead / Architect",
      "Security & Compliance Officer",
      "Business Owner",
    ]),
    GAP(),
    H2("Distribution List"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2640, 2640, 2640, 1440],
      rows: [
        hRow(["Name", "Title", "Email", "Distribution"], [2640, 2640, 2640, 1440]),
        dRow(["[Name]", "[Title]", "[email]", "\u2610 Approval    \u2610 Info"], [2640, 2640, 2640, 1440], 0),
        dRow(["[Name]", "[Title]", "[email]", "\u2610 Approval    \u2610 Info"], [2640, 2640, 2640, 1440], 1),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 1 — EXECUTIVE SUMMARY
// ─────────────────────────────────────────────────────────────────────────────
function section1() {
  return [
    H1("1.  Executive Summary"),
    H2("1.1  Project Purpose & Business Justification"),
    BODY("This Project Charter formally authorises [Project Name] and grants the Project Manager the authority to apply organisational resources to project activities. It defines the project scope, objectives, schedule, budget, stakeholder commitments, and governance structure."),
    GAP(),
    infoBox("Problem Statement", "[Describe the business problem, pain point, or opportunity that this project addresses. What happens if this project is not executed?]"),
    GAP(),
    infoBox("Strategic Alignment", "[Describe how this project aligns to the organisation\u2019s strategic goals, OKRs, or portfolio priorities. Reference the specific strategic initiative or roadmap item.]", LB, NAVY),
    GAP(),
    infoBox("Expected Business Benefits & Value", "[Quantified benefits: e.g., \u201CReduce operational cost by 20% (approx. $X/year)\u201D, \u201CIncrease customer retention rate from 72% to 85%\u201D, \u201CReduce time-to-market from 12 to 8 weeks\u201D.]", LGREEN, GREEN),
    GAP(),
    H2("1.2  Project Identification at a Glance"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [4680, 4680],
      rows: [
        hRow(["Field", "Value"], [4680, 4680], NAVY),
        dRow(["Project ID", "[ORG]-PROJ-[YYYY]-[NNN]"], [4680, 4680], 0),
        dRow(["Project Manager", "[Name, Title, Email]"], [4680, 4680], 1),
        dRow(["Sponsor", "[Name, Title, Email]"], [4680, 4680], 0),
        dRow(["Delivery Methodology", "[ ] Waterfall    [ ] Scrum    [ ] SAFe    [ ] Kanban    [ ] Hybrid"], [4680, 4680], 1),
        dRow(["Start Date", "[YYYY-MM-DD]"], [4680, 4680], 0),
        dRow(["Target End Date", "[YYYY-MM-DD]   (Duration: [N] months)"], [4680, 4680], 1),
        dRow(["Total Estimated Budget", "$[X,XXX,XXX]  (Currency: USD)"], [4680, 4680], 0),
        dRow(["Overall Risk Level", "[ ] Low    [ ] Medium    [ ] High    [ ] Critical"], [4680, 4680], 1),
        dRow(["SRS Reference", "[ORG]-SRS-[PROJECT]-[VERSION]"], [4680, 4680], 0),
        dRow(["Charter Status", "\u2610 Draft    \u2610 In Review    \u2610 Approved    \u2610 Active    \u2610 Closed"], [4680, 4680], 1),
      ],
    }),
    GAP(),
    H2("1.3  Key Contacts"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2340, 2340, 2340, 2340],
      rows: [
        hRow(["Name", "Role", "Email", "Availability"], [2340, 2340, 2340, 2340]),
        dRow(["[Name]", "Project Sponsor",     "[email]", "[ ] Full-time    [ ] Part-time"], [2340, 2340, 2340, 2340], 0),
        dRow(["[Name]", "Project Manager",     "[email]", "[ ] Full-time    [ ] Part-time"], [2340, 2340, 2340, 2340], 1),
        dRow(["[Name]", "Technical Lead",      "[email]", "[ ] Full-time    [ ] Part-time"], [2340, 2340, 2340, 2340], 0),
        dRow(["[Name]", "Business Owner",      "[email]", "[ ] Full-time    [ ] Part-time"], [2340, 2340, 2340, 2340], 1),
        dRow(["[Name]", "Security Officer",    "[email]", "[ ] Full-time    [ ] Part-time"], [2340, 2340, 2340, 2340], 0),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 2 — PROJECT DEFINITION
// ─────────────────────────────────────────────────────────────────────────────
function section2() {
  return [
    H1("2.  Project Definition"),
    H2("2.1  Objectives & Success Criteria"),
    BODY("Each objective must be SMART (Specific, Measurable, Achievable, Relevant, Time-bound) and traceable to the SRS requirements that implement it."),
    GAP(),
    objectiveCard(
      "OBJ-001",
      "[Specific, measurable objective statement. E.g.: Migrate 100% of analytics workloads to cloud platform with query latency p95 < 5 seconds.]",
      "[Measurable KPI. E.g.: p95 query latency < 5s; availability \u2265 99.95%; zero data-loss migration.]",
      "[YYYY-MM-DD]",
      "SRS \u00A73.0 FR-001\u2013FR-0NN  \u00B7  SRS \u00A74.1 NFR-PERF-001\u2013NFR-PERF-00N"
    ),
    GAP(),
    objectiveCard(
      "OBJ-002",
      "[Second measurable objective. E.g.: Achieve SOC 2 Type II compliance for the platform within 6 months of go-live.]",
      "[E.g.: Zero critical or high security findings in final security audit. All NFR-SEC items implemented and verified.]",
      "[YYYY-MM-DD]",
      "SRS \u00A74.3 NFR-SEC-001\u2013NFR-SEC-0NN"
    ),
    GAP(),
    objectiveCard(
      "OBJ-003",
      "[Third objective. E.g.: Deliver feature set for Persona A as defined in user stories US-101\u2013US-120 by Sprint 6.]",
      "[E.g.: All User Acceptance Tests (UAT) passed by business owner; DoD met for all stories; JIRA board at 100% Done.]",
      "[YYYY-MM-DD]",
      "SRS \u00A75.0 US-101\u2013US-120"
    ),
    GAP(),
    H2("2.2  Project Scope"),
    H3("2.2.1  In Scope"),
    infoBox("Deliverable 1", "[Name and description. E.g.: Cloud infrastructure (AWS VPC, Compute, Storage, Networking) fully provisioned and security-hardened.]"),
    GAP(),
    infoBox("Deliverable 2", "[Name and description. E.g.: Data pipeline refactored from legacy ETL to Apache Spark-based streaming architecture.]"),
    GAP(),
    infoBox("Deliverable 3", "[Name and description. E.g.: API gateway layer implementing FR-001\u2013FR-030 with BDD acceptance criteria verified.]"),
    GAP(),
    infoBox("Deliverable 4", "[Name and description. E.g.: End-user documentation, runbooks, and training materials for production operations team.]"),
    GAP(),
    H3("2.2.2  Out of Scope"),
    ITALIC("The following items are explicitly excluded from this project. Any inclusion requires a formal Change Request (CR) approved by the Sponsor."),
    GAP(),
    infoBox("Excluded Items", "[List each excluded item explicitly. E.g.:\n\u2014 UI / UX redesign of the front-end portal\n\u2014 Legacy system decommissioning\n\u2014 Migration of historical data older than 5 years\n\u2014 Third-party BI tool replacement (Tableau remains)\n\u2014 Multi-region / multi-cloud deployment]", LR, RED),
    GAP(),
    H3("2.2.3  Assumptions & Scope Boundaries"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [600, 5160, 3600],
      rows: [
        hRow(["#", "Assumption", "Consequence if False"], [600, 5160, 3600], TEAL),
        dRow(["A-01", "Budget approval confirmed before project kick-off ([YYYY-MM-DD])", "Project start delayed until budget approved"], [600, 5160, 3600], 0),
        dRow(["A-02", "Key team members available full-time throughout project lifecycle", "Timeline must be re-scoped; risk RISK-003 escalated"], [600, 5160, 3600], 1),
        dRow(["A-03", "Cloud provider ([AWS / Azure / GCP]) account provisioned and access granted by [Date]", "Phase 1 infrastructure work cannot begin; MS-001 at risk"], [600, 5160, 3600], 0),
        dRow(["A-04", "Legacy system remains stable and accessible during migration period", "Parallel-run approach required; adds cost and timeline risk"], [600, 5160, 3600], 1),
        dRow(["A-05", "Regulatory/compliance framework ([e.g., SOC 2, GDPR, HIPAA]) requirements are stable and known at project start", "Security redesign required mid-project; significant cost and schedule impact"], [600, 5160, 3600], 0),
        dRow(["A-0N", "[Additional assumption]", "[Consequence]"], [600, 5160, 3600], 1),
      ],
    }),
    GAP(),
    H2("2.3  Requirements Reference & Traceability"),
    BODY("This Project Charter is the parent governing document for the Software Requirements Specification (SRS) listed below. All functional and non-functional requirements, user stories, and acceptance criteria are detailed in the SRS. This section establishes the bidirectional traceability link between charter objectives and SRS content."),
    GAP(),
    sectionBanner("REQUIREMENTS TRACEABILITY LINK", PURPLE),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2800, 6560],
      rows: [
        hRow(["Field", "Value"], [2800, 6560], PURPLE),
        dRow(["SRS Document ID",          "[ORG]-SRS-[PROJECT]-[VERSION]"], [2800, 6560], 0),
        dRow(["SRS Version & Status",     "[e.g., v2.1 \u2014 Approved]"], [2800, 6560], 1),
        dRow(["SRS Location",             "[URL to SRS in document repository or SharePoint]"], [2800, 6560], 0),
        dRow(["Traceability Matrix (RTM)", "[ORG]-RTM-[PROJECT]-[VERSION]  @  [URL]"], [2800, 6560], 1),
        dRow(["Functional Requirements",  "SRS \u00A73.0  \u2014  FR-001 through FR-0NN  ([N] requirements)"], [2800, 6560], 0),
        dRow(["NFR \u2014 Tech / Architecture", "SRS \u00A74.1  \u2014  NFR-TECH-001 through NFR-TECH-0NN"], [2800, 6560], 1),
        dRow(["NFR \u2014 Observability",      "SRS \u00A74.2  \u2014  NFR-OBS-001 through NFR-OBS-0NN"], [2800, 6560], 0),
        dRow(["NFR \u2014 Cybersecurity",      "SRS \u00A74.3  \u2014  NFR-SEC-001 through NFR-SEC-0NN"], [2800, 6560], 1),
        dRow(["NFR \u2014 Performance",        "SRS \u00A74.4  \u2014  NFR-PERF-001 through NFR-PERF-0NN"], [2800, 6560], 0),
        dRow(["User Stories",              "SRS \u00A75.0  \u2014  US-101 through US-1NN  ([N] stories, JIRA-aligned)"], [2800, 6560], 1),
        dRow(["Requirements Syntax",       "EARS (Appendix A), BDD/Given-When-Then (Appendix B), Volere Fit Criteria (Appendix C)"], [2800, 6560], 0),
        dRow(["Total Requirements Count", "[N] FRs  +  [N] NFRs  +  [N] User Stories"], [2800, 6560], 1),
        dRow(["Acceptance Criterion",      "All SRS requirements pass acceptance tests per RTM before production release"], [2800, 6560], 0),
      ],
    }),
    GAP(),
    H3("Objective-to-Requirement Mapping"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1440, 3960, 3960],
      rows: [
        hRow(["Objective", "SRS Requirements (IDs)", "Acceptance Test / Verification Method"], [1440, 3960, 3960], PURPLE),
        dRow(["OBJ-001", "FR-001, FR-002, FR-003, NFR-PERF-001, NFR-PERF-002", "Performance test results meet p95 latency SLA; zero data-loss report"], [1440, 3960, 3960], 0),
        dRow(["OBJ-002", "NFR-SEC-001 through NFR-SEC-0NN", "External security audit report; penetration test sign-off; SOC 2 attestation"], [1440, 3960, 3960], 1),
        dRow(["OBJ-003", "US-101 through US-120", "UAT sign-off by Business Owner; all JIRA tickets in Done; DoD verified"], [1440, 3960, 3960], 0),
        dRow(["OBJ-00N", "[FR / NFR / US IDs]", "[Verification method]"], [1440, 3960, 3960], 1),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 3 — ORGANISATION & GOVERNANCE
// ─────────────────────────────────────────────────────────────────────────────
function section3() {
  const raciW = [2760, 1320, 1320, 1320, 1320, 1320];
  return [
    H1("3.  Project Organisation & Governance"),
    H2("3.1  Roles & Responsibilities"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2200, 2360, 2400, 2400],
      rows: [
        hRow(["Role", "Name  /  Title", "Contact", "Authority Level"], [2200, 2360, 2400, 2400], INDIGO),
        dRow(["Project Sponsor",           "[Name, VP / Director]", "[email]", "Approves scope, budget, major decisions; final escalation authority"], [2200, 2360, 2400, 2400], 0),
        dRow(["Project Manager",           "[Name, PM / PgM]",     "[email]", "Day-to-day execution; approves decisions within budget threshold"], [2200, 2360, 2400, 2400], 1),
        dRow(["Steering Committee Chair",  "[Name, Title]",         "[email]", "Strategic oversight; gate reviews; portfolio alignment"], [2200, 2360, 2400, 2400], 0),
        dRow(["Technical Lead / Architect","[Name, Title]",         "[email]", "Technical decisions; architecture reviews; escalation for design trade-offs"], [2200, 2360, 2400, 2400], 1),
        dRow(["Business Owner",           "[Name, Title]",         "[email]", "Requirements validation; UAT sign-off; business acceptance"],   [2200, 2360, 2400, 2400], 0),
        dRow(["Security & Compliance",    "[Name, Title]",         "[email]", "Security requirement approval; compliance validation; penetration test sign-off"], [2200, 2360, 2400, 2400], 1),
        dRow(["QA Lead",                  "[Name, Title]",         "[email]", "Test strategy; acceptance test execution; quality gates"],      [2200, 2360, 2400, 2400], 0),
        dRow(["Product Owner (Agile)",    "[Name, Title]",         "[email]", "Backlog ownership; story acceptance; sprint priorities (if Scrum/SAFe)"], [2200, 2360, 2400, 2400], 1),
      ],
    }),
    GAP(),
    H2("3.2  RACI Matrix"),
    ITALIC("R = Responsible  \u00B7  A = Accountable  \u00B7  C = Consulted  \u00B7  I = Informed"),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: raciW,
      rows: [
        hRow(["Decision / Activity", "Sponsor", "PM", "Tech Lead", "Biz Owner", "Security"], raciW, INDIGO),
        dRow(["Charter approval & project authorisation",    "A",  "R",  "C",  "C",  "I"], raciW, 0),
        dRow(["Scope change (major: >$50K or >2 weeks)",     "A",  "R",  "C",  "C",  "I"], raciW, 1),
        dRow(["Budget approval & reforecast",                "A",  "R",  "I",  "I",  "I"], raciW, 0),
        dRow(["Architecture decisions",                     "I",  "C",  "A/R","C",  "C"], raciW, 1),
        dRow(["Requirements sign-off",                      "I",  "C",  "C",  "A/R","C"], raciW, 0),
        dRow(["Security & compliance sign-off",             "I",  "C",  "C",  "I",  "A/R"],raciW, 1),
        dRow(["Sprint / PI planning (Agile)",               "I",  "R",  "C",  "C",  "I"], raciW, 0),
        dRow(["UAT acceptance",                             "I",  "C",  "I",  "A/R","I"], raciW, 1),
        dRow(["Production go-live decision",                "A",  "R",  "C",  "C",  "C"], raciW, 0),
        dRow(["Project closure",                            "A",  "R",  "C",  "C",  "I"], raciW, 1),
      ],
    }),
    GAP(),
    H2("3.3  Governance Structure"),
    H3("Review Cadence"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2000, 2200, 2160, 3000],
      rows: [
        hRow(["Cadence", "Forum / Meeting", "Attendees", "Agenda Items"], [2000, 2200, 2160, 3000], INDIGO),
        dRow(["Daily", "Stand-up (Scrum/Kanban)", "Team + PM", "Yesterday / Today / Blockers"], [2000, 2200, 2160, 3000], 0),
        dRow(["Weekly", "Team status review", "PM + Tech Lead + QA", "Progress, risks, decisions needed"], [2000, 2200, 2160, 3000], 1),
        dRow(["Bi-weekly / Sprint", "Sprint review / demo", "Team + Business Owner", "Demo, backlog grooming, sprint plan"], [2000, 2200, 2160, 3000], 0),
        dRow(["Monthly", "Sponsor review", "PM + Sponsor + Leads", "Status, budget, risks, decisions, milestone tracking"], [2000, 2200, 2160, 3000], 1),
        dRow(["Quarterly / Per PI", "Steering committee gate", "Committee + PM + Sponsor", "Gate review, portfolio alignment, go/no-go"], [2000, 2200, 2160, 3000], 0),
        dRow(["Ad hoc", "Change Request review", "PM + Sponsor (+ Committee if major)", "Impact assessment, approval / rejection"], [2000, 2200, 2160, 3000], 1),
      ],
    }),
    GAP(),
    H3("Change Control Process"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 3480, 3480],
      rows: [
        hRow(["Change Type", "Process", "Approval Authority"], [2400, 3480, 3480], INDIGO),
        dRow(["Minor (cosmetic, no impact to scope / budget / timeline)", "PM logs in change log; no formal CR required", "Project Manager"], [2400, 3480, 3480], 0),
        dRow(["Moderate (<$50K budget impact or <2-week timeline impact)", "PM raises Change Request (CR); impact assessment within 5 business days", "PM + Sponsor concurrence"], [2400, 3480, 3480], 1),
        dRow(["Major (>\u00A350K or >2-week delay, or scope boundary change)", "Formal CR with business case; steering committee review at next gate", "Steering Committee + Sponsor"], [2400, 3480, 3480], 0),
        dRow(["Strategic (changes project objective or charter purpose)", "Full charter revision required; re-baseline and re-approve", "Sponsor + Steering Committee"], [2400, 3480, 3480], 1),
      ],
    }),
    GAP(),
    H3("Escalation Path"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1440, 2760, 2760, 2400],
      rows: [
        hRow(["Level", "Trigger", "Escalate To", "Response Time"], [1440, 2760, 2760, 2400], INDIGO),
        dRow(["L1", "Team blocker, minor risk, technical decision", "Project Manager", "Same day"], [1440, 2760, 2760, 2400], 0),
        dRow(["L2", "Budget overrun, scope dispute, major risk materialised", "Project Sponsor", "Within 2 business days"], [1440, 2760, 2760, 2400], 1),
        dRow(["L3", "Strategic conflict, major stakeholder disagreement, go/no-go decision", "Steering Committee", "At next scheduled gate or within 5 days"], [1440, 2760, 2760, 2400], 0),
      ],
    }),
    GAP(),
    H2("3.4  Sign-Off & Charter Authorisation"),
    BODY("By signing below, the Project Sponsor formally authorises this project, commits organisational resources, and grants the Project Manager the authority to execute this project within the boundaries defined in this charter."),
    GAP(),
    signOffTable([
      "Project Sponsor  \u2014  Project authorisation & resource commitment",
      "Project Manager  \u2014  Charter acknowledged & execution authority accepted",
      "Steering Committee Chair  \u2014  Portfolio alignment confirmed",
      "Technical Lead  \u2014  Technical feasibility confirmed",
      "Security Officer  \u2014  Compliance and security approach confirmed",
      "Business Owner  \u2014  Business requirements and benefits confirmed",
    ]),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 4 — SCHEDULE & TIMELINE
// ─────────────────────────────────────────────────────────────────────────────
function section4() {
  const msW = [900, 2760, 1400, 1200, 3100];
  return [
    H1("4.  Project Schedule & Timeline"),
    H2("4.1  Schedule Overview"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [4680, 4680],
      rows: [
        hRow(["Schedule Field", "Value"], [4680, 4680], TEAL),
        dRow(["Planned Start Date",     "[YYYY-MM-DD]"],   [4680, 4680], 0),
        dRow(["Planned End Date",       "[YYYY-MM-DD]"],   [4680, 4680], 1),
        dRow(["Total Duration",         "[N months / N sprints / N PIs]"], [4680, 4680], 0),
        dRow(["Delivery Framework",     "[ ] Waterfall phases    [ ] Scrum sprints (2-week)    [ ] SAFe PI (8-week)    [ ] Kanban flow    [ ] Hybrid"], [4680, 4680], 1),
        dRow(["Sprint / PI Cadence",    "[e.g., 2-week sprints  \u00B7  5 sprints per PI  \u00B7  PI every 10 weeks]"], [4680, 4680], 0),
        dRow(["Schedule Status",        "[ ] On Track    [ ] At Risk    [ ] Delayed"],     [4680, 4680], 1),
        dRow(["Last Updated",           "[YYYY-MM-DD]"],   [4680, 4680], 0),
      ],
    }),
    GAP(),
    H2("4.2  Major Milestones"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: msW,
      rows: [
        hRow(["ID", "Milestone", "Target Date", "Status", "Key Dependencies"], msW, TEAL),
        milestoneRow("MS-001", "Project Kick-Off  \u2014  Charter approved; team onboarded; environments provisioned",   "[YYYY-MM-DD]", "None", 0),
        milestoneRow("MS-002", "Architecture Review  \u2014  Solution design approved by Tech Lead and Security",        "[YYYY-MM-DD]", "MS-001 complete", 1),
        milestoneRow("MS-003", "Sprint / Phase 1 Complete  \u2014  Core infrastructure and foundational services ready", "[YYYY-MM-DD]", "MS-002 approved", 0),
        milestoneRow("MS-004", "Sprint / Phase 2 Complete  \u2014  FR-001\u2013FR-030 implemented; unit tests green",    "[YYYY-MM-DD]", "MS-003 complete", 1),
        milestoneRow("MS-005", "Security Audit  \u2014  NFR-SEC items verified; penetration test executed",             "[YYYY-MM-DD]", "MS-004; NFR-SEC-001+", 0),
        milestoneRow("MS-006", "User Acceptance Testing (UAT)  \u2014  Business Owner sign-off on all user stories",    "[YYYY-MM-DD]", "MS-005 passed", 1),
        milestoneRow("MS-007", "Production Go-Live  \u2014  Sponsor approval; monitoring active; runbooks ready",       "[YYYY-MM-DD]", "MS-006; MS-005", 0),
        milestoneRow("MS-008", "Project Closure  \u2014  Lessons learned; benefits realisation baseline set",           "[YYYY-MM-DD]", "MS-007 stable", 1),
      ],
    }),
    GAP(),
    H2("4.3  Key Dependencies"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [900, 1800, 3060, 1800, 1800],
      rows: [
        hRow(["ID", "Type", "Description", "Owner", "Due Date"], [900, 1800, 3060, 1800, 1800], TEAL),
        dRow(["DEP-001", "External",       "Cloud infrastructure account provisioning by Platform team", "[Platform Lead]", "[YYYY-MM-DD]"], [900, 1800, 3060, 1800, 1800], 0),
        dRow(["DEP-002", "Cross-project",  "Data Warehouse consolidation project delivers schema by [Date]", "[DW PM]",      "[YYYY-MM-DD]"], [900, 1800, 3060, 1800, 1800], 1),
        dRow(["DEP-003", "Organisational", "Security review approval for data classification framework",   "[Security Lead]","[YYYY-MM-DD]"], [900, 1800, 3060, 1800, 1800], 0),
        dRow(["DEP-004", "Resource",       "2 senior database architects hired and onboarded",            "[HR + PM]",       "[YYYY-MM-DD]"], [900, 1800, 3060, 1800, 1800], 1),
        dRow(["DEP-00N", "[Type]",         "[Description of dependency]",                                 "[Owner]",         "[YYYY-MM-DD]"], [900, 1800, 3060, 1800, 1800], 0),
      ],
    }),
    GAP(),
    H2("4.4  Delivery Approach (SAFe / Agile Notes)"),
    BODY("If the project follows an Agile or SAFe delivery model, include the following. Skip this section for pure Waterfall delivery."),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2800, 6560],
      rows: [
        hRow(["SAFe / Agile Field", "Value"], [2800, 6560], TEAL),
        dRow(["Program Increment (PI)",   "[PI-N  \u2014  YYYY-MM-DD to YYYY-MM-DD]"],                   [2800, 6560], 0),
        dRow(["Agile Release Train (ART)","[ART Name  \u00B7  [N] teams  \u00B7  [N] sprints per PI]"], [2800, 6560], 1),
        dRow(["Epic / Feature ID",        "[EPIC-XXX  \u2014  [Epic Title]  (Portfolio Kanban)"],        [2800, 6560], 0),
        dRow(["Epic Hypothesis Statement","[Describe the assumed customer benefit and measurable outcome that will validate or invalidate this investment. Refer to Appendix D.]"], [2800, 6560], 1),
        dRow(["Lean Business Case",       "[Reference to Lean Business Case document, or note if embedded in Appendix D]"], [2800, 6560], 0),
        dRow(["PI Roadmap",               "[Reference to PI planning artefacts  \u00B7  Committed Objectives for PI-N]"],    [2800, 6560], 1),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 5 — BUDGET & RESOURCES
// ─────────────────────────────────────────────────────────────────────────────
function section5() {
  return [
    H1("5.  Project Budget & Resources"),
    H2("5.1  Budget Summary"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [3960, 2700, 2700],
      rows: [
        hRow(["Budget Category", "Estimated Amount", "% of Total"], [3960, 2700, 2700], ORANGE),
        dRow(["Personnel  (salaries, contractors, consultants)", "$[X,XXX,XXX]", "[XX]%"], [3960, 2700, 2700], 0),
        dRow(["Cloud / Infrastructure  (compute, storage, networking)", "$[XXX,XXX]",  "[XX]%"], [3960, 2700, 2700], 1),
        dRow(["Software Licences  (tools, subscriptions, SaaS)",        "$[XXX,XXX]",  "[XX]%"], [3960, 2700, 2700], 0),
        dRow(["Professional Services  (audit, security testing, training)", "$[XXX,XXX]", "[XX]%"], [3960, 2700, 2700], 1),
        dRow(["Contingency Reserve  ([10\u201315]% of above)",           "$[XXX,XXX]",  "[XX]%"], [3960, 2700, 2700], 0),
        new TableRow({ children: [
          new TableCell({ borders: bAll, width: { size: 3960, type: WidthType.DXA }, shading: { fill: LO, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "TOTAL ESTIMATED BUDGET", bold: true, font: "Arial", size: 20, color: ORANGE })] })] }),
          new TableCell({ columnSpan: 2, borders: bAll, width: { size: 5400, type: WidthType.DXA }, shading: { fill: LO, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 150, right: 150 },
            children: [new Paragraph({ children: [new TextRun({ text: "$[X,XXX,XXX]  \u2014  [ ] Approved    [ ] Pending Approval", bold: true, font: "Arial", size: 20, color: ORANGE })] })] }),
        ]}),
      ],
    }),
    GAP(),
    H2("5.2  Budget Constraints & Notes"),
    infoBox("Budget Approval Authority", "[Name, Title]  \u2014  Approved on [YYYY-MM-DD]  \u00B7  Finance Reference: [REF-XXXX]", LO, ORANGE),
    GAP(),
    infoBox("Budget Constraints", "[E.g.: Hard cap at $850K; no contingency overrun permitted without board approval. Infrastructure costs to be reviewed monthly via cloud cost dashboard.]", LR, RED),
    GAP(),
    H2("5.3  Resource Plan"),
    BODY("High-level resource allocation. Detailed staffing plan to be maintained in the Resource Management Plan."),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 1440, 1800, 2160, 1560],
      rows: [
        hRow(["Role", "FTE Count", "Type", "Availability", "Phase / Duration"], [2400, 1440, 1800, 2160, 1560], ORANGE),
        dRow(["Project Manager",           "1",  "Internal FTE",  "Full-time",  "All phases"], [2400, 1440, 1800, 2160, 1560], 0),
        dRow(["Solution Architect",        "1",  "Internal FTE",  "Full-time",  "Phase 1\u20132"], [2400, 1440, 1800, 2160, 1560], 1),
        dRow(["Senior Backend Developer",  "[N]","Internal FTE",  "Full-time",  "Phase 2\u20133"], [2400, 1440, 1800, 2160, 1560], 0),
        dRow(["Frontend Developer",        "[N]","Contractor",    "Full-time",  "Phase 2\u20133"], [2400, 1440, 1800, 2160, 1560], 1),
        dRow(["QA Engineer",               "[N]","Internal FTE",  "Full-time",  "Phase 2\u20134"], [2400, 1440, 1800, 2160, 1560], 0),
        dRow(["Database Architect",        "[N]","Contractor",    "Full-time",  "Phase 1\u20132"], [2400, 1440, 1800, 2160, 1560], 1),
        dRow(["Security Engineer",         "1",  "Internal FTE",  "Part-time",  "Phase 1  &  3"], [2400, 1440, 1800, 2160, 1560], 0),
        dRow(["DevOps / Platform Engineer","[N]","Internal FTE",  "Full-time",  "All phases"], [2400, 1440, 1800, 2160, 1560], 1),
        dRow(["Business Analyst",          "1",  "Internal FTE",  "Full-time",  "Phase 1\u20132"], [2400, 1440, 1800, 2160, 1560], 0),
        dRow(["Sponsor / Exec Steering",   "[N]","Internal FTE",  "[N] hrs/mo", "Monthly reviews"], [2400, 1440, 1800, 2160, 1560], 1),
      ],
    }),
    GAP(),
    infoBox("Resource Constraints", "[Document any known resource constraints. E.g.: \u201COnly 2 security engineers available in the organisation; shared with 3 other projects. Security-specific work must be scheduled 4 weeks in advance.\u201D]", LR, RED),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 6 — STAKEHOLDER MANAGEMENT
// ─────────────────────────────────────────────────────────────────────────────
function section6() {
  const stW = [900, 1800, 1800, 2060, 1400, 1400];
  return [
    H1("6.  Stakeholder Management"),
    H2("6.1  Stakeholder Register"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: stW,
      rows: [
        hRow(["ID", "Name", "Title", "Role in Project", "Engagement Level", "Influence"], stW, INDIGO),
        dRow(["STAKE-001", "[Name]", "VP / Director",       "Sponsor \u2014 authorises charter, approves changes",          "Executive", "High"], stW, 0),
        dRow(["STAKE-002", "[Name]", "[Title]",              "Project Manager \u2014 day-to-day execution",                   "Active",    "High"], stW, 1),
        dRow(["STAKE-003", "[Name]", "Head of Engineering",  "Technical Lead \u2014 architecture, technical decisions",       "Active",    "High"], stW, 0),
        dRow(["STAKE-004", "[Name]", "Business Unit Lead",   "Business Owner \u2014 requirements validation, UAT sign-off",   "Active",    "Medium"], stW, 1),
        dRow(["STAKE-005", "[Name]", "CISO / Security Mgr",  "Security Officer \u2014 compliance, NFR-SEC approval",          "Active",    "High"], stW, 0),
        dRow(["STAKE-006", "[Name]", "QA Manager",           "QA Lead \u2014 test strategy, acceptance gate",                 "Active",    "Medium"], stW, 1),
        dRow(["STAKE-007", "[Name]", "[Title]",              "Steering Committee \u2014 gate reviews, portfolio alignment",    "Periodic",  "High"], stW, 0),
        dRow(["STAKE-00N", "[Name]", "[Title]",              "[Role description]",                                            "[Level]",   "[H/M/L]"], stW, 1),
      ],
    }),
    GAP(),
    H2("6.2  Stakeholder Engagement Strategy"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 2760, 2400, 2400],
      rows: [
        hRow(["Stakeholder Group", "Communication Goal", "Method / Frequency", "Owner"], [1800, 2760, 2400, 2400], INDIGO),
        dRow(["Project Sponsor",      "Strategic decisions, risks, financial status",          "Monthly sponsor review; ad hoc CR notifications",           "PM"], [1800, 2760, 2400, 2400], 0),
        dRow(["Steering Committee",   "Gate reviews, portfolio alignment, go/no-go decisions", "Quarterly / per PI; formal gate presentation",             "PM + Sponsor"], [1800, 2760, 2400, 2400], 1),
        dRow(["Business Owner",       "Requirements validation; UAT preparation; demos",        "Sprint reviews / bi-weekly; UAT sessions",                 "PM + PO"], [1800, 2760, 2400, 2400], 0),
        dRow(["Technical Leads",      "Architecture review; technical trade-off decisions",     "Weekly team review; architecture review boards",           "Tech Lead"], [1800, 2760, 2400, 2400], 1),
        dRow(["Security & Compliance","Security NFR review; penetration test schedule; audit",  "Milestone-driven (Phase 1 kick-off; Phase 3 audit)",       "Security Lead"], [1800, 2760, 2400, 2400], 0),
        dRow(["Development Team",     "Sprint progress, blockers, retrospective improvements",  "Daily stand-up; sprint planning; retrospective",           "PM + Scrum Master"], [1800, 2760, 2400, 2400], 1),
        dRow(["End Users / Testers",  "UAT participation; feedback collection; training",       "UAT sessions; training workshops; user guides",            "Business Owner + PM"], [1800, 2760, 2400, 2400], 0),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 7 — CONSTRAINTS & DEPENDENCIES
// ─────────────────────────────────────────────────────────────────────────────
function section7() {
  return [
    H1("7.  Constraints & Dependencies"),
    H2("7.1  Technical Constraints"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [720, 3840, 4800],
      rows: [
        hRow(["#", "Constraint", "Impact / Rationale"], [720, 3840, 4800], TEAL),
        dRow(["TC-01", "Cloud provider: [AWS / Azure / GCP] only; no multi-cloud", "Architecture must be designed for single-cloud; affects portability trade-offs"], [720, 3840, 4800], 0),
        dRow(["TC-02", "Technology stack: [e.g., Python, Node.js, PostgreSQL, Kubernetes]", "Team skills and toolchain aligned to approved stack only"], [720, 3840, 4800], 1),
        dRow(["TC-03", "API integration points limited to documented interfaces ([list systems])", "No direct database access to external systems; API contracts must be agreed"], [720, 3840, 4800], 0),
        dRow(["TC-04", "[Additional technical constraint]", "[Impact description]"], [720, 3840, 4800], 1),
      ],
    }),
    GAP(),
    H2("7.2  Organisational Constraints"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [720, 3840, 4800],
      rows: [
        hRow(["#", "Constraint", "Impact / Rationale"], [720, 3840, 4800], TEAL),
        dRow(["OC-01", "Team distributed across [N] time zones ([e.g., EST, CET, IST])", "Core collaboration hours limited to [08:00\u201312:00 EST]; async tooling required"], [720, 3840, 4800], 0),
        dRow(["OC-02", "No additional headcount above approved resource plan", "Scope must be contained within current team capacity"], [720, 3840, 4800], 1),
        dRow(["OC-03", "Procurement lead time: [N] weeks for contractor approvals", "Contractor hiring must be initiated by [Date] to avoid Phase 1 delay"], [720, 3840, 4800], 0),
        dRow(["OC-0N", "[Constraint]", "[Impact]"], [720, 3840, 4800], 1),
      ],
    }),
    GAP(),
    H2("7.3  Regulatory & Compliance Constraints"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [720, 3840, 4800],
      rows: [
        hRow(["#", "Regulation / Standard", "Requirement"], [720, 3840, 4800], RED),
        dRow(["RC-01", "[e.g., GDPR / CCPA]",  "Data residency: personal data must remain in [EU / US] regions; data deletion rights must be implemented (see NFR-SEC)"], [720, 3840, 4800], 0),
        dRow(["RC-02", "[e.g., SOC 2 Type II]", "Annual audit; controls evidence required for security, availability, confidentiality domains (see NFR-SEC, NFR-OBS)"], [720, 3840, 4800], 1),
        dRow(["RC-03", "[e.g., ISO 27001]",     "Information security management controls must be embedded in design and verified during security audit (see NFR-SEC)"], [720, 3840, 4800], 0),
        dRow(["RC-0N", "[Regulation]",           "[Requirement]"], [720, 3840, 4800], 1),
      ],
    }),
    GAP(),
    H2("7.4  Financial Constraints"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [720, 3840, 4800],
      rows: [
        hRow(["#", "Constraint", "Impact / Rationale"], [720, 3840, 4800], ORANGE),
        dRow(["FC-01", "Budget hard cap: $[X,XXX,XXX]; no contingency overrun without board approval", "Any overage requires formal Change Request and reforecast"], [720, 3840, 4800], 0),
        dRow(["FC-02", "Fiscal year boundary: expenditure must be approved within FY[YYYY] budget cycle", "Unspent budget may not roll over; major decisions needed by [Q4 date]"], [720, 3840, 4800], 1),
        dRow(["FC-03", "[Additional financial constraint]", "[Impact]"], [720, 3840, 4800], 0),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 8 — RISK MANAGEMENT
// ─────────────────────────────────────────────────────────────────────────────
function section8() {
  const rW = [900, 2200, 800, 800, 1860, 2800];
  return [
    H1("8.  Risk Management"),
    H2("8.1  Overall Project Risk Assessment"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [4680, 4680],
      rows: [
        hRow(["Risk Field", "Value"], [4680, 4680], RED),
        dRow(["Overall Risk Level",         "[ ] Low    [ ] Medium    [ ] High    [ ] Critical"], [4680, 4680], 0),
        dRow(["Risk Review Cadence",         "Monthly in sponsor review; immediately upon new risk identification"],     [4680, 4680], 1),
        dRow(["Risk Register Location",     "[URL to shared risk tracking log / JIRA board / Confluence page]"],         [4680, 4680], 0),
        dRow(["Escalation Trigger",         "If Risk Score (Impact \u00D7 Probability) \u2265 [threshold], escalate to Sponsor within 2 business days"], [4680, 4680], 1),
        dRow(["Risk Owner",                 "Project Manager (primary)  \u00B7  Individual risk owners assigned per RISK-00N"], [4680, 4680], 0),
      ],
    }),
    GAP(),
    H2("8.2  Risk Register"),
    ITALIC("Impact: High / Medium / Low  \u00B7  Probability: High (>60%) / Medium (30\u201360%) / Low (<30%)"),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: rW,
      rows: [
        hRow(["Risk ID", "Title & Description", "Impact", "Prob.", "Owner", "Mitigation Strategy  +  Contingency Plan"], rW, RED),
        riskRow("RISK-001", "Legacy system complexity \u2014 Undocumented dependencies and schema debt may prevent clean migration", "High", "Medium", "[DB Architect]", "Proof-of-concept on 50 most complex items in Phase 1; allocate 2 specialist DB architects. Contingency: extend Phase 2 by 4 weeks if POC reveals >30% rework.", 0),
        riskRow("RISK-002", "Cloud infrastructure cost overrun \u2014 Unexpected compute/storage costs exceed infrastructure budget", "Medium", "Medium", "[DevOps Lead]", "Implement AWS/Azure cost monitoring from day 1; monthly right-sizing reviews; set budget alerts at 80% and 95% threshold. Contingency: scale down non-critical environments.", 1),
        riskRow("RISK-003", "Key person dependency / attrition \u2014 Loss of critical skills (DB architect, security engineer) mid-project", "High", "Low", "[PM + HR]", "Cross-train 2 backup team members; maintain living knowledge base and runbooks. Contingency: engage specialist contractor agency on retainer.", 0),
        riskRow("RISK-004", "Security compliance gap \u2014 NFR-SEC requirements may be under-scoped; audit findings could delay go-live", "High", "Medium", "[Security Lead]", "Engage Security team at kick-off; conduct threat modelling in Phase 1; schedule pre-audit in Phase 3. Contingency: buffer 3 weeks pre-go-live for remediation sprint.", 1),
        riskRow("RISK-005", "Scope creep \u2014 Undocumented feature additions expand scope beyond charter boundaries", "Medium", "High", "[PM + PO]", "Enforce Change Request (CR) process; review out-of-scope list at every sprint review; PM to reject informal scope additions. Contingency: formal re-baselining if >10% scope growth.", 0),
        riskRow("RISK-006", "Third-party dependency delay \u2014 External platform / API not delivered on time (DEP-001 or DEP-002)", "Medium", "Medium", "[PM]", "Include 2-week buffer after each external dependency date; maintain offline/mock alternatives for integration testing. Contingency: parallel-track with mocked interfaces.", 1),
        riskRow("RISK-00N", "[Risk title \u2014 brief description]", "[H/M/L]", "[H/M/L]", "[Owner]", "[Mitigation strategy and contingency plan]", 0),
      ],
    }),
    GAP(),
    H2("8.3  Risk Response Matrix"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 2400, 4560],
      rows: [
        hRow(["Impact", "Probability", "Recommended Response"], [2400, 2400, 4560], RED),
        dRow(["High",   "High",   "AVOID or TRANSFER \u2014 Immediate action required; escalate to Sponsor; formal CR if in-scope change needed"], [2400, 2400, 4560], 0),
        dRow(["High",   "Medium", "MITIGATE \u2014 Assign dedicated owner; implement mitigation plan this sprint/phase; weekly monitoring"], [2400, 2400, 4560], 1),
        dRow(["High",   "Low",    "MITIGATE \u2014 Document contingency plan; review monthly; trigger mitigation if probability increases"], [2400, 2400, 4560], 0),
        dRow(["Medium", "High",   "MITIGATE \u2014 Implement controls immediately; track weekly; flag in sponsor review"], [2400, 2400, 4560], 1),
        dRow(["Medium", "Medium", "MONITOR \u2014 Assign owner; include in monthly risk review; define trigger for escalation"], [2400, 2400, 4560], 0),
        dRow(["Low",    "Any",    "ACCEPT \u2014  Log in register; review quarterly; no active mitigation unless probability increases"], [2400, 2400, 4560], 1),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 9 — ACCEPTANCE CRITERIA & DELIVERY VERIFICATION
// ─────────────────────────────────────────────────────────────────────────────
function section9() {
  return [
    H1("9.  Acceptance Criteria & Delivery Verification"),
    H2("9.1  Project Acceptance Criteria"),
    BODY("The project is considered complete and accepted when ALL of the following criteria have been satisfied and verified by the designated approver."),
    GAP(),
    sectionBanner("PROJECT ACCEPTANCE GATE  \u2014  All criteria must be met before production go-live", GREEN),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [600, 4560, 2400, 1800],
      rows: [
        hRow(["#", "Criterion", "Verification Method", "Approver"], [600, 4560, 2400, 1800], GREEN),
        dRow(["AC-01", "All SRS requirements (FR + NFR) pass acceptance tests as defined in the RTM ([ORG]-RTM-[PROJECT]-[VERSION])", "RTM sign-off; all test cases in Passed state", "QA Lead"], [600, 4560, 2400, 1800], 0),
        dRow(["AC-02", "User Acceptance Testing (UAT) completed and approved by Business Owner for all user stories (US-101 through US-1NN)", "UAT sign-off document; JIRA board 100% Done", "Business Owner"], [600, 4560, 2400, 1800], 1),
        dRow(["AC-03", "Security audit completed; all Critical and High findings remediated; penetration test report signed off", "Security audit report + pen test results", "Security Officer"], [600, 4560, 2400, 1800], 0),
        dRow(["AC-04", "Performance benchmarks met: [e.g., p95 latency <5s, availability \u226599.95%, error rate <0.1%] under target load", "Load test report; monitoring dashboard baseline", "Tech Lead + QA Lead"], [600, 4560, 2400, 1800], 1),
        dRow(["AC-05", "Observability stack operational: logs, metrics, alerts, and dashboards active and validated in production", "Monitoring runbook validated; alerts tested", "Tech Lead + DevOps"], [600, 4560, 2400, 1800], 0),
        dRow(["AC-06", "Operational runbooks, deployment guides, and user documentation delivered and reviewed", "Documentation review sign-off", "PM + Tech Lead"], [600, 4560, 2400, 1800], 1),
        dRow(["AC-07", "Sponsor production go-live approval granted after MS-006 sign-off and all above criteria met", "Go-live approval email / sign-off form", "Project Sponsor"], [600, 4560, 2400, 1800], 0),
      ],
    }),
    GAP(),
    H2("9.2  Deliverable Acceptance"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 2760, 2400, 2400],
      rows: [
        hRow(["Deliverable", "Acceptance Criteria", "Verification Method", "Target Date  /  Owner"], [1800, 2760, 2400, 2400], NAVY),
        dRow(["Cloud Infrastructure",   "AWS environment passes security audit; networking latency <100ms; cost within budget", "Infrastructure audit report + performance test",     "[Date]  \u00B7  [Infrastructure Lead]"], [1800, 2760, 2400, 2400], 0),
        dRow(["Data Pipeline",          "All ETL workflows validated; data integrity 100%; SLA met for throughput and latency", "Data quality tests + reconciliation report",           "[Date]  \u00B7  [Data Lead]"], [1800, 2760, 2400, 2400], 1),
        dRow(["API / Application Layer","FR-001\u2013FR-0NN implemented; unit test coverage \u226580%; integration tests green",  "Test coverage report + integration test results",    "[Date]  \u00B7  [Tech Lead]"], [1800, 2760, 2400, 2400], 0),
        dRow(["Security Controls",      "All NFR-SEC-001\u2013NFR-SEC-0NN verified; no critical findings in pen test",           "Pen test report + security audit sign-off",           "[Date]  \u00B7  [Security Lead]"], [1800, 2760, 2400, 2400], 1),
        dRow(["User Stories",           "All user stories in SRS \u00A75.0 pass UAT; DoD criteria met; JIRA tickets in Done",    "UAT sign-off document + JIRA board export",           "[Date]  \u00B7  [Business Owner]"], [1800, 2760, 2400, 2400], 0),
        dRow(["Documentation",          "Runbooks, user guides, and deployment docs reviewed and approved by target audience",   "Document review checklist sign-off",                  "[Date]  \u00B7  [PM]"], [1800, 2760, 2400, 2400], 1),
      ],
    }),
    GAP(),
    H2("9.3  Requirements Traceability Matrix Reference"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2800, 6560],
      rows: [
        hRow(["RTM Field", "Value"], [2800, 6560], PURPLE),
        dRow(["RTM Document ID",     "[ORG]-RTM-[PROJECT]-[VERSION]"], [2800, 6560], 0),
        dRow(["RTM Location",        "[URL to RTM in document repository]"], [2800, 6560], 1),
        dRow(["RTM Coverage",        "Maps: Charter Objective \u2192 SRS Requirement \u2192 Design Artefact \u2192 Test Case \u2192 Acceptance Criterion"], [2800, 6560], 0),
        dRow(["Traceability Status", "[ ] Complete    [ ] In Progress    [ ] Gaps Identified"], [2800, 6560], 1),
        dRow(["RTM Owner",           "[Business Analyst / QA Lead]"], [2800, 6560], 0),
        dRow(["Last Updated",        "[YYYY-MM-DD]"], [2800, 6560], 1),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// SECTION 10 — DOCUMENT MANAGEMENT
// ─────────────────────────────────────────────────────────────────────────────
function section10() {
  return [
    H1("10.  Document Management & Versioning"),
    H2("10.1  Version History"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [900, 1600, 2200, 2520, 2140],
      rows: [
        hRow(["Version", "Date", "Author", "Change Summary", "Approval Status"], [900, 1600, 2200, 2520, 2140]),
        dRow(["1.0", "[YYYY-MM-DD]", "[Author]", "Initial charter draft", "\u2610 Draft    \u2610 Approved"], [900, 1600, 2200, 2520, 2140], 0),
        dRow(["1.1", "",             "",          "",                      "\u2610 Draft    \u2610 Approved"], [900, 1600, 2200, 2520, 2140], 1),
        dRow(["2.0", "",             "",          "",                      "\u2610 Draft    \u2610 Approved"], [900, 1600, 2200, 2520, 2140], 0),
      ],
    }),
    GAP(),
    H2("10.2  Supporting Document Register"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1440, 2760, 1800, 3360],
      rows: [
        hRow(["Document ID", "Title", "Version / Date", "Location"], [1440, 2760, 1800, 3360]),
        dRow(["[ORG]-SRS-[PROJ]-[VER]",   "Software Requirements Specification (SRS)",   "[vX.Y  \u00B7  Date]", "[URL]"], [1440, 2760, 1800, 3360], 0),
        dRow(["[ORG]-RTM-[PROJ]-[VER]",   "Requirements Traceability Matrix (RTM)",       "[vX.Y  \u00B7  Date]", "[URL]"], [1440, 2760, 1800, 3360], 1),
        dRow(["[ORG]-RISK-[PROJ]-[VER]",  "Risk Register",                                "Living document",      "[URL]"], [1440, 2760, 1800, 3360], 0),
        dRow(["[ORG]-ARCH-[PROJ]-[VER]",  "Architecture Design Document (ADD)",           "[vX.Y  \u00B7  Date]", "[URL]"], [1440, 2760, 1800, 3360], 1),
        dRow(["[ORG]-TEST-[PROJ]-[VER]",  "Test Strategy & Plan",                         "[vX.Y  \u00B7  Date]", "[URL]"], [1440, 2760, 1800, 3360], 0),
        dRow(["[ORG]-RUNB-[PROJ]-[VER]",  "Operational Runbooks",                         "[vX.Y  \u00B7  Date]", "[URL]"], [1440, 2760, 1800, 3360], 1),
        dRow(["[Finance REF-XXXX]",        "Budget Approval Document",                     "[Date]",               "[URL]"], [1440, 2760, 1800, 3360], 0),
        dRow(["[ORG]-PI-[PROJ]-[VER]",    "PI Roadmap (SAFe only)",                       "[PI-N  \u00B7  Date]", "[URL]"], [1440, 2760, 1800, 3360], 1),
      ],
    }),
    GAP(),
    H2("10.3  Charter Change Management"),
    BODY("Amendments to this Project Charter require the following process:"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 3960, 3600],
      rows: [
        hRow(["Change Level", "Trigger Condition", "Approval Required"], [1800, 3960, 3600]),
        dRow(["Clarification",   "Factual correction, typo fix, contact update (no impact to scope / budget / timeline)", "Project Manager"], [1800, 3960, 3600], 0),
        dRow(["Minor Update",    "Schedule adjustment <2 weeks; budget reforecast <$50K; stakeholder change", "PM + Sponsor concurrence"], [1800, 3960, 3600], 1),
        dRow(["Major Revision",  "Scope boundary change; budget change >\u00A350K; objective re-statement; new risk materialised with strategic impact", "Steering Committee + Sponsor; re-issue as new version"], [1800, 3960, 3600], 0),
        dRow(["Full Rebaseline", "Project purpose or strategic alignment fundamentally changed; replaces this charter entirely", "Board / Executive Committee"], [1800, 3960, 3600], 1),
      ],
    }),
    PB(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// APPENDICES
// ─────────────────────────────────────────────────────────────────────────────
function appendices() {
  return [
    H1("Appendix A  \u2014  Detailed RACI Matrix"),
    BODY("Expand the RACI matrix in Section 3.2 with all project activities and workstreams. Use R = Responsible, A = Accountable, C = Consulted, I = Informed."),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912],
      rows: [
        hRow(["Activity / Workstream", "Sponsor", "PM", "Tech Lead", "Biz Owner", "Security", "QA Lead", "Dev Team"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], NAVY),
        dRow(["Requirements elicitation",             "I", "R", "C", "A", "C", "I", "I"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 0),
        dRow(["Solution architecture design",          "I", "C", "A/R","I", "C", "I", "C"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 1),
        dRow(["Sprint / iteration planning",           "I", "R", "C", "C", "I", "C", "R"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 0),
        dRow(["Development (coding & code review)",   "I", "C", "A", "I", "I", "C", "R"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 1),
        dRow(["Security implementation (NFR-SEC)",    "I", "C", "R", "I", "A", "C", "R"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 0),
        dRow(["Unit & integration testing",           "I", "C", "C", "I", "I", "A/R","R"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 1),
        dRow(["Security audit & penetration test",    "I", "C", "C", "I", "A/R","C", "I"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 0),
        dRow(["User Acceptance Testing (UAT)",        "I", "R", "C", "A/R","I", "R", "C"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 1),
        dRow(["Production deployment",                "I", "A", "R", "I", "C", "C", "R"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 0),
        dRow(["Lessons learned & project closure",   "A", "R", "C", "C", "I", "I", "C"], [2400, 1008, 1008, 1008, 1008, 1008, 1008, 912], 1),
      ],
    }),
    GAP(), PB(),

    H1("Appendix B  \u2014  Glossary"),
    BODY("Terms used in this Project Charter and the companion SRS document."),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2400, 6960],
      rows: [
        hRow(["Term", "Definition"], [2400, 6960]),
        dRow(["Project Charter",   "A formal document that authorises a project, defines its objectives, scope, stakeholders, and governance, and grants the PM authority to apply organisational resources."], [2400, 6960], 0),
        dRow(["SRS (Software Requirements Specification)", "A document conforming to ISO/IEC/IEEE 29148:2018 that defines functional requirements, non-functional requirements, and user stories for a software system."], [2400, 6960], 1),
        dRow(["RTM (Requirements Traceability Matrix)", "A matrix linking charter objectives \u2192 SRS requirements \u2192 design artefacts \u2192 test cases \u2192 acceptance criteria."], [2400, 6960], 0),
        dRow(["SMART Objective",   "Specific, Measurable, Achievable, Relevant, Time-bound. A quality standard for project objective statements."], [2400, 6960], 1),
        dRow(["RACI Matrix",       "Responsibility assignment matrix: Responsible, Accountable, Consulted, Informed. Defines who does what on each activity."], [2400, 6960], 0),
        dRow(["EARS",              "Easy Approach to Requirements Syntax. Five patterns (Ubiquitous, Event-Driven, State-Driven, Optional Feature, Unwanted Behaviour) for writing unambiguous requirements. Used in SRS \u00A73\u20134."], [2400, 6960], 1),
        dRow(["BDD (Behaviour-Driven Development)", "Given / When / Then format for acceptance criteria. Used in SRS user stories and functional requirements to enable direct test derivation."], [2400, 6960], 0),
        dRow(["Volere Fit Criterion", "A measurable condition defining when a non-functional requirement is satisfied. Used in SRS \u00A74 (NFR tables, Fit Criterion column)."], [2400, 6960], 1),
        dRow(["INVEST",            "Independent, Negotiable, Valuable, Estimable, Small, Testable. Quality criteria for user stories. Validated in each JIRA story card in SRS \u00A75."], [2400, 6960], 0),
        dRow(["PMBOK",             "Project Management Body of Knowledge. PMI\u2019s standard for project management (6th and 7th editions used as reference for this charter structure)."], [2400, 6960], 1),
        dRow(["PRINCE2",           "Projects IN Controlled Environments. UK project management standard. Charter equivalent: Project Initiation Document (PID)."], [2400, 6960], 0),
        dRow(["ISO 21500",         "ISO Guidance on Project Management. Defines charter as the document that formally authorises a project and links it to organisational strategy."], [2400, 6960], 1),
        dRow(["SAFe",              "Scaled Agile Framework. Portfolio / programme-level agile delivery. Charter equivalents: Epic Hypothesis Statement + Lean Business Case + PI Roadmap."], [2400, 6960], 0),
        dRow(["PI (Program Increment)", "SAFe planning cycle, typically 8\u201312 weeks. Contains 4\u20135 sprints + 1 Innovation & Planning (IP) sprint."], [2400, 6960], 1),
        dRow(["BABOK",             "Business Analysis Body of Knowledge (IIBA). Guides the business analysis approach to requirements and stakeholder engagement referenced in this charter."], [2400, 6960], 0),
        dRow(["Change Request (CR)", "A formal document requesting a change to project scope, budget, schedule, or objectives. Requires approval per the change control process in Section 3.3."], [2400, 6960], 1),
        dRow(["DoD (Definition of Done)", "A shared team agreement defining when a user story is considered complete. Defined in SRS \u00A75 JIRA story cards."], [2400, 6960], 0),
        dRow(["DoR (Definition of Ready)", "A shared team agreement defining when a user story is ready to be pulled into a sprint. Defined in SRS \u00A75 JIRA story cards."], [2400, 6960], 1),
      ],
    }),
    GAP(), PB(),

    H1("Appendix C  \u2014  AI Agent Metadata Schema"),
    BODY("To support transposition of this Project Charter to an AI requirements-management agent, the following structured metadata fields should be maintained in a companion JSON or YAML file alongside this document. The agent uses these fields to cross-reference requirements, track approvals, trigger alerts, and generate status reports."),
    GAP(),
    sectionBanner("STRUCTURED METADATA FIELDS  \u2014  Machine-Readable Charter", PURPLE),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2200, 1600, 2560, 3000],
      rows: [
        hRow(["Field Name", "Type", "Example Value", "Purpose for AI Agent"], [2200, 1600, 2560, 3000], PURPLE),
        dRow(["project_id",          "String",       "PROJ-2026-001",                   "Unique identifier for cross-referencing across SRS, RTM, JIRA"], [2200, 1600, 2560, 3000], 0),
        dRow(["charter_version",     "String",       "1.0",                             "Semantic version tracking; agent detects outdated references"], [2200, 1600, 2560, 3000], 1),
        dRow(["status",              "Enum",         "draft | in-review | approved | active | closed", "Agent filters active projects; detects stale approvals"], [2200, 1600, 2560, 3000], 0),
        dRow(["created_date",        "ISO 8601",     "2026-04-13T10:30:00Z",            "Audit trail; agent detects charter age and version drift"], [2200, 1600, 2560, 3000], 1),
        dRow(["approval_date",       "ISO 8601",     "2026-04-15T14:00:00Z",            "Validates approval before project resources are committed"], [2200, 1600, 2560, 3000], 0),
        dRow(["sponsor_id",          "String",       "EMP-12345",                       "Links to HR / identity system; agent can request approval"], [2200, 1600, 2560, 3000], 1),
        dRow(["pm_id",               "String",       "EMP-67890",                       "Agent sends status summaries, risk alerts to PM"], [2200, 1600, 2560, 3000], 0),
        dRow(["srs_reference_id",    "String",       "ORG-SRS-PROJ-2026-001-v2.1",      "Agent retrieves SRS to cross-check requirement coverage"], [2200, 1600, 2560, 3000], 1),
        dRow(["rtm_reference_id",    "String",       "ORG-RTM-PROJ-2026-001",           "Agent validates test coverage against charter acceptance criteria"], [2200, 1600, 2560, 3000], 0),
        dRow(["objectives[]",        "Array[Object]","[{id, statement, metric, srs_link}]", "Agent maps each objective to SRS requirements; alerts if orphaned"], [2200, 1600, 2560, 3000], 1),
        dRow(["milestones[]",        "Array[Object]","[{id, name, target_date, status}]","Agent monitors milestone dates; triggers reminders 2 weeks prior"], [2200, 1600, 2560, 3000], 0),
        dRow(["risks[]",             "Array[Object]","[{id, title, impact, prob, owner}]","Agent calculates risk score; escalates high-priority risks"], [2200, 1600, 2560, 3000], 1),
        dRow(["budget_total_usd",    "Number",       "850000",                          "Agent monitors actuals vs. budget; alerts at 80% and 95% thresholds"], [2200, 1600, 2560, 3000], 0),
        dRow(["approval_status",     "Enum",         "pending | approved | rejected",   "Agent blocks resource allocation until approval_status = approved"], [2200, 1600, 2560, 3000], 1),
        dRow(["risk_level",          "Enum",         "low | medium | high | critical",  "Agent triggers escalation workflow if risk_level \u2265 high"], [2200, 1600, 2560, 3000], 0),
        dRow(["tags[]",              "Array[String]","[\"cloud\", \"migration\", \"q2-2026\"]", "Agent filters and groups projects by portfolio / domain / quarter"], [2200, 1600, 2560, 3000], 1),
      ],
    }),
    GAP(),
    BODY("Example companion metadata file (JSON format):"),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
      rows: [new TableRow({ children: [new TableCell({
        borders: bAll, width: { size: 9360, type: WidthType.DXA },
        shading: { fill: "1E293B", type: ShadingType.CLEAR },
        margins: { top: 140, bottom: 140, left: 200, right: 200 },
        children: [
          new Paragraph({ children: [new TextRun({ text: "{", font: "Courier New", size: 18, color: WHITE })] }),
          new Paragraph({ children: [new TextRun({ text: '  "metadata": {', font: "Courier New", size: 18, color: "94D2BD" })] }),
          new Paragraph({ children: [new TextRun({ text: '    "project_id": "PROJ-2026-001",', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '    "charter_version": "1.0",', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '    "status": "approved",', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '    "approval_date": "2026-04-15T14:00:00Z",', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '    "srs_reference_id": "ORG-SRS-PROJ-2026-001-v2.1",', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '    "risk_level": "medium",', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '    "approval_status": "approved"', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '  },', font: "Courier New", size: 18, color: "94D2BD" })] }),
          new Paragraph({ children: [new TextRun({ text: '  "objectives": [', font: "Courier New", size: 18, color: "94D2BD" })] }),
          new Paragraph({ children: [new TextRun({ text: '    { "id": "OBJ-001", "srs_link": "FR-001,NFR-PERF-001", "status": "in-progress" }', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '  ],', font: "Courier New", size: 18, color: "94D2BD" })] }),
          new Paragraph({ children: [new TextRun({ text: '  "milestones": [', font: "Courier New", size: 18, color: "94D2BD" })] }),
          new Paragraph({ children: [new TextRun({ text: '    { "id": "MS-001", "target_date": "2026-05-01", "status": "pending" }', font: "Courier New", size: 18, color: "E9D8A6" })] }),
          new Paragraph({ children: [new TextRun({ text: '  ]', font: "Courier New", size: 18, color: "94D2BD" })] }),
          new Paragraph({ children: [new TextRun({ text: "}", font: "Courier New", size: 18, color: WHITE })] }),
        ],
      })] })],
    }),
    GAP(), PB(),

    H1("Appendix D  \u2014  SAFe Epic Hypothesis Statement  (if applicable)"),
    BODY("Complete this section only if the project is delivered under the Scaled Agile Framework (SAFe) as a Portfolio Epic. The Epic Hypothesis Statement replaces or supplements the traditional project charter at the portfolio level."),
    GAP(),
    new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2800, 6560],
      rows: [
        hRow(["SAFe Field", "Value"], [2800, 6560], TEAL),
        dRow(["Epic ID",                  "[EPIC-XXXX]  (Portfolio Kanban ID)"], [2800, 6560], 0),
        dRow(["Epic Title",               "[Concise epic title, e.g.: Cloud Analytics Platform Migration]"], [2800, 6560], 1),
        dRow(["Epic Owner",               "[Name, Title]"], [2800, 6560], 0),
        dRow(["Hypothesis Statement",     "We believe that [doing / building / implementing THIS] for [these customers/users] will achieve [this outcome]. We will know we have succeeded when [we see this measurable signal]."], [2800, 6560], 1),
        dRow(["Business Outcome Hypothesis", "[E.g.: Migrating analytics to cloud will reduce operational cost by 30% and improve report generation speed by 60% within 2 PI cycles after go-live.]"], [2800, 6560], 0),
        dRow(["Leading Indicator",        "[E.g.: 50% of analytics workloads migrated by PI-2 with latency benchmarks met]"], [2800, 6560], 1),
        dRow(["Non-Functional Requirements", "[Reference SRS \u00A74 NFR-PERF and NFR-SEC items; these form the non-negotiable quality bar]"], [2800, 6560], 0),
        dRow(["Minimum Viable Product (MVP)", "[Define the minimum feature set that validates the hypothesis and delivers business value. Reference SRS User Stories US-101\u2013US-1NN.]"], [2800, 6560], 1),
        dRow(["In-Scope Features (PI-N)", "[List committed features for the current Program Increment. Reference SRS FRs.]"], [2800, 6560], 0),
        dRow(["Out-of-Scope for PI-N",   "[Features deferred to future PIs or epics]"], [2800, 6560], 1),
        dRow(["Go / No-Go Criteria",      "[Conditions that would cause the epic to be split, pivoted, or stopped. Linked to MS-007 go-live gate in Section 4.2.]"], [2800, 6560], 0),
        dRow(["Lean Business Case Summary", "[Reference to full Lean Business Case document, or embed key financial justification here]"], [2800, 6560], 1),
      ],
    }),
    GAP(), GAP(),
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// MAIN DOCUMENT ASSEMBLY
// ─────────────────────────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets",
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
          { level: 1, format: LevelFormat.BULLET, text: "\u25E6", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 1080, hanging: 360 } } } },
        ]},
      { reference: "numA",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]},
      { reference: "numB",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]},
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
      default: new Header({
        children: [new Paragraph({
          children: [
            new TextRun({ text: "PROJECT CHARTER  \u00B7  [Project Name]", font: "Arial", size: 18, color: GREY2 }),
            new TextRun({ text: "\t[ORG]-PROJ-[YYYY]-[NNN]  \u00B7  v1.0", font: "Arial", size: 18, color: GREY2 }),
          ],
          tabStops: [{ type: "right", position: 9360 }],
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: BLUE, space: 2 } },
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          children: [
            new TextRun({ text: "CONFIDENTIAL  \u00B7  Internal Use Only", font: "Arial", size: 16, color: GREY2 }),
            new TextRun({ text: "\tPage ", font: "Arial", size: 16, color: GREY2 }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 16, color: GREY2 }),
            new TextRun({ text: " of ", font: "Arial", size: 16, color: GREY2 }),
            new TextRun({ children: [PageNumber.TOTAL_PAGES], font: "Arial", size: 16, color: GREY2 }),
          ],
          tabStops: [{ type: "right", position: 9360 }],
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: BLUE, space: 2 } },
        })],
      }),
    },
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
      ...section7(),
      ...section8(),
      ...section9(),
      ...section10(),
      ...appendices(),
    ],
  }],
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('../mnt/outputs/Project_Charter.docx', buffer);
  console.log('Done');
});
