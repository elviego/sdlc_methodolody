const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, LevelFormat, TableOfContents
} = require('docx');
const fs = require('fs');

// ── helpers ──────────────────────────────────────────────────────────────────
const BLUE      = "1F4E79";
const LIGHT_BLU = "D6E4F0";
const MID_BLU   = "2E75B6";
const GREY      = "F2F2F2";
const DARK_GREY = "595959";

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({ text, bold: true, color: BLUE, size: 32, font: "Arial" })],
    spacing: { before: 360, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: MID_BLU, space: 4 } },
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text, bold: true, color: MID_BLU, size: 26, font: "Arial" })],
    spacing: { before: 240, after: 80 },
  });
}

function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    children: [new TextRun({ text, bold: true, color: DARK_GREY, size: 22, font: "Arial" })],
    spacing: { before: 160, after: 60 },
  });
}

function body(text, options = {}) {
  return new Paragraph({
    children: [new TextRun({ text, font: "Arial", size: 22, color: "000000", ...options })],
    spacing: { before: 60, after: 60 },
  });
}

function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    children: [new TextRun({ text, font: "Arial", size: 22 })],
    spacing: { before: 40, after: 40 },
  });
}

function spacer() {
  return new Paragraph({ children: [new TextRun("")], spacing: { before: 80, after: 80 } });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

// Simple 2-col header row
function headerRow(col1, col2, col3) {
  const cols = col3 ? [col1, col2, col3] : [col1, col2];
  const colW = col3 ? [3120, 3120, 3120] : [4680, 4680];
  return new TableRow({
    tableHeader: true,
    children: cols.map((c, i) => new TableCell({
      borders,
      width: { size: colW[i], type: WidthType.DXA },
      shading: { fill: BLUE, type: ShadingType.CLEAR },
      margins: { top: 100, bottom: 100, left: 150, right: 150 },
      children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
    })),
  });
}

function dataRow(col1, col2, col3, shade = false) {
  const cols = col3 !== undefined ? [col1, col2, col3] : [col1, col2];
  const colW = col3 !== undefined ? [3120, 3120, 3120] : [4680, 4680];
  return new TableRow({
    children: cols.map((c, i) => new TableCell({
      borders,
      width: { size: colW[i], type: WidthType.DXA },
      shading: { fill: shade ? GREY : "FFFFFF", type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 150, right: 150 },
      children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
    })),
  });
}

function blueBox(labelText, placeholder) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      new TableRow({ children: [new TableCell({
        borders,
        width: { size: 9360, type: WidthType.DXA },
        shading: { fill: LIGHT_BLU, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
        children: [
          new Paragraph({ children: [new TextRun({ text: labelText, bold: true, font: "Arial", size: 20, color: BLUE })] }),
          new Paragraph({ children: [new TextRun({ text: placeholder, font: "Arial", size: 20, italics: true, color: DARK_GREY })] }),
        ],
      })] }),
    ],
  });
}

// ── Section builders ──────────────────────────────────────────────────────────

function coverPage() {
  return [
    spacer(), spacer(), spacer(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: "SOFTWARE DEVELOPMENT LIFE CYCLE", bold: true, font: "Arial", size: 56, color: BLUE })],
      spacing: { before: 200, after: 120 },
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: "Template Pack", font: "Arial", size: 40, color: MID_BLU })],
      spacing: { before: 0, after: 400 },
    }),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        dataRow("Organization:", "[Organization Name]", undefined, true),
        dataRow("Project Name:", "[Project Name]", undefined, false),
        dataRow("Version:", "1.0", undefined, true),
        dataRow("Date:", "[Date]", undefined, false),
        dataRow("Author:", "[Author Name]", undefined, true),
        dataRow("Status:", "[ ] Draft  [ ] Review  [ ] Approved", undefined, false),
      ],
    }),
    spacer(), spacer(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: "Hybrid / Flexible Methodology", font: "Arial", size: 22, italics: true, color: DARK_GREY })],
    }),
    pageBreak(),
  ];
}

// ── TEMPLATE 1: Requirements & Planning ──────────────────────────────────────
function requirementsTemplate() {
  return [
    h1("TEMPLATE 1 — Requirements & Planning"),
    h2("1.1  Project Charter"),
    blueBox("Project Title", "[Enter project title]"),
    spacer(),
    blueBox("Business Objective", "[Describe the business problem or opportunity being addressed]"),
    spacer(),
    blueBox("Project Scope", "[Define what is in scope and out of scope]"),
    spacer(),
    h3("Stakeholders"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 3120, 3120],
      rows: [
        headerRow("Stakeholder", "Role", "Responsibility"),
        dataRow("[Name]", "[Role]", "[Responsibility]", false),
        dataRow("[Name]", "[Role]", "[Responsibility]", true),
        dataRow("[Name]", "[Role]", "[Responsibility]", false),
      ],
    }),
    spacer(),
    h3("Project Timeline"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 3120, 3120],
      rows: [
        headerRow("Milestone", "Target Date", "Owner"),
        dataRow("Project Kick-off", "[Date]", "[Owner]", false),
        dataRow("Requirements Freeze", "[Date]", "[Owner]", true),
        dataRow("Design Complete", "[Date]", "[Owner]", false),
        dataRow("Development Complete", "[Date]", "[Owner]", true),
        dataRow("UAT Sign-off", "[Date]", "[Owner]", false),
        dataRow("Go-Live", "[Date]", "[Owner]", true),
      ],
    }),
    spacer(),
    h3("Risks & Assumptions"),
    blueBox("Assumptions", "[List key assumptions made during planning]"),
    spacer(),
    blueBox("Risks", "[List risks, likelihood, impact, and mitigation strategies]"),
    spacer(),
    h2("1.2  Software Requirements Specification (SRS)"),
    h3("Functional Requirements"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [1500, 5360, 1200, 1300],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["REQ-ID", "Requirement Description", "Priority", "Status"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [1500, 5360, 1200, 1300][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...[1,2,3].map((n, i) => new TableRow({
          children: [`FR-00${n}`, "[Describe functional requirement]", "[ ] High / Med / Low", "[ ] Open"].map((c, j) =>
            new TableCell({
              borders,
              width: { size: [1500, 5360, 1200, 1300][j], type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
            })
          ),
        })),
      ],
    }),
    spacer(),
    h3("Non-Functional Requirements"),
    bullet("Performance: [e.g., system shall respond within 2 seconds under normal load]"),
    bullet("Security: [e.g., all data shall be encrypted at rest and in transit]"),
    bullet("Scalability: [e.g., system shall support up to X concurrent users]"),
    bullet("Availability: [e.g., 99.9% uptime SLA]"),
    bullet("Compliance: [e.g., GDPR, HIPAA, SOC 2]"),
    spacer(),
    h3("Acceptance Criteria"),
    blueBox("Definition of Done", "[Describe the conditions that must be met for each requirement to be considered complete]"),
    spacer(),
    pageBreak(),
  ];
}

// ── TEMPLATE 2: High-Level Design ────────────────────────────────────────────
function hldTemplate() {
  return [
    h1("TEMPLATE 2 — High-Level Design (HLD)"),
    h2("2.1  Document Purpose"),
    body("This document provides an architectural overview of [System Name], describing major components, their interactions, and the technology stack chosen. It serves as the blueprint for detailed design and development."),
    spacer(),
    h2("2.2  System Architecture Overview"),
    blueBox("Architecture Diagram", "[Insert architecture diagram here — e.g., C4 Context Diagram, system landscape, or block diagram]"),
    spacer(),
    h3("Architecture Style"),
    bullet("[ ] Monolithic"),
    bullet("[ ] Microservices"),
    bullet("[ ] Event-Driven"),
    bullet("[ ] Serverless"),
    bullet("[ ] Other: [specify]"),
    spacer(),
    h2("2.3  Component Overview"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2500, 3860, 3000],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["Component", "Responsibility", "Technology / Stack"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [2500, 3860, 3000][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...["Frontend", "Backend API", "Database", "Auth Service", "Messaging / Queue"].map((comp, i) =>
          new TableRow({
            children: [comp, "[Describe responsibility]", "[e.g., React, Node.js, PostgreSQL]"].map((c, j) =>
              new TableCell({
                borders,
                width: { size: [2500, 3860, 3000][j], type: WidthType.DXA },
                shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
              })
            ),
          })
        ),
      ],
    }),
    spacer(),
    h2("2.4  Integration Points"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2340, 2340, 2340, 2340],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["Integration", "Direction", "Protocol", "Notes"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: 2340, type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...["[System A] → [System B]", "[System B] → [External API]"].map((comp, i) =>
          new TableRow({
            children: [comp, "[ ] Inbound / Outbound", "REST / gRPC / MQ", "[Notes]"].map((c, j) =>
              new TableCell({
                borders,
                width: { size: 2340, type: WidthType.DXA },
                shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
              })
            ),
          })
        ),
      ],
    }),
    spacer(),
    h2("2.5  Data Flow"),
    blueBox("Data Flow Diagram", "[Insert DFD or sequence diagram illustrating key data flows between components]"),
    spacer(),
    h2("2.6  Security Architecture"),
    bullet("Authentication: [e.g., OAuth 2.0 / SAML / JWT]"),
    bullet("Authorization: [e.g., RBAC, ABAC]"),
    bullet("Data Encryption: [at rest / in transit]"),
    bullet("Network Security: [firewalls, VPCs, WAF]"),
    bullet("Secrets Management: [e.g., Vault, AWS Secrets Manager]"),
    spacer(),
    h2("2.7  Deployment Architecture"),
    blueBox("Deployment Diagram", "[Insert deployment diagram — e.g., cloud topology, container orchestration, on-prem layout]"),
    spacer(),
    bullet("Hosting: [ ] Cloud  [ ] On-Prem  [ ] Hybrid — Provider: [AWS / Azure / GCP / Other]"),
    bullet("Containerisation: [ ] Docker  [ ] Kubernetes  [ ] None"),
    bullet("CI/CD Pipeline: [e.g., GitHub Actions, Jenkins, Azure DevOps]"),
    bullet("Environments: Dev | QA | Staging | Production"),
    spacer(),
    h2("2.8  Design Decisions & Trade-offs"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2340, 2340, 2340, 2340],
      rows: [
        headerRow("Decision", "Options Considered", "Decision Made", "Rationale"),
        dataRow("[Topic]", "[Option A vs B]", "[Chosen option]", "[Why]", false),
        dataRow("[Topic]", "[Option A vs B]", "[Chosen option]", "[Why]", true),
      ],
    }),
    spacer(),
    pageBreak(),
  ];
}

// ── TEMPLATE 3: Low-Level Design ─────────────────────────────────────────────
function lldTemplate() {
  return [
    h1("TEMPLATE 3 — Low-Level Design (LLD)"),
    h2("3.1  Document Purpose"),
    body("This document provides the detailed technical design of [Module / Feature Name] sufficient for developers to implement without further clarification."),
    spacer(),
    h2("3.2  Module Overview"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 6240],
      rows: [
        dataRow("Module Name", "[Module Name]", undefined, true),
        dataRow("Parent System", "[System Name from HLD]", undefined, false),
        dataRow("Author", "[Designer Name]", undefined, true),
        dataRow("Version", "[1.0]", undefined, false),
      ],
    }),
    spacer(),
    h2("3.3  Class / Module Design"),
    blueBox("Class Diagram", "[Insert UML class diagram or entity relationship for this module]"),
    spacer(),
    h3("Class Definitions"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2500, 2200, 2200, 2460],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["Class / Module", "Attributes", "Methods", "Relationships"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [2500, 2200, 2200, 2460][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...[["[ClassName]", "[field: type]", "[methodName(): return]", "[extends / uses]"], ["[ClassName]", "[field: type]", "[methodName(): return]", "[extends / uses]"]].map((row, i) =>
          new TableRow({
            children: row.map((c, j) =>
              new TableCell({
                borders,
                width: { size: [2500, 2200, 2200, 2460][j], type: WidthType.DXA },
                shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
              })
            ),
          })
        ),
      ],
    }),
    spacer(),
    h2("3.4  API / Interface Design"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [1200, 1800, 2000, 2160, 2200],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["Method", "Endpoint", "Request Body", "Response", "Auth Required"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [1200, 1800, 2000, 2160, 2200][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...["GET", "POST", "PUT", "DELETE"].map((method, i) =>
          new TableRow({
            children: [method, "/[resource]", "[{field: type}]", "[200 / 201 / 204]", "[ ] Yes / No"].map((c, j) =>
              new TableCell({
                borders,
                width: { size: [1200, 1800, 2000, 2160, 2200][j], type: WidthType.DXA },
                shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
              })
            ),
          })
        ),
      ],
    }),
    spacer(),
    h2("3.5  Database Design"),
    blueBox("ER Diagram", "[Insert ER diagram for the tables/collections relevant to this module]"),
    spacer(),
    h3("Table Definitions"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2340, 1800, 1620, 1200, 2400],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["Column Name", "Data Type", "Constraints", "Nullable", "Description"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [2340, 1800, 1620, 1200, 2400][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...["id", "created_at", "[column]"].map((col, i) =>
          new TableRow({
            children: [col, i===0?"UUID":"TIMESTAMP", i===0?"PK, NOT NULL":"NOT NULL", "No", i===0?"Primary key":"[Description]"].map((c, j) =>
              new TableCell({
                borders,
                width: { size: [2340, 1800, 1620, 1200, 2400][j], type: WidthType.DXA },
                shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
              })
            ),
          })
        ),
      ],
    }),
    spacer(),
    h2("3.6  Error Handling Strategy"),
    bullet("Define error codes and their meanings"),
    bullet("Retry logic: [e.g., exponential backoff with max 3 retries]"),
    bullet("Fallback behaviour: [e.g., default cache, graceful degradation]"),
    bullet("Logging & alerting: [e.g., structured logs to ELK, PagerDuty alert on 5xx]"),
    spacer(),
    h2("3.7  Sequence Diagrams"),
    blueBox("Sequence Diagram — Happy Path", "[Insert UML sequence diagram for primary user flow]"),
    spacer(),
    blueBox("Sequence Diagram — Error / Edge Case", "[Insert UML sequence diagram for error or alternative flow]"),
    spacer(),
    pageBreak(),
  ];
}

// ── TEMPLATE 4: Development & Code Review ────────────────────────────────────
function devTemplate() {
  return [
    h1("TEMPLATE 4 — Development & Code Review"),
    h2("4.1  Coding Standards"),
    h3("General Principles"),
    bullet("Follow SOLID, DRY, and KISS principles"),
    bullet("Maximum function length: [e.g., 50 lines]"),
    bullet("Maximum file length: [e.g., 300 lines]"),
    bullet("Use meaningful variable and function names"),
    bullet("Write self-documenting code; add comments only where non-obvious logic exists"),
    spacer(),
    h3("Language / Framework Standards"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 3120, 3120],
      rows: [
        headerRow("Category", "Standard", "Tool / Linter"),
        dataRow("Code Style", "[e.g., PEP 8, Airbnb JS Guide]", "[eslint, flake8]", false),
        dataRow("Formatting", "[e.g., Prettier, Black]", "[Prettier, Black]", true),
        dataRow("Type Safety", "[e.g., TypeScript strict mode]", "[tsc, mypy]", false),
        dataRow("Documentation", "[e.g., JSDoc, Docstrings]", "[typedoc, sphinx]", true),
        dataRow("Test Coverage", "[e.g., ≥ 80% line coverage]", "[Jest, pytest-cov]", false),
      ],
    }),
    spacer(),
    h2("4.2  Sprint Planning Template"),
    blueBox("Sprint Goal", "[One sentence describing what this sprint should achieve]"),
    spacer(),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [1200, 4000, 1000, 1560, 1600],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["Story ID", "User Story / Task", "Points", "Assignee", "Status"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [1200, 4000, 1000, 1560, 1600][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...[1,2,3,4].map((n, i) => new TableRow({
          children: [`US-00${n}`, "As a [role], I want to [action] so that [benefit]", "[#]", "[Name]", "[ ] To Do"].map((c, j) =>
            new TableCell({
              borders,
              width: { size: [1200, 4000, 1000, 1560, 1600][j], type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
            })
          ),
        })),
      ],
    }),
    spacer(),
    h2("4.3  Code Review Checklist"),
    h3("Functionality"),
    bullet("[ ]  Code correctly implements the acceptance criteria"),
    bullet("[ ]  Edge cases and error conditions are handled"),
    bullet("[ ]  No unintended side effects on other modules"),
    spacer(),
    h3("Code Quality"),
    bullet("[ ]  Naming is clear and consistent with conventions"),
    bullet("[ ]  No dead code or commented-out blocks left in"),
    bullet("[ ]  No magic numbers or hardcoded strings (use constants / config)"),
    bullet("[ ]  Functions and classes follow single-responsibility principle"),
    spacer(),
    h3("Security"),
    bullet("[ ]  Inputs are validated and sanitised"),
    bullet("[ ]  No sensitive data (keys, passwords) in source code"),
    bullet("[ ]  Authorisation checks are in place"),
    bullet("[ ]  Dependencies are up to date and free of known CVEs"),
    spacer(),
    h3("Testing"),
    bullet("[ ]  Unit tests cover new code (≥ 80% coverage)"),
    bullet("[ ]  Integration tests updated where applicable"),
    bullet("[ ]  All existing tests pass"),
    spacer(),
    h3("Documentation"),
    bullet("[ ]  README or inline docs updated"),
    bullet("[ ]  API contracts updated if changed"),
    bullet("[ ]  Change reflected in CHANGELOG"),
    spacer(),
    blueBox("Reviewer Notes", "[Enter any comments, suggestions, or blockers here]"),
    spacer(),
    pageBreak(),
  ];
}

// ── TEMPLATE 5: Testing, Deployment & Maintenance ────────────────────────────
function testingDeploymentTemplate() {
  return [
    h1("TEMPLATE 5 — Testing, Deployment & Maintenance"),
    h2("5.1  Test Plan"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 6240],
      rows: [
        dataRow("Test Plan ID", "[TP-001]", undefined, true),
        dataRow("Feature / Release", "[Feature / Release Name]", undefined, false),
        dataRow("Test Lead", "[Name]", undefined, true),
        dataRow("Test Environment", "[Dev / QA / Staging]", undefined, false),
        dataRow("Target Go-Live", "[Date]", undefined, true),
      ],
    }),
    spacer(),
    h3("Test Scope"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 3120, 3120],
      rows: [
        headerRow("Test Type", "In Scope", "Out of Scope"),
        dataRow("Unit Testing", "[ ] Yes  [ ] No", "[What is excluded]", false),
        dataRow("Integration Testing", "[ ] Yes  [ ] No", "[What is excluded]", true),
        dataRow("System / E2E Testing", "[ ] Yes  [ ] No", "[What is excluded]", false),
        dataRow("Performance Testing", "[ ] Yes  [ ] No", "[What is excluded]", true),
        dataRow("Security Testing", "[ ] Yes  [ ] No", "[What is excluded]", false),
        dataRow("UAT", "[ ] Yes  [ ] No", "[What is excluded]", true),
      ],
    }),
    spacer(),
    h3("Test Cases"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [1200, 2400, 1800, 1800, 1160, 1000],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["TC-ID", "Description", "Pre-conditions", "Steps", "Expected", "Pass/Fail"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [1200, 2400, 1800, 1800, 1160, 1000][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...[1,2,3].map((n, i) => new TableRow({
          children: [`TC-00${n}`, "[What is being tested]", "[System state before test]", "[Step 1\nStep 2]", "[Expected result]", "[ ]"].map((c, j) =>
            new TableCell({
              borders,
              width: { size: [1200, 2400, 1800, 1800, 1160, 1000][j], type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
            })
          ),
        })),
      ],
    }),
    spacer(),
    h3("Bug Report Template"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 6240],
      rows: [
        dataRow("Bug ID", "[BUG-001]", undefined, true),
        dataRow("Title", "[Short description]", undefined, false),
        dataRow("Severity", "[ ] Critical  [ ] High  [ ] Medium  [ ] Low", undefined, true),
        dataRow("Priority", "[ ] P1  [ ] P2  [ ] P3  [ ] P4", undefined, false),
        dataRow("Reporter", "[Name]", undefined, true),
        dataRow("Assigned To", "[Developer]", undefined, false),
        dataRow("Environment", "[Dev / QA / Staging / Prod]", undefined, true),
        dataRow("Steps to Reproduce", "[Step 1, Step 2, Step 3...]", undefined, false),
        dataRow("Expected Result", "[What should happen]", undefined, true),
        dataRow("Actual Result", "[What actually happens]", undefined, false),
        dataRow("Attachments", "[Screenshots / Logs]", undefined, true),
        dataRow("Status", "[ ] Open  [ ] In Progress  [ ] Resolved  [ ] Closed", undefined, false),
      ],
    }),
    spacer(),
    h2("5.2  UAT Sign-off"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        dataRow("UAT Reference", "[UAT-001]", undefined, true),
        dataRow("Project / Release", "[Name]", undefined, false),
        dataRow("UAT Period", "[Start Date] — [End Date]", undefined, true),
        dataRow("Business Owner", "[Name]", undefined, false),
        dataRow("Test Lead", "[Name]", undefined, true),
      ],
    }),
    spacer(),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2340, 1500, 1500, 4020],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["Feature / Scenario", "Pass", "Fail", "Comments"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [2340, 1500, 1500, 4020][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...[1,2,3].map((n, i) => new TableRow({
          children: [`[Scenario ${n}]`, "[ ]", "[ ]", "[Notes]"].map((c, j) =>
            new TableCell({
              borders,
              width: { size: [2340, 1500, 1500, 4020][j], type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
            })
          ),
        })),
      ],
    }),
    spacer(),
    blueBox("UAT Outcome", "[ ] PASSED — Ready for deployment\n[ ] CONDITIONAL — Outstanding items listed below\n[ ] FAILED — Requires rework\n\nNotes: [Enter any conditions or observations]"),
    spacer(),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 3120, 3120],
      rows: [
        headerRow("Approver", "Role", "Signature / Date"),
        dataRow("[Name]", "Business Owner", "________________", false),
        dataRow("[Name]", "QA Lead", "________________", true),
        dataRow("[Name]", "Project Manager", "________________", false),
      ],
    }),
    spacer(),
    h2("5.3  Release & Deployment Checklist"),
    h3("Pre-Deployment"),
    bullet("[ ]  All acceptance criteria verified and signed off"),
    bullet("[ ]  No open Critical or High bugs"),
    bullet("[ ]  Release notes drafted and reviewed"),
    bullet("[ ]  Runbook / deployment guide updated"),
    bullet("[ ]  Rollback plan documented and tested"),
    bullet("[ ]  Infrastructure capacity confirmed"),
    bullet("[ ]  Feature flags configured"),
    bullet("[ ]  Change Advisory Board (CAB) approval obtained [if applicable]"),
    spacer(),
    h3("Deployment Steps"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [1000, 4360, 2000, 2000],
      rows: [
        new TableRow({
          tableHeader: true,
          children: ["#", "Step", "Owner", "Status"].map((c, i) =>
            new TableCell({
              borders,
              width: { size: [1000, 4360, 2000, 2000][i], type: WidthType.DXA },
              shading: { fill: BLUE, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [new TextRun({ text: c, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
            })
          ),
        }),
        ...["Notify stakeholders of maintenance window", "Take database backup", "Deploy to production", "Run smoke tests", "Enable feature flags / cut-over traffic", "Monitor dashboards & alerts for 30 mins"].map((step, i) =>
          new TableRow({
            children: [`${i+1}`, step, "[Owner]", "[ ] Done"].map((c, j) =>
              new TableCell({
                borders,
                width: { size: [1000, 4360, 2000, 2000][j], type: WidthType.DXA },
                shading: { fill: i % 2 === 0 ? "FFFFFF" : GREY, type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20 })] })],
              })
            ),
          })
        ),
      ],
    }),
    spacer(),
    h3("Post-Deployment"),
    bullet("[ ]  Verify key user journeys in production"),
    bullet("[ ]  Confirm monitoring & alerting is active"),
    bullet("[ ]  Send go-live notification to stakeholders"),
    bullet("[ ]  Update JIRA / project tracking tool"),
    bullet("[ ]  Archive deployment artifacts"),
    spacer(),
    h2("5.4  Post-Mortem / Retrospective Template"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 6240],
      rows: [
        dataRow("Incident / Sprint", "[Reference]", undefined, true),
        dataRow("Date", "[Date of incident or end of sprint]", undefined, false),
        dataRow("Facilitator", "[Name]", undefined, true),
        dataRow("Attendees", "[Names]", undefined, false),
      ],
    }),
    spacer(),
    h3("What Went Well"),
    blueBox("Successes", "[List positive outcomes, practices that should be continued]"),
    spacer(),
    h3("What Could Be Improved"),
    blueBox("Improvements", "[List pain points, process gaps, or issues encountered]"),
    spacer(),
    h3("Action Items"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4000, 3000, 2360],
      rows: [
        headerRow("Action Item", "Owner", "Due Date"),
        dataRow("[Action]", "[Name]", "[Date]", false),
        dataRow("[Action]", "[Name]", "[Date]", true),
        dataRow("[Action]", "[Name]", "[Date]", false),
      ],
    }),
    spacer(),
    h2("5.5  Change Request Template"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [3120, 6240],
      rows: [
        dataRow("Change Request ID", "[CR-001]", undefined, true),
        dataRow("Date Raised", "[Date]", undefined, false),
        dataRow("Raised By", "[Name / Team]", undefined, true),
        dataRow("Priority", "[ ] Critical  [ ] High  [ ] Medium  [ ] Low", undefined, false),
        dataRow("Description of Change", "[Describe the change being requested]", undefined, true),
        dataRow("Business Justification", "[Why is this change needed?]", undefined, false),
        dataRow("Impact Assessment", "[What systems, teams, or users are affected?]", undefined, true),
        dataRow("Estimated Effort", "[Story points / hours / days]", undefined, false),
        dataRow("Proposed Implementation Date", "[Date]", undefined, true),
        dataRow("Approval Status", "[ ] Pending  [ ] Approved  [ ] Rejected  [ ] Deferred", undefined, false),
        dataRow("Approved By", "[Name / Role]", undefined, true),
      ],
    }),
    spacer(),
  ];
}

// ── Assemble & write ──────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }, {
          level: 1, format: LevelFormat.BULLET, text: "\u25CB", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } },
        }],
      },
    ],
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: BLUE },
        paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: MID_BLU },
        paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, font: "Arial", color: DARK_GREY },
        paragraph: { spacing: { before: 160, after: 60 }, outlineLevel: 2 } },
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
            new TextRun({ text: "SDLC Template Pack", font: "Arial", size: 18, color: DARK_GREY }),
            new TextRun({ text: "\t[Project Name]", font: "Arial", size: 18, color: DARK_GREY }),
          ],
          tabStops: [{ type: "right", position: 9360 }],
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 4 } },
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          children: [
            new TextRun({ text: "Confidential — Internal Use Only\t", font: "Arial", size: 18, color: DARK_GREY }),
            new TextRun({ text: "Page ", font: "Arial", size: 18, color: DARK_GREY }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 18, color: DARK_GREY }),
          ],
          tabStops: [{ type: "right", position: 9360 }],
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 4 } },
        })],
      }),
    },
    children: [
      ...coverPage(),
      ...requirementsTemplate(),
      ...hldTemplate(),
      ...lldTemplate(),
      ...devTemplate(),
      ...testingDeploymentTemplate(),
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("/sessions/nice-wonderful-darwin/mnt/outputs/SDLC_Template_Pack.docx", buf);
  console.log("Done");
}).catch(err => { console.error(err); process.exit(1); });
