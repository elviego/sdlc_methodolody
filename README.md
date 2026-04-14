# SDLC Methodology · Document Templates & Deliverables

> **Hybrid / Flexible delivery methodology** — a curated set of project document templates grounded in industry standards, ready to use and designed to be transposed to an AI requirements-management agent.

---

## Table of Contents

1. [Methodology Overview](#1-methodology-overview)
2. [Project Phases & Deliverables](#2-project-phases--deliverables)
3. [Document Templates](#3-document-templates)
   - [Project Charter](#31-project-charter)
   - [Software Requirements Specification (SRS)](#32-software-requirements-specification-srs)
   - [SDLC Template Pack](#33-sdlc-template-pack)
4. [Frameworks & Standards Referenced](#4-frameworks--standards-referenced)
5. [Document ID Naming Convention](#5-document-id-naming-convention)
6. [Repository Structure](#6-repository-structure)
7. [Generator Scripts](#7-generator-scripts)
8. [Quick Start](#8-quick-start)

---

## 1. Methodology Overview

This repository uses a **Hybrid / Flexible SDLC methodology** — combining the governance rigour of traditional project management (PMI PMBOK, PRINCE2, ISO 21500) with the iterative delivery cadence of modern Agile frameworks (Scrum, SAFe, Kanban).

### Core Principles

| Principle | Description |
|-----------|-------------|
| **Structured governance** | Formal project charter, sponsor sign-off, change control, and steering committee oversight |
| **Iterative delivery** | Sprint- or PI-based delivery cycles with working software at every increment |
| **Requirements traceability** | Every user story and functional requirement traces back to a charter objective and forward to a test case |
| **Measurable quality** | Non-functional requirements expressed with Volere Fit Criteria; acceptance criteria in BDD format |
| **AI-agent readiness** | All documents include structured metadata fields (IDs, status enums, ISO 8601 dates) for automated processing |

### Methodology Selection Guide

```
Project Complexity ──────────────────────────────────────────────►
Low                   Medium                    High
  │                      │                        │
Kanban              Scrum / Hybrid           SAFe / Hybrid
(flow-based)        (sprint-based)         (PI-based, multi-team)
```

---

## 2. Project Phases & Deliverables

### Phase Overview

```
┌─────────────────┐  ┌─────────────────┐  ┌─────────────────┐  ┌─────────────────┐
│  INITIATION     │  │  REQUIREMENTS   │  │  DESIGN         │  │  DEVELOPMENT    │
│  & PLANNING     │─►│  & ANALYSIS     │─►│  & ARCHITECTURE │─►│  & CODE REVIEW  │
│                 │  │                 │  │                 │  │                 │
│ • Project       │  │ • SRS           │  │ • HLD           │  │ • Sprint/PI     │
│   Charter       │  │ • User Stories  │  │ • LLD           │  │   execution     │
│ • Stakeholder   │  │ • Requirements  │  │ • Data Model    │  │ • Code review   │
│   register      │  │   traceability  │  │ • API contracts │  │ • Unit tests    │
└─────────────────┘  └─────────────────┘  └─────────────────┘  └─────────────────┘
         │                    │                    │                    │
         ▼                    ▼                    ▼                    ▼
┌─────────────────┐  ┌─────────────────┐  ┌─────────────────┐
│  TESTING &      │  │  DEPLOYMENT     │  │  MAINTENANCE    │
│  QA             │─►│  & RELEASE      │─►│  & OPERATIONS   │
│                 │  │                 │  │                 │
│ • Test strategy │  │ • Runbooks      │  │ • SLA monitoring│
│ • UAT           │  │ • Release notes │  │ • Incident mgmt │
│ • Security audit│  │ • Go-live gate  │  │ • Retrospectives│
└─────────────────┘  └─────────────────┘  └─────────────────┘
```

### Deliverables by Phase

| Phase | Document | Owner | Framework Reference |
|-------|----------|-------|---------------------|
| Initiation | **Project Charter** | Project Manager / Sponsor | PMI PMBOK · PRINCE2 PID · ISO 21500 |
| Requirements | **Software Requirements Specification (SRS)** | BA / Product Owner | ISO/IEC/IEEE 29148:2018 · EARS · BDD · Volere |
| Requirements | Requirements Traceability Matrix (RTM) | BA / QA Lead | PMI PMBOK · BABOK |
| Design | High-Level Design (HLD) | Solution Architect | SDLC Template Pack |
| Design | Low-Level Design (LLD) | Senior Developer | SDLC Template Pack |
| Development | Code Review Checklist | Tech Lead | SDLC Template Pack |
| Testing | Test Strategy & Plan | QA Lead | SDLC Template Pack |
| Deployment | Deployment & Release Plan | DevOps / PM | SDLC Template Pack |
| Maintenance | Maintenance & Operations Plan | Platform / DevOps | SDLC Template Pack |

---

## 3. Document Templates

### 3.1 Project Charter

📄 [`templates/project-charter/Project_Charter.docx`](templates/project-charter/Project_Charter.docx)

The Project Charter formally authorises a project, grants the Project Manager authority over organisational resources, and establishes the governance baseline. It is the **parent document** for the SRS — every SRS requirement traces back to a Charter objective.

#### Sections

| # | Section | Description |
|---|---------|-------------|
| — | Cover Page | Project ID, version, status, SRS reference, classification |
| — | Document Control | Version history, approval sign-off table, distribution list |
| 1 | Executive Summary | Purpose, business justification, key contacts, at-a-glance table |
| 2 | Project Definition | SMART objectives (one card per objective with SRS traceability), scope in/out, assumptions table, requirements reference card linking to SRS |
| 3 | Organisation & Governance | Roles & responsibilities, full RACI matrix, governance structure (review cadence, change control tiers, escalation path), sponsor sign-off table |
| 4 | Schedule & Timeline | Schedule overview, milestones table (with status checkboxes), dependencies table, SAFe/Agile PI planning section |
| 5 | Budget & Resources | Budget allocation table (by category), resource plan (FTE/contractor by role and phase) |
| 6 | Stakeholder Management | Stakeholder register, engagement strategy table |
| 7 | Constraints & Dependencies | Technical, organisational, regulatory, and financial constraints |
| 8 | Risk Management | Overall risk assessment, risk register (severity-coded rows), risk response matrix |
| 9 | Acceptance Criteria | Project acceptance gate checklist, deliverable acceptance table, RTM reference |
| 10 | Document Management | Version history, supporting document register, charter change management tiers |
| A | Appendix A | Full RACI matrix across all workstreams |
| B | Appendix B | Glossary (Charter, SRS, RTM, SMART, RACI, EARS, BDD, Volere, INVEST, PMBOK, PRINCE2, ISO 21500, SAFe, BABOK, CR, DoD, DoR) |
| C | Appendix C | AI Agent Metadata Schema — JSON fields and sample structure for automated agent processing |
| D | Appendix D | SAFe Epic Hypothesis Statement template (for SAFe/Agile delivery) |

#### Key Design Decisions

- **Colour-coded by concern**: BLUE = objectives, TEAL = schedule/scope, INDIGO = governance/stakeholders, RED = risks, ORANGE = budget, PURPLE = SRS traceability, GREEN = acceptance gates
- **Bidirectional SRS link**: Section 2.3 maps each Charter objective → SRS requirement IDs → verification method
- **Change control tiers**: Four levels (clarification → minor → major → full rebaseline) with defined approval authority at each tier
- **AI-agent ready**: Appendix C defines the machine-readable JSON metadata schema with all fields needed for automated cross-referencing, status tracking, and alert generation

---

### 3.2 Software Requirements Specification (SRS)

📄 [`templates/srs/SRS_Template_v2.docx`](templates/srs/SRS_Template_v2.docx)  
🌐 [`templates/srs/SRS_Template.html`](templates/srs/SRS_Template.html) *(interactive, sticky TOC, anchor links)*

The SRS defines the complete requirements baseline for the system. It conforms to **ISO/IEC/IEEE 29148:2018** and is structured to support direct transposition to an AI requirements-management agent and import into JIRA.

#### Sections

| # | Section | Description |
|---|---------|-------------|
| — | Cover Page | System name, document ID, version, status, classification, author |
| — | Document Control | Version history, approval sign-off, distribution list |
| 1 | Introduction | Purpose, scope (in/out boxes), intended audience table, document conventions (SHALL/SHOULD/MAY), requirement ID naming convention |
| 2 | System Overview | System context, high-level architecture, system interfaces, user personas, operating environment |
| 3 | Functional Requirements | FR cards (one per requirement): EARS statement, priority, status, primary flow, acceptance criteria in BDD (Given/When/Then) |
| 4 | Non-Functional Requirements | Colour-coded NFR tables by category: 4.1 Technical/Architecture (TEAL), 4.2 Observability (INDIGO), 4.3 Cybersecurity (RED), 4.4 Performance (ORANGE), 4.5 Availability & Resilience (TEAL) |
| 5 | User Stories | Epic overview table + **Epic cards** (SAFe Hypothesis Statement, success metrics/KPIs, in/out scope, risk panel, progress bar, dependency list); JIRA-aligned story cards: two-column layout (main 60% + details panel 40%), BDD acceptance criteria (green happy path / red error case), sub-tasks table, INVEST validation grid, DoR/DoD checklists, linked issues |
| 6 | Requirements Validation | Validation strategy, review process, traceability matrix structure |
| A | Appendix A | How to write requirements: EARS syntax patterns with examples (Ubiquitous, Event-Driven, State-Driven, Optional Feature, Unwanted Behaviour) |
| B | Appendix B | How to write acceptance criteria: BDD/Given-When-Then guide with examples |
| C | Appendix C | How to write user stories: INVEST criteria, Volere Fit Criteria, JIRA field mapping table (20 fields), AI agent schema |
| D | Appendix D | Requirement anti-patterns and common mistakes |

#### Key Design Decisions

- **EARS syntax**: All functional requirements written in one of five EARS patterns for unambiguity
- **BDD acceptance criteria**: Every FR and user story has Given/When/Then scenarios (happy path + error case)
- **Volere Fit Criteria**: NFRs include a measurable fit criterion column — no vague quality statements
- **Epic cards (SAFe-aligned)**: Each epic includes a Hypothesis Statement ("We believe / for whom / will achieve / we will know when"), measurable KPIs, in/out-of-scope feature lists, risk panel, story progress bar, dependency register, and Definition of Done at the epic level
- **JIRA-aligned user stories**: Story cards map 1:1 to JIRA fields (Summary, Description, Acceptance Criteria, Story Points, Epic Link, Sprint, Fix Version/s, Components, Labels, Linked Issues, Sub-tasks, DoR, DoD)
- **INVEST validation**: Each story card includes a 6-cell INVEST grid for story quality verification
- **AI-agent ready**: Appendix C.4 maps every SRS field to its JIRA counterpart and includes a structured JSON schema for agent processing

#### NFR Category Colour Coding

| Category | Colour | Prefix |
|----------|--------|--------|
| Technical / Architecture | Teal | `NFR-TECH-` |
| Observability | Indigo | `NFR-OBS-` |
| Cybersecurity | Red | `NFR-SEC-` |
| Performance | Orange | `NFR-PERF-` |
| Availability & Resilience | Teal | `NFR-AVAIL-` |
| User Stories | Purple | `US-` |

---

### 3.3 SDLC Template Pack

📄 [`templates/sdlc-pack/SDLC_Template_Pack.docx`](templates/sdlc-pack/SDLC_Template_Pack.docx)

A single-file pack containing templates for all remaining SDLC phases. Use the individual sections as standalone documents for each phase.

| Template | Section | Key Contents |
|----------|---------|--------------|
| **Requirements & Planning** | 1 | Business objectives, stakeholder register, high-level scope, constraints, assumptions, initial risk log, sign-off table |
| **High-Level Design (HLD)** | 2 | System context diagram, architectural patterns, component overview, integration points, technology stack, security architecture, deployment topology, NFR mapping |
| **Low-Level Design (LLD)** | 3 | Module specifications, class/data model, API contracts, database schema, sequence diagrams, error handling, performance design |
| **Development & Code Review** | 4 | Coding standards, PR checklist, code review criteria, definition of done for stories, branch strategy, peer review sign-off |
| **Testing, Deployment & Maintenance** | 5 | Test strategy, test types (unit/integration/E2E/security/performance), UAT plan, deployment runbook, release checklist, maintenance procedures, SLA definitions |

---

## 4. Frameworks & Standards Referenced

| Framework / Standard | Version | Applied In |
|---------------------|---------|------------|
| **ISO/IEC/IEEE 29148** | 2018 | SRS structure, requirement completeness, traceability |
| **EARS** (Easy Approach to Requirements Syntax) | — | SRS §3–4: all requirement statements |
| **BDD** (Behaviour-Driven Development) | — | SRS §3–5: acceptance criteria format |
| **Volere** (Fit Criteria) | v16 | SRS §4: NFR measurement |
| **INVEST** | — | SRS §5: user story quality validation |
| **PMI PMBOK** | 6th & 7th ed. | Project Charter structure, governance, risk management |
| **PRINCE2** | 2017 | Project Initiation Document structure, change control |
| **ISO 21500** | 2021 | Project Charter governance, PM authority, strategic alignment |
| **SAFe** (Scaled Agile Framework) | 6.0 | Epic Hypothesis Statement, PI planning, lean business case |
| **BABOK** | v3 | Business analysis planning, stakeholder engagement, requirements elicitation |

---

## 5. Document ID Naming Convention

All documents use a consistent ID scheme for traceability across the project:

```
[ORG]-[TYPE]-[PROJECT]-[VERSION]

Examples:
  ACME-PROJ-ANALYTICS-001     Project ID
  ACME-CHARTER-ANALYTICS-v1.0 Project Charter
  ACME-SRS-ANALYTICS-v2.1     Software Requirements Specification
  ACME-RTM-ANALYTICS-v1.0     Requirements Traceability Matrix
  ACME-HLD-ANALYTICS-v1.0     High-Level Design
  ACME-LLD-ANALYTICS-v1.0     Low-Level Design
```

### Backlog Hierarchy

Requirements are structured in a four-level hierarchy, from strategic portfolio down to task-level work items:

```
Portfolio Epic  (PE-NNN)   — Strategic investment; spans multiple ARTs / programmes
       │
       ▼
    Epic  (EP-NNN)          — Large feature body; owns a SAFe Hypothesis Statement & KPIs
       │
       ▼
  Feature  (FEAT-NNN)       — Deliverable capability within a PI / programme increment
       │
       ▼
 User Story  (US-NNN)       — JIRA Story card; INVEST-valid; BDD acceptance criteria
       │
       ▼
   Sub-task  (SUB-NNN)      — Backend / frontend / test implementation tasks

Functional & Non-Functional Requirements sit alongside this hierarchy and are traced via the RTM:

  FR-NNN  ──► implements ──►  Epic / Feature
  NFR-NNN ──► constrains ──►  Epic / User Story
```

### Epic Examples (SRS Section 5.1)

| Epic ID | Title | Hypothesis Goal | FRs | Stories |
|---------|-------|-----------------|-----|---------|
| `EP-001` | User Identity & Account Management | Reduce profile support tickets by 40%; achieve GDPR Art. 16 compliance | `FR-001` | `US-101–103` |
| `EP-002` | Product Catalogue & Inventory Management | Eliminate engineering bottleneck for catalogue updates; 60% time-to-market reduction | `FR-002` | `US-201–205` |

Each Epic card in the HTML includes:
- **SAFe Hypothesis Statement** — We believe / for whom / will achieve / we will know when
- **Success Metrics / KPIs** — measurable targets tied to NFRs
- **In/out scope** — feature list with US/FR cross-references and explicit exclusions
- **Story progress bar** — planned vs. completed points
- **Risk panel** — per-epic risks with severity colour coding
- **Dependency register** — infra, cross-team, and data dependencies
- **Definition of Done** — epic-level acceptance gate

### Requirement IDs (within SRS)

| Type | Format | Example |
|------|--------|---------|
| Portfolio Epic | `PE-[NNN]` | `PE-012` |
| Epic | `EP-[NNN]` | `EP-001` |
| Feature | `FEAT-[NNN]` | `FEAT-007` |
| Functional Requirement | `FR-[NNN]` | `FR-001` |
| NFR — Technical/Architecture | `NFR-TECH-[NNN]` | `NFR-TECH-003` |
| NFR — Observability | `NFR-OBS-[NNN]` | `NFR-OBS-001` |
| NFR — Cybersecurity | `NFR-SEC-[NNN]` | `NFR-SEC-005` |
| NFR — Performance | `NFR-PERF-[NNN]` | `NFR-PERF-002` |
| NFR — Availability | `NFR-AVAIL-[NNN]` | `NFR-AVAIL-001` |
| User Story | `US-[NNN]` | `US-101` |
| Sub-task | `SUB-[NNN]` | `SUB-003` |
| Charter Objective | `OBJ-[NNN]` | `OBJ-001` |
| Milestone | `MS-[NNN]` | `MS-003` |
| Risk | `RISK-[NNN]` | `RISK-004` |
| Stakeholder | `STAKE-[NNN]` | `STAKE-001` |
| Dependency | `DEP-[NNN]` | `DEP-002` |

---

## 6. Repository Structure

```
sdlc_methodolody/
│
├── README.md                                  ← This file
│
├── templates/
│   ├── project-charter/
│   │   └── Project_Charter.docx               ← Project Charter template (Word)
│   │
│   ├── srs/
│   │   ├── SRS_Template_v2.docx               ← SRS template (Word, full visual structure)
│   │   └── SRS_Template.html                  ← SRS template (HTML, interactive TOC)
│   │
│   └── sdlc-pack/
│       └── SDLC_Template_Pack.docx            ← All SDLC phase templates (Word)
│
└── generators/
    ├── package.json                           ← npm project (docx dependency)
    ├── charter.js                             ← Project Charter generator
    ├── srs_v2.js                              ← SRS generator (v2, full visual fidelity)
    └── generate.js                            ← SDLC Template Pack generator
```

---

## 7. Generator Scripts

All `.docx` templates are programmatically generated using the [`docx`](https://www.npmjs.com/package/docx) npm library. This ensures:

- **Reproducibility**: Regenerate any document from source at any time
- **Consistency**: All documents share the same colour palette, typography, and design system
- **Maintainability**: Changes to structure or content are version-controlled

### Prerequisites

```bash
cd generators
npm install
```

### Generate all documents

```bash
# Project Charter
node charter.js
# Output: ../templates/project-charter/Project_Charter.docx

# SRS (Software Requirements Specification)
node srs_v2.js
# Output: ../templates/srs/SRS_Template_v2.docx

# SDLC Template Pack (all phases)
node generate.js
# Output: ../templates/sdlc-pack/SDLC_Template_Pack.docx
```

### Design System (shared across all generators)

| Token | Hex | Used For |
|-------|-----|----------|
| `NAVY` | `#1F4E79` | H1 headings, header cells |
| `BLUE` | `#2E75B6` | H2 headings, borders, objective cards |
| `TEAL` | `#1F6B75` | H3 headings, schedule/scope tables |
| `INDIGO` | `#4338CA` | Governance, stakeholder tables, NFR-OBS |
| `RED` | `#DC3545` | Risk tables, security NFRs, out-of-scope |
| `ORANGE` | `#C75B00` | Budget, performance NFRs |
| `PURPLE` | `#6554C0` | SRS traceability, user stories |
| `GREEN` | `#375623` | Acceptance gates, BDD happy path |

---

## 8. Quick Start

### New Project Setup

1. **Copy the Project Charter template** and fill in:
   - Project ID (e.g., `ACME-PROJ-[NAME]-001`)
   - Sponsor, PM, and key stakeholder names
   - SMART objectives (Section 2.1 — one card per objective)
   - Scope in/out (Section 2.2)
   - SRS reference ID (Section 2.3)
   - Budget and resource plan (Section 5)

2. **Copy the SRS template** and fill in:
   - System name and document ID
   - Functional Requirements using EARS syntax (Section 3)
   - Non-Functional Requirements with Volere Fit Criteria (Section 4)
   - User Stories with BDD acceptance criteria (Section 5)
   - Link back to Charter ID in Section 1.1

3. **Create the RTM** (Requirements Traceability Matrix) linking:
   - Charter Objective → SRS Requirement → Design Artefact → Test Case → Acceptance Criterion

4. **Use the SDLC Template Pack** for HLD, LLD, code review, testing, and deployment artefacts.

### AI Agent Integration

For AI agent processing, maintain a companion `charter-metadata.json` file alongside the Project Charter:

```json
{
  "metadata": {
    "project_id": "ACME-PROJ-[NAME]-001",
    "charter_version": "1.0",
    "status": "approved",
    "approval_date": "YYYY-MM-DDT00:00:00Z",
    "srs_reference_id": "ACME-SRS-[NAME]-v1.0",
    "rtm_reference_id": "ACME-RTM-[NAME]-v1.0",
    "risk_level": "medium",
    "approval_status": "approved"
  },
  "objectives": [
    { "id": "OBJ-001", "srs_link": "FR-001,NFR-PERF-001", "status": "in-progress" }
  ],
  "milestones": [
    { "id": "MS-001", "target_date": "YYYY-MM-DD", "status": "pending" }
  ]
}
```

See **Project Charter Appendix C** for the full schema definition.

---

## Licence

Templates and generator scripts are provided as-is for use as internal project artefacts. Adapt to your organisation's standards and governance requirements.

---

*Generated with [Claude](https://claude.ai) · Frameworks: ISO/IEC/IEEE 29148 · PMI PMBOK · PRINCE2 · ISO 21500 · SAFe · BABOK · EARS · BDD · Volere · INVEST*
