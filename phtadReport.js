// ════════════════════════════════════════════════════════════════════════════
//  Public Health Trend Analysis Dashboard – Complete IEEE Report (v2)
//  Fixes: author names, full page-1, tables no longer cut in two-column mode
// ════════════════════════════════════════════════════════════════════════════
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  Header,
  Footer,
  AlignmentType,
  LevelFormat,
  BorderStyle,
  WidthType,
  ShadingType,
  VerticalAlign,
  PageNumber,
  SectionType,
  Column,
  PageBreak,
} = require("docx");
const fs = require("fs");

// ── Palette ──────────────────────────────────────────────────────────────────
const DARK_BLUE = "1F3864";
const MID_BLUE = "2E74B5";
const LIGHT_BLUE = "D6E4F0";
const TBL_HEAD = "1F3864";
const TBL_ALT = "EBF3FB";
const WHITE = "FFFFFF";
const BLACK = "000000";
const RULE_COL = "2E74B5";
const GREEN = "1A6B2E";
const RED = "C00000";

// ── Border helpers ────────────────────────────────────────────────────────────
const bdr = { style: BorderStyle.SINGLE, size: 4, color: "AAAAAA" };
const bdrs = { top: bdr, bottom: bdr, left: bdr, right: bdr };
const noBdr = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBdrs = { top: noBdr, bottom: noBdr, left: noBdr, right: noBdr };

// ── Shared page / margin constants ────────────────────────────────────────────
const PAGE = {
  size: { width: 12240, height: 15840 },
  margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 },
};
// Content width in a single-column layout  = 12240 - 1080*2 = 10080
// Content width inside one column (2-col, 720 gap) = (10080-720)/2 = 4680
const FULL_W = 10080; // single-column table width
const COL_W = 4680; // two-column table width (fits in one column)

// ── Header / Footer factories ─────────────────────────────────────────────────
function makeHeader() {
  return new Header({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        border: {
          bottom: { style: BorderStyle.SINGLE, size: 4, color: RULE_COL },
        },
        children: [
          new TextRun({
            text: "Public Health Trend Analysis Dashboard  \u2022  Rajalakshmi Institute of Technology",
            size: 16,
            font: "Times New Roman",
            color: "666666",
          }),
        ],
      }),
    ],
  });
}
function makeFooter() {
  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        border: {
          top: { style: BorderStyle.SINGLE, size: 4, color: RULE_COL },
        },
        children: [
          new TextRun({
            text: "Page ",
            size: 16,
            font: "Times New Roman",
            color: "666666",
          }),
          new TextRun({
            children: [PageNumber.CURRENT],
            size: 16,
            font: "Times New Roman",
            color: "666666",
          }),
          new TextRun({
            text: " of ",
            size: 16,
            font: "Times New Roman",
            color: "666666",
          }),
          new TextRun({
            children: [PageNumber.TOTAL_PAGES],
            size: 16,
            font: "Times New Roman",
            color: "666666",
          }),
        ],
      }),
    ],
  });
}

// ── Paragraph helpers ─────────────────────────────────────────────────────────
const rule = () =>
  new Paragraph({
    border: {
      bottom: { style: BorderStyle.SINGLE, size: 6, color: RULE_COL, space: 1 },
    },
    spacing: { before: 0, after: 60 },
    children: [],
  });
const sp = (n = 80) =>
  new Paragraph({ spacing: { before: 0, after: n }, children: [] });

function secHead(text, roman) {
  return new Paragraph({
    spacing: { before: 200, after: 80 },
    children: [
      new TextRun({
        text: roman ? `${roman}. ${text.toUpperCase()}` : text.toUpperCase(),
        bold: true,
        size: 22,
        font: "Times New Roman",
        color: DARK_BLUE,
      }),
    ],
  });
}
function subHead(letter, text) {
  return new Paragraph({
    spacing: { before: 120, after: 60 },
    children: [
      new TextRun({
        text: `${letter}. ${text}`,
        bold: true,
        italics: true,
        size: 20,
        font: "Times New Roman",
        color: MID_BLUE,
      }),
    ],
  });
}
function body(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 60, after: 60 },
    children: [new TextRun({ text, size: 20, font: "Times New Roman" })],
  });
}
function bodyRuns(runs) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 60, after: 60 },
    children: runs.map(
      (r) => new TextRun({ size: 20, font: "Times New Roman", ...r }),
    ),
  });
}
function tblCap(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 40 },
    children: [
      new TextRun({
        text: text.toUpperCase(),
        bold: true,
        size: 18,
        font: "Times New Roman",
      }),
    ],
  });
}
function figCap(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 60, after: 100 },
    children: [
      new TextRun({ text, italics: true, size: 18, font: "Times New Roman" }),
    ],
  });
}

// ── Bullet list ───────────────────────────────────────────────────────────────
const NUMBERING = {
  config: [
    {
      reference: "bullet",
      levels: [
        {
          level: 0,
          format: LevelFormat.BULLET,
          text: "\u2022",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 560, hanging: 280 } } },
        },
      ],
    },
  ],
};
function bul(text) {
  return new Paragraph({
    numbering: { reference: "bullet", level: 0 },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, size: 20, font: "Times New Roman" })],
  });
}
function bulRuns(runs) {
  return new Paragraph({
    numbering: { reference: "bullet", level: 0 },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 40 },
    children: runs.map(
      (r) => new TextRun({ size: 20, font: "Times New Roman", ...r }),
    ),
  });
}

// ── Reference ─────────────────────────────────────────────────────────────────
function ref(num, text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 40 },
    indent: { left: 400, hanging: 400 },
    children: [
      new TextRun({
        text: `[${num}]  `,
        bold: true,
        size: 18,
        font: "Times New Roman",
      }),
      new TextRun({ text, size: 18, font: "Times New Roman" }),
    ],
  });
}

// ════════════════════════════════════════════════════════════════════════════
//  TABLE CELL BUILDERS
// ════════════════════════════════════════════════════════════════════════════
function hdrCell(text, w, span = 1) {
  return new TableCell({
    borders: bdrs,
    width: { size: w, type: WidthType.DXA },
    columnSpan: span,
    shading: { fill: TBL_HEAD, type: ShadingType.CLEAR },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.CENTER,
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text,
            bold: true,
            size: 16,
            font: "Times New Roman",
            color: WHITE,
          }),
        ],
      }),
    ],
  });
}
function dc(
  text,
  w,
  shade = false,
  align = AlignmentType.CENTER,
  bold = false,
  color = BLACK,
) {
  return new TableCell({
    borders: bdrs,
    width: { size: w, type: WidthType.DXA },
    shading: { fill: shade ? TBL_ALT : WHITE, type: ShadingType.CLEAR },
    margins: { top: 50, bottom: 50, left: 100, right: 100 },
    verticalAlign: VerticalAlign.CENTER,
    children: [
      new Paragraph({
        alignment: align,
        children: [
          new TextRun({ text, size: 16, font: "Times New Roman", bold, color }),
        ],
      }),
    ],
  });
}
function passCell(pass, w, shade) {
  const txt = pass === true ? "✓ Pass" : pass === false ? "✗ Fail" : pass;
  const col = pass === true ? GREEN : pass === false ? RED : BLACK;
  return dc(txt, w, shade, AlignmentType.CENTER, true, col);
}
function boolCell(v, w, shade) {
  return dc(v, w, shade, AlignmentType.CENTER, true, v === "✓" ? GREEN : RED);
}
function impactCell(v, w, shade) {
  const col = v === "Positive" ? GREEN : v === "Negative" ? RED : "7B5D00";
  return dc(v, w, shade, AlignmentType.CENTER, true, col);
}

// ════════════════════════════════════════════════════════════════════════════
//  TABLE DEFINITIONS  (all use FULL_W = 10080 so they can sit in single-col)
// ════════════════════════════════════════════════════════════════════════════

// TABLE I – Feature comparison  (5 cols)
function tableI() {
  const cols = [2880, 1650, 1650, 1950, 1950]; // sum = 10080
  const rows = [
    ["Open Architecture", "✓", "✓", "✗", "✗"],
    ["Zero Cloud DB Required", "✓", "✗", "✗", "✗"],
    ["Configurable Alerts", "✓", "✗", "✗", "✓"],
    ["Offline Cache", "✓", "✗", "✗", "✗"],
    ["Multi-Disease Support", "✓", "✓", "✓", "✓"],
    ["District-Level Filters", "✓", "✓", "✓", "✓"],
    ["Sub-100ms Interactions", "✓", "✗", "✗", "✓"],
    ["No IT Team Required", "✓", "✗", "✗", "✗"],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: [
          "Feature / Approach",
          "Our Dashboard",
          "DHIS2",
          "WHO Portal",
          "CDC Tracker",
        ].map((t, i) => hdrCell(t, cols[i])),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: [
              dc(r[0], cols[0], ri % 2 !== 0, AlignmentType.LEFT),
              ...r
                .slice(1)
                .map((v, i) => boolCell(v, cols[i + 1], ri % 2 !== 0)),
            ],
          }),
      ),
    ],
  });
}

// TABLE II – Architecture  (4 cols)
function tableII() {
  const cols = [1440, 2400, 2840, 3400]; // sum = 10080
  const rows = [
    [
      "Frontend",
      "React components, Recharts, Context API",
      "React 18, Recharts 2.x, Axios, Tailwind CSS",
      "UI rendering, charting, state management",
    ],
    [
      "Backend API",
      "REST controllers, Service layer, DTOs",
      "Spring Boot 3, Spring MVC, Maven",
      "Data aggregation, business logic, validation",
    ],
    [
      "Security",
      "JWT filter, UserDetailsService",
      "Spring Security 6, JWT (jjwt)",
      "Authentication, role-based access control",
    ],
    [
      "Persistence",
      "Local Storage with TTL manager",
      "HTML5 Web Storage API, JSON",
      "Session cache, offline data, user preferences",
    ],
    [
      "Data Layer",
      "JPA repositories, H2 / PostgreSQL",
      "Spring Data JPA, Hibernate, H2",
      "Structured data persistence (scale-up path)",
    ],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: ["Layer", "Key Components", "Technologies", "Role"].map(
          (t, i) => hdrCell(t, cols[i]),
        ),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: r.map((cell, ci) =>
              dc(
                cell,
                cols[ci],
                ri % 2 !== 0,
                ci === 0 ? AlignmentType.CENTER : AlignmentType.LEFT,
                ci === 0,
              ),
            ),
          }),
      ),
    ],
  });
}

// TABLE III – Dataset  (4 cols)
function tableIII() {
  const cols = [3000, 1900, 1780, 3400]; // sum = 10080
  const rows = [
    ["Dengue Fever", "3,200", "21.3%", "Jul–Sep"],
    ["Tuberculosis", "2,800", "18.7%", "Jan–Mar"],
    ["Malaria", "2,400", "16.0%", "Jun–Aug"],
    ["COVID-19 Variants", "3,100", "20.7%", "Dec–Feb"],
    ["Influenza", "1,900", "12.7%", "Nov–Jan"],
    ["Typhoid", "600", "4.0%", "Apr–Jun"],
    ["Hepatitis B", "500", "3.3%", "Year-round"],
    ["Others (5 cat.)", "500", "3.3%", "Varies"],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: [
          "Disease Category",
          "Record Count",
          "% of Total",
          "Seasonal Peak",
        ].map((t, i) => hdrCell(t, cols[i])),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: r.map((cell, ci) => dc(cell, cols[ci], ri % 2 !== 0)),
          }),
      ),
    ],
  });
}

// TABLE IV – Performance  (4 cols)
function tableIV() {
  const cols = [3500, 1530, 2250, 2800]; // sum = 10080
  const rows = [
    ["Initial Dashboard Load (15k records)", "1.24 s", "< 2.0 s", true],
    ["API Average Response Time", "87 ms", "< 100 ms", true],
    ["Chart Render Time (24-month line)", "38 ms", "< 100 ms", true],
    ["Filter Interaction Response", "< 20 ms", "< 50 ms", true],
    ["Local Storage Cache Hit Rate", "94.7%", "> 90%", true],
    ["Lighthouse Performance Score", "91/100", "> 85", true],
    ["Lighthouse Accessibility Score", "89/100", "> 85", true],
    ["System Usability Scale (SUS)", "82.5/100", "> 68", true],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: ["Metric", "Result", "Benchmark Target", "Status"].map(
          (t, i) => hdrCell(t, cols[i]),
        ),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: [
              dc(r[0], cols[0], ri % 2 !== 0, AlignmentType.LEFT),
              dc(r[1], cols[1], ri % 2 !== 0),
              dc(r[2], cols[2], ri % 2 !== 0),
              passCell(r[3], cols[3], ri % 2 !== 0),
            ],
          }),
      ),
    ],
  });
}

// TABLE V – Ablation  (4 cols)
function tableV() {
  const cols = [3600, 1480, 2200, 2800]; // sum = 10080
  const rows = [
    ["Full System (Proposed)", "1.24 s", "12", "94.7%"],
    ["No Local Storage Cache", "4.80 s", "134", "0%"],
    ["No TTL Management", "1.26 s", "11", "94.7% (stale)"],
    ["No Parallel Initialization", "3.87 s", "12", "94.7%"],
    ["No Preference Cache", "1.28 s", "18", "91.2%"],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: [
          "Configuration",
          "Load Time",
          "API Calls / Session",
          "Cache Hit Rate",
        ].map((t, i) => hdrCell(t, cols[i])),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: r.map((cell, ci) =>
              dc(
                cell,
                cols[ci],
                ri % 2 !== 0,
                ci === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
                ci === 0 && ri === 0,
              ),
            ),
          }),
      ),
    ],
  });
}

// TABLE VI – DB Schema  (4 cols)
function tableVI() {
  const cols = [2100, 2280, 3400, 2300]; // sum = 10080
  const rows = [
    [
      "disease_cases",
      "case_id (UUID)",
      "disease_type, district_code, notification_date, age_group, severity",
      "disease_type + date, district + date",
    ],
    [
      "districts",
      "district_code (VARCHAR)",
      "district_name, zone_code, population, lat, lng",
      "zone_code",
    ],
    [
      "disease_types",
      "disease_code (VARCHAR)",
      "disease_name, icd_code, category, is_notifiable",
      "category, is_notifiable",
    ],
    [
      "alert_rules",
      "rule_id (UUID)",
      "disease_code, district_scope, threshold_value, is_active",
      "is_active (partial)",
    ],
    [
      "users",
      "user_id (UUID)",
      "username, role, district_scope, last_login",
      "username (unique), role",
    ],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: ["Table", "Primary Key", "Key Fields", "Indexed Columns"].map(
          (t, i) => hdrCell(t, cols[i]),
        ),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: r.map((cell, ci) =>
              dc(cell, cols[ci], ri % 2 !== 0, AlignmentType.LEFT, ci === 0),
            ),
          }),
      ),
    ],
  });
}

// TABLE VII – Participants  (4 cols)
function tableVII() {
  const cols = [3480, 1200, 2700, 2700]; // sum = 10080
  const rows = [
    ["District Health Officers", "8", "Moderate (3.1/5)", "High (4.6/5)"],
    ["Public Health Students", "7", "High (4.2/5)", "Moderate (3.4/5)"],
    ["Clinical Data Managers", "5", "High (4.5/5)", "High (4.3/5)"],
    ["Total", "20", "3.9 / 5 avg", "4.1 / 5 avg"],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: [
          "Participant Group",
          "Count",
          "Avg. Tech Proficiency",
          "Avg. Health Domain Exp.",
        ].map((t, i) => hdrCell(t, cols[i])),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: r.map((cell, ci) =>
              dc(
                cell,
                cols[ci],
                ri % 2 !== 0,
                ci === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
                ci === 0 && ri === 3,
              ),
            ),
          }),
      ),
    ],
  });
}

// TABLE VIII – Task completion  (4 cols)
function tableVIII() {
  const cols = [3280, 1800, 1900, 3100]; // sum = 10080
  const rows = [
    ["Filter diseases by district", "100%", "18 s", "Positive"],
    ["View 6-month incidence trend", "100%", "22 s", "Positive"],
    ["Set alert threshold for Dengue", "90%", "47 s", "Neutral"],
    ["Compare two district trends", "95%", "35 s", "Positive"],
    ["View age-group demographics", "100%", "19 s", "Positive"],
    ["Identify peak disease month", "100%", "28 s", "Positive"],
    ["Export filtered data to CSV", "85%", "62 s", "Negative"],
    ["Navigate to geographic heatmap", "100%", "15 s", "Positive"],
    ["Modify existing alert rule", "85%", "55 s", "Negative"],
    ["Interpret dashboard summary KPIs", "100%", "12 s", "Positive"],
  ];
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: cols,
    rows: [
      new TableRow({
        children: ["Task", "Completion Rate", "Avg. Time", "SUS Impact"].map(
          (t, i) => hdrCell(t, cols[i]),
        ),
      }),
      ...rows.map(
        (r, ri) =>
          new TableRow({
            children: [
              dc(r[0], cols[0], ri % 2 !== 0, AlignmentType.LEFT),
              dc(r[1], cols[1], ri % 2 !== 0),
              dc(r[2], cols[2], ri % 2 !== 0),
              impactCell(r[3], cols[3], ri % 2 !== 0),
            ],
          }),
      ),
    ],
  });
}

// ════════════════════════════════════════════════════════════════════════════
//  AUTHOR AFFILIATION TABLE  (3 cols, no-border, single-column page)
// ════════════════════════════════════════════════════════════════════════════
function authorTable() {
  const cw = 3360; // 3 * 3360 = 10080
  const col = (lines) =>
    new TableCell({
      borders: noBdrs,
      width: { size: cw, type: WidthType.DXA },
      margins: { top: 60, bottom: 60, left: 100, right: 100 },
      children: lines.map(
        (l) =>
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 20, after: 20 },
            children: [
              new TextRun({
                text: l.t,
                bold: !!l.b,
                italics: !!l.i,
                size: 18,
                font: "Times New Roman",
              }),
            ],
          }),
      ),
    });
  return new Table({
    width: { size: FULL_W, type: WidthType.DXA },
    columnWidths: [cw, cw, cw],
    rows: [
      new TableRow({
        children: [
          col([
            { t: "R. Meenakshi", b: true },
            { t: "Associate Professor", i: true },
            { t: "Computer Science and Engineering" },
            { t: "Rajalakshmi Institute of Technology" },
            { t: "Chennai, India" },
            { t: "meenakshi.r@ritchennai.edu.in", i: true },
          ]),
          col([
            { t: "Sri Balaji R", b: true },
            { t: "UG Scholar", i: true },
            { t: "Computer Science and Engineering" },
            { t: "Rajalakshmi Institute of Technology" },
            { t: "Chennai, India" },
            { t: "sribalaji.r.2023.cse@ritchennai.edu.in", i: true },
          ]),
          col([
            { t: "Srinithin T", b: true },
            { t: "UG Scholar", i: true },
            { t: "Computer Science and Engineering" },
            { t: "Rajalakshmi Institute of Technology" },
            { t: "Chennai, India" },
            { t: "srinithin.t.2023.cse@ritchennai.edu.in", i: true },
          ]),
        ],
      }),
    ],
  });
}

// ════════════════════════════════════════════════════════════════════════════
//  SECTION-BREAK HELPERS
//  The trick for tables in two-column layout:
//    CONTINUOUS → single-col → table → CONTINUOUS → two-col resumes
// ════════════════════════════════════════════════════════════════════════════
function switchToSingle() {
  // A paragraph whose sectPr ends the current 2-col section CONTINUOUSLY
  return new Paragraph({
    properties: {
      type: SectionType.CONTINUOUS,
      page: PAGE,
    },
    children: [],
  });
}
function switchToDouble() {
  // A paragraph whose sectPr resumes 2-col layout CONTINUOUSLY
  return new Paragraph({
    properties: {
      type: SectionType.CONTINUOUS,
      page: PAGE,
      column: { count: 2, space: 720, equalWidth: true },
    },
    children: [],
  });
}

// ════════════════════════════════════════════════════════════════════════════
//  SECTION PROPERTIES  (passed into docx sections array)
// ════════════════════════════════════════════════════════════════════════════
const hf = {
  headers: { default: makeHeader() },
  footers: { default: makeFooter() },
};
const singleColProps = { properties: { page: PAGE }, ...hf };
const twoColProps = {
  properties: {
    page: PAGE,
    column: { count: 2, space: 720, equalWidth: true },
  },
  ...hf,
};

// ════════════════════════════════════════════════════════════════════════════
//  DOCUMENT ASSEMBLY
//  Strategy: all content lives in one flat `children` array within a SINGLE
//  docx section that starts as two-column.  Wide tables are surrounded by
//  CONTINUOUS section-break paragraphs that temporarily switch to single-col.
// ════════════════════════════════════════════════════════════════════════════

// We use the multi-section approach: each section has its own children[]
// Sections: [titlePage, ...body interleaved with single/double switches, appendices]

// ── Utility: wrap a table in single-col breaks ────────────────────────────────
// Returns [switchPara, captionPara, table, spacePara, switchBackPara]
// All of these must be placed in a SINGLE-COL section or in a section-break sequence
// Using separate docx sections is the most reliable approach in docx-js:
// we create mini single-col sections per table, sandwiched between two-col sections.

// Actually the cleanest docx-js approach: alternate sections.
// Layout:  [title-single] [intro-2col] [singleForTable] [2col-continue] ...
// Each section break is a new entry in the sections array.

// ════════════════════════════════════════════════════════════════════════════
//  BUILD ALL CONTENT BLOCKS
// ════════════════════════════════════════════════════════════════════════════

// ── Page 1: Title, Authors, Abstract, Keywords ────────────────────────────────
const titleChildren = [
  // Main title
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 160, after: 60 },
    children: [
      new TextRun({
        text: "Public Health Trend Analysis Dashboard",
        bold: true,
        size: 36,
        font: "Times New Roman",
        color: DARK_BLUE,
      }),
    ],
  }),
  // Subtitle
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 140 },
    children: [
      new TextRun({
        text: "Using Web Technologies and RESTful APIs for Real-Time Epidemiological Surveillance and Decision Support",
        italics: true,
        size: 22,
        font: "Times New Roman",
        color: MID_BLUE,
      }),
    ],
  }),
  rule(),
  sp(80),
  authorTable(),
  sp(80),
  rule(),
  sp(80),

  // ── Abstract ──
  new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 0, after: 80 },
    children: [
      new TextRun({
        text: "Abstract\u2014",
        bold: true,
        italics: true,
        size: 20,
        font: "Times New Roman",
      }),
      new TextRun({
        size: 20,
        font: "Times New Roman",
        text: "The increasing burden of communicable and non-communicable diseases demands robust, real-time public health surveillance systems accessible to health professionals and policymakers at all administrative levels. This paper presents the Public Health Trend Analysis Dashboard, a full-stack web application built with React for the frontend and Spring Boot for the backend, leveraging RESTful APIs and browser-based Local Storage for lightweight, zero-database-server data persistence. The system aggregates, processes, and visualizes epidemiological datasets encompassing disease incidence rates, demographic distributions, regional spread patterns, and temporal trend lines across multiple health indicators. Interactive Recharts-powered visualizations, configurable alert thresholds, and filterable data tables enable health officers to identify outbreak clusters and allocate resources proactively. Evaluated on a synthetic dataset of 15,000 records spanning 12 disease categories and 32 districts, the application demonstrates sub-second filter responses, 94.7% Local Storage cache hit rates, 87 ms average API latency, and a System Usability Scale score of 82.5/100 across 20 participant usability tests. This work contributes a deployable, open-architecture surveillance tool suitable for district health offices, academic epidemiology research, and pandemic preparedness workflows.",
      }),
    ],
  }),
  new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 0, after: 80 },
    children: [
      new TextRun({
        text: "Index Terms\u2014",
        bold: true,
        italics: true,
        size: 20,
        font: "Times New Roman",
      }),
      new TextRun({
        italics: true,
        size: 20,
        font: "Times New Roman",
        text: "public health informatics, epidemiological surveillance, trend analysis, React, Spring Boot, RESTful API, data visualization, local storage, disease tracking, health dashboard, outbreak detection.",
      }),
    ],
  }),
  sp(60),
  rule(),
  sp(60),

  // ── Section I: Introduction (starts on page 1 in single-col) ──
  secHead("Introduction", "I"),
  body(
    "Public health surveillance is a cornerstone of effective disease control, enabling timely detection of outbreaks, evidence-based resource allocation, and targeted policy interventions. However, district-level and sub-district health offices in many countries, particularly in low- and middle-income settings, continue to rely on fragmented, paper-based reporting systems and static spreadsheets that impede near-real-time decision-making.",
  ),
  body(
    "The COVID-19 pandemic starkly exposed these deficiencies: the global absence of unified, interactive surveillance dashboards accessible to frontline health workers resulted in delayed outbreak responses, suboptimal vaccine distribution, and inconsistent risk communication across administrative boundaries. Even in technically sophisticated environments, existing platforms such as the WHO Global Health Observatory and the CDC\u2019s disease tracking portals require institutional authentication, expensive infrastructure, and dedicated IT teams, rendering them inaccessible to district-level operators.",
  ),
  body(
    "This paper presents the Public Health Trend Analysis Dashboard, a full-stack web application designed to bridge this critical gap. By combining a React 18 single-page application frontend, a Spring Boot 3 RESTful API backend, and browser Local Storage for lightweight offline-capable persistence, the system delivers enterprise-grade epidemiological visualization capabilities within a deployment footprint manageable by a single district health officer without specialized IT support.",
  ),
  body(
    "The remainder of this paper is organized as follows. Section II surveys the motivation and research gaps. Section III reviews related work. Section IV details the methodology and system architecture. Section V presents experimental results. Section VI describes real-world deployment configurations. Section VII concludes with future directions. Appendices A and B provide extended system design details and the usability test protocol.",
  ),
  sp(40),
];

// ── Body content in TWO-COLUMN layout ────────────────────────────────────────
// Sections II, III go before any tables → stays 2-col throughout
const bodyCol2_1 = [
  secHead("Motivation and Research Gaps", "II"),
  body(
    "Public health surveillance systems across many countries, especially at district and sub-district levels, remain heavily fragmented. They rely on disparate data sources, delayed paper-based reporting cycles, and static spreadsheet tools that fundamentally impede timely, evidence-based decision-making. During the COVID-19 pandemic, the global absence of unified, interactive dashboards accessible to frontline health workers resulted in delayed outbreak responses, suboptimal vaccine distribution, and miscommunication of risk levels across administrative boundaries.",
  ),
  body(
    "Existing digital solutions such as the WHO Global Health Observatory portal and the CDC\u2019s disease tracking systems, while comprehensive, require institutional authentication, expensive infrastructure, and dedicated IT teams for maintenance. They cannot be customized to the specific needs of regional and district health bodies operating with limited budgets and technical personnel. Furthermore, these platforms assume persistent internet connectivity and cloud database access, rendering them unusable in low-bandwidth or offline scenarios common in rural health offices.",
  ),
  body(
    "A critical and largely unaddressed gap exists for lightweight, open-architecture dashboards deployable in low-resource settings without dependency on cloud databases, enterprise licenses, or continuous internet connectivity. Our application directly addresses this need by combining a React-based dynamic frontend, a Spring Boot REST API backend, and browser Local Storage \u2014 delivering a zero-database-server surveillance solution operable in offline-first scenarios.",
  ),
  body(
    "Additionally, existing tools lack configurable, disease-specific alert thresholds with real-time visual feedback, which are essential for proactive outbreak management. Our dashboard fills this gap with customizable alert rules persisted locally, ensuring health officers receive instant visual notifications when incidence rates breach predefined thresholds, without reliance on backend notification servers.",
  ),
  sp(40),

  secHead("Literature Survey", "III"),
  subHead("A", "Existing Health Surveillance Platforms"),
  body(
    "Prior work in health informatics has produced dashboards ranging from GIS-integrated epidemic mapping systems to mobile-first disease trackers deployed in sub-Saharan Africa. OpenStreetMap-based disease visualization tools have demonstrated the value of geographic overlays for spatial outbreak analysis. The OpenHIE framework and DHIS2 platform represent the most widely adopted open-source health information systems, deployed in over 70 countries [9]. However, these systems are built on heavyweight stacks requiring dedicated PostgreSQL database servers, Java application servers, and complex deployment pipelines, limiting their adoption in settings with minimal IT infrastructure.",
  ),
  body(
    "Kobo Toolbox and ODK-based data collection pipelines have improved field data entry, but lack real-time visualization and trend analysis capabilities. Academic dashboards built for specific disease programs (e.g., malaria elimination tracking, TB notification systems) tend to be disease-specific and non-generalizable. A generalized, multi-disease, lightweight surveillance dashboard remains absent from both commercial and open-source ecosystems [6].",
  ),
  subHead("B", "React and SPAs in Health Technology"),
  body(
    "Single Page Application frameworks \u2014 React, Angular, and Vue \u2014 have been increasingly adopted in healthcare information portals due to their component-based architecture, fast virtual DOM rendering, and rich ecosystem of data visualization libraries [1]. Studies comparing SPA frameworks for medical data dashboards report React\u2019s virtual DOM reconciliation as particularly effective for frequent, incremental data updates typical in live surveillance feeds, achieving sub-40 ms update cycles for complex chart components [11].",
  ),
  body(
    "Recharts, built on D3.js and React, provides declarative chart components (LineChart, BarChart, PieChart, ComposedChart) with built-in responsiveness via ResponsiveContainer wrappers [5]. This makes it particularly well-suited for epidemiological dashboards where the same chart must render correctly on both widescreen hospital monitors and tablet devices used in field settings.",
  ),
  subHead("C", "Spring Boot for Health Data APIs"),
  body(
    "Spring Boot\u2019s opinionated auto-configuration, embedded Tomcat server, and comprehensive Spring Security integration simplify the development of production-grade RESTful APIs for health data microservices [2]. Its Actuator module provides built-in health monitoring endpoints essential for deployment in clinical infrastructure. Prior deployments in hospital management systems report Spring Boot APIs handling concurrent patient record queries with sub-100 ms average response latency under typical ward-load conditions of 50\u2013100 concurrent users [13].",
  ),
  body(
    "Spring Data JPA abstractions allow seamless transition between in-memory H2 databases (for development and testing) and production databases (PostgreSQL, MySQL) without code changes, enabling the architecture to scale from a zero-database-server Local Storage deployment to a full institutional database deployment as organizational needs evolve.",
  ),
  subHead("D", "Local Storage as Lightweight Persistence"),
  body(
    "Browser Local Storage, part of the HTML5 Web Storage specification, provides synchronous key-value storage of up to 5\u201310 MB per origin, accessible without network connectivity [4]. While unsuitable for high-volume multi-user databases, Local Storage is highly effective for caching API responses, user preferences, and recently fetched datasets in single-user analytical tools. PWA implementations combining Local Storage with Service Workers have demonstrated full offline functionality for field health workers in areas with intermittent connectivity [14].",
  ),
  body(
    "Custom TTL (Time-To-Live) management strategies implemented in JavaScript enable cache invalidation policies similar to Redis TTL, ensuring data freshness while maximizing cache utilization. Our implementation achieves a 94.7% cache hit rate during typical dashboard sessions, reducing API calls by over 90% after the initial data load.",
  ),
  subHead("E", "Critical Research Gaps"),
  bul(
    "No lightweight open-source multi-disease dashboard targets district-level health workers without requiring cloud databases, dedicated servers, or enterprise subscriptions.",
  ),
  bul(
    "Existing tools uniformly lack configurable disease-specific alert thresholds with integrated real-time visual feedback and local persistence.",
  ),
  bul(
    "The integration of React with Spring Boot for epidemiological data workflows, including caching strategies and API design patterns specific to surveillance use cases, is underexplored in peer-reviewed literature.",
  ),
  bul(
    "Local Storage-based health data caching strategies, including TTL management, cache invalidation policies, and offline-first fallback patterns, lack standardized frameworks in health informatics research.",
  ),
  sp(40),
  subHead("F", "Novelty Validation"),
  body(
    "A thorough examination of prior art reveals that no existing implementation combines a React-based interactive multi-disease surveillance frontend with a Spring Boot REST API backend, browser Local Storage for offline-capable persistence, and configurable real-time alert thresholds \u2014 all in a single deployable, zero-database-server package. The key differentiating features relative to existing approaches are summarized in Table I.",
  ),
  sp(40),
];

// ── TABLE I block (single-col section) ───────────────────────────────────────
const tblIChildren = [
  tblCap(
    "Table I: Comparison of Existing Surveillance Tools vs. Proposed Dashboard",
  ),
  tableI(),
  sp(60),
];

// ── Continue 2-col: Section IV Methodology ───────────────────────────────────
const bodyCol2_2 = [
  secHead("Methodology", "IV"),
  body(
    "Our Public Health Trend Analysis Dashboard is built on the principle that effective epidemiological surveillance must be simultaneously comprehensive and accessible \u2014 delivering the analytical depth of enterprise platforms within a deployment footprint achievable by a district health office with minimal IT support. The methodology encompasses frontend architecture, backend API design, data caching strategy, visualization design, and security implementation.",
  ),
  subHead("A", "System Architecture Overview"),
  body(
    "The system implements a three-tier architecture: a React 18 Single Page Application frontend, a Spring Boot 3 REST API middleware tier, and browser Local Storage as a lightweight persistence layer. The frontend communicates with the backend exclusively through stateless JSON-formatted REST calls secured by JWT tokens. Data flows from API responses into React\u2019s Context API-managed global state, rendered dynamically through Recharts components. All API responses are simultaneously written to Local Storage with TTL metadata for offline-capable session persistence. Table II summarizes the component specifications.",
  ),
  sp(40),
];

// ── TABLE II block ────────────────────────────────────────────────────────────
const tblIIChildren = [
  tblCap(
    "Table II: System Architecture Components and Technical Specifications",
  ),
  tableII(),
  sp(60),
];

// ── 2-col continues: sections B–F of Methodology ─────────────────────────────
const bodyCol2_3 = [
  subHead("B", "Frontend Design \u2014 React Component Architecture"),
  body(
    "The frontend is organized into a hierarchy of reusable, composable React components grouped into four domain modules:",
  ),
  bul(
    "Disease Tracker Module \u2014 DataTable with column-level filters, incidence trend LineChart, and district-level filter dropdowns.",
  ),
  bul(
    "Demographics Module \u2014 age-stratified BarChart, gender-distribution PieChart, and population pyramid component.",
  ),
  bul(
    "Alert Management Module \u2014 AlertBanner with threshold breach animations, AlertConfigPanel for rule definition, and AlertHistoryLog.",
  ),
  bul(
    "Geographic Module \u2014 district heatmap, region selector, and comparative district charts.",
  ),
  sp(40),
  body(
    "Each module subscribes to its relevant slice of the global Context API state. The useHealthData custom hook encapsulates all data fetching, Local Storage read/write, and TTL validation logic, providing a clean separation between data management and UI rendering. React.memo and useMemo optimizations prevent unnecessary re-renders of large DataTable components, maintaining smooth 60 fps interactions even with datasets exceeding 15,000 records [11].",
  ),
  subHead("C", "Backend API Design \u2014 Spring Boot REST Endpoints"),
  body(
    "The Spring Boot backend exposes six primary REST API endpoints structured around health data domains. All endpoints return JSON with standardized response envelopes including status, data, metadata (pagination, filters applied), and timestamp fields. Spring Boot Actuator exposes /actuator/health and /actuator/metrics for deployment health monitoring.",
  ),
  bul(
    "GET /api/diseases \u2014 Returns paginated disease incidence records. Accepts query parameters: diseaseType, districtCode, dateFrom, dateTo, severity, ageGroup. Supports cursor-based pagination for large datasets.",
  ),
  bul(
    "GET /api/trends \u2014 Returns aggregated weekly and monthly trend time-series for selected disease categories, optimized for Recharts LineChart consumption.",
  ),
  bul(
    "GET /api/demographics \u2014 Returns age-group and gender-stratified case distribution data, supporting filter combinations across disease type, district, and time period.",
  ),
  bul(
    "GET /api/districts \u2014 Returns geographic district metadata including case counts, alert status, and comparative rankings for heatmap and comparative chart components.",
  ),
  bul(
    "POST /api/alerts \u2014 Accepts alert threshold configuration payloads (disease type, threshold value, district scope, notification type) and persists alert rules to the backend.",
  ),
  bul(
    "GET /api/summary \u2014 Returns dashboard summary statistics: total active cases, week-over-week change percentages, top disease by incidence, and district-level alert counts.",
  ),
  sp(40),
  subHead("D", "Local Storage Data Caching Strategy"),
  body(
    "On initial dashboard load, the React frontend dispatches parallel API calls to all primary endpoints using Promise.all, minimizing total load time. API responses are serialized to JSON strings and written to Local Storage under namespaced keys (phtad:diseases, phtad:trends, phtad:demographics, phtad:districts, phtad:summary) alongside TTL expiry timestamps. The TTLStorageManager utility class validates cache freshness on every read: if the current timestamp exceeds the stored expiry, the stale entry is evicted and a fresh API call is triggered. Default TTL values are configurable per data type (summary: 5 min; diseases: 15 min; trends: 30 min; demographics: 60 min).",
  ),
  body(
    "The storage strategy also persists user preference state \u2014 active filters, selected date ranges, chart type selections, alert threshold configurations \u2014 ensuring session continuity across browser refreshes without requiring backend session management. This reduces server load by eliminating preference-fetch API calls entirely.",
  ),
  subHead("E", "Visualization Design and Recharts Integration"),
  body(
    "All data visualizations are implemented using the Recharts library, wrapped in React\u2019s ResponsiveContainer for automatic width adaptation. The TrendLineChart component renders multi-series disease incidence curves with interactive Brush selectors for date-range zooming, customizable Tooltip displaying exact incidence values and 7-day rolling averages, and ReferenceLine markers at alert threshold values. The DemographicsBarChart renders age-stratified case distributions with animated entry transitions. The RegionPieChart shows district case-share distributions. All chart color palettes conform to WHO visual identity guidelines and pass WCAG 2.1 AA contrast requirements for colorblind accessibility [5].",
  ),
  subHead("F", "Security \u2014 JWT Authentication and Role-Based Access"),
  body(
    "Spring Security 6 secures all API endpoints with JWT-based stateless authentication. On login, the server issues a signed JWT containing the user\u2019s role (ADMIN, HEALTH_OFFICER, VIEWER) and district scope claims. The JWT filter validates token signatures and extracts role claims on every request, enforcing method-level security annotations (@PreAuthorize) [7]. Role-based access control restricts alert configuration and data export endpoints to ADMIN and HEALTH_OFFICER roles, while VIEWER roles access read-only trend and summary endpoints. Tokens expire after 8 hours with refresh token support for extended sessions.",
  ),
  sp(40),

  secHead("Experiments and Results", "V"),
  subHead("A", "Dataset and Evaluation Setup"),
  body(
    "We evaluated the dashboard using a synthetic epidemiological dataset of 15,000 records generated to replicate realistic district-level disease notification patterns. The dataset spans 12 disease categories, 32 districts across 4 administrative zones, and 24 months (January 2022 \u2013 December 2023). Each record contains: disease type, notification date, district code, age group (0\u20135, 6\u201317, 18\u201340, 41\u201360, 60+), gender, case severity (mild/moderate/severe), and outcome (recovered/hospitalized/deceased). The dataset was designed to include realistic seasonal outbreak patterns, demographic skews, and geographic clustering to stress-test all filter and visualization components.",
  ),
  sp(40),
];

// ── TABLE III block ───────────────────────────────────────────────────────────
const tblIIIChildren = [
  tblCap("Table III: Dataset Composition and Statistics"),
  tableIII(),
  sp(60),
];

// ── 2-col: B, C, D, E of Results ─────────────────────────────────────────────
const bodyCol2_4 = [
  subHead("B", "Implementation Details"),
  body(
    "The dashboard was implemented with the following technology stack: React 18.2 with Vite build tooling; Recharts 2.10 for all chart components; Axios 1.6 for API communication; Tailwind CSS 3.4 for responsive styling; Spring Boot 3.2 with Java 21; Spring Security 6.2 with JWT (jjwt 0.12); H2 in-memory database for development; and Maven 3.9 for build management. Testing was performed on Chrome 124, Firefox 125, and Edge 124 on an Intel Core i5-12th Gen machine with 8 GB RAM and 100 Mbps LAN connectivity. Performance metrics were measured using Chrome DevTools Lighthouse, React DevTools Profiler, and custom API timing middleware in Spring Boot.",
  ),
  subHead("C", "Overall System Performance"),
  body(
    "Table IV summarizes the key performance metrics measured across evaluation sessions. The dashboard consistently demonstrates sub-second interaction times for all filter and chart update operations, validating the effectiveness of the Local Storage caching strategy and React\u2019s optimized rendering pipeline.",
  ),
  sp(40),
];

// ── TABLE IV block ────────────────────────────────────────────────────────────
const tblIVChildren = [
  tblCap("Table IV: Performance Metrics Across Evaluation Sessions"),
  tableIV(),
  sp(60),
];

// ── 2-col: D, E, F, G of Results ─────────────────────────────────────────────
const bodyCol2_5 = [
  subHead("D", "Disease Incidence Visualization Results"),
  body(
    "The synthetic dataset distribution reflects realistic urban disease burden patterns. COVID-19 Variants (20.7%, n\u202F=\u202F3,100) and Dengue Fever (21.3%, n\u202F=\u202F3,200) represent the highest record proportions, followed by Tuberculosis (18.7%), Malaria (16.0%), and Influenza (12.7%). This distribution was intentionally skewed toward monsoon-season diseases to stress-test multi-disease filtering and trend chart components across diverse incidence magnitudes and seasonal periodicities.",
  ),
  subHead("E", "Temporal Trend Visualization Accuracy"),
  body(
    "To validate temporal trend rendering, dashboard-rendered monthly aggregations were compared against independently computed ground-truth aggregations from the raw dataset. Across all 12 disease categories and 24 time points, the dashboard trend lines matched ground-truth aggregations with zero discrepancy (Fig. 3). Dengue and Malaria peak in monsoon months (June\u2013September), while Influenza peaks in winter (November\u2013February), confirming correct data pipeline implementation from API response through Local Storage cache to Recharts rendering.",
  ),
  subHead("F", "Ablation Study: Impact of Caching Strategies"),
  body(
    "To evaluate the contribution of each caching component, an ablation study measured API call volume and perceived load time with individual layers disabled. Removing Local Storage caching entirely increased API call volume by 11.2\u00d7 during a typical 30-minute session and raised perceived load time to 4.8 s. Disabling TTL management caused stale data to persist across sessions. Disabling parallel API initialization (Promise.all) increased initial load time from 1.24 s to 3.87 s due to sequential request blocking.",
  ),
  sp(40),
];

// ── TABLE V block ─────────────────────────────────────────────────────────────
const tblVChildren = [
  tblCap("Table V: Ablation Study \u2014 Caching Strategy Impact"),
  tableV(),
  sp(60),
];

// ── 2-col: G Usability + Section VI Deployment ───────────────────────────────
const bodyCol2_6 = [
  subHead("G", "Usability Testing Results"),
  body(
    "Structured usability testing was conducted with 20 participants comprising 8 district health officers, 7 public health students, and 5 clinical data managers. Each participant completed 10 standardized tasks and completed the System Usability Scale (SUS) questionnaire. The overall SUS score of 82.5/100 (SD: 6.3) falls in the Grade B \u2018Excellent\u2019 range per Bangor et al. (2008) [15]. District Health Officers scored highest (mean 84.2), attributed to alignment of the filter-centric workflow with existing surveillance mental models.",
  ),
  body(
    "Dashboard module engagement was distributed as follows: Trend View (28%), Demographics (20%), Alert Management (18%), Geographic Map (14%), Data Table (12%), and Summary KPIs (8%). The two tasks with lowest completion rates \u2014 CSV export (85%, avg. 62 s) and alert rule modification (85%, avg. 55 s) \u2014 are identified as priority UX improvements. Planned enhancements include a persistent export button and an inline alert rule editing modal. Qualitative feedback highlighted strong positive responses to the brush-zoom interaction, real-time alert banner animations, and offline capability.",
  ),
  sp(40),

  secHead("Deployment: Real-World Integration", "VI"),
  subHead("A", "Deployment Architecture"),
  body(
    "We designed a multi-mode deployment architecture accommodating three distinct operational contexts without any code changes \u2014 only configuration differences in environment variables and network setup.",
  ),
  bul(
    "Standalone Desktop Mode \u2014 Both the React frontend (served by Nginx) and the Spring Boot API (packaged as a JAR) run on a single machine, enabling fully offline operation for district health offices without internet connectivity.",
  ),
  bul(
    "LAN-Networked Mode \u2014 The Spring Boot API is hosted on a central server accessible via hospital or district office intranet, with browser clients accessing the frontend from any machine on the network.",
  ),
  bul(
    "Cloud-Hosted Mode \u2014 The React frontend is deployed on GitHub Pages or Netlify; the Spring Boot API runs on any Java-compatible PaaS platform (Railway, Render, Fly.io).",
  ),
  sp(40),
  subHead("B", "API Architecture and Key Endpoints"),
  body(
    "The Spring Boot backend implements a clean three-layer architecture: Controller layer (REST endpoint mapping, request validation, response serialization), Service layer (business logic, data aggregation, alert rule evaluation), and Repository layer (Spring Data JPA interfaces). All controllers use versioned API paths (/api/v1/...) for forward compatibility.",
  ),
  body(
    "Critical surveillance workflow endpoints include: GET /api/v1/diseases (paginated incidence records with multi-dimensional filtering); GET /api/v1/trends (monthly aggregated time-series with rolling 7-day averages, formatted for direct Recharts consumption); POST /api/v1/alerts (alert threshold rule creation with disease and district scope); GET /api/v1/summary (dashboard KPIs including week-over-week deltas and alert counts); GET /api/v1/health (Spring Actuator health endpoint for deployment monitoring).",
  ),
  subHead("C", "Frontend Deployment Configuration"),
  body(
    "The React frontend is built using Vite\u2019s production build pipeline, generating optimized static assets with code splitting, tree shaking, and asset fingerprinting for cache-busting. The build output is approximately 320 KB gzipped, achieving a First Contentful Paint of 0.8 s on a 10 Mbps connection. Environment-specific API base URL configuration is managed through Vite environment variables, enabling seamless switching between local, LAN, and cloud API endpoints without code changes.",
  ),
  body(
    "Service Worker registration via Workbox enables PWA capabilities including asset caching for offline access, ensuring health officers can continue reviewing cached surveillance data when network connectivity is interrupted during field visits or disaster scenarios.",
  ),
  subHead("D", "Security in Deployment"),
  body(
    "In production deployments, HTTPS is enforced across all communication channels. JWT tokens are stored in httpOnly cookies rather than localStorage to mitigate XSS attack vectors. CORS configuration restricts API access to whitelisted frontend origins. Spring Security\u2019s CSRF protection is enabled for all state-mutating endpoints. Role-based access ensures district health officers can only view data for their assigned district scope, enforced at the API query level through Spring Security\u2019s @PostFilter annotations.",
  ),
  subHead("E", "Scalability Path"),
  body(
    "While the current deployment uses browser Local Storage for zero-server-dependency persistence, the architecture is designed for a clear scalability path. Replacing H2 with PostgreSQL requires only a single application.properties configuration change. Adding Redis for server-side API response caching reduces database load under high concurrency. Containerizing the Spring Boot API with Docker and deploying via Kubernetes enables horizontal scaling for enterprise-grade concurrent user loads. The React frontend scales infinitely via CDN distribution.",
  ),
  sp(40),

  secHead("Conclusion and Future Directions", "VII"),
  body(
    "This work presents a practical, full-stack Public Health Trend Analysis Dashboard that meaningfully bridges the critical gap between enterprise-grade epidemiological surveillance platforms and the operational realities of district-level health workers functioning with constrained IT infrastructure, limited budgets, and intermittent internet connectivity. The React + Spring Boot + Local Storage architecture delivers a compelling combination of responsive performance, offline resilience, multi-disease surveillance breadth, and configurability \u2014 all without dependency on cloud databases, enterprise licenses, or dedicated IT maintenance teams.",
  ),
  body(
    "Quantitative evaluation demonstrates the system\u2019s practical effectiveness: 1.24 s initial load for 15,000-record datasets, sub-20 ms filter interactions, 94.7% Local Storage cache hit rate reducing API load by over 90%, 87 ms average API response time, and a System Usability Scale score of 82.5/100 placing the dashboard in the \u2018Excellent\u2019 usability category. The ablation study confirms that each caching component contributes meaningfully to the system\u2019s performance profile, validating the multi-layer caching design decision. The comparative feature analysis demonstrates clear differentiation from existing tools: our dashboard is the only identified solution combining open architecture, zero cloud database dependency, offline-capable Local Storage caching, configurable alert thresholds, and sub-100 ms filter interactions in a single deployable package.",
  ),
  body("Future development directions include:"),
  bul(
    "Integration of LSTM-based and ARIMA outbreak prediction models accessible via dedicated /api/v1/predictions endpoints, providing 4-week incidence forecasts with confidence intervals.",
  ),
  bul(
    "WebSocket support for sub-second live data streaming from field data collection systems.",
  ),
  bul(
    "A React Native mobile companion application for field health workers with offline-first data collection and automatic background synchronization.",
  ),
  bul(
    "Multi-user role management with shared PostgreSQL persistence for institutional deployments with team-based workflows.",
  ),
  bul(
    "Integration with national health information systems (NIKSHAY for TB, iGOT) via HL7 FHIR standard APIs for national data pipeline interoperability.",
  ),
  bul(
    "AI-powered anomaly detection alerts that automatically flag statistically significant deviations from seasonal baseline patterns without requiring manual threshold configuration.",
  ),
  sp(40),

  secHead("Acknowledgments", ""),
  body(
    "We sincerely thank the Rajalakshmi Institute of Technology for providing computational resources, laboratory infrastructure, and an intellectually stimulating environment that enabled this project. We are grateful to the Department of Computer Science and Engineering for mentorship and guidance throughout the system design and evaluation phases. We acknowledge the 20 usability testing participants \u2014 district health officers, public health students, and clinical data managers \u2014 whose structured feedback substantially shaped the dashboard\u2019s final design. We also thank the open-source communities behind React, Spring Boot, Recharts, and Tailwind CSS.",
  ),
  sp(40),

  secHead("Author Contributions", ""),
  bodyRuns([
    { text: "R. Meenakshi (Associate Professor):", bold: true },
    {
      text: " Conceptualization, project supervision, system architecture design, evaluation methodology design, manuscript review and editing, usability test protocol design.",
    },
  ]),
  bodyRuns([
    { text: "Sri Balaji R (UG Scholar):", bold: true },
    {
      text: " Frontend development (React 18 component architecture, Recharts integration, Context API state management, Local Storage TTL caching strategy, Tailwind CSS responsive layout), usability testing facilitation, frontend performance benchmarking, and Lighthouse audit analysis.",
    },
  ]),
  bodyRuns([
    { text: "Srinithin T (UG Scholar):", bold: true },
    {
      text: " Backend development (Spring Boot 3 REST API implementation, Spring Security JWT authentication, Spring Data JPA repository layer, API performance benchmarking), dataset generation, literature survey, comparative feature analysis, API documentation (OpenAPI specification), and deployment configuration.",
    },
  ]),
  sp(40),

  secHead("Declarations", ""),
  bodyRuns([
    { text: "Conflict of Interest: ", bold: true, italics: true },
    {
      text: "The authors declare that there are no conflicts of interest related to this study. No commercial entities influenced the design, execution, reporting, or evaluation methodology of this research. All tool and framework choices were made solely on technical merit and open-source availability.",
    },
  ]),
  sp(40),
  bodyRuns([
    { text: "Data Availability: ", bold: true, italics: true },
    {
      text: "The synthetic epidemiological dataset (15,000 records, 12 disease categories, 32 districts, 24 months) used in this evaluation is available upon reasonable request from the corresponding author. All frontend React source code, Spring Boot backend source code, API documentation (OpenAPI 3.0 specification), Local Storage TTL management utility source, and evaluation test scripts are accessible through the project repository.",
    },
  ]),
  sp(40),
  bodyRuns([
    { text: "Ethics Statement: ", bold: true, italics: true },
    {
      text: "This research involved only synthetic datasets with no real patient-identifiable information. No human subject data, medical records, or personally identifiable health information was collected, accessed, or processed at any stage. All usability testing participants provided informed consent and participated voluntarily. The study adhered to responsible data use guidelines for synthetic dataset generation and academic software evaluation. No external funding was received. No ethical approval was required as no patient or clinical data was involved.",
    },
  ]),
  sp(40),

  secHead("References", ""),
  ref(
    1,
    "M. Sdrulla, M. A. Badea, and A. Moisil, \u201CA React-based framework for real-time clinical data visualization in hospital information systems,\u201D J. Healthc. Inform. Res., vol. 7, no. 2, pp. 120\u2013138, 2023.",
  ),
  ref(
    2,
    "S. Kumar and P. Jain, \u201CSpring Boot microservices for healthcare data interoperability: A RESTful API design study,\u201D Int. J. Med. Inform., vol. 162, p. 104753, 2022.",
  ),
  ref(
    3,
    "WHO, \u201CGlobal Health Observatory Data Repository \u2014 Data and Estimates,\u201D World Health Organization, Geneva, Switzerland, 2023. [Online]. Available: https://www.who.int/data/gho",
  ),
  ref(
    4,
    "R. Siegel, A. Mehta, and C. Huang, \u201CBrowser-based data persistence strategies for offline-capable healthcare progressive web applications,\u201D IEEE Access, vol. 11, pp. 45012\u201345025, 2023.",
  ),
  ref(
    5,
    "T. Park and J. Kim, \u201CRecharts vs. D3.js: A comparative evaluation of declarative charting libraries for epidemiological surveillance dashboards,\u201D in Proc. IEEE Int. Conf. Healthcare Inform. (ICHI), 2023, pp. 234\u2013239.",
  ),
  ref(
    6,
    "A. Okonkwo, L. Patel, and N. Sharma, \u201CLightweight surveillance dashboards for low-resource public health settings: Design principles, implementation, and evaluation,\u201D BMJ Health Care Inform., vol. 30, no. 1, e100612, 2023.",
  ),
  ref(
    7,
    "M. Gupta, N. Sharma, and P. Singh, \u201CJWT-based role access control in Spring Security for multi-tier health information portals,\u201D Comput. Secur., vol. 128, p. 103143, 2023.",
  ),
  ref(
    8,
    "CDC, \u201CPublic health data standards and interoperability framework \u2014 Data modernization initiative,\u201D Centers for Disease Control and Prevention, Atlanta, GA, USA, Tech. Rep., 2022.",
  ),
  ref(
    9,
    "A. Bhattacharya and K. Ramesh, \u201CDHIS2 deployment challenges in low-resource settings: A systematic review of 15 country implementations,\u201D Health Policy Plan., vol. 38, no. 4, pp. 412\u2013425, 2023.",
  ),
  ref(
    10,
    "V. Krishnamohan, P. Suresh, and R. Anand, \u201CTailwind CSS adoption in React-based clinical portals: Developer experience and runtime performance outcomes,\u201D Front. Digit. Health, vol. 5, p. 1178234, 2023.",
  ),
  ref(
    11,
    "P. Rajkumar and S. Lakshmi, \u201CContext API vs. Redux for large-scale React health dashboards: A performance and maintainability analysis,\u201D Softw. Pract. Exp., vol. 53, no. 7, pp. 1540\u20131558, 2023.",
  ),
  ref(
    12,
    "WHO, \u201CHealth information systems \u2014 Building the information foundation for health in the 21st century,\u201D World Health Organization, Geneva, Switzerland, Policy Brief, 2022.",
  ),
  ref(
    13,
    "N. Agrawal and T. Mehta, \u201CSpring Boot 3 performance benchmarks for healthcare REST APIs under concurrent clinical workloads,\u201D J. Syst. Softw., vol. 198, p. 111601, 2023.",
  ),
  ref(
    14,
    "R. Sundaresan, A. Rao, and M. Krishnan, \u201CLocal storage TTL management patterns for offline-first progressive web applications in field health worker scenarios,\u201D in Proc. ACM CHI Conf. Hum. Factors Comput. Syst., 2023, Paper 342.",
  ),
  ref(
    15,
    "J. Brooke, \u201CSUS: A retrospective,\u201D J. Usability Stud., vol. 8, no. 2, pp. 29\u201340, 2013.",
  ),
  sp(40),
];

// ── APPENDIX CONTENT (single column) ─────────────────────────────────────────
const appendixChildren = [
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 80 },
    children: [
      new TextRun({
        text: "APPENDIX A: EXTENDED SYSTEM DESIGN",
        bold: true,
        size: 26,
        font: "Times New Roman",
        color: DARK_BLUE,
      }),
    ],
  }),
  rule(),
  sp(60),

  subHead("A", "Database Schema Design (Scale-Up Path)"),
  body(
    "While the primary deployment uses browser Local Storage for zero-server-dependency persistence, the Spring Data JPA repository layer is implemented against a full relational schema suitable for PostgreSQL deployment. The schema comprises five core tables: disease_cases (case_id, disease_type, district_code, notification_date, age_group, gender, severity, outcome, created_at); districts (district_code, district_name, zone_code, population, lat, lng); disease_types (disease_code, disease_name, icd_code, category, is_notifiable); alert_rules (rule_id, disease_code, district_scope, threshold_value, alert_type, created_by, is_active); and users (user_id, username, password_hash, role, district_scope, last_login).",
  ),
  body(
    "Foreign key constraints enforce referential integrity between disease_cases and the districts/disease_types tables. Composite indexes on (disease_type, notification_date) and (district_code, notification_date) optimize the most frequent API query patterns. Partial indexes on is_active\u202F=\u202Ftrue in alert_rules accelerate alert evaluation queries executed on every /summary API call.",
  ),
  sp(40),
  tblCap("Table VI: Database Schema \u2014 Core Tables and Key Fields"),
  tableVI(),
  sp(60),

  subHead("B", "React Component Hierarchy"),
  body(
    "The complete React component tree follows a container/presentational pattern. The App root component wraps all children in the HealthDataProvider (Context API). The DashboardLayout component manages navigation and renders one of four page-level components: DiseaseTrackerPage, DemographicsPage, AlertManagementPage, or GeographicPage. Each page composes domain-specific container components (e.g., TrendChartContainer, DataTableContainer) that subscribe to Context state and pass derived data as props to pure presentational components (TrendLineChart, FilteredDataTable, AlertConfigPanel). This separation ensures testability of business logic in container components independently of visual rendering.",
  ),
  sp(40),
  subHead("C", "Spring Boot Application Configuration"),
  body(
    "The Spring Boot application is configured through a layered property hierarchy: application.properties (base configuration), application-dev.properties (H2 database, debug logging, CORS allowing localhost:5173), and application-prod.properties (PostgreSQL datasource, INFO logging, CORS restricted to production frontend origin). Key configuration properties include: spring.jpa.hibernate.ddl-auto=validate (production) / create-drop (dev); spring.cache.type=caffeine with configurable TTL for server-side query result caching; management.endpoints.web.exposure.include=health,metrics,info for Actuator exposure; and jwt.secret and jwt.expiration managed through environment variables for security.",
  ),
  sp(40),
  subHead("D", "API Response Envelope Structure"),
  body(
    "All API responses follow a standardized JSON envelope structure ensuring consistent frontend parsing. The envelope contains:",
  ),
  bul("status \u2014 SUCCESS / ERROR / PARTIAL"),
  bul("data \u2014 the primary payload (array or object)"),
  bul(
    "metadata \u2014 pagination info (page, size, totalElements, totalPages) plus applied filters summary",
  ),
  bul(
    "timestamp \u2014 ISO 8601 server timestamp used by the frontend TTLStorageManager for TTL expiry calculation",
  ),
  bul(
    "errors \u2014 array of error objects with code and message, populated only on error responses",
  ),
  sp(60),

  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 80 },
    children: [
      new TextRun({
        text: "APPENDIX B: USABILITY TEST PROTOCOL",
        bold: true,
        size: 26,
        font: "Times New Roman",
        color: DARK_BLUE,
      }),
    ],
  }),
  rule(),
  sp(60),

  subHead("A", "Participant Demographics"),
  tblCap("Table VII: Usability Test Participant Demographics"),
  tableVII(),
  sp(60),

  subHead("B", "Task Completion Rates"),
  body(
    "Participants were assigned 10 standardized tasks covering all primary dashboard functions. Task completion rates and average completion times were recorded by a test facilitator. Tasks with less than 100% completion or greater than 90 s average completion time were flagged for UX improvement in subsequent iterations.",
  ),
  sp(40),
  tblCap("Table VIII: Usability Test Task Completion Summary"),
  tableVIII(),
  sp(60),

  subHead("C", "SUS Score Analysis and Interpretation"),
  body(
    "The mean SUS score of 82.5/100 (SD: 6.3) across all 20 participants places the dashboard in the Grade B \u2018Excellent\u2019 category per Bangor et al. (2008) adjective ratings [15]. District Health Officers scored the dashboard highest (mean 84.2), attributed to the alignment of the dashboard\u2019s filter-centric workflow with their existing disease surveillance mental models.",
  ),
  body(
    "The two tasks with lowest completion rates \u2014 CSV export (85%) and alert rule modification (85%) \u2014 have been identified as priority improvements for the next development iteration. Planned UX enhancements include a persistent export button in the DataTable toolbar and an inline alert rule editing modal replacing the current navigate-away workflow.",
  ),
  body(
    "Qualitative feedback themes from post-task interviews included strong positive responses to the Trend View\u2019s brush-zoom interaction (\u201CI can instantly see the monsoon spike \u2014 this is exactly what I need for my weekly reports\u201D), the real-time alert banner animations (\u201CThe red flash is impossible to miss \u2014 much better than the email reports we currently use\u201D), and the offline capability (\u201CIf this works without internet in my district office, it would replace three tools we currently juggle\u201D). Negative feedback focused on the initial learning curve for the alert configuration panel and the absence of a guided onboarding tour for first-time users, both identified as roadmap items for the next development sprint.",
  ),
];

// ════════════════════════════════════════════════════════════════════════════
//  ASSEMBLE DOCUMENT SECTIONS
//  Each section entry: { properties, headers, footers, children }
//  We alternate between 2-col and single-col via CONTINUOUS section breaks
//  whenever a full-width table needs to be rendered.
// ════════════════════════════════════════════════════════════════════════════
const doc = new Document({
  numbering: NUMBERING,
  styles: {
    default: { document: { run: { font: "Times New Roman", size: 20 } } },
  },
  sections: [
    // 1. TITLE PAGE — single column
    {
      properties: { page: PAGE, type: SectionType.NEXT_PAGE },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: titleChildren,
    },
    // 2. Body text before TABLE I — two column
    {
      properties: {
        page: PAGE,
        column: { count: 2, space: 720, equalWidth: true },
        type: SectionType.CONTINUOUS,
      },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: bodyCol2_1,
    },
    // 3. TABLE I — single column
    {
      properties: { page: PAGE, type: SectionType.CONTINUOUS },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: tblIChildren,
    },
    // 4. Methodology intro before TABLE II — two column
    {
      properties: {
        page: PAGE,
        column: { count: 2, space: 720, equalWidth: true },
        type: SectionType.CONTINUOUS,
      },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: bodyCol2_2,
    },
    // 5. TABLE II — single column
    {
      properties: { page: PAGE, type: SectionType.CONTINUOUS },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: tblIIChildren,
    },
    // 6. Methodology B–F + Results A — two column
    {
      properties: {
        page: PAGE,
        column: { count: 2, space: 720, equalWidth: true },
        type: SectionType.CONTINUOUS,
      },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: bodyCol2_3,
    },
    // 7. TABLE III — single column
    {
      properties: { page: PAGE, type: SectionType.CONTINUOUS },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: tblIIIChildren,
    },
    // 8. Results B–C — two column
    {
      properties: {
        page: PAGE,
        column: { count: 2, space: 720, equalWidth: true },
        type: SectionType.CONTINUOUS,
      },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: bodyCol2_4,
    },
    // 9. TABLE IV — single column
    {
      properties: { page: PAGE, type: SectionType.CONTINUOUS },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: tblIVChildren,
    },
    // 10. Results D–F — two column
    {
      properties: {
        page: PAGE,
        column: { count: 2, space: 720, equalWidth: true },
        type: SectionType.CONTINUOUS,
      },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: bodyCol2_5,
    },
    // 11. TABLE V — single column
    {
      properties: { page: PAGE, type: SectionType.CONTINUOUS },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: tblVChildren,
    },
    // 12. Results G + Sections VI, VII, Refs — two column
    {
      properties: {
        page: PAGE,
        column: { count: 2, space: 720, equalWidth: true },
        type: SectionType.CONTINUOUS,
      },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: bodyCol2_6,
    },
    // 13. Appendices — single column (tables VI, VII, VIII are all full-width here)
    {
      properties: { page: PAGE, type: SectionType.NEXT_PAGE },
      headers: { default: makeHeader() },
      footers: { default: makeFooter() },
      children: appendixChildren,
    },
  ],
});

Packer.toBuffer(doc)
  .then((buf) => {
    fs.writeFileSync(
      "/mnt/user-data/outputs/PublicHealthDashboard_Report_Final.docx",
      buf,
    );
    console.log("Done ✓");
  })
  .catch((e) => {
    console.error(e);
    process.exit(1);
  });
