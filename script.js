bash

cat << 'EOF' > /home/claude/build_report.js
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageBreak, VerticalAlign, PageNumber, Header, Footer,
  TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

// ── COLORS ──────────────────────────────────────────────
const C = {
  primary:   "1A3C6B",   // deep navy
  accent:    "2E7D52",   // green
  amber:     "C8842A",   // warm amber
  light:     "EAF0F8",   // very light blue
  lightGreen:"E8F5EE",
  lightAmber:"FFF3E0",
  gray:      "F5F5F5",
  darkText:  "1A1A2E",
  midGray:   "666666",
  white:     "FFFFFF",
};

// ── BORDERS ─────────────────────────────────────────────
const border = (color="CCCCCC", size=4) => ({ style: BorderStyle.SINGLE, size, color });
const allBorders = (c="CCCCCC",s=4) => ({ top:border(c,s), bottom:border(c,s), left:border(c,s), right:border(c,s) });
const noBorder = () => ({ style: BorderStyle.NONE, size: 0, color: "FFFFFF" });
const noBorders = () => ({ top:noBorder(), bottom:noBorder(), left:noBorder(), right:noBorder() });

// ── TEXT HELPERS ────────────────────────────────────────
const run = (text, opts={}) => new TextRun({
  text, font:"Arial",
  size: opts.size||22,
  bold: opts.bold||false,
  italics: opts.italic||false,
  color: opts.color||C.darkText,
  ...opts
});

const para = (children, opts={}) => new Paragraph({
  children: Array.isArray(children) ? children : [children],
  alignment: opts.align||AlignmentType.LEFT,
  spacing: { before: opts.before||0, after: opts.after||160, line: opts.line||276 },
  indent: opts.indent ? { left: opts.indent } : undefined,
  ...opts
});

const heading1 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text, font:"Arial", size:32, bold:true, color:C.white })],
  spacing: { before:360, after:200 },
  shading: { fill: C.primary, type: ShadingType.CLEAR },
  indent: { left: 200, right: 200 },
});

const heading2 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  children: [new TextRun({ text, font:"Arial", size:26, bold:true, color:C.primary })],
  spacing: { before:300, after:160 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: C.primary, space:2 } },
});

const heading3 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  children: [new TextRun({ text, font:"Arial", size:22, bold:true, color:C.accent })],
  spacing: { before:220, after:120 },
});

const spacer = (size=120) => new Paragraph({ children:[new TextRun("")], spacing:{before:0,after:size} });

// ── CELL HELPERS ─────────────────────────────────────────
const cell = (children, opts={}) => new TableCell({
  children: Array.isArray(children) ? children : [children],
  width: opts.width ? { size: opts.width, type: WidthType.DXA } : undefined,
  shading: opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
  borders: opts.borders || allBorders(),
  margins: { top:80, bottom:80, left:140, right:140 },
  verticalAlign: opts.vAlign || VerticalAlign.TOP,
  columnSpan: opts.span,
});

const hCell = (text, w, fill=C.primary) => cell(
  para(run(text, {bold:true, color:C.white, size:20})),
  { width:w, fill, borders: allBorders(C.primary,4) }
);
const dCell = (text, w, fill=C.white) => cell(
  para(run(text, {size:20})),
  { width:w, fill }
);
const dCell2 = (runs, w, fill=C.white) => cell(
  para(Array.isArray(runs)?runs:[runs]),
  { width:w, fill }
);

// ── BULLET HELPER ────────────────────────────────────────
const bullet = (text) => new Paragraph({
  numbering: { reference:"bullets", level:0 },
  children: [run(text, {size:20})],
  spacing: { before:40, after:80 },
});

// ════════════════════════════════════════════════════════
// CONTENT
// ════════════════════════════════════════════════════════

const children = [];

// ── COVER PAGE ──────────────────────────────────────────
children.push(
  spacer(1200),
  para([
    run("ប្រព័ន្ធព័ត៌មានវិទ្យា", {size:24, color:C.midGray}),
  ], {align:AlignmentType.CENTER, after:80}),
  para([
    run("System Analysis Report", {size:52, bold:true, color:C.primary}),
  ], {align:AlignmentType.CENTER, after:120}),
  para([
    run("Student Attendance Management System", {size:30, italic:true, color:C.accent}),
  ], {align:AlignmentType.CENTER, after:600}),

  new Table({
    width: { size:6000, type:WidthType.DXA },
    rows: [
      new TableRow({ children:[
        new TableCell({
          children:[
            para(run("Project 2  |  System Analysis", {size:22, color:C.white, bold:true}), {align:AlignmentType.CENTER, after:60}),
            para(run("ការគ្រប់គ្រងវត្តមានសិស្សសាលា", {size:20, color:"D4E8FF"}), {align:AlignmentType.CENTER}),
          ],
          shading:{ fill:C.primary, type:ShadingType.CLEAR },
          borders: noBorders(),
          margins:{top:200,bottom:200,left:300,right:300},
          width:{size:6000,type:WidthType.DXA},
        })
      ]}),
    ],
    alignment: AlignmentType.CENTER,
  }),

  spacer(800),
  para(run("Prepared by: Student Group  |  Academic Year 2024–2025", {size:20, color:C.midGray}), {align:AlignmentType.CENTER}),
  new Paragraph({ children:[new PageBreak()], spacing:{before:0,after:0} }),
);

// ── PAGE 2: TABLE OF CONTENTS (manual) ──────────────────
children.push(
  heading1("📋  Table of Contents"),
  spacer(80),
);
const tocItems = [
  ["1.", "Process Flow", "3"],
  ["2.", "Data Modeling — Entity Relationship Diagram", "5"],
  ["3.", "Information System Architecture (N-Tier)", "8"],
  ["4.", "Interface Design", "10"],
];
for (const [num, title, pg] of tocItems) {
  children.push(
    para([
      run(`${num}  ${title}`, {size:22, bold:true, color:C.primary}),
      new TextRun({ text:`\t${pg}`, font:"Arial", size:22, color:C.midGray }),
    ], {
      tabStops:[{type:TabStopType.RIGHT, position:8000, leader:3}],
      before:80, after:120,
    })
  );
}
children.push(
  new Paragraph({ children:[new PageBreak()], spacing:{before:0,after:0} }),
);

// ════════════════════════════════════════════════════════
// SECTION 1 — PROCESS FLOW
// ════════════════════════════════════════════════════════
children.push(
  heading1("1.  Process Flow — ដំណើរការស្រង់វត្តមាន"),
  spacer(60),
  para(run("ដំណើរការស្រង់វត្តមានចាប់ផ្តើមពីពេលដែលសិស្សឈានជើងចូលក្នុងបរិវេណសាលា ឬបន្ទប់រៀន។ ប្រព័ន្ធត្រូវកំណត់អត្តសញ្ញាណ ចុះឈ្មោះ និងធ្វើបច្ចុប្បន្នភាពទិន្នន័យភ្លាមៗ ហើយជូនដំណឹងដល់ភាគីពាក់ព័ន្ធ។", {size:21}), {after:200}),

  heading2("1.1  Overview of the Attendance Process"),
  para(run("The attendance process is triggered when a student enters a classroom or the school premises. The system identifies the student via biometric scan, card, or mobile check-in, records the timestamp, and updates the attendance database in real time.", {size:21}), {after:160}),

  heading3("1.2  Step-by-Step Process Flow"),
);

// Process flow table
const steps = [
  ["1", "Student Arrives", "Student enters school premises or specific classroom.", C.light, C.primary],
  ["2", "Identity Capture", "System captures student identity: RFID card, fingerprint, face scan, or QR code.", C.white, C.primary],
  ["3", "Identity Verification", "System queries the database to verify the student's enrolled identity and schedule.", C.light, C.primary],
  ["4", "Schedule Check", "System cross-checks the current time and course schedule for the student.", C.white, C.primary],
  ["5", "Status Classification", "Attendance status is assigned: Present / Late / Absent / Excused.", C.light, C.primary],
  ["6", "Data Recording", "Timestamp and status are written to the attendance database.", C.white, C.primary],
  ["7", "Notification Dispatch", "If absent or late, the system sends an automated notification to parents/guardian.", C.light, C.primary],
  ["8", "Report Generation", "Teacher / admin can export daily, weekly, or monthly attendance reports.", C.white, C.primary],
];
children.push(
  new Table({
    width:{ size:9026, type:WidthType.DXA },
    columnWidths:[700,2000,4626,900,800],
    rows:[
      new TableRow({ tableHeader:true, children:[
        hCell("Step",700), hCell("Process Name",2000), hCell("Description",4626), hCell("Actor",900), hCell("Output",800),
      ]}),
      ...steps.map(([s,name,desc,fill]) =>
        new TableRow({ children:[
          cell(para(run(s,{bold:true,size:20,color:C.primary,align:AlignmentType.CENTER}),{align:AlignmentType.CENTER}),{width:700,fill:C.light}),
          cell(para(run(name,{bold:true,size:20})),{width:2000,fill}),
          cell(para(run(desc,{size:19})),{width:4626,fill}),
          cell(para(run(s<="4"?"System / Student":"System",{size:18,color:C.midGray})),{width:900,fill}),
          cell(para(run("Record",{size:18,color:C.midGray})),{width:800,fill}),
        ]})
      ),
    ],
  }),
  spacer(200),

  heading3("1.3  Attendance Status Definitions"),
  new Table({
    width:{size:9026,type:WidthType.DXA},
    columnWidths:[1800,2000,5226],
    rows:[
      new TableRow({ tableHeader:true, children:[ hCell("Status",1800), hCell("Khmer Term",2000), hCell("Criteria",5226) ]}),
      ...([
        ["Present","វត្តមាន","Student checks in within the allowed window before the class starts.","E8F5EE"],
        ["Late","មកយឺត","Student checks in after the allowed window but before 50% of class time.","FFF8E1"],
        ["Absent","អវត្តមាន","No check-in recorded for the session.","FDECEA"],
        ["Excused","មានការអនុញ្ញាត","Absence pre-approved by teacher or admin with supporting reason.","E3F2FD"],
      ].map(([s,k,c,f]) =>
        new TableRow({ children:[
          dCell(s,1800,f),
          dCell(k,2000,f),
          dCell(c,5226,f),
        ]})
      )),
    ],
  }),
  spacer(200),

  heading3("1.4  Decision Points in the Flow"),
  bullet("Is the student enrolled in the current course? → Yes: proceed | No: flag as unregistered"),
  bullet("Is the check-in time within the grace period? → Yes: Present | No: Late or Absent"),
  bullet("Is an excuse form submitted? → Yes: Excused | No: Unexcused Absent"),
  bullet("Is the absence count above the threshold? → Yes: alert sent to advisor and parent"),
  spacer(100),
  new Paragraph({ children:[new PageBreak()], spacing:{before:0,after:0} }),
);

// ════════════════════════════════════════════════════════
// SECTION 2 — DATA MODELING
// ════════════════════════════════════════════════════════
children.push(
  heading1("2.  Data Modeling — Entity Relationship Diagram"),
  spacer(60),
  para(run("ម៉ូដែលទិន្នន័យចាប់យកទំនាក់ទំនងរវាងបុគ្គល (People) ពេលវេលា (Time) និងរចនាសម្ព័ន្ធសិក្សា (Academic Structure)។ ការធ្វើ Normalization ត្រូវបំពេញដល់ 3NF ដើម្បីជៀសវាងការស្ទួននៃទិន្នន័យ។", {size:21}), {after:200}),

  heading2("2.1  Core Entities and Attributes"),
);

const entities = [
  {name:"STUDENT", color:C.light, borderColor:C.primary, attrs:[
    "StudentID (PK) — Unique identifier",
    "FullName — Full name in Khmer / Latin",
    "DateOfBirth — Date of birth",
    "Gender — Gender",
    "ContactPhone — Phone number",
    "ParentEmail — Parent / guardian email",
    "EnrollmentDate — Date of first enrollment",
    "ProgramID (FK) — Link to academic program",
    "PhotoURL — Student photo for facial recognition",
  ]},
  {name:"TEACHER", color:"E8F5EE", borderColor:C.accent, attrs:[
    "TeacherID (PK) — Unique identifier",
    "FullName — Teacher full name",
    "DepartmentID (FK) — Assigned department",
    "Email — Institutional email",
    "Phone — Contact number",
  ]},
  {name:"COURSE", color:"FFF8E1", borderColor:C.amber, attrs:[
    "CourseID (PK) — Unique course code",
    "CourseName — Course title (Khmer + English)",
    "Credits — Number of academic credits",
    "ProgramID (FK) — Owning program",
    "DepartmentID (FK) — Owning department",
  ]},
  {name:"CLASS_SESSION", color:C.light, borderColor:C.primary, attrs:[
    "SessionID (PK) — Unique session ID",
    "CourseID (FK) — Link to course",
    "TeacherID (FK) — Instructor for session",
    "RoomID (FK) — Classroom location",
    "StartTime — Scheduled start date/time",
    "EndTime — Scheduled end date/time",
    "SessionType — Lecture / Lab / Tutorial",
  ]},
  {name:"ATTENDANCE_RECORD", color:"FDECEA", borderColor:"C0392B", attrs:[
    "RecordID (PK) — Unique record ID",
    "StudentID (FK) — Student who checked in",
    "SessionID (FK) — Session being attended",
    "CheckInTime — Actual timestamp of check-in",
    "CheckInMethod — RFID / Biometric / QR / Manual",
    "Status — Present / Late / Absent / Excused",
    "Notes — Optional remarks",
  ]},
  {name:"EXCUSE_REQUEST", color:"E3F2FD", borderColor:"1565C0", attrs:[
    "ExcuseID (PK) — Unique excuse ID",
    "StudentID (FK) — Requesting student",
    "SessionID (FK) — Session to be excused",
    "Reason — Text reason",
    "DocumentURL — Supporting file (if any)",
    "SubmittedAt — Submission timestamp",
    "ApprovedBy (FK) — TeacherID who approved",
    "Status — Pending / Approved / Rejected",
  ]},
  {name:"ROOM", color:C.gray, borderColor:C.midGray, attrs:[
    "RoomID (PK) — Room identifier",
    "RoomName — Room name / number",
    "Building — Building name",
    "Capacity — Maximum student capacity",
    "HasScanner — Boolean: scanner installed?",
  ]},
  {name:"PROGRAM", color:"E8F5EE", borderColor:C.accent, attrs:[
    "ProgramID (PK) — Program identifier",
    "ProgramName — e.g. Computer Science",
    "DepartmentID (FK) — Owning department",
    "DurationYears — Program length",
  ]},
];

for (const e of entities) {
  children.push(
    new Table({
      width:{size:9026,type:WidthType.DXA},
      columnWidths:[2400,6626],
      rows:[
        new TableRow({ tableHeader:true, children:[
          new TableCell({
            children:[para(run(e.name,{bold:true,size:21,color:C.white}))],
            shading:{fill:e.borderColor,type:ShadingType.CLEAR},
            borders: allBorders(e.borderColor,6),
            margins:{top:80,bottom:80,left:160,right:160},
            columnSpan:2,
            width:{size:9026,type:WidthType.DXA},
          }),
        ]}),
        ...e.attrs.map((a,i) => new TableRow({ children:[
          dCell(a.split("—")[0].trim(), 2400, i%2===0?e.color:C.white),
          dCell((a.split("—")[1]||"").trim(), 6626, i%2===0?e.color:C.white),
        ]})),
      ],
    }),
    spacer(160),
  );
}

children.push(
  heading2("2.2  Relationships Summary"),
  new Table({
    width:{size:9026,type:WidthType.DXA},
    columnWidths:[2400,2000,1600,3026],
    rows:[
      new TableRow({ tableHeader:true, children:[
        hCell("Entity A",2400), hCell("Relationship",2000), hCell("Entity B",1600), hCell("Cardinality",3026),
      ]}),
      ...([
        ["STUDENT","enrolls in","PROGRAM","Many students → One program"],
        ["TEACHER","teaches","CLASS_SESSION","One teacher → Many sessions"],
        ["COURSE","has","CLASS_SESSION","One course → Many sessions"],
        ["STUDENT","has attendance in","CLASS_SESSION","Many-to-Many (via ATTENDANCE_RECORD)"],
        ["STUDENT","submits","EXCUSE_REQUEST","One student → Many excuses"],
        ["TEACHER","approves","EXCUSE_REQUEST","One teacher → Many approvals"],
        ["CLASS_SESSION","held in","ROOM","Many sessions → One room"],
        ["COURSE","belongs to","PROGRAM","Many courses → One program"],
      ].map(([a,r,b,c],i) =>
        new TableRow({ children:[
          dCell(a,2400,i%2===0?C.light:C.white),
          dCell2([run(r,{size:19,italic:true,color:C.accent})],2000,i%2===0?C.light:C.white),
          dCell(b,1600,i%2===0?C.light:C.white),
          dCell(c,3026,i%2===0?C.light:C.white),
        ]})
      )),
    ],
  }),
  spacer(100),
  new Paragraph({ children:[new PageBreak()], spacing:{before:0,after:0} }),
);

// ════════════════════════════════════════════════════════
// SECTION 3 — IS ARCHITECTURE
// ════════════════════════════════════════════════════════
children.push(
  heading1("3.  Information System Architecture — N-Tier"),
  spacer(60),
  para(run("ប្រព័ន្ធស្រង់វត្តមានដើរតាម N-Tier Architecture ដែលបំបែកការទទួលខុសត្រូវជាស្រទាប់ (Layers) ច្បាស់លាស់ ដើម្បីធានានូវ Scalability, Maintainability, និង Security ។", {size:21}), {after:200}),
  heading2("3.1  Architecture Layers"),
);

const tiers = [
  {
    tier:"Tier 1 — Presentation Layer", fill:C.light, color:C.primary,
    components:["Web Browser (React / Vue.js SPA)", "Mobile App (Flutter / React Native)", "Teacher Tablet Interface", "Admin Web Dashboard"],
    role:"Handles all user interaction, rendering of UI, and sends API requests to the Application Layer.",
    tech:"React.js, Flutter, Tailwind CSS, PWA",
  },
  {
    tier:"Tier 2 — Application Layer (API)", fill:"E8F5EE", color:C.accent,
    components:["REST API / GraphQL Server", "Attendance Service", "Notification Service", "Report Generation Service", "Authentication & Authorization (JWT / OAuth2)"],
    role:"Contains all business logic: attendance processing, schedule validation, excuse handling, report aggregation.",
    tech:"Node.js / Laravel / Spring Boot, JWT, Redis (caching)",
  },
  {
    tier:"Tier 3 — Data Access Layer", fill:"FFF8E1", color:C.amber,
    components:["ORM / Repository Pattern", "Database Connection Pool", "Cache Layer (Redis)", "Data Validation & Sanitization"],
    role:"Abstracts database operations from business logic. Handles connection pooling, query optimization, and data integrity.",
    tech:"Sequelize / Eloquent / Hibernate, Prisma",
  },
  {
    tier:"Tier 4 — Database Layer", fill:C.gray, color:C.midGray,
    components:["Primary Relational Database (PostgreSQL / MySQL)", "Read Replica for Reports", "Backup & Recovery System", "Audit Log Database"],
    role:"Persistent storage of all system data. Supports ACID transactions, indexing for performance, and automated backups.",
    tech:"PostgreSQL 15, pgAudit, pg_backup",
  },
  {
    tier:"Tier 5 — Hardware / IoT Layer", fill:"FDECEA", color:"C0392B",
    components:["RFID Scanner Devices", "Fingerprint Biometric Sensors", "QR Code Readers", "Face Recognition Camera", "Network Switch / LAN"],
    role:"Physical devices that capture student identity data and transmit to the Application Layer via secure APIs.",
    tech:"ESP32 / Raspberry Pi, MQTT protocol, TLS/SSL",
  },
];

for (const t of tiers) {
  children.push(
    new Table({
      width:{size:9026,type:WidthType.DXA},
      columnWidths:[9026],
      rows:[
        new TableRow({ children:[
          new TableCell({
            children:[para(run(t.tier,{bold:true,size:22,color:C.white}))],
            shading:{fill:t.color,type:ShadingType.CLEAR},
            borders: allBorders(t.color,4),
            margins:{top:100,bottom:100,left:200,right:200},
            width:{size:9026,type:WidthType.DXA},
          }),
        ]}),
        new TableRow({ children:[
          new TableCell({
            children:[
              para([run("Role: ",{bold:true,size:20}), run(t.role,{size:20})], {after:80}),
              para([run("Technologies: ",{bold:true,size:20,color:t.color}), run(t.tech,{size:20,italic:true})], {after:80}),
              para(run("Key Components:",{bold:true,size:20}), {after:60}),
              ...t.components.map(c => new Paragraph({
                numbering:{reference:"bullets",level:0},
                children:[run(c,{size:19})],
                spacing:{before:20,after:40},
              })),
            ],
            shading:{fill:t.fill,type:ShadingType.CLEAR},
            borders: allBorders(t.color,4),
            margins:{top:120,bottom:120,left:200,right:200},
            width:{size:9026,type:WidthType.DXA},
          }),
        ]}),
      ],
    }),
    spacer(140),
  );
}

children.push(
  heading2("3.2  Cross-Cutting Concerns"),
  new Table({
    width:{size:9026,type:WidthType.DXA},
    columnWidths:[2600,6426],
    rows:[
      new TableRow({tableHeader:true, children:[hCell("Concern",2600), hCell("Implementation",6426)]}),
      ...([
        ["Security","TLS/HTTPS on all channels, JWT tokens with refresh, role-based access control (RBAC), input sanitization to prevent SQL injection and XSS.","E8F5EE"],
        ["Logging & Audit","All check-in events, login attempts, and data changes logged to an immutable audit table with user, timestamp, and action.","FFF8E1"],
        ["Scalability","Horizontal scaling of the API layer via Docker containers and load balancer. Database read replicas for reporting queries.","E3F2FD"],
        ["Offline Mode","Mobile app caches offline check-ins locally (SQLite) and syncs when connectivity is restored (conflict resolution strategy).","FDECEA"],
        ["Data Privacy","Student biometric data stored as hashed/encrypted templates, not raw images. Compliant with applicable data protection laws.","E8F5EE"],
      ].map(([c,d,f],i) =>
        new TableRow({ children:[
          dCell(c,2600,i%2===0?C.light:C.white),
          dCell(d,6426,i%2===0?C.light:C.white),
        ]})
      )),
    ],
  }),
  spacer(100),
  new Paragraph({ children:[new PageBreak()], spacing:{before:0,after:0} }),
);

// ════════════════════════════════════════════════════════
// SECTION 4 — INTERFACE DESIGN
// ════════════════════════════════════════════════════════
children.push(
  heading1("4.  Interface Design — ការរចនាចំណុចប្រទាក់"),
  spacer(60),
  para(run("ចំណុចប្រទាក់ (UI) ត្រូវបានរចនាឡើងដើម្បីភាពរហ័ស ភាពច្បាស់លាស់ និងការប្រើប្រាស់ប្រកបដោយប្រសិទ្ធភាព ក្នុងបរិស្ថានដែលមមាញឹក។ គោលការណ៍ UX Heuristics (Nielsen) ត្រូវបានអនុវត្ត។", {size:21}), {after:200}),

  heading2("4.1  Design Principles Applied"),
  new Table({
    width:{size:9026,type:WidthType.DXA},
    columnWidths:[2400,1600,5026],
    rows:[
      new TableRow({tableHeader:true, children:[hCell("Principle",2400), hCell("Source",1600), hCell("Application in This System",5026)]}),
      ...([
        ["Visibility of System Status","Nielsen #1","Real-time feedback after every check-in: green ✓ (Present) / yellow ⚠ (Late) / red ✗ (Absent). No silent failures.","E8F5EE"],
        ["Match Between System and World","Nielsen #2","Status labels displayed in Khmer alongside English. Icons reinforce text meaning (📅 schedule, 👤 student, ✅ present).","FFF8E1"],
        ["Error Prevention","Nielsen #5","Form inputs validated before submission. Date pickers replace manual date entry. QR codes with built-in checksum.","E3F2FD"],
        ["Recognition Over Recall","Nielsen #6","Dashboard shows today's class list immediately. Student photo displayed on check-in confirmation to prevent false positives.","FDECEA"],
        ["Aesthetic & Minimal Design","Nielsen #8","Mobile check-in view shows only 3 critical elements: Student Name, Class, Status. No unnecessary decoration on high-frequency screens.","E8F5EE"],
        ["Accessibility","WCAG 2.1","Minimum contrast ratio 4.5:1, touch targets ≥ 44px, screen reader labels on all interactive elements, bilingual labels.","FFF8E1"],
      ].map(([p,s,d,f],i) =>
        new TableRow({ children:[
          dCell(p,2400,i%2===0?C.light:C.white),
          dCell2([run(s,{size:18,color:C.primary,bold:true})],1600,i%2===0?C.light:C.white),
          dCell(d,5026,i%2===0?C.light:C.white),
        ]})
      )),
    ],
  }),
  spacer(200),

  heading2("4.2  User Interfaces by Role"),
);

const screens = [
  {
    role:"Student — Mobile Check-In Screen",
    color:C.primary, fill:C.light,
    elements:[
      "QR Code scanner view (full-screen camera feed)",
      "Alternative: manual 6-digit PIN entry",
      "Instant confirmation card: Name + Course + Time + Status (color-coded)",
      "Push notification to parent on Late / Absent",
      "Attendance history tab: calendar view showing present/absent days",
    ],
    ux:"Optimized for speed: check-in completed in < 5 seconds. Large tap targets. Works offline with sync.",
  },
  {
    role:"Teacher — Session Management Screen",
    color:C.accent, fill:"E8F5EE",
    elements:[
      "Today's session list with quick Launch button",
      "Live class roster: real-time student check-in status grid",
      "Manual override: mark student as Present / Late / Excused",
      "Bulk actions: mark entire class after deadline",
      "Export attendance PDF / CSV for current session",
    ],
    ux:"Designed for desktop/tablet. Supports keyboard shortcuts. Sortable columns. One-click report generation.",
  },
  {
    role:"Admin — Dashboard & Reports Screen",
    color:C.amber, fill:"FFF8E1",
    elements:[
      "KPI summary cards: total students, attendance rate %, absent today",
      "Department-level attendance heat map (weekly/monthly)",
      "Student detail view with attendance timeline",
      "Excuse request approval queue",
      "Configurable alert thresholds (e.g., 3 unexcused absences triggers advisor notification)",
      "System health: scanner device status, last sync time",
    ],
    ux:"Data-heavy but organized by tabs. Charts rendered for quick insight. Drilldown from summary to individual record.",
  },
  {
    role:"Parent — Notification & Portal",
    color:"1565C0", fill:"E3F2FD",
    elements:[
      "SMS / Email notifications on each absence or late check-in",
      "Simple web portal: monthly attendance summary for their child",
      "View excuse request status",
      "Contact homeroom teacher (direct message link)",
    ],
    ux:"Read-only, minimal interface. Designed for non-technical users. Mobile-first, minimal navigation.",
  },
];

for (const s of screens) {
  children.push(
    new Table({
      width:{size:9026,type:WidthType.DXA},
      columnWidths:[9026],
      rows:[
        new TableRow({ children:[
          new TableCell({
            children:[para(run(s.role,{bold:true,size:22,color:C.white}))],
            shading:{fill:s.color,type:ShadingType.CLEAR},
            borders: allBorders(s.color,4),
            margins:{top:100,bottom:100,left:200,right:200},
            width:{size:9026,type:WidthType.DXA},
          }),
        ]}),
        new TableRow({ children:[
          new TableCell({
            children:[
              para([run("UX Note: ",{bold:true,size:20,color:s.color}), run(s.ux,{size:20,italic:true})], {after:100}),
              para(run("Key Screen Elements:",{bold:true,size:20}),{after:60}),
              ...s.elements.map(e => new Paragraph({
                numbering:{reference:"bullets",level:0},
                children:[run(e,{size:19})],
                spacing:{before:20,after:40},
              })),
            ],
            shading:{fill:s.fill,type:ShadingType.CLEAR},
            borders: allBorders(s.color,4),
            margins:{top:120,bottom:120,left:200,right:200},
            width:{size:9026,type:WidthType.DXA},
          }),
        ]}),
      ],
    }),
    spacer(140),
  );
}

children.push(
  heading2("4.3  Wireframe Layout Descriptions"),
  heading3("Mobile Check-In (Student)"),
  new Table({
    width:{size:9026,type:WidthType.DXA},
    columnWidths:[3000,6026],
    rows:[
      ...([
        ["Top Bar (64px)", "App logo left | Current time right | Notification bell"],
        ["Hero Zone (40%)", "Camera viewfinder for QR scan OR large PIN pad"],
        ["Status Card (100px)", "Animated: green/yellow/red card showing check-in result"],
        ["Bottom Nav (56px)", "Home | History | Excuse | Profile — 4 tab icons"],
      ].map(([z,d],i) =>
        new TableRow({ children:[
          dCell(z,3000,i%2===0?C.light:C.white),
          dCell(d,6026,i%2===0?C.light:C.white),
        ]})
      )),
    ],
  }),
  spacer(120),
  heading3("Admin Dashboard (Desktop)"),
  new Table({
    width:{size:9026,type:WidthType.DXA},
    columnWidths:[3000,6026],
    rows:[
      ...([
        ["Left Sidebar (220px)", "Navigation menu: Dashboard, Students, Courses, Reports, Settings"],
        ["Top Header (60px)", "Page title | Search bar | Notification icon | Admin avatar"],
        ["KPI Row (120px)", "4 metric cards: Today Present %, Absent Count, Late Count, Open Excuses"],
        ["Main Content Area", "Tabs: Attendance Table | Heat Map Chart | Excuse Queue"],
        ["Right Panel (280px, optional)", "Quick actions: Export, Add Manual Record, Send Alert"],
      ].map(([z,d],i) =>
        new TableRow({ children:[
          dCell(z,3000,i%2===0?C.light:C.white),
          dCell(d,6026,i%2===0?C.light:C.white),
        ]})
      )),
    ],
  }),
  spacer(200),

  heading2("4.4  Color & Typography System"),
  new Table({
    width:{size:9026,type:WidthType.DXA},
    columnWidths:[2000,2200,4826],
    rows:[
      new TableRow({tableHeader:true, children:[hCell("Element",2000), hCell("Value",2200), hCell("Usage",4826)]}),
      ...([
        ["Primary Color","#1A3C6B (Navy)","Navigation, headers, primary buttons — conveys trust, authority"],
        ["Success / Present","#2E7D52 (Green)","Present status, confirmations, positive actions"],
        ["Warning / Late","#F9A825 (Amber)","Late status, low attendance alerts, pending states"],
        ["Danger / Absent","#C0392B (Red)","Absent status, critical alerts, delete actions"],
        ["Background","#F5F7FA (Off-white)","Page background — reduces eye strain in long sessions"],
        ["Primary Font","Inter / DM Sans 400/500/600","Body text — optimized for screen legibility at small sizes"],
        ["Display Font","Khmer OS Siemreap + Inter","Headings — bilingual support Khmer + Latin"],
        ["Base Font Size","16px (mobile), 14px (dense tables)","Accessible minimum per WCAG 2.1 AA"],
      ].map(([e,v,u],i) =>
        new TableRow({ children:[
          dCell(e,2000,i%2===0?C.light:C.white),
          dCell2([run(v,{size:19,color:C.primary,bold:true})],2200,i%2===0?C.light:C.white),
          dCell(u,4826,i%2===0?C.light:C.white),
        ]})
      )),
    ],
  }),
  spacer(200),
);

// ── FOOTER NOTE ─────────────────────────────────────────
children.push(
  new Paragraph({
    children:[run("━".repeat(60),{size:16,color:"DDDDDD"})],
    spacing:{before:400,after:120},
    alignment:AlignmentType.CENTER,
  }),
  para([
    run("System Analysis — Student Attendance Management System  |  Project 2  |  ",{size:18,color:C.midGray}),
    run("Academic Year 2024–2025",{size:18,color:C.primary,bold:true}),
  ], {align:AlignmentType.CENTER, after:60}),
  para(run("All diagrams, entity descriptions, and interface specifications contained in this document are original work prepared for academic submission.", {size:16, color:"AAAAAA", italic:true}), {align:AlignmentType.CENTER}),
);

// ════════════════════════════════════════════════════════
// BUILD DOCUMENT
// ════════════════════════════════════════════════════════
const doc = new Document({
  creator: "Student — System Analysis Project 2",
  title: "System Analysis: Student Attendance Management System",
  description: "Process Flow, Data Modeling, IS Architecture, Interface Design",
  styles: {
    default: {
      document: { run: { font:"Arial", size:22, color:C.darkText } },
    },
    paragraphStyles: [
      { id:"Heading1", name:"Heading 1", basedOn:"Normal", next:"Normal", quickFormat:true,
        run:{ size:32, bold:true, font:"Arial", color:C.white },
        paragraph:{ spacing:{before:400,after:200}, outlineLevel:0 }},
      { id:"Heading2", name:"Heading 2", basedOn:"Normal", next:"Normal", quickFormat:true,
        run:{ size:26, bold:true, font:"Arial", color:C.primary },
        paragraph:{ spacing:{before:300,after:160}, outlineLevel:1 }},
      { id:"Heading3", name:"Heading 3", basedOn:"Normal", next:"Normal", quickFormat:true,
        run:{ size:22, bold:true, font:"Arial", color:C.accent },
        paragraph:{ spacing:{before:200,after:100}, outlineLevel:2 }},
    ],
  },
  numbering: {
    config: [{
      reference:"bullets",
      levels:[{ level:0, format:LevelFormat.BULLET, text:"•", alignment:AlignmentType.LEFT,
        style:{ paragraph:{ indent:{left:440, hanging:220} } } }],
    }],
  },
  sections: [{
    properties: {
      page: {
        size: { width:11906, height:16838 },
        margin: { top:1080, right:1080, bottom:1080, left:1080 },
      },
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          children: [
            new TextRun({ text:"System Analysis  |  Student Attendance Management System", font:"Arial", size:16, color:"999999" }),
            new TextRun({ children:[new PageNumber()], font:"Arial", size:16, color:"999999" }),
          ],
          alignment: AlignmentType.RIGHT,
          border: { bottom:{ style:BorderStyle.SINGLE, size:4, color:"DDDDDD", space:4 } },
          spacing:{ after:100 },
        })],
      }),
    },
    children,
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync('/home/claude/system_analysis_attendance.docx', buf);
  console.log('OK');
}).catch(e => { console.error(e); process.exit(1); });
EOF
node /home/claude/build_report.js
Output

/home/claude/build_report.js:741
            new TextRun({ children:[new PageNumber()], font:"Arial", size:16, color:"999999" }),
                                    ^

TypeError: PageNumber is not a constructor
    at Object.<anonymous> (/home/claude/build_report.js:741:37)
    at Module._compile (node:internal/modules/cjs/loader:1705:14)
    at Object..js (node:internal/modules/cjs/loader:1838:10)
    at Module.load (node:internal/modules/cjs/loader:1441:32)
    at Function._load (node:internal/modules/cjs/loader:1263:12)
    at TracingChannel.traceSync (node:diagnostics_channel:328:14)
    at wrapModuleLoad (node:internal/modules/cjs/loader:237:24)
    at Function.executeUserEntryPoint [as runMain] (node:internal/modules/run_main:171:5)
    at node:internal/main/run_main_module:36:49

Node.js v22.22.2
