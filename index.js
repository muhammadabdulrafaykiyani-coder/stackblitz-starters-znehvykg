const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, LevelFormat, TableOfContents
} = require('docx');
const fs = require('fs');

const BLUE     = "1F3864";
const MBLUE    = "2E75B6";
const LBLUE    = "BDD7EE";
const WHITE    = "FFFFFF";
const DARK     = "1A1A1A";
const GRAY     = "595959";
const ROWALT   = "EBF3FB";

const cb = { style: BorderStyle.SINGLE, size: 4, color: MBLUE };
const tb = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const allB  = { top: cb, bottom: cb, left: cb, right: cb };
const thinB = { top: tb, bottom: tb, left: tb, right: tb };

// ── primitives ──────────────────────────────────────────────────────────────
function run(text, opts = {}) {
  return new TextRun({ text, font: "Calibri", size: opts.size || 22,
    bold: opts.bold, color: opts.color || DARK, italics: opts.italic });
}
function para(children, opts = {}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.JUSTIFIED,
    spacing: { before: opts.before ?? 60, after: opts.after ?? 60, line: 276 },
    border: opts.border,
    numbering: opts.num,
    heading: opts.heading,
    children: Array.isArray(children) ? children : [children],
  });
}
function h1(text) {
  return para([run(text, { size: 32, bold: true, color: BLUE })],
    { heading: HeadingLevel.HEADING_1, before: 280, after: 120, align: AlignmentType.LEFT });
}
function h2(text) {
  return para([run(text, { size: 26, bold: true, color: MBLUE })],
    { heading: HeadingLevel.HEADING_2, before: 200, after: 80, align: AlignmentType.LEFT });
}
function h3(text) {
  return para([run(text, { size: 23, bold: true, color: GRAY })],
    { heading: HeadingLevel.HEADING_3, before: 140, after: 60, align: AlignmentType.LEFT });
}
function body(text) {
  return para([run(text)], { before: 60, after: 60 });
}
function bul(text, ref = "b1") {
  return para([run(text)], { num: { reference: ref, level: 0 }, before: 40, after: 40, align: AlignmentType.LEFT });
}
function sp() { return para([run("")]); }
function pb() { return new Paragraph({ children: [new PageBreak()] }); }

// ── table helpers ────────────────────────────────────────────────────────────
function cell(text, width, { hdr = false, alt = false, center = false, bold = false } = {}) {
  return new TableCell({
    borders: hdr ? allB : thinB,
    width: { size: width, type: WidthType.DXA },
    shading: { fill: hdr ? BLUE : (alt ? ROWALT : WHITE), type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: [para([run(text, { bold: hdr || bold, color: hdr ? WHITE : DARK, size: 21 })],
      { align: center ? AlignmentType.CENTER : AlignmentType.LEFT, before: 0, after: 0 })]
  });
}
function hrow(cols, ws) {
  return new TableRow({ tableHeader: true, children: cols.map((t, i) => cell(t, ws[i], { hdr: true, center: true })) });
}
function drow(cols, ws, alt = false) {
  return new TableRow({ children: cols.map((t, i) => cell(String(t), ws[i], { alt })) });
}
function infoRow(label, value, ws = [2800, 6560], alt = false) {
  return new TableRow({ children: [
    cell(label, ws[0], { alt, bold: true }),
    cell(value,  ws[1], { alt }),
  ]});
}

// ── cover table ─────────────────────────────────────────────────────────────
function coverRow(label, value) {
  return new TableRow({ children: [
    cell(label, 2800, { alt: true, bold: true }),
    cell(value,  5200),
  ]});
}

// ══════════════════════════════════════════════════════════════════════════════
const doc = new Document({
  numbering: {
    config: [
      { reference: "b1", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "b2", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u25E6",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }] },
    ]
  },
  styles: {
    default: { document: { run: { font: "Calibri", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Calibri", color: BLUE },
        paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Calibri", color: MBLUE },
        paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 23, bold: true, font: "Calibri", color: GRAY },
        paragraph: { spacing: { before: 140, after: 60 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: { size: { width: 12240, height: 15840 },
               margin: { top: 1440, right: 1260, bottom: 1440, left: 1260 } }
    },
    headers: {
      default: new Header({ children: [
        para([
          run("Hotel Management System  |  Software Requirements Specification", { size: 18, italic: true, color: GRAY })
        ], { align: AlignmentType.RIGHT, before: 0, after: 0,
             border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: MBLUE, space: 1 } } })
      ]})
    },
    footers: {
      default: new Footer({ children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          border: { top: { style: BorderStyle.SINGLE, size: 6, color: MBLUE, space: 1 } },
          children: [
            run("NUTECH  |  Page ", { size: 18, color: GRAY }),
            new TextRun({ children: [PageNumber.CURRENT], size: 18, color: GRAY, font: "Calibri" }),
            run(" of ", { size: 18, color: GRAY }),
            new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 18, color: GRAY, font: "Calibri" }),
          ]
        })
      ]})
    },
    children: [

      // ═══════════════════════════════════════
      //  COVER PAGE
      // ═══════════════════════════════════════
      sp(), sp(), sp(),
      para([run("National University of Technology (NUTECH)", { size: 44, bold: true, color: BLUE })],
        { align: AlignmentType.CENTER, before: 0, after: 40,
          border: { bottom: { style: BorderStyle.THICK, size: 12, color: BLUE, space: 4 } } }),
      para([run("Islamabad, Pakistan", { size: 22, italic: true, color: MBLUE })],
        { align: AlignmentType.CENTER, before: 40, after: 200 }),

      para([run("SOFTWARE REQUIREMENTS SPECIFICATION", { size: 36, bold: true, color: WHITE })],
        { align: AlignmentType.CENTER, before: 120, after: 120 }), // shading not on para; we wrap in table

      // Use a single-row, single-col table to get background on the title banner
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [ new TableRow({ children: [ new TableCell({
          borders: allB,
          width: { size: 9360, type: WidthType.DXA },
          shading: { fill: BLUE, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 200, right: 200 },
          children: [
            para([run("SOFTWARE REQUIREMENTS SPECIFICATION", { size: 36, bold: true, color: WHITE })],
              { align: AlignmentType.CENTER, before: 0, after: 0 }),
            para([run("Hotel Management System", { size: 44, bold: true, color: LBLUE })],
              { align: AlignmentType.CENTER, before: 80, after: 0 }),
          ]
        }) ]}) ]
      }),

      para([run("Version 1.0   |   May 2025", { size: 22, italic: true, color: GRAY })],
        { align: AlignmentType.CENTER, before: 80, after: 240 }),

      sp(), sp(),

      new Table({
        width: { size: 8000, type: WidthType.DXA },
        columnWidths: [2800, 5200],
        rows: [
          coverRow("Prepared By",    "Malaika Hassan"),
          coverRow("Institution",    "National University of Technology (NUTECH)"),
          coverRow("Department",     "Computer Science"),
          coverRow("Document Type",  "Software Requirements Specification (SRS)"),
          coverRow("Project Title",  "Hotel Management System"),
          coverRow("Version",        "1.0"),
          coverRow("Date",           "May 2025"),
          coverRow("Status",         "Final"),
        ]
      }),
      pb(),

      // ═══════════════════════════════════════
      //  REVISION HISTORY
      // ═══════════════════════════════════════
      h1("Revision History"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1200, 2000, 4560, 1600],
        rows: [
          hrow(["Version", "Date", "Description", "Author"], [1200, 2000, 4560, 1600]),
          drow(["1.0", "May 2025", "Initial SRS — Hotel Management System", "Malaika Hassan"], [1200, 2000, 4560, 1600]),
        ]
      }),
      pb(),

      // ═══════════════════════════════════════
      //  TABLE OF CONTENTS
      // ═══════════════════════════════════════
      h1("Table of Contents"),
      new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-3" }),
      pb(),

      // ═══════════════════════════════════════
      //  1. INTRODUCTION
      // ═══════════════════════════════════════
      h1("1.  Introduction"),
      body("This Software Requirements Specification (SRS) document provides a comprehensive and structured description of the Hotel Management System (HMS). The system is developed by Malaika Hassan as an academic project at the National University of Technology (NUTECH), Islamabad. This document describes all functional and non-functional requirements, system constraints, user characteristics, and interface specifications in accordance with the IEEE Std 830-1998 SRS standard."),

      h2("1.1  Purpose"),
      body("The purpose of this document is to define the complete requirements for the Hotel Management System — a Java-based desktop application intended to automate and digitize the daily operational workflows of a hotel. The SRS serves as the foundational reference for design, development, testing, and future maintenance of the system. It ensures a shared understanding of system behaviour between the developer and academic evaluators."),

      h2("1.2  Document Conventions"),
      bul("Bold text denotes important terms, headings, and key concepts."),
      bul("Italic text is used for document names, system-specific terms, and references."),
      bul("HMS refers to the Hotel Management System throughout this document."),
      bul("Functional requirements are identified with the prefix FR-XXX."),
      bul("Non-functional requirements are identified with the prefix NFR-XXX."),
      bul("Priority levels used: High, Medium, Low."),

      h2("1.3  Intended Audience and Reading Suggestions"),
      body("This document is intended for the following audiences:"),
      bul("Project Supervisor / Faculty Advisor — to evaluate the completeness and correctness of requirements."),
      bul("Developer (Malaika Hassan) — to guide design, coding, and testing activities."),
      bul("Quality Assurance — to derive test cases from stated requirements."),
      bul("Future Maintainers — to understand system behaviour for enhancements."),
      body("All readers should begin with Sections 1 and 2. Developers should focus on Sections 3 and 4; testers on Sections 3 and 5."),

      h2("1.4  Project Scope"),
      body("The Hotel Management System is a standalone Java desktop application designed to automate the core operations of a hotel. The system handles customer registration, room management, reservations, check-in and check-out, billing, employee management, and reporting. It supports two user roles — Administrator and Receptionist — with role-based access controls."),
      body("The system is scoped to a single hotel property. It does not include online booking integration, mobile application support, or multi-branch management in its initial release."),

      h2("1.5  Definitions, Acronyms, and Abbreviations"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 6960],
        rows: [
          hrow(["Term / Acronym", "Definition"], [2400, 6960]),
          drow(["HMS",        "Hotel Management System — the system described in this document"], [2400, 6960], false),
          drow(["SRS",        "Software Requirements Specification — this document"], [2400, 6960], true),
          drow(["NUTECH",     "National University of Technology, Islamabad, Pakistan"], [2400, 6960], false),
          drow(["GUI",        "Graphical User Interface"], [2400, 6960], true),
          drow(["JDBC",       "Java Database Connectivity — API connecting Java to MySQL"], [2400, 6960], false),
          drow(["MySQL",      "Relational database system used for backend data storage"], [2400, 6960], true),
          drow(["Java Swing", "Java GUI toolkit for building the desktop interface"], [2400, 6960], false),
          drow(["DBMS",       "Database Management System"], [2400, 6960], true),
          drow(["FR",         "Functional Requirement"], [2400, 6960], false),
          drow(["NFR",        "Non-Functional Requirement"], [2400, 6960], true),
          drow(["Admin",      "Administrator — superuser with full system access"], [2400, 6960], false),
          drow(["Check-in",   "The process of registering a guest and assigning a room"], [2400, 6960], true),
          drow(["Check-out",  "The process of releasing a guest's room and generating a bill"], [2400, 6960], false),
          drow(["CNIC",       "Computerized National Identity Card (Pakistan)"], [2400, 6960], true),
        ]
      }),

      h2("1.6  References"),
      bul("IEEE Std 830-1998 — IEEE Recommended Practice for Software Requirements Specifications."),
      bul("Java SE 17 Documentation — Oracle Corporation."),
      bul("MySQL 8.0 Reference Manual — Oracle Corporation."),
      bul("Java Swing API Documentation — Oracle Corporation."),
      bul("NUTECH Project Guidelines — Department of Computer Science, 2024–2025."),
      pb(),

      // ═══════════════════════════════════════
      //  2. OVERALL DESCRIPTION
      // ═══════════════════════════════════════
      h1("2.  Overall Description"),

      h2("2.1  Product Perspective"),
      body("The Hotel Management System is a self-contained desktop application that replaces paper-based hotel operations. It is not derived from or dependent on any larger system. The application communicates with a local MySQL database via JDBC. The architectural layers are: (1) Presentation Layer — Java Swing GUI; (2) Business Logic Layer — Java classes; (3) Data Layer — MySQL database."),

      h2("2.2  Product Functions"),
      body("The system provides the following major functions:"),
      bul("User Authentication — secure login with role-based access control."),
      bul("Room Management — add, update, delete, and view rooms with type, floor, price, and status."),
      bul("Customer Management — register and maintain guest records."),
      bul("Reservation Management — create, modify, view, and cancel room reservations."),
      bul("Check-In / Check-Out — process arrivals and departures; update room availability in real time."),
      bul("Billing and Invoice Generation — calculate bills, add extra charges, apply tax, and generate invoices."),
      bul("Employee Management — add, update, and manage hotel staff (admin only)."),
      bul("Dashboard and Reports — display key metrics and generate occupancy and revenue reports."),

      h2("2.3  User Classes and Characteristics"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1800, 2000, 5560],
        rows: [
          hrow(["Role", "Access Level", "Responsibilities"], [1800, 2000, 5560]),
          drow(["Administrator", "Full Access", "Manage rooms, employees, customers, view reports, configure system settings."], [1800, 2000, 5560], false),
          drow(["Receptionist",  "Limited Access", "Handle check-in/check-out, create reservations, manage customer records, generate bills."], [1800, 2000, 5560], true),
        ]
      }),

      h2("2.4  Operating Environment"),
      bul("Operating System: Windows 10 / Windows 11 (64-bit)"),
      bul("Programming Language: Java SE 17 or higher"),
      bul("GUI Framework: Java Swing"),
      bul("Database: MySQL 8.0"),
      bul("Database Connectivity: JDBC (mysql-connector-java-8.x)"),
      bul("IDE: NetBeans IDE / IntelliJ IDEA"),
      bul("Minimum RAM: 4 GB"),
      bul("Minimum Storage: 500 MB free disk space"),
      bul("Display Resolution: 1024 × 768 or higher"),
      bul("Java Runtime Environment (JRE) 17+ must be installed on the host machine."),

      h2("2.5  Design and Implementation Constraints"),
      bul("The application must be developed in Java with the Swing GUI framework."),
      bul("The database must be MySQL; no alternative DBMS is permitted."),
      bul("The system is a desktop application and does not require internet connectivity for core functions."),
      bul("All user passwords must be stored as hashed values in the database."),
      bul("The system interface must be entirely in English."),
      bul("The system must be deployable on Windows without additional frameworks beyond Java and MySQL."),

      h2("2.6  Assumptions and Dependencies"),
      bul("MySQL is installed and properly configured on the host machine before system deployment."),
      bul("Java Runtime Environment (JRE 17+) is installed on all machines running the application."),
      bul("Hotel staff operating the system have basic computer literacy."),
      bul("Room pricing is static and managed by the administrator; dynamic pricing is out of scope."),
      bul("The system assumes a single hotel property; multi-branch operations are not supported."),
      pb(),

      // ═══════════════════════════════════════
      //  3. FUNCTIONAL REQUIREMENTS
      // ═══════════════════════════════════════
      h1("3.  Functional Requirements"),
      body("Each functional requirement is assigned a unique identifier (FR-XXX) and a priority level (High / Medium / Low)."),

      h2("3.1  User Authentication Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-001", "The system shall provide a login screen with username and password fields.", "High", "All"], [1100, 5460, 1400, 1400], false),
          drow(["FR-002", "The system shall authenticate users against stored credentials in the database.", "High", "All"], [1100, 5460, 1400, 1400], true),
          drow(["FR-003", "The system shall display an error message for invalid login credentials.", "High", "All"], [1100, 5460, 1400, 1400], false),
          drow(["FR-004", "The system shall lock an account after 5 consecutive failed login attempts.", "Medium", "All"], [1100, 5460, 1400, 1400], true),
          drow(["FR-005", "The system shall allow the administrator to reset user passwords.", "Medium", "Admin"], [1100, 5460, 1400, 1400], false),
          drow(["FR-006", "The system shall display a role-specific dashboard after successful login.", "High", "All"], [1100, 5460, 1400, 1400], true),
          drow(["FR-007", "The system shall provide a secure logout option accessible from all screens.", "High", "All"], [1100, 5460, 1400, 1400], false),
        ]
      }),

      h2("3.2  Room Management Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-008", "The system shall allow the admin to add new rooms with room number, type, floor, price per night, and status.", "High", "Admin"], [1100, 5460, 1400, 1400], false),
          drow(["FR-009", "The system shall support room types: Single, Double, Suite, Deluxe, and Family Room.", "High", "Admin"], [1100, 5460, 1400, 1400], true),
          drow(["FR-010", "The system shall display all rooms with their current status (Available, Occupied, Under Maintenance).", "High", "All"], [1100, 5460, 1400, 1400], false),
          drow(["FR-011", "The system shall allow the admin to update room details.", "High", "Admin"], [1100, 5460, 1400, 1400], true),
          drow(["FR-012", "The system shall allow the admin to delete rooms that are not currently occupied.", "Medium", "Admin"], [1100, 5460, 1400, 1400], false),
          drow(["FR-013", "The system shall support searching for rooms by type, status, and floor number.", "High", "All"], [1100, 5460, 1400, 1400], true),
          drow(["FR-014", "The system shall update room status automatically upon check-in and check-out.", "High", "System"], [1100, 5460, 1400, 1400], false),
          drow(["FR-015", "The system shall allow marking a room as Under Maintenance with a reason and date.", "Medium", "Admin"], [1100, 5460, 1400, 1400], true),
        ]
      }),

      h2("3.3  Customer Management Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-016", "The system shall allow adding customers with name, CNIC/passport, phone, email, address, and nationality.", "High", "Receptionist"], [1100, 5460, 1400, 1400], false),
          drow(["FR-017", "The system shall validate CNIC format (XXXXX-XXXXXXX-X) during customer registration.", "High", "System"], [1100, 5460, 1400, 1400], true),
          drow(["FR-018", "The system shall display a complete list of all registered customers.", "High", "All"], [1100, 5460, 1400, 1400], false),
          drow(["FR-019", "The system shall allow updating existing customer information.", "Medium", "Receptionist"], [1100, 5460, 1400, 1400], true),
          drow(["FR-020", "The system shall support customer search by name, CNIC, or phone number.", "High", "All"], [1100, 5460, 1400, 1400], false),
          drow(["FR-021", "The system shall display a customer's full booking history upon selection.", "Medium", "All"], [1100, 5460, 1400, 1400], true),
        ]
      }),

      h2("3.4  Reservation Management Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-022", "The system shall allow creating reservations by selecting a customer, room, check-in date, and check-out date.", "High", "Receptionist"], [1100, 5460, 1400, 1400], false),
          drow(["FR-023", "The system shall prevent double-booking of the same room for overlapping dates.", "High", "System"], [1100, 5460, 1400, 1400], true),
          drow(["FR-024", "The system shall automatically generate a unique reservation ID for every booking.", "High", "System"], [1100, 5460, 1400, 1400], false),
          drow(["FR-025", "The system shall display all current and upcoming reservations in a tabular view.", "High", "All"], [1100, 5460, 1400, 1400], true),
          drow(["FR-026", "The system shall allow cancellation of reservations before the check-in date.", "Medium", "Receptionist"], [1100, 5460, 1400, 1400], false),
          drow(["FR-027", "The system shall calculate the expected total cost when a reservation is created.", "High", "System"], [1100, 5460, 1400, 1400], true),
          drow(["FR-028", "The system shall allow modification of reservation dates if the room remains available.", "Medium", "Receptionist"], [1100, 5460, 1400, 1400], false),
        ]
      }),

      h2("3.5  Check-In and Check-Out Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-029", "The system shall process guest check-in by selecting an existing confirmed reservation.", "High", "Receptionist"], [1100, 5460, 1400, 1400], false),
          drow(["FR-030", "Upon check-in, the system shall update the room status to Occupied.", "High", "System"], [1100, 5460, 1400, 1400], true),
          drow(["FR-031", "The system shall support walk-in check-in without a prior reservation.", "Medium", "Receptionist"], [1100, 5460, 1400, 1400], false),
          drow(["FR-032", "The system shall process guest check-out by selecting an active booking.", "High", "Receptionist"], [1100, 5460, 1400, 1400], true),
          drow(["FR-033", "Upon check-out, the system shall update the room status to Available.", "High", "System"], [1100, 5460, 1400, 1400], false),
          drow(["FR-034", "The system shall record the actual check-out date and time.", "High", "System"], [1100, 5460, 1400, 1400], true),
          drow(["FR-035", "The system shall display a summary of all guests currently checked in.", "High", "All"], [1100, 5460, 1400, 1400], false),
        ]
      }),

      h2("3.6  Billing and Invoice Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-036", "The system shall auto-calculate the bill as: (room price/night × nights stayed) + extra charges + tax.", "High", "System"], [1100, 5460, 1400, 1400], false),
          drow(["FR-037", "The system shall allow adding extra charges (room service, laundry, meals) to a guest bill.", "Medium", "Receptionist"], [1100, 5460, 1400, 1400], true),
          drow(["FR-038", "The system shall apply a configurable tax percentage to the total bill amount.", "High", "System"], [1100, 5460, 1400, 1400], false),
          drow(["FR-039", "The system shall generate a detailed printable invoice at the time of checkout.", "High", "Receptionist"], [1100, 5460, 1400, 1400], true),
          drow(["FR-040", "The system shall record the payment method (cash or card) for each transaction.", "Medium", "Receptionist"], [1100, 5460, 1400, 1400], false),
          drow(["FR-041", "The system shall maintain a permanent record of all generated invoices.", "High", "System"], [1100, 5460, 1400, 1400], true),
        ]
      }),

      h2("3.7  Employee Management Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-042", "The system shall allow the admin to add employees with name, designation, phone, salary, and login credentials.", "High", "Admin"], [1100, 5460, 1400, 1400], false),
          drow(["FR-043", "The system shall display a list of all hotel employees.", "High", "Admin"], [1100, 5460, 1400, 1400], true),
          drow(["FR-044", "The system shall allow the admin to update employee records.", "Medium", "Admin"], [1100, 5460, 1400, 1400], false),
          drow(["FR-045", "The system shall allow the admin to delete an employee record.", "Medium", "Admin"], [1100, 5460, 1400, 1400], true),
          drow(["FR-046", "The system shall assign each employee a system role (Admin or Receptionist).", "High", "Admin"], [1100, 5460, 1400, 1400], false),
        ]
      }),

      h2("3.8  Dashboard and Reporting Module"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 5460, 1400, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority", "Role"], [1100, 5460, 1400, 1400]),
          drow(["FR-047", "The dashboard shall display: total rooms, occupied rooms, available rooms, and rooms under maintenance.", "High", "All"], [1100, 5460, 1400, 1400], false),
          drow(["FR-048", "The dashboard shall show the number of active reservations and today's expected arrivals/departures.", "High", "All"], [1100, 5460, 1400, 1400], true),
          drow(["FR-049", "The system shall allow the admin to view total revenue for a selected date range.", "High", "Admin"], [1100, 5460, 1400, 1400], false),
          drow(["FR-050", "The system shall generate an occupancy report showing room usage over a specified period.", "Medium", "Admin"], [1100, 5460, 1400, 1400], true),
          drow(["FR-051", "The system shall display a list of today's pending check-ins and check-outs on the dashboard.", "Medium", "All"], [1100, 5460, 1400, 1400], false),
        ]
      }),
      pb(),

      // ═══════════════════════════════════════
      //  4. NON-FUNCTIONAL REQUIREMENTS
      // ═══════════════════════════════════════
      h1("4.  Non-Functional Requirements"),

      h2("4.1  Performance Requirements"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 6860, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority"], [1100, 6860, 1400]),
          drow(["NFR-001", "The system shall load the login screen within 2 seconds of application launch.", "High"], [1100, 6860, 1400], false),
          drow(["NFR-002", "All database queries shall return results within 3 seconds under normal operating load.", "High"], [1100, 6860, 1400], true),
          drow(["NFR-003", "The system shall handle a database of up to 10,000 customer records without performance degradation.", "Medium"], [1100, 6860, 1400], false),
          drow(["NFR-004", "Invoice generation shall complete within 5 seconds.", "Medium"], [1100, 6860, 1400], true),
        ]
      }),

      h2("4.2  Security Requirements"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 6860, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority"], [1100, 6860, 1400]),
          drow(["NFR-005", "All user passwords shall be stored as hashed values (SHA-256) in the database — never in plain text.", "High"], [1100, 6860, 1400], false),
          drow(["NFR-006", "The system shall enforce role-based access control; receptionists shall not access administrative functions.", "High"], [1100, 6860, 1400], true),
          drow(["NFR-007", "The system shall automatically terminate an inactive user session after 30 minutes.", "Medium"], [1100, 6860, 1400], false),
          drow(["NFR-008", "Password fields shall always display masked characters; no plain-text display is permitted.", "High"], [1100, 6860, 1400], true),
          drow(["NFR-009", "Financial reports and employee salary data shall be accessible only to the administrator.", "High"], [1100, 6860, 1400], false),
        ]
      }),

      h2("4.3  Reliability and Availability"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 6860, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority"], [1100, 6860, 1400]),
          drow(["NFR-010", "The system shall provide meaningful error messages in case of a database connection failure.", "High"], [1100, 6860, 1400], false),
          drow(["NFR-011", "Critical operations (check-in, check-out, billing) shall use database transactions to prevent data loss.", "High"], [1100, 6860, 1400], true),
          drow(["NFR-012", "The system shall catch and handle all exceptions gracefully without crashing.", "High"], [1100, 6860, 1400], false),
          drow(["NFR-013", "The system shall be available during all hotel operating hours without planned downtime.", "High"], [1100, 6860, 1400], true),
        ]
      }),

      h2("4.4  Usability Requirements"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 6860, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority"], [1100, 6860, 1400]),
          drow(["NFR-014", "The user interface shall be intuitive enough for hotel staff to use without formal technical training.", "High"], [1100, 6860, 1400], false),
          drow(["NFR-015", "All input forms shall include clear labels, input validation feedback, and clearly labelled action buttons.", "High"], [1100, 6860, 1400], true),
          drow(["NFR-016", "The system shall use a consistent color scheme and layout across all screens.", "Medium"], [1100, 6860, 1400], false),
          drow(["NFR-017", "Date input fields shall use date-picker controls to minimize data-entry errors.", "Medium"], [1100, 6860, 1400], true),
        ]
      }),

      h2("4.5  Maintainability and Portability"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1100, 6860, 1400],
        rows: [
          hrow(["ID", "Requirement", "Priority"], [1100, 6860, 1400]),
          drow(["NFR-018", "The system shall follow the MVC (Model-View-Controller) architectural pattern.", "Medium"], [1100, 6860, 1400], false),
          drow(["NFR-019", "The codebase shall include inline comments for all major classes and methods.", "Medium"], [1100, 6860, 1400], true),
          drow(["NFR-020", "The system shall be deployable on any Windows machine with Java JRE 17+ and MySQL 8.0 installed.", "High"], [1100, 6860, 1400], false),
        ]
      }),
      pb(),

      // ═══════════════════════════════════════
      //  5. EXTERNAL INTERFACE REQUIREMENTS
      // ═══════════════════════════════════════
      h1("5.  External Interface Requirements"),

      h2("5.1  User Interfaces"),
      body("The system provides a Java Swing GUI consisting of the following major screens:"),
      bul("Login Screen — username/password form with a Login button and error message display area."),
      bul("Dashboard — summary cards showing room availability, active reservations, and today's arrivals/departures."),
      bul("Room Management — tabular list of rooms with Add, Edit, Delete, and Search functionality."),
      bul("Customer Management — registration form and searchable customer list with booking history."),
      bul("Reservation Screen — booking form with date-pickers, room dropdown, customer lookup, and cost preview."),
      bul("Check-In / Check-Out Screen — active reservation list with action buttons to process arrivals and departures."),
      bul("Billing Screen — auto-populated bill with extra charges, tax calculation, and Print Invoice button."),
      bul("Employee Management Screen — staff records table with CRUD controls (admin only)."),
      bul("Reports Screen — date-range selectors with revenue and occupancy summary tables (admin only)."),

      h2("5.2  Hardware Interfaces"),
      body("The system operates on a standard Windows PC or laptop and does not require specialized hardware. If a printer is connected, the system can send invoices to the system default printer via Java's javax.print API."),

      h2("5.3  Software Interfaces"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2200, 2400, 4760],
        rows: [
          hrow(["Component", "Technology", "Description"], [2200, 2400, 4760]),
          drow(["Application Layer",  "Java SE 17 + Swing",            "Desktop GUI providing all user-facing functionality."], [2200, 2400, 4760], false),
          drow(["Database Layer",     "MySQL 8.0",                     "Relational database storing all persistent application data."], [2200, 2400, 4760], true),
          drow(["DB Connectivity",    "JDBC (mysql-connector-java)",   "Java–MySQL bridge for executing SQL queries."], [2200, 2400, 4760], false),
          drow(["Printing",           "Java Print API (javax.print)",  "Sends formatted invoices to the system printer."], [2200, 2400, 4760], true),
        ]
      }),

      h2("5.4  Communication Interfaces"),
      body("The Hotel Management System does not require any network or internet communication interfaces. All data exchange occurs locally between the Java application and the MySQL server on the same machine. No REST APIs, web services, or external network calls are used in the initial release."),
      pb(),

      // ═══════════════════════════════════════
      //  6. SYSTEM MODELS
      // ═══════════════════════════════════════
      h1("6.  System Models"),

      h2("6.1  Use Case Descriptions"),
      body("The following use cases describe the key actor–system interactions:"),

      h3("UC-001: Guest Check-In"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 6960],
        rows: [
          infoRow("Use Case ID",      "UC-001"),
          infoRow("Use Case Name",    "Guest Check-In", [2400, 6960], true),
          infoRow("Actor(s)",         "Receptionist, Administrator"),
          infoRow("Description",      "Allows staff to register a guest's arrival and assign an available room.", [2400, 6960], true),
          infoRow("Preconditions",    "A confirmed reservation exists OR walk-in request is made. A room is available."),
          infoRow("Main Flow",        "1. Staff opens Check-In screen.\n2. Staff selects existing reservation or initiates walk-in.\n3. Staff verifies guest details.\n4. System assigns room and records check-in timestamp.\n5. System updates room status to Occupied.", [2400, 6960], true),
          infoRow("Postconditions",   "Room status = Occupied. Check-in record created."),
          infoRow("Alternate Flow",   "If no reservation exists, staff selects an available room for walk-in guest.", [2400, 6960], true),
        ]
      }),

      sp(),
      h3("UC-002: Guest Check-Out and Invoice Generation"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 6960],
        rows: [
          infoRow("Use Case ID",      "UC-002"),
          infoRow("Use Case Name",    "Guest Check-Out and Invoice Generation", [2400, 6960], true),
          infoRow("Actor(s)",         "Receptionist, Administrator"),
          infoRow("Description",      "Processes a guest's departure and generates a billing invoice.", [2400, 6960], true),
          infoRow("Preconditions",    "Guest is currently checked in."),
          infoRow("Main Flow",        "1. Staff selects guest from active check-ins.\n2. System calculates total bill (nights × rate + extras + tax).\n3. Staff reviews and confirms the bill.\n4. Staff records payment method.\n5. System generates and saves the invoice.\n6. System updates room status to Available.", [2400, 6960], true),
          infoRow("Postconditions",   "Invoice saved. Room available. Guest booking closed."),
          infoRow("Alternate Flow",   "Staff can add extra charges before confirming the final bill.", [2400, 6960], true),
        ]
      }),

      sp(),
      h3("UC-003: Room Reservation"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 6960],
        rows: [
          infoRow("Use Case ID",      "UC-003"),
          infoRow("Use Case Name",    "Room Reservation", [2400, 6960], true),
          infoRow("Actor(s)",         "Receptionist, Administrator"),
          infoRow("Description",      "Creates a future room booking for a registered customer.", [2400, 6960], true),
          infoRow("Preconditions",    "Customer is registered in the system. Selected room is available for the requested dates."),
          infoRow("Main Flow",        "1. Staff opens Reservation screen.\n2. Staff selects customer and room.\n3. Staff enters check-in and check-out dates.\n4. System verifies availability and calculates expected cost.\n5. Staff confirms. System generates Reservation ID.\n6. Room is marked as reserved for the given period.", [2400, 6960], true),
          infoRow("Postconditions",   "Reservation record created with unique ID. Room blocked for selected dates."),
          infoRow("Alternate Flow",   "If room is unavailable, system displays a conflict message and suggests alternatives.", [2400, 6960], true),
        ]
      }),

      sp(),
      h3("UC-004: Admin Manages Employee Records"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 6960],
        rows: [
          infoRow("Use Case ID",      "UC-004"),
          infoRow("Use Case Name",    "Manage Employee Records", [2400, 6960], true),
          infoRow("Actor(s)",         "Administrator"),
          infoRow("Description",      "The administrator adds, updates, or removes hotel staff records.", [2400, 6960], true),
          infoRow("Preconditions",    "Administrator is logged in."),
          infoRow("Main Flow",        "1. Admin navigates to Employee Management.\n2. Admin selects Add / Edit / Delete.\n3. Admin enters or modifies employee details.\n4. System validates and saves changes to the database.", [2400, 6960], true),
          infoRow("Postconditions",   "Employee record is created, updated, or removed in the database."),
          infoRow("Alternate Flow",   "If required fields are missing, the system displays a validation error.", [2400, 6960], true),
        ]
      }),

      h2("6.2  Data Requirements"),
      body("The following are the key entities and their primary attributes stored in the database:"),

      h3("Customer"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 2400, 4160],
        rows: [
          hrow(["Attribute", "Data Type", "Description"], [2800, 2400, 4160]),
          drow(["customer_id",   "INT (PK, Auto)", "Unique customer identifier"], [2800, 2400, 4160], false),
          drow(["full_name",     "VARCHAR(100)",   "Customer's full name"], [2800, 2400, 4160], true),
          drow(["cnic",          "VARCHAR(15)",    "CNIC or passport number"], [2800, 2400, 4160], false),
          drow(["phone",         "VARCHAR(15)",    "Contact phone number"], [2800, 2400, 4160], true),
          drow(["email",         "VARCHAR(100)",   "Email address"], [2800, 2400, 4160], false),
          drow(["nationality",   "VARCHAR(50)",    "Customer's nationality"], [2800, 2400, 4160], true),
          drow(["address",       "TEXT",           "Residential address"], [2800, 2400, 4160], false),
        ]
      }),

      sp(),
      h3("Room"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 2400, 4160],
        rows: [
          hrow(["Attribute", "Data Type", "Description"], [2800, 2400, 4160]),
          drow(["room_id",       "INT (PK, Auto)", "Unique room identifier"], [2800, 2400, 4160], false),
          drow(["room_number",   "VARCHAR(10)",    "Room number (e.g., 101, 202)"], [2800, 2400, 4160], true),
          drow(["room_type",     "VARCHAR(30)",    "Type: Single, Double, Suite, Deluxe, Family"], [2800, 2400, 4160], false),
          drow(["floor",         "INT",            "Floor number"], [2800, 2400, 4160], true),
          drow(["price_per_night","DECIMAL(10,2)", "Nightly rate in PKR"], [2800, 2400, 4160], false),
          drow(["status",        "ENUM",           "Available / Occupied / Under Maintenance"], [2800, 2400, 4160], true),
        ]
      }),

      sp(),
      h3("Reservation"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 2400, 4160],
        rows: [
          hrow(["Attribute", "Data Type", "Description"], [2800, 2400, 4160]),
          drow(["reservation_id", "INT (PK, Auto)", "Unique reservation identifier"], [2800, 2400, 4160], false),
          drow(["customer_id",    "INT (FK)",       "Reference to Customer table"], [2800, 2400, 4160], true),
          drow(["room_id",        "INT (FK)",       "Reference to Room table"], [2800, 2400, 4160], false),
          drow(["checkin_date",   "DATE",           "Planned check-in date"], [2800, 2400, 4160], true),
          drow(["checkout_date",  "DATE",           "Planned check-out date"], [2800, 2400, 4160], false),
          drow(["status",         "ENUM",           "Confirmed / Cancelled / Completed"], [2800, 2400, 4160], true),
          drow(["total_cost",     "DECIMAL(10,2)",  "Estimated total cost at booking"], [2800, 2400, 4160], false),
        ]
      }),
      pb(),

      // ═══════════════════════════════════════
      //  7. APPENDICES
      // ═══════════════════════════════════════
      h1("7.  Appendices"),

      h2("Appendix A — Requirements Traceability Matrix"),
      body("The table below maps each functional requirement to its corresponding module and use case:"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1200, 3200, 2760, 2200],
        rows: [
          hrow(["FR ID", "Description (Summary)", "Module", "Related UC"], [1200, 3200, 2760, 2200]),
          drow(["FR-001–007", "Authentication & Login",       "User Authentication",    "—"],       [1200, 3200, 2760, 2200], false),
          drow(["FR-008–015", "Room CRUD & Status",           "Room Management",        "—"],       [1200, 3200, 2760, 2200], true),
          drow(["FR-016–021", "Customer Records",             "Customer Management",    "UC-003"],  [1200, 3200, 2760, 2200], false),
          drow(["FR-022–028", "Booking & Availability",       "Reservation Management", "UC-003"],  [1200, 3200, 2760, 2200], true),
          drow(["FR-029–035", "Arrivals & Departures",        "Check-In / Check-Out",   "UC-001, UC-002"], [1200, 3200, 2760, 2200], false),
          drow(["FR-036–041", "Bill Calculation & Invoice",   "Billing Module",         "UC-002"],  [1200, 3200, 2760, 2200], true),
          drow(["FR-042–046", "Staff Records",                "Employee Management",    "UC-004"],  [1200, 3200, 2760, 2200], false),
          drow(["FR-047–051", "Dashboard & Reports",          "Reporting Module",       "—"],       [1200, 3200, 2760, 2200], true),
        ]
      }),

      sp(),
      h2("Appendix B — Summary of Non-Functional Requirements"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1200, 3000, 3560, 1600],
        rows: [
          hrow(["NFR ID", "Category", "Description (Summary)", "Priority"], [1200, 3000, 3560, 1600]),
          drow(["NFR-001–004", "Performance",          "Response times: login ≤ 2s, queries ≤ 3s, invoices ≤ 5s.", "High/Medium"],      [1200, 3000, 3560, 1600], false),
          drow(["NFR-005–009", "Security",             "Hashed passwords, RBAC, session timeout, masked fields.", "High"],              [1200, 3000, 3560, 1600], true),
          drow(["NFR-010–013", "Reliability",          "Graceful error handling, DB transactions, no crashes.", "High"],                 [1200, 3000, 3560, 1600], false),
          drow(["NFR-014–017", "Usability",            "Intuitive UI, validation feedback, consistent layout.", "High/Medium"],         [1200, 3000, 3560, 1600], true),
          drow(["NFR-018–020", "Maintainability",      "MVC pattern, code comments, Windows portability.", "Medium/High"],             [1200, 3000, 3560, 1600], false),
        ]
      }),

      sp(),
      h2("Appendix C — Glossary of Additional Terms"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 6960],
        rows: [
          hrow(["Term", "Meaning"], [2400, 6960]),
          drow(["Walk-in",        "A guest who arrives without a prior reservation."], [2400, 6960], false),
          drow(["Occupancy Rate", "The percentage of rooms currently occupied at a given time."], [2400, 6960], true),
          drow(["Tax Rate",       "A configurable percentage applied to the subtotal of a guest bill."], [2400, 6960], false),
          drow(["Invoice",        "A detailed billing document issued to a guest upon checkout."], [2400, 6960], true),
          drow(["RBAC",           "Role-Based Access Control — restricting features by user role."], [2400, 6960], false),
          drow(["Session",        "An active login period for a system user."], [2400, 6960], true),
          drow(["Transaction",    "An atomic database operation that ensures data consistency."], [2400, 6960], false),
        ]
      }),

      sp(), sp(),
      para([
        run("End of Software Requirements Specification Document", { size: 20, italic: true, color: GRAY })
      ], { align: AlignmentType.CENTER, before: 200, after: 0,
           border: { top: { style: BorderStyle.SINGLE, size: 6, color: MBLUE, space: 4 } } }),
      para([
        run("Hotel Management System  |  Malaika Hassan  |  NUTECH  |  Version 1.0  |  May 2025",
          { size: 18, italic: true, color: GRAY })
      ], { align: AlignmentType.CENTER, before: 60, after: 0 }),
    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("/mnt/user-data/outputs/Hotel_Management_System_SRS.docx", buf);
  console.log("Done: Hotel_Management_System_SRS.docx");
}).catch(e => { console.error(e); process.exit(1); });// run `node index.js` in the terminal

console.log(`Hello Node.js v${process.versions.node}!`);
