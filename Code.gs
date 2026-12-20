
/********************************************************
 SMARTLEAD - LEAD MANAGEMENT SYSTEM
 Complete Google Apps Script Project
********************************************************/

const CONFIG = {
  DASHBOARD: "Lead Summary",
  HIGH_VALUE_THRESHOLD: 1000,
  CURRENCY: "USD"
};

// ======================================================
// 1. CUSTOM MENU
// ======================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("SmartLead")
    .addItem("Clean My Leads", "cleanLeads")
    .addItem("Generate Dashboard", "generateDashboard")
    .addSeparator()
    .addItem("Add New Lead", "addNewLead")
    .addToUi();
}

// ======================================================
// 2. CLEAN LEAD DATA
// ======================================================

function cleanLeads() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() === CONFIG.DASHBOARD) {
    ui.alert("Select your original lead data sheet first.");
    return;
  }

  const data = sheet.getDataRange().getValues();

  if (data.length < 2) {
    ui.alert("No lead records found.");
    return;
  }

  const headers = data[0].map(normalizeHeader);

  const columns = {
    name: headers.indexOf("name"),
    email: headers.indexOf("email"),
    phone: headers.indexOf("phone"),
    company: headers.indexOf("company"),
    budget: headers.indexOf("budget")
  };

  if (Object.values(columns).some(i => i === -1)) {
    ui.alert(
      "Required columns: Name, Email, Phone, Company, Budget."
    );
    return;
  }

  const seenEmails = new Set();
  const seenPhones = new Set();

  const output = [[
    "Name",
    "Email",
    "Phone",
    "Company",
    "Budget",
    "Lead Score",
    "Priority"
  ]];

  let duplicates = 0;
  let invalid = 0;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    if (row.every(v => v === "" || v === null)) continue;

    const name = cleanText(row[columns.name]);
    const email = String(row[columns.email] || "")
      .trim().toLowerCase();

    const phone = String(row[columns.phone] || "")
      .replace(/\D/g, "");

    const company = cleanText(row[columns.company]);
    const budget = parseBudget(row[columns.budget]);

    if (!name && !email && !phone && !company) {
      invalid++;
      continue;
    }

    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      invalid++;
      continue;
    }

    const duplicate =
      (email && seenEmails.has(email)) ||
      (phone && seenPhones.has(phone));

    if (duplicate) {
      duplicates++;
      continue;
    }

    if (email) seenEmails.add(email);
    if (phone) seenPhones.add(phone);

    output.push([
      name,
      email,
      phone,
      company,
      budget,
      calculateScore(budget),
      calculatePriority(budget)
    ]);
  }

  const filter = sheet.getFilter();
  if (filter) filter.remove();

  sheet.clear();

  sheet.getRange(1, 1, output.length, 7)
    .setValues(output);

  formatLeadSheet(sheet, output.length - 1);

  generateDashboardForSheet(sheet);

  ui.alert(
    "SMARTLEAD AUTOMATION COMPLETED!\n\n" +
    "Original records: " + (data.length - 1) +
    "\nUnique leads: " + (output.length - 1) +
    "\nDuplicates removed: " + duplicates +
    "\nInvalid records skipped: " + invalid +
    "\n\nDashboard updated successfully."
  );
}

// ======================================================
// 3. DATA CLEANING AND SCORING
// ======================================================

function normalizeHeader(value) {
  return String(value)
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function cleanText(value) {
  return String(value || "")
    .trim()
    .replace(/\s+/g, " ")
    .replace(/\b[a-z]/g, c => c.toUpperCase());
}

function parseBudget(value) {
  if (typeof value === "number") return value;

  const cleaned = String(value || "")
    .replace(/,/g, "")
    .replace(/[^0-9.-]/g, "");

  return Number(cleaned) || 0;
}

function calculateScore(budget) {
  if (budget >= 5000) return 100;
  if (budget >= 2500) return 80;
  if (budget >= 1000) return 60;
  if (budget >= 500) return 40;
  return 20;
}

function calculatePriority(budget) {
  if (budget >= CONFIG.HIGH_VALUE_THRESHOLD) return "HIGH";
  if (budget >= 500) return "MEDIUM";
  return "LOW";
}

// ======================================================
// 4. PROFESSIONAL LEAD SHEET FORMATTING
// ======================================================

function formatLeadSheet(sheet, count) {
  sheet.setFrozenRows(1);

  sheet.getRange("A1:G1")
    .setBackground("#172554")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  if (count > 0) {
    sheet.getRange(2, 5, count, 1)
      .setNumberFormat('"$"#,##0.00');

    sheet.getRange(2, 6, count, 1)
      .setNumberFormat("0");

    sheet.getRange(2, 1, count, 6)
      .setBackground("#F8FAFC");

    const priorities = sheet.getRange(2, 7, count, 1)
      .getValues();

    const colors = priorities.map(row => {
      if (row[0] === "HIGH") return ["#D1FAE5"];
      if (row[0] === "MEDIUM") return ["#FEF3C7"];
      return ["#FEE2E2"];
    });

    sheet.getRange(2, 7, count, 1)
      .setBackgrounds(colors);

    sheet.getRange(1, 1, count + 1, 7)
      .createFilter();
  }

  sheet.getDataRange()
    .setFontFamily("Arial")
    .setVerticalAlignment("middle");

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 210);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 180);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 110);
  sheet.setColumnWidth(7, 110);
}

// ======================================================
// 5. ADD NEW LEAD THROUGH CUSTOM MENU
// ======================================================

function addNewLead() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() === CONFIG.DASHBOARD) {
    ui.alert("Open your original lead data sheet first.");
    return;
  }

  const fields = [
    "Client Name",
    "Email Address",
    "Phone Number",
    "Company Name",
    "Budget in USD"
  ];

  const values = [];

  for (const field of fields) {
    const response = ui.prompt(
      "SmartLead - New Lead",
      "Enter " + field + ":",
      ui.ButtonSet.OK_CANCEL
    );

    if (response.getSelectedButton() !== ui.Button.OK) {
      ui.alert("Lead entry cancelled.");
      return;
    }

    values.push(response.getResponseText().trim());
  }

  const name = cleanText(values[0]);
  const email = values[1].toLowerCase();
  const phone = values[2].replace(/\D/g, "");
  const company = cleanText(values[3]);

  if (!name || !email || !values[4]) {
    ui.alert("Name, email and budget are required.");
    return;
  }

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    ui.alert("Enter a valid email address.");
    return;
  }

  const budget = Number(values[4].replace(/,/g, ""));

  if (!Number.isFinite(budget) || budget < 0) {
    ui.alert("Enter a valid non-negative budget.");
    return;
  }

  const data = sheet.getDataRange().getValues();

  if (data.length < 1) {
    ui.alert("Lead sheet is empty.");
    return;
  }

  const headers = data[0].map(normalizeHeader);

  const emailCol = headers.indexOf("email");
  const phoneCol = headers.indexOf("phone");

  if (emailCol === -1 || phoneCol === -1) {
    ui.alert("Email and Phone columns are required.");
    return;
  }

  const duplicate = data.slice(1).some(row => {
    const oldEmail = String(row[emailCol] || "")
      .trim().toLowerCase();

    const oldPhone = String(row[phoneCol] || "")
      .replace(/\D/g, "");

    return oldEmail === email ||
      (phone && oldPhone === phone);
  });

  if (duplicate) {
    ui.alert("Duplicate lead detected. Not added.");
    return;
  }

  // Append the new record.
  sheet.appendRow([
    name,
    email,
    phone,
    company,
    budget
  ]);

  // Reprocess data and refresh dashboard.
  cleanLeads();
}

// ======================================================
// 6. GENERATE DASHBOARD
// ======================================================

function generateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = ss.getActiveSheet();

  if (source.getName() === CONFIG.DASHBOARD) {
    SpreadsheetApp.getUi().alert(
      "Select the original lead data sheet first."
    );
    return;
  }

  generateDashboardForSheet(source);

  ss.setActiveSheet(
    ss.getSheetByName(CONFIG.DASHBOARD)
  );

  SpreadsheetApp.getUi().alert(
    "SmartLead Dashboard generated successfully!"
  );
}

// ======================================================
// 7. DASHBOARD CALCULATIONS AND DESIGN
// ======================================================

function generateDashboardForSheet(source) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = source.getDataRange().getValues();

  if (data.length < 2) {
    throw new Error("No lead records found.");
  }

  const headers = data[0].map(normalizeHeader);

  const budgetCol = headers.indexOf("budget");
  const priorityCol = headers.indexOf("priority");

  if (budgetCol === -1 || priorityCol === -1) {
    throw new Error(
      "Budget and Priority columns are missing."
    );
  }

  const records = data.slice(1).filter(row =>
    row.some(v => v !== "" && v !== null)
  );

  const total = records.length;

  const high = records.filter(
    r => r[priorityCol] === "HIGH"
  ).length;

  const medium = records.filter(
    r => r[priorityCol] === "MEDIUM"
  ).length;

  const low = records.filter(
    r => r[priorityCol] === "LOW"
  ).length;

  const totalBudget = records.reduce(
    (sum, row) => sum + parseBudget(row[budgetCol]),
    0
  );

  let dashboard = ss.getSheetByName(CONFIG.DASHBOARD);

  if (!dashboard) {
    dashboard = ss.insertSheet(CONFIG.DASHBOARD);
  }

  // Remove previous charts.
  dashboard.getCharts().forEach(chart => {
    dashboard.removeChart(chart);
  });

  // Remove old merged cells safely.
  dashboard.getDataRange()
    .getMergedRanges()
    .forEach(range => range.breakApart());

  dashboard.clear();

  const summary = [
    ["SMARTLEAD DASHBOARD", ""],
    ["PERFORMANCE METRIC", "RESULT"],
    ["Total Leads", total],
    ["High Priority Leads", high],
    ["Medium Priority Leads", medium],
    ["Low Priority Leads", low],
    ["Total Pipeline Budget", totalBudget],
    ["High Priority Percentage", total ? high / total : 0],
    ["", ""],
    ["LEAD PRIORITY", "COUNT"],
    ["High", high],
    ["Medium", medium],
    ["Low", low]
  ];

  dashboard.getRange(1, 1, summary.length, 2)
    .setValues(summary);

  // Title formatting.
  dashboard.getRange("A1:B1")
    .merge()
    .setBackground("#172554")
    .setFontColor("#FFFFFF")
    .setFontSize(18)
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  // Headers.
  dashboard.getRange("A2:B2")
    .setBackground("#DBEAFE")
    .setFontWeight("bold");

  dashboard.getRange("A10:B10")
    .setBackground("#DBEAFE")
    .setFontWeight("bold");

  // Metrics.
  dashboard.getRange("A3:B8")
    .setBackground("#F8FAFC");

  dashboard.getRange("B7")
    .setNumberFormat('"$"#,##0.00');

  dashboard.getRange("B8")
    .setNumberFormat("0.0%");

  // Priority table.
  dashboard.getRange("A11:B13")
    .setBackground("#F8FAFC");

  dashboard.getRange("A1:B13")
    .setVerticalAlignment("middle")
    .setFontFamily("Arial");

  dashboard.setColumnWidth(1, 240);
  dashboard.setColumnWidth(2, 180);
  dashboard.setFrozenRows(2);

  // Priority chart with matching colours.
  const chart = dashboard.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(dashboard.getRange("A10:B13"))
    .setPosition(2, 4, 0, 0)
    .setOption("title", "Lead Priority Distribution")
    .setOption("pieHole", 0.55)
    .setOption("slices", {
      0: { color: "#16A34A" },
      1: { color: "#EAB308" },
      2: { color: "#EF4444" }
    })
    .setOption("width", 550)
    .setOption("height", 350)
    .build();

  dashboard.insertChart(chart);
}
