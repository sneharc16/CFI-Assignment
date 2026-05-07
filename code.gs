// ============================================================
// CFI HIRING TRACKER — FINAL FIXED VERSION
// ============================================================

const SHEET_NAME     = "Candidates";
const ARCHIVE_SHEET  = "Archive";
const TEMPLATE_SHEET = "Email Templates";
const SENDER_NAME    = "Team Crashfree India";

// ── MENU ─────────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🚀 CFI Hiring")
    .addItem("1. Setup Dropdown & Colors",  "setupDropdown")
    .addItem("2. Setup Email Templates",    "setupEmailTemplates")
    .addItem("3. Create Application Form",  "createApplicationForm")
    .addItem("4. Build Dashboard",          "buildDashboard")
    .addItem("5. Setup All Triggers",       "setupTriggers")
    .addSeparator()
    .addItem("▶ Test Email Directly",       "testEmailDirectly")
    .addItem("▶ Test Stale Alert",          "staleCandidateAlert")
    .addItem("▶ Test Daily Summary",        "dailyPipelineSummary")
    .addToUi();
}

// ── SETUP TRIGGERS ────────────────────────────────────────────
// THIS is the function that was broken — onStatusChange was never being created
function setupTriggers() {
  // Wipe every existing trigger first
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Installable onEdit — the ONLY way to send email on dropdown change
  ScriptApp.newTrigger("onStatusChange")
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  // 2. Form submit
  ScriptApp.newTrigger("onFormSubmit")
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();

  // 3. Daily stale alert — 9 AM
  ScriptApp.newTrigger("staleCandidateAlert")
    .timeBased().everyDays(1).atHour(9).create();

  // 4. Daily summary — 8 AM
  ScriptApp.newTrigger("dailyPipelineSummary")
    .timeBased().everyDays(1).atHour(8).create();

  SpreadsheetApp.getUi().alert(
    "✅ All 4 triggers created!\n\n" +
    "1. onStatusChange — On edit\n" +
    "2. onFormSubmit — On form submit\n" +
    "3. staleCandidateAlert — Daily 9 AM\n" +
    "4. dailyPipelineSummary — Daily 8 AM"
  );
}

function onStatusChange(e) {
  try {
    const sheet = e.range.getSheet();
    if (sheet.getName() !== SHEET_NAME) return;
    if (e.range.getColumn() !== 7) return; // Column G only

    const row = e.range.getRow();
    if (row < 2) return; // Skip header

    // 🔑 KEY FIX: Read directly from cell, not e.value
    const newStatus = sheet.getRange(row, 7).getValue();
    
    Logger.log(`Row ${row}: Status = "${newStatus}"`);

    if (!newStatus || newStatus.toString().trim() === "") {
      Logger.log("Empty status - skipping");
      return;
    }

    // Read full row
    const rowData = sheet.getRange(row, 1, 1, 9).getValues()[0];
    const name = rowData[1];
    const email = rowData[2];
    const role = rowData[4];

    if (!email || email.toString().trim() === "") {
      Logger.log("No email - skipping");
      return;
    }

    // Update timestamp
    sheet.getRange(row, 9).setValue(new Date());

    // Send email
    sendStatusEmail(email.toString(), name.toString(), role.toString(), newStatus.toString());

    // Archive if rejected
    if (newStatus.toString().trim() === "Rejected") {
      Utilities.sleep(500);
      archiveCandidate(sheet, row);
    }

  } catch (err) {
    Logger.log("ERROR: " + err.message);
    Logger.log("Stack: " + err.stack);
  }
}

// ── GET TEMPLATE ─────────────────────────────────────────────
function getTemplate(status) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TEMPLATE_SHEET);

  if (!sheet) {
    Logger.log("Email Templates sheet missing");
    return null;
  }

  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const cellStatus = data[i][0].toString().trim();
    if (cellStatus === status.trim()) {
      Logger.log("Template found for: " + status);
      return { subject: data[i][1], body: data[i][2] };
    }
  }

  Logger.log("No template found for: [" + status + "]");
  return null;
}

// ── SEND EMAIL ────────────────────────────────────────────────
function sendStatusEmail(email, name, role, status) {
  if (!email || !status) return;

  const template = getTemplate(status);
  if (!template) {
    Logger.log("Template missing for status: " + status);
    return;
  }

  const firstName = name ? name.split(" ")[0] : "there";

  const subject = template.subject
    .replace(/{{name}}/g, name)
    .replace(/{{role}}/g, role);

  const body = template.body
    .replace(/{{name}}/g, firstName)
    .replace(/{{role}}/g, role);

  try {
    MailApp.sendEmail({
      to:       email,
      subject:  subject,
      htmlBody: body,
      name:     SENDER_NAME
    });
    Logger.log("✅ Email sent to " + email + " for status: " + status);
  } catch (err) {
    Logger.log("❌ Email failed: " + err.message);
  }
}

// ── FORM SUBMIT ───────────────────────────────────────────────
function onFormSubmit(e) {
  try {
    const ss              = SpreadsheetApp.getActiveSpreadsheet();
    const candidatesSheet = ss.getSheetByName(SHEET_NAME);

    Logger.log("Form submitted");

    const formSheet = ss.getSheets().find(s => s.getName().startsWith("Form Responses"));
    if (!formSheet) { Logger.log("No Form Responses sheet"); return; }

    const lastRow = formSheet.getLastRow();
    if (lastRow < 2) return;

    const headers = formSheet.getRange(1, 1, 1, formSheet.getLastColumn()).getValues()[0];
    const rowData = formSheet.getRange(lastRow, 1, 1, formSheet.getLastColumn()).getValues()[0];

    Logger.log("Headers: " + JSON.stringify(headers));
    Logger.log("Data: "    + JSON.stringify(rowData));

    const getValue = (keyword) => {
      const idx = headers.findIndex(h =>
        h.toString().toLowerCase().includes(keyword.toLowerCase())
      );
      return idx !== -1 ? rowData[idx].toString().trim() : "";
    };

    const name   = getValue("name");
    const email  = getValue("email");
    const phone  = getValue("phone");
    const role   = getValue("role");
    const resume = getValue("resume") || getValue("portfolio") || getValue("link");

    Logger.log(`Parsed → Name:${name} Email:${email} Role:${role}`);

    if (!email) { Logger.log("No email — aborting"); return; }

    candidatesSheet.appendRow([
      new Date(), name, email, phone, role,
      resume, "Applied", new Date(), new Date()
    ]);

    Logger.log("Row added to Candidates for: " + name);

    sendStatusEmail(email, name, role, "Applied");

  } catch (err) {
    Logger.log("onFormSubmit error: " + err.message);
  }
}

// ── ARCHIVE CANDIDATE ─────────────────────────────────────────
// Removed Utilities.sleep — was causing 5-7 min execution time
function archiveCandidate(sheet, row) {
  try {
    const ss      = SpreadsheetApp.getActiveSpreadsheet();
    let archive   = ss.getSheetByName(ARCHIVE_SHEET);
    if (!archive) archive = ss.insertSheet(ARCHIVE_SHEET);

    // Add headers if archive is empty
    if (archive.getLastRow() === 0) {
      const headers = sheet.getRange(1, 1, 1, 9).getValues();
      archive.getRange(1, 1, 1, 9).setValues(headers)
        .setBackground("#3949AB")
        .setFontColor("white")
        .setFontWeight("bold");
    }

    // Copy row then delete
    const rowData = sheet.getRange(row, 1, 1, 9).getValues();
    archive.appendRow(rowData[0]);
    sheet.deleteRow(row);

    Logger.log("Archived row " + row);
  } catch (err) {
    Logger.log("archiveCandidate error: " + err.message);
  }
}

function staleCandidateAlert() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    
    if (!sheet) return;
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const today = new Date();
    const stale = [];

    data.forEach((row, index) => {
      const actualRow = index + 2;
      const status = row[6]; // Column G
      const lastUpdated = row[8]; // Column I

      // Only check Shortlisted
      if (status !== "Shortlisted") return;

      // 🔑 KEY FIX: Better date validation
      if (!lastUpdated || !(lastUpdated instanceof Date)) {
        Logger.log(`Row ${actualRow}: Invalid date`);
        return;
      }

      const days = Math.floor((today - lastUpdated) / 86400000);

      if (days >= 5) {
        stale.push({ 
          name: row[1] || "Unknown", 
          email: row[2] || "No email", 
          days, 
          row: actualRow 
        });
      }
    });

    if (stale.length === 0) return;

    // Send email
    const owner = Session.getActiveUser().getEmail();
    const rows = stale.map(c =>
      `<tr>
        <td style="padding:8px;border:1px solid #ddd">${c.name}</td>
        <td style="padding:8px;border:1px solid #ddd">${c.email}</td>
        <td style="padding:8px;border:1px solid #ddd;color:#B71C1C">${c.days} days</td>
      </tr>`
    ).join("");

    MailApp.sendEmail({
      to: owner,
      subject: `⚠️ CFI: ${stale.length} Stale Candidates`,
      htmlBody: `
        <h2 style="color:#3949AB">Stale Candidate Alert</h2>
        <table style="border-collapse:collapse">
          <tr style="background:#3949AB;color:white">
            <th style="padding:8px">Name</th>
            <th style="padding:8px">Email</th>
            <th style="padding:8px">Days</th>
          </tr>${rows}
        </table>
        <p><a href="${ss.getUrl()}">Open Tracker</a></p>`
    });

  } catch (err) {
    Logger.log("ERROR: " + err.message);
  }
}

// ── DAILY SUMMARY ─────────────────────────────────────────────
function dailyPipelineSummary() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data  = sheet.getLastRow() > 1
    ? sheet.getRange(2, 7, sheet.getLastRow() - 1, 1).getValues().flat()
    : [];

  const counts = { "Applied":0, "Shortlisted":0, "Interview Scheduled":0, "Offer Made":0, "Rejected":0 };
  data.forEach(s => { if (s in counts) counts[s]++; });
  const total = Object.values(counts).reduce((a, b) => a + b, 0);

  MailApp.sendEmail({
    to: Session.getActiveUser().getEmail(),
    subject: `📊 CFI Daily Summary – ${new Date().toDateString()}`,
    htmlBody: `
      <h2 style="color:#3949AB">Daily Hiring Pipeline</h2>
      <table border="1" cellpadding="8" style="border-collapse:collapse;font-family:Arial">
        <tr style="background:#3949AB;color:white"><th>Status</th><th>Count</th></tr>
        <tr><td>📥 Applied</td><td>${counts["Applied"]}</td></tr>
        <tr><td>⭐ Shortlisted</td><td>${counts["Shortlisted"]}</td></tr>
        <tr><td>📅 Interview Scheduled</td><td>${counts["Interview Scheduled"]}</td></tr>
        <tr><td>🎉 Offer Made</td><td>${counts["Offer Made"]}</td></tr>
        <tr><td>❌ Rejected</td><td>${counts["Rejected"]}</td></tr>
        <tr style="font-weight:bold;background:#E8EAF6"><td>Total</td><td>${total}</td></tr>
      </table>
      <p><a href="${ss.getUrl()}">Open Tracker</a></p>`
  });
}

// ── SETUP DROPDOWN ────────────────────────────────────────────
function setupDropdown() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  const range = sheet.getRange(2, 7, 300, 1);

  range.setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(
        ["Applied","Shortlisted","Rejected","Interview Scheduled","Offer Made"], true)
      .setAllowInvalid(false).build()
  );

  sheet.clearConditionalFormatRules();

  const colors = {
    "Applied":             ["#E3F2FD","#1565C0"],
    "Shortlisted":         ["#FFF9C4","#F57F17"],
    "Rejected":            ["#FFEBEE","#B71C1C"],
    "Interview Scheduled": ["#E8F5E9","#2E7D32"],
    "Offer Made":          ["#F3E5F5","#6A1B9A"],
  };

  const rules = Object.entries(colors).map(([status, [bg, fg]]) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(status)
      .setBackground(bg).setFontColor(fg).setBold(true)
      .setRanges([range]).build()
  );
  sheet.setConditionalFormatRules(rules);
  SpreadsheetApp.getUi().alert("✅ Dropdown ready!");
}

// ── SETUP EMAIL TEMPLATES ─────────────────────────────────────
function setupEmailTemplates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TEMPLATE_SHEET);
  if (!sheet) sheet = ss.insertSheet(TEMPLATE_SHEET);
  sheet.clear();
  sheet.clearFormats();

  sheet.getRange(1, 1, 1, 3).setValues([["Status","Subject","Email Body (HTML allowed)"]])
    .setBackground("#3949AB").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(12);

  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 320);
  sheet.setColumnWidth(3, 600);

  const templates = [
    ["Applied",
     "✅ Application Received – {{role}} | Crashfree India",
     "<p>Hi {{name}},</p><p>Thank you for applying for the <strong>{{role}}</strong> role at <strong>Crashfree India</strong>. We have received your application and will be in touch shortly.</p><p>Warm regards,<br/><strong>Team Crashfree India</strong></p>"],
    ["Shortlisted",
     "🎉 You've been Shortlisted – {{role}} | Crashfree India",
     "<p>Hi {{name}},</p><p>Great news! You have been <strong>shortlisted</strong> for the <strong>{{role}}</strong> role at Crashfree India. We will reach out shortly with next steps.</p><p>Warm regards,<br/><strong>Team Crashfree India</strong></p>"],
    ["Rejected",
     "Update on Your Application – {{role}} | Crashfree India",
     "<p>Hi {{name}},</p><p>Thank you for applying for the <strong>{{role}}</strong> role. After careful consideration, we will not be moving forward with your application at this time. We wish you all the best.</p><p>Warm regards,<br/><strong>Team Crashfree India</strong></p>"],
    ["Interview Scheduled",
     "📅 Interview Invitation – {{role}} | Crashfree India",
     "<p>Hi {{name}},</p><p>We are excited to invite you for an <strong>interview</strong> for the <strong>{{role}}</strong> role. We will share the date, time and format shortly. Please reply to confirm your availability.</p><p>Warm regards,<br/><strong>Team Crashfree India</strong></p>"],
    ["Offer Made",
     "🚀 Offer Letter – {{role}} | Crashfree India",
     "<p>Hi {{name}},</p><p>Congratulations! We are thrilled to extend an <strong>offer</strong> for the <strong>{{role}}</strong> role. Your formal offer letter will follow shortly. Welcome aboard!</p><p>Warm regards,<br/><strong>Team Crashfree India</strong></p>"]
  ];

  templates.forEach((row, i) => {
    const r = sheet.getRange(i + 2, 1, 1, 3);
    r.setValues([row]).setWrap(true).setVerticalAlignment("top");
    r.setBackground(i % 2 === 0 ? "#F5F5F5" : "#FFFFFF");
    sheet.setRowHeight(i + 2, 100);
  });

  sheet.setFrozenRows(1);
  SpreadsheetApp.getUi().alert("✅ Email Templates populated!");
}

// ── TEST EMAIL DIRECTLY ───────────────────────────────────────
function testEmailDirectly() {
  Logger.log("--- START TEST ---");

  Logger.log("Step 1: Raw MailApp test");
  try {
    MailApp.sendEmail({
      to: "src718523@gmail.com",
      subject: "CFI Test Email",
      body: "Raw MailApp works."
    });
    Logger.log("✅ Step 1 passed");
  } catch (err) {
    Logger.log("❌ Step 1 failed: " + err.message);
    return;
  }

  Logger.log("Step 2: getTemplate for Rejected");
  const t = getTemplate("Rejected");
  if (!t) {
    Logger.log("❌ Step 2 failed — no template found");
    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(TEMPLATE_SHEET);
    if (sheet) Logger.log("Sheet contents: " + JSON.stringify(sheet.getDataRange().getValues()));
    return;
  }
  Logger.log("✅ Step 2 passed: " + t.subject);

  Logger.log("Step 3: sendStatusEmail for Rejected");
  sendStatusEmail("src718523@gmail.com", "Ashi", "Founder's Office Intern", "Rejected");
  Logger.log("✅ Step 3 complete — check inbox");
  Logger.log("--- END TEST ---");
}

// ── CREATE FORM ───────────────────────────────────────────────
function createApplicationForm() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const form = FormApp.create("Crashfree India – Internship Application");

  form.setDescription("Apply for an internship at Crashfree India.");
  form.addTextItem().setTitle("Full Name").setRequired(true);
  form.addTextItem().setTitle("Email Address").setRequired(true);
  form.addTextItem().setTitle("Phone Number").setRequired(true);
  form.addListItem().setTitle("Role Applying For")
    .setChoiceValues(["Founder's Office Intern","Content Intern","Research Intern","Operations Intern"])
    .setRequired(true);
  form.addTextItem().setTitle("Resume / Portfolio Link (Google Drive or LinkedIn)").setRequired(true);
  form.addParagraphTextItem().setTitle("Why do you want to work at Crashfree India?").setRequired(true);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  const dash = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard");
  dash.getRange("C1").setValue(form.getPublishedUrl());

  SpreadsheetApp.getUi().alert("✅ Form created!\n\n" + form.getPublishedUrl());
}

// ── BUILD DASHBOARD ───────────────────────────────────────────
function buildDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dash = ss.getSheetByName("Dashboard");
  if (!dash) dash = ss.insertSheet("Dashboard");
  dash.clear();
  dash.clearFormats();

  dash.setColumnWidth(1,30); dash.setColumnWidth(2,220);
  dash.setColumnWidth(3,130); dash.setColumnWidth(4,130);
  dash.setColumnWidth(5,130); dash.setColumnWidth(6,130);

  dash.getRange("B1:F1").merge()
    .setValue("🚀 CRASHFREE INDIA — HIRING DASHBOARD")
    .setBackground("#3949AB").setFontColor("#FFFFFF")
    .setFontSize(16).setFontWeight("bold")
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  dash.setRowHeight(1, 50);

  dash.getRange("B2:F2").merge()
    .setFormula('="Last updated: "&TEXT(NOW(),"dd mmm yyyy, hh:mm AM/PM")')
    .setBackground("#E8EAF6").setFontColor("#3949AB")
    .setFontSize(10).setHorizontalAlignment("center");

  dash.getRange("B4:F4").merge().setValue("PIPELINE OVERVIEW")
    .setBackground("#C5CAE9").setFontColor("#1A237E")
    .setFontWeight("bold").setFontSize(12);

  const statuses = [
    ["📥 Applied",             "Applied",             "#E3F2FD","#1565C0"],
    ["⭐ Shortlisted",         "Shortlisted",         "#FFF9C4","#F57F17"],
    ["📅 Interview Scheduled", "Interview Scheduled", "#E8F5E9","#2E7D32"],
    ["🎉 Offer Made",          "Offer Made",          "#F3E5F5","#6A1B9A"],
    ["❌ Rejected (Archived)", "Rejected",            "#FFEBEE","#B71C1C"],
  ];

  statuses.forEach(([label, status, bg, fg], i) => {
    const row = 5 + i;
    dash.setRowHeight(row, 36);
    dash.getRange(row, 2).setValue(label).setFontWeight("bold")
      .setBackground(bg).setFontColor(fg).setFontSize(11);
    dash.getRange(row, 3)
      .setFormula(`=COUNTIF(Candidates!G:G,"${status}")`)
      .setBackground(bg).setFontColor(fg)
      .setFontSize(14).setFontWeight("bold").setHorizontalAlignment("center");
  });

  dash.setRowHeight(10, 36);
  dash.getRange("B10").setValue("📊 Total Active")
    .setBackground("#3949AB").setFontColor("white").setFontWeight("bold");
  dash.getRange("C10").setFormula("=COUNTA(Candidates!B:B)-1")
    .setBackground("#3949AB").setFontColor("white")
    .setFontSize(14).setFontWeight("bold").setHorizontalAlignment("center");

  dash.getRange("B12:F12").merge().setValue("🔗 APPLICATION FORM")
    .setBackground("#C5CAE9").setFontColor("#1A237E").setFontWeight("bold").setFontSize(12);
  dash.getRange("B13:F13").merge()
    .setFormula('=IFERROR(HYPERLINK(C1,"Click here to open Application Form"),"Run Create Application Form first")')
    .setFontColor("#1565C0").setHorizontalAlignment("center");

  dash.getRange("B15:F15").merge().setValue("RECENT CANDIDATES (Last 10)")
    .setBackground("#C5CAE9").setFontColor("#1A237E").setFontWeight("bold").setFontSize(12);

  ["Name","Role","Status","Date Applied","Last Updated"].forEach((h, i) => {
    dash.getRange(16, 2+i).setValue(h)
      .setFontWeight("bold").setBackground("#3949AB")
      .setFontColor("white").setHorizontalAlignment("center");
  });

  for (let i = 0; i < 10; i++) {
    const row    = 17 + i;
    const offset = i + 1;
    dash.getRange(row,2).setFormula(`=IFERROR(INDEX(Candidates!B:B,COUNTA(Candidates!B:B)+1-${offset}),"")`);
    dash.getRange(row,3).setFormula(`=IFERROR(INDEX(Candidates!E:E,COUNTA(Candidates!B:B)+1-${offset}),"")`);
    dash.getRange(row,4).setFormula(`=IFERROR(INDEX(Candidates!G:G,COUNTA(Candidates!B:B)+1-${offset}),"")`);
    dash.getRange(row,5).setFormula(`=IFERROR(INDEX(Candidates!H:H,COUNTA(Candidates!B:B)+1-${offset}),"")`);
    dash.getRange(row,6).setFormula(`=IFERROR(INDEX(Candidates!I:I,COUNTA(Candidates!B:B)+1-${offset}),"")`);
    dash.getRange(row, 2, 1, 5).setBackground(i % 2 === 0 ? "#F5F5F5" : "#FFFFFF");
  }

  dash.getRange("H4").setValue("Status").setFontWeight("bold");
  dash.getRange("I4").setValue("Count").setFontWeight("bold");
  ["Applied","Shortlisted","Interview Scheduled","Offer Made"].forEach((s, i) => {
    dash.getRange(5+i, 8).setValue(s);
    dash.getRange(5+i, 9).setFormula(`=COUNTIF(Candidates!G:G,"${s}")`);
  });

  const chart = dash.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(dash.getRange("H4:I8"))
    .setPosition(4, 10, 0, 0)
    .setOption("title", "Pipeline Breakdown")
    .setOption("width", 380).setOption("height", 280)
    .setOption("pieHole", 0.4).build();
  dash.insertChart(chart);

  SpreadsheetApp.getUi().alert("✅ Dashboard built!");
}

function comprehensiveTest() {
  Logger.log("=== TEST START ===");
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  
  // Add test row
  const testRow = sheet.getLastRow() + 1;
  sheet.getRange(testRow, 1, 1, 9).setValues([[
    new Date(),
    "Test User",
    "your-actual-email@gmail.com",  // 🔴 PUT YOUR EMAIL HERE
    "9999999999",
    "Founder's Office Intern",
    "http://resume.link",
    "Applied",
    new Date(),
    new Date()
  ]]);
  
  Logger.log(`Added test row: ${testRow}`);
  
  // Test email sending
  sendStatusEmail("your-actual-email@gmail.com", "Test User", "Founder's Office Intern", "Applied");
  Logger.log("Email sent!");
  
  // Change status
  Utilities.sleep(2000);
  sheet.getRange(testRow, 7).setValue("Shortlisted");
  Logger.log("Status changed - trigger should fire");
  
  Logger.log("=== TEST COMPLETE - Check your email! ===");
}
