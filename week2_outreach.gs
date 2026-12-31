
/************************************************************
 * 3SVK WEEK 2 PROJECT
 * Automated Outreach Dispatch, Webhook Ingestion
 * and SLA Escalation Engine
 *
 * Platform: Google Sheets + Google Apps Script
 * SAFETY: DRY_RUN is true. No real emails are sent.
 ************************************************************/

const W2_CONFIG = {
  DRY_RUN: true,
  SLA_HOURS: 48,
  MAX_ATTEMPTS: 3,
  SHEETS: {
    QUEUE: "Outreach_Queue",
    ESCALATIONS: "Escalations",
    AUDIT: "Workflow_Audit",
    SPONSOR: "Workshop_Sponsor",
    REFERRAL: "Partner_Referral",
    LOGS: "Week2_Logs"
  }
};

const W2_HEADERS = {
  Outreach_Queue: [
    "Lead_ID", "Company", "Contact_Name", "Email",
    "Lead_Score", "Outreach_Status", "Template_Name",
    "Subject", "Message_Body", "Attempt_Count",
    "Created_At", "Dispatched_At", "Last_Response_At",
    "Idempotency_Key", "Error_Details"
  ],
  Escalations: [
    "Lead_ID", "Company", "Contact_Name", "Email",
    "Dispatched_At", "Escalation_Time", "Status",
    "Alert_Details"
  ],
  Workflow_Audit: [
    "Template_ID", "Organization_Type", "Subject",
    "Message_Body", "Active"
  ],
  Workshop_Sponsor: [
    "Template_ID", "Organization_Type", "Subject",
    "Message_Body", "Active"
  ],
  Partner_Referral: [
    "Template_ID", "Organization_Type", "Subject",
    "Message_Body", "Active"
  ],
  Week2_Logs: [
    "Timestamp", "Action", "Lead_ID", "Status", "Details"
  ]
};

/************************************************************
 * 1. SETUP SHEETS AND EMAIL TEMPLATES
 ************************************************************/

function w2Setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(W2_HEADERS).forEach(name => {
    let sheet = ss.getSheetByName(name);

    if (!sheet) {
      sheet = ss.insertSheet(name);
    }

    const headers = W2_HEADERS[name];

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length)
        .setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold");
    }
  });

  w2AddTemplates_();

  w2Log(
    "SETUP",
    "SYSTEM",
    "SUCCESS",
    "Week 2 sheets and templates checked successfully."
  );

  return "Week 2 setup completed successfully.";
}

function w2AddTemplates_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const templates = {
    Workflow_Audit: [
      [
        "WA01", "EdTech",
        "Automation Workflow Review for {{Company}}",
        "Hello {{Contact_Name}},\n\nWe would like to discuss automation workflow improvements for {{Company}}.\n\nRegards,\nAutomation Team",
        true
      ],
      [
        "WA02", "SaaS",
        "Automation Workflow Review for {{Company}}",
        "Hello {{Contact_Name}},\n\nWe are interested in exploring workflow automation opportunities with {{Company}}.\n\nRegards,\nAutomation Team",
        true
      ]
    ],
    Workshop_Sponsor: [
      [
        "WS01", "College",
        "Workshop Collaboration Opportunity for {{Company}}",
        "Hello {{Contact_Name}},\n\nWe would like to explore a workshop collaboration opportunity with {{Company}}.\n\nRegards,\nAutomation Team",
        true
      ],
      [
        "WS02", "Training",
        "Workshop Collaboration Opportunity for {{Company}}",
        "Hello {{Contact_Name}},\n\nWe would like to discuss a training workshop collaboration with {{Company}}.\n\nRegards,\nAutomation Team",
        true
      ]
    ],
    Partner_Referral: [
      [
        "PR01", "MSME",
        "Partnership Opportunity for {{Company}}",
        "Hello {{Contact_Name}},\n\nWe would like to explore a possible partnership with {{Company}}.\n\nRegards,\nAutomation Team",
        true
      ]
    ]
  };

  Object.keys(templates).forEach(name => {
    const sheet = ss.getSheetByName(name);

    if (sheet && sheet.getLastRow() < 2) {
      sheet.getRange(
        2, 1, templates[name].length, 5
      ).setValues(templates[name]);
    }
  });
}

/************************************************************
 * 2. LOGGING
 ************************************************************/

function w2Log(action, leadId, status, details) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(W2_CONFIG.SHEETS.LOGS);

  if (!sheet) {
    sheet = ss.insertSheet(W2_CONFIG.SHEETS.LOGS);
    sheet.appendRow(W2_HEADERS.Week2_Logs);
  }

  sheet.appendRow([
    new Date(),
    action,
    leadId,
    status,
    details
  ]);
}

/************************************************************
 * 3. CREATE OUTREACH QUEUE
 * Reads leads from Clean_Leads and avoids duplicates.
 ************************************************************/

function w2CreateOutreachQueue() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = ss.getSheetByName("Clean_Leads");
  const queue = ss.getSheetByName(W2_CONFIG.SHEETS.QUEUE);

  if (!queue) {
    throw new Error("Run w2Setup() first.");
  }

  if (!source || source.getLastRow() < 2) {
    throw new Error("Clean_Leads has no lead records.");
  }

  const sourceData = source.getDataRange().getValues();
  const headers = sourceData[0].map(h =>
    String(h).trim().toLowerCase()
  );

  function findColumn(names) {
    return headers.findIndex(h => names.includes(h));
  }

  const companyCol = findColumn(["company", "company_name", "organization"]);
  const contactCol = findColumn(["contact_name", "name", "contact"]);
  const emailCol = findColumn(["email", "email_address"]);
  const scoreCol = findColumn(["lead_score", "score"]);

  if ([companyCol, contactCol, emailCol].includes(-1)) {
    throw new Error(
      "Clean_Leads must contain Company, Contact_Name and Email headings."
    );
  }

  const existing = queue.getLastRow() > 1
    ? queue.getRange(2, 1, queue.getLastRow() - 1, 15).getValues()
    : [];

  const existingKeys = new Set(
    existing.map(row => String(row[13] || "").trim())
  );

  const newRows = [];
  let added = 0;

  for (let i = 1; i < sourceData.length; i++) {
    const row = sourceData[i];

    const company = row[companyCol];
    const contact = row[contactCol];
    const email = String(row[emailCol] || "").trim().toLowerCase();
    const score = scoreCol >= 0 ? row[scoreCol] : "";

    if (!company || !contact || !email) continue;

    const key = email + "|W2";
    if (existingKeys.has(key)) continue;

    const template = w2ChooseTemplate_(company, score);
    const leadId = "W2-" + Utilities.getUuid().substring(0, 8);

    const subject = template.subject
      .replace(/{{Company}}/g, company);

    const body = template.body
      .replace(/{{Company}}/g, company)
      .replace(/{{Contact_Name}}/g, contact);

    newRows.push([
      leadId,
      company,
      contact,
      email,
      score,
      "Pending",
      template.name,
      subject,
      body,
      0,
      new Date(),
      "",
      "",
      key,
      ""
    ]);

    existingKeys.add(key);
    added++;
  }

  if (newRows.length > 0) {
    queue.getRange(
      queue.getLastRow() + 1,
      1,
      newRows.length,
      15
    ).setValues(newRows);
  }

  w2Log(
    "QUEUE_CREATION",
    "SYSTEM",
    "SUCCESS",
    added + " new outreach records created."
  );

  return added + " new outreach records created.";
}

function w2ChooseTemplate_(company, score) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const scoreNumber = Number(score || 0);

  let sheetName = "Partner_Referral";

  if (scoreNumber >= 80) {
    sheetName = "Workflow_Audit";
  } else if (scoreNumber >= 60) {
    sheetName = "Workshop_Sponsor";
  }

  const sheet = ss.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (rows[i][4] === true || String(rows[i][4]).toLowerCase() === "true") {
      return {
        name: sheetName,
        subject: rows[i][2],
        body: rows[i][3]
      };
    }
  }

  throw new Error("No active template found in " + sheetName);
}

/************************************************************
 * 4. OUTREACH DISPATCH
 * DRY RUN ONLY - DOES NOT SEND EMAILS.
 ************************************************************/

function w2DispatchOutreach() {
  if (!W2_CONFIG.DRY_RUN) {
    throw new Error("Safety check: DRY_RUN must remain true.");
  }

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    throw new Error("Another dispatch process is running.");
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(W2_CONFIG.SHEETS.QUEUE);

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error("No outreach records found.");
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h).trim());

    const statusCol = headers.indexOf("Outreach_Status");
    const attemptCol = headers.indexOf("Attempt_Count");
    const dispatchCol = headers.indexOf("Dispatched_At");
    const errorCol = headers.indexOf("Error_Details");
    const idCol = headers.indexOf("Lead_ID");

    if ([statusCol, attemptCol, dispatchCol, errorCol, idCol].includes(-1)) {
      throw new Error("Required Outreach_Queue headings are missing.");
    }

    let count = 0;
    const now = new Date();

    for (let i = 1; i < data.length; i++) {
      const row = data[i];

      if (String(row[statusCol]).trim() !== "Pending") continue;

      row[statusCol] = "Dry Run";
      row[attemptCol] = Number(row[attemptCol] || 0) + 1;
      row[dispatchCol] = now;
      row[errorCol] = "";

      count++;

      w2Log(
        "DISPATCH",
        row[idCol],
        "DRY_RUN",
        "Outreach simulated. No email sent."
      );
    }

    sheet.getRange(2, 1, data.length - 1, headers.length)
      .setValues(data.slice(1));

    return count + " outreach records processed successfully.";
  } finally {
    lock.releaseLock();
  }
}

/************************************************************
 * 5. WEBHOOK INGESTION
 * Accepts JSON containing email or leadId and reply status.
 ************************************************************/

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("Webhook request body is empty.");
    }

    const payload = JSON.parse(e.postData.contents);

    const result = w2ProcessWebhook_(payload);

    return ContentService
      .createTextOutput(JSON.stringify({
        success: true,
        message: result
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    w2Log(
      "WEBHOOK",
      "SYSTEM",
      "ERROR",
      error.message
    );

    return ContentService
      .createTextOutput(JSON.stringify({
        success: false,
        error: error.message
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function w2ProcessWebhook_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(W2_CONFIG.SHEETS.QUEUE);

  if (!sheet) throw new Error("Outreach_Queue not found.");

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());

  const idCol = headers.indexOf("Lead_ID");
  const emailCol = headers.indexOf("Email");
  const statusCol = headers.indexOf("Outreach_Status");
  const responseCol = headers.indexOf("Last_Response_At");

  const leadId = String(payload.leadId || "").trim();
  const email = String(payload.email || "").trim().toLowerCase();

  if (!leadId && !email) {
    throw new Error("Provide leadId or email.");
  }

  for (let i = 1; i < data.length; i++) {
    const matchesId = leadId &&
      String(data[i][idCol]).trim() === leadId;

    const matchesEmail = email &&
      String(data[i][emailCol]).trim().toLowerCase() === email;

    if (matchesId || matchesEmail) {
      sheet.getRange(i + 1, statusCol + 1).setValue("Replied");
      sheet.getRange(i + 1, responseCol + 1).setValue(new Date());

      w2Log(
        "WEBHOOK_REPLY",
        data[i][idCol],
        "REPLIED",
        String(payload.message || "Partner reply received.")
      );

      return "Partner reply recorded successfully.";
    }
  }

  throw new Error("Matching lead was not found.");
}

/************************************************************
 * 6. SLA ESCALATION
 * Escalates leads with no response after 48 hours.
 ************************************************************/

function w2CheckSLA() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const queue = ss.getSheetByName(W2_CONFIG.SHEETS.QUEUE);
  const escalation = ss.getSheetByName(W2_CONFIG.SHEETS.ESCALATIONS);

  if (!queue || !escalation) {
    throw new Error("Run w2Setup() first.");
  }

  const data = queue.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());

  const idCol = headers.indexOf("Lead_ID");
  const companyCol = headers.indexOf("Company");
  const contactCol = headers.indexOf("Contact_Name");
  const emailCol = headers.indexOf("Email");
  const statusCol = headers.indexOf("Outreach_Status");
  const dispatchCol = headers.indexOf("Dispatched_At");

  const existingIds = new Set();

  if (escalation.getLastRow() > 1) {
    escalation.getRange(2, 1, escalation.getLastRow() - 1, 1)
      .getValues()
      .forEach(row => existingIds.add(String(row[0])));
  }

  const now = new Date();
  const limitMs = W2_CONFIG.SLA_HOURS * 60 * 60 * 1000;
  const newEscalations = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = String(row[statusCol]).trim();
    const dispatchedAt = row[dispatchCol];

    if (!["Dry Run", "Dispatched"].includes(status)) continue;
    if (!(dispatchedAt instanceof Date)) continue;

    const elapsed = now.getTime() - dispatchedAt.getTime();

    if (elapsed >= limitMs && !existingIds.has(String(row[idCol]))) {
      newEscalations.push([
        row[idCol],
        row[companyCol],
        row[contactCol],
        row[emailCol],
        dispatchedAt,
        now,
        "Escalated",
        "No response received within 48 hours."
      ]);

      w2Log(
        "SLA_ESCALATION",
        row[idCol],
        "ESCALATED",
        "No response received within 48 hours."
      );
    }
  }

  if (newEscalations.length > 0) {
    escalation.getRange(
      escalation.getLastRow() + 1,
      1,
      newEscalations.length,
      8
    ).setValues(newEscalations);
  }

  return newEscalations.length + " SLA escalations created.";
}

/************************************************************
 * 7. TEST WEBHOOK LOCALLY
 * This does not require public deployment.
 ************************************************************/

function w2TestWebhook() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(W2_CONFIG.SHEETS.QUEUE);

  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error("Create outreach records first.");
  }

  const leadId = sheet.getRange(2, 1).getValue();

  const result = w2ProcessWebhook_({
    leadId: leadId,
    message: "Test partner reply received."
  });

  return result;
}

/************************************************************
 * 8. TEST SLA FUNCTION
 * Uses existing dispatch timestamps.
 ************************************************************/

function w2TestSLA() {
  return w2CheckSLA();
}

/************************************************************
 * 9. SYSTEM STATUS
 ************************************************************/

function w2SystemStatus() {
  return {
    dryRun: W2_CONFIG.DRY_RUN,
    slaHours: W2_CONFIG.SLA_HOURS,
    maxAttempts: W2_CONFIG.MAX_ATTEMPTS,
    message: "Week 2 automation system is configured."
  };
}
