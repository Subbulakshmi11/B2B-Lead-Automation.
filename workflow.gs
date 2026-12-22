
/********************************************************
 B2B LEAD ENRICHMENT, DEDUPLICATION & VERIFICATION
 Google Apps Script
*********************************************************/

const CONFIG = {
  RAW: "Raw_Sample_Leads",
  MASTER: "Leads_Master",
  CLEAN: "Clean_Leads",
  REVIEW: "Review_Needed",
  LOGS: "Run_Logs"
};

const INPUT_HEADERS = [
  "Company",
  "Contact_Name",
  "Email",
  "Website",
  "Organization_Type",
  "Team_Size",
  "Automation_Readiness"
];

const CLEAN_HEADERS = [
  ...INPUT_HEADERS,
  "Lead_Score",
  "Status"
];

const REVIEW_HEADERS = [
  ...INPUT_HEADERS,
  "Review_Reason"
];

const LOG_HEADERS = [
  "Timestamp",
  "Process",
  "Status",
  "Records_Processed",
  "Details"
];


/*************** TEST CONNECTION ****************/

function runTestPipeline() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.values(CONFIG).forEach(name => {
    if (!ss.getSheetByName(name)) {
      throw new Error("Missing sheet: " + name);
    }
  });

  Logger.log("All five sheets connected successfully!");
}


/*************** MAIN AUTOMATION ****************/

function runLeadAutomation() {

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    throw new Error("Another automation run is already active.");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  try {

    const rawSheet = ss.getSheetByName(CONFIG.RAW);
    const masterSheet = ss.getSheetByName(CONFIG.MASTER);
    const cleanSheet = ss.getSheetByName(CONFIG.CLEAN);
    const reviewSheet = ss.getSheetByName(CONFIG.REVIEW);
    const logSheet = ss.getSheetByName(CONFIG.LOGS);

    // Check sheet headings
    validateHeaders(rawSheet, INPUT_HEADERS);
    validateHeaders(masterSheet, INPUT_HEADERS);
    validateHeaders(cleanSheet, CLEAN_HEADERS);
    validateHeaders(reviewSheet, REVIEW_HEADERS);
    validateHeaders(logSheet, LOG_HEADERS);

    // Read records
    const rawData = getRecords(rawSheet);
    const masterData = getRecords(masterSheet);

    // Existing duplicate records
    const knownEmails = new Set();
    const knownCompanies = new Set();
    const knownDomains = new Set();

    masterData.forEach(row => {
      const email = normalizeEmail(row[2]);
      const company = normalizeCompany(row[0]);
      const domain = getDomain(row[3]);

      if (email) knownEmails.add(email);
      if (company) knownCompanies.add(company);
      if (domain) knownDomains.add(domain);
    });

    const cleanResults = [];
    const reviewResults = [];

    rawData.forEach(row => {

      const company = cleanText(row[0]);
      const contact = cleanText(row[1]);
      const email = normalizeEmail(row[2]);
      const website = cleanText(row[3]);
      const organization = cleanText(row[4]);
      const teamSize = cleanText(row[5]);
      const readiness = cleanText(row[6]);

      const cleanedRow = [
        company,
        contact,
        email,
        website,
        organization,
        teamSize,
        readiness
      ];

      const reasons = [];

      // Required field checks
      if (!company) {
        reasons.push("Missing company name");
      }

      if (!email) {
        reasons.push("Missing email");
      } else if (!isValidEmail(email)) {
        reasons.push("Invalid email format");
      }

      // Duplicate checks
      const companyKey = normalizeCompany(company);
      const domain = getDomain(website);

      if (email && knownEmails.has(email)) {
        reasons.push("Duplicate email");
      }

      if (companyKey && knownCompanies.has(companyKey)) {
        reasons.push("Duplicate company");
      }

      if (domain && knownDomains.has(domain)) {
        reasons.push("Duplicate website domain");
      }

      // Route duplicate records to review
      if (reasons.length > 0) {

        reviewResults.push([
          ...cleanedRow,
          [...new Set(reasons)].join("; ")
        ]);

      } else {

        // Calculate lead score
        const score = calculateLeadScore(
          organization,
          teamSize,
          readiness
        );

        cleanResults.push([
          ...cleanedRow,
          score,
          "Valid"
        ]);

      }

      // Prevent duplicates inside the current batch
      if (email) knownEmails.add(email);
      if (companyKey) knownCompanies.add(companyKey);
      if (domain) knownDomains.add(domain);

    });

    // Clear previous output, keeping headings
    clearOutput(cleanSheet);
    clearOutput(reviewSheet);

    // Write valid records
    writeRecords(cleanSheet, cleanResults);

    // Write records requiring review
    writeRecords(reviewSheet, reviewResults);

    // Log successful execution
    addLog(
      logSheet,
      "Lead Automation",
      "SUCCESS",
      rawData.length,
      "Clean: " + cleanResults.length +
      ", Review: " + reviewResults.length
    );

    Logger.log("Automation completed successfully.");
    Logger.log("Total: " + rawData.length);
    Logger.log("Clean: " + cleanResults.length);
    Logger.log("Review: " + reviewResults.length);

  } catch (error) {

    const logSheet = ss.getSheetByName(CONFIG.LOGS);

    if (logSheet) {
      addLog(
        logSheet,
        "Lead Automation",
        "ERROR",
        0,
        error.message
      );
    }

    Logger.log("Automation error: " + error.message);
    throw error;

  } finally {
    lock.releaseLock();
  }
}


/*************** DATA CLEANING ****************/

function cleanText(value) {
  return String(value ?? "").trim().replace(/\s+/g, " ");
}

function normalizeEmail(value) {
  return cleanText(value).toLowerCase();
}

function normalizeCompany(value) {
  return cleanText(value)
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function getDomain(value) {

  let website = cleanText(value).toLowerCase();

  if (!website) return "";

  try {
    if (!/^https?:\/\//i.test(website)) {
      website = "https://" + website;
    }

    return new URL(website).hostname
      .replace(/^www\./, "");

  } catch (error) {
    return "";
  }
}

function isValidEmail(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}


/*************** LEAD SCORING ****************/

function calculateLeadScore(
  organization,
  teamSize,
  readiness
) {

  let score = 0;

  const type = cleanText(organization).toLowerCase();
  const size = Number(teamSize);
  const level = cleanText(readiness).toLowerCase();

  // Organization type: maximum 30
  const supportedTypes = [
    "saas",
    "edtech",
    "college",
    "training",
    "msme"
  ];

  if (supportedTypes.includes(type)) {
    score += 30;
  }

  // Team size: maximum 30
  if (Number.isFinite(size) && size >= 100) {
    score += 30;
  } else if (Number.isFinite(size) && size >= 50) {
    score += 25;
  } else if (Number.isFinite(size) && size >= 20) {
    score += 20;
  } else if (Number.isFinite(size) && size > 0) {
    score += 10;
  }

  // Automation readiness: maximum 40
  if (level === "high") {
    score += 40;
  } else if (level === "medium") {
    score += 25;
  } else if (level === "low") {
    score += 10;
  }

  return Math.min(score, 100);
}


/*************** SHEET HELPERS ****************/

function validateHeaders(sheet, expected) {

  const actual = sheet
    .getRange(1, 1, 1, expected.length)
    .getValues()[0]
    .map(cleanText);

  const valid = expected.every(
    (header, index) => actual[index] === header
  );

  if (!valid) {
    throw new Error(
      "Incorrect headings in sheet: " + sheet.getName()
    );
  }
}

function getRecords(sheet) {

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  return sheet
    .getRange(2, 1, lastRow - 1, INPUT_HEADERS.length)
    .getValues()
    .filter(row => row.some(value => cleanText(value) !== ""));
}

function clearOutput(sheet) {

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (lastRow > 1) {
    sheet
      .getRange(2, 1, lastRow - 1, lastColumn)
      .clearContent();
  }
}

function writeRecords(sheet, records) {

  if (records.length === 0) return;

  sheet
    .getRange(2, 1, records.length, records[0].length)
    .setValues(records);
}


/*************** EXECUTION LOGGING ****************/

function addLog(
  sheet,
  process,
  status,
  count,
  details
) {

  sheet.appendRow([
    new Date(),
    process,
    status,
    count,
    details
  ]);
}


/*************** SPREADSHEET MENU ****************/

function onOpen() {

  SpreadsheetApp.getUi()
    .createMenu("Lead Automation")
    .addItem("Run Lead Automation", "runLeadAutomation")
    .addItem("Test Sheet Connection", "runTestPipeline")
    .addToUi();

}
