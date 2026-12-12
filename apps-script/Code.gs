/**
 * Standalone Google Apps Script Web App for Registration Analytics Dashboard.
 * Reads ONLY from Sheet1 of "Main (Do not do any change)" without modifying it,
 * strips all PII (names, emails, phone numbers, addresses, badge/PGI numbers),
 * and returns real-time anonymized analytics records as JSON.
 *
 * Deployment steps:
 * 1. Open https://script.google.com and create a "New project".
 * 2. Paste this entire file into Code.gs and save.
 * 3. Click Deploy -> New deployment -> Select type: "Web app".
 * 4. Set "Execute as": Me
 * 5. Set "Who has access": Anyone
 * 6. Click Deploy, authorize Sheets read access, and copy the Web App URL (/exec).
 */

const SPREADSHEET_ID = "1YY6tf4Q9D6QKHrhMYTFHCddJvtD3HYCP6eATaerm_Z8";
const SHEET_NAME = "Sheet1";

function doGet(e) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonResponse({ ok: false, error: `Sheet "${SHEET_NAME}" not found` });
    }

    const values = sheet.getDataRange().getDisplayValues();
    if (!values || values.length < 2) {
      return jsonResponse({
        ok: true,
        updatedAt: new Date().toISOString(),
        total: 0,
        records: []
      });
    }

    const headers = values[0].map(h => String(h || "").trim().toLowerCase());
    const col = {
      timestamp: findCol(headers, ["timestamp"]),
      gender: findCol(headers, ["gender"]),
      dob: findCol(headers, ["date of birth", "dob"]),
      occupation: findCol(headers, ["occupation"]),
      bloodGroup: findCol(headers, ["blood group", "blood"]),
      status: findCol(headers, ["status"]),
      pgi: findCol(headers, ["pgi number", "pgi"])
    };

    const records = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const hasAnyValue = row.some(cell => String(cell || "").trim() !== "");
      if (!hasAnyValue) continue;

      const timestamp = getCell(row, col.timestamp);
      const gender = normalizeGender(getCell(row, col.gender));
      const dobStr = getCell(row, col.dob);
      const occupation = getCell(row, col.occupation) || "Unspecified";
      const bloodGroup = normalizeBloodGroup(getCell(row, col.bloodGroup));
      const status = normalizeStatus(getCell(row, col.status));
      const pgiVal = getCell(row, col.pgi);

      records.push({
        timestamp,
        gender,
        age: computeAge(dobStr),
        occupation,
        bloodGroup,
        status,
        hasPgi: pgiVal !== ""
      });
    }

    return jsonResponse({
      ok: true,
      updatedAt: new Date().toISOString(),
      total: records.length,
      records
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function findCol(headers, candidates) {
  for (const c of candidates) {
    const exact = headers.indexOf(c);
    if (exact !== -1) return exact;
  }
  for (const c of candidates) {
    const partial = headers.findIndex(h => h.includes(c));
    if (partial !== -1) return partial;
  }
  return -1;
}

function getCell(row, idx) {
  if (idx < 0 || idx >= row.length) return "";
  return String(row[idx] || "").trim();
}

function normalizeGender(val) {
  if (!val) return "Other";
  const lower = val.toLowerCase();
  if (lower === "m" || lower === "male") return "Male";
  if (lower === "f" || lower === "female") return "Female";
  return val;
}

function normalizeStatus(val) {
  if (!val) return "Pending";
  const lower = val.toLowerCase();
  if (lower.startsWith("acc") || lower.startsWith("app")) return "Accepted";
  if (lower.startsWith("rej")) return "Rejected";
  if (lower.startsWith("pen")) return "Pending";
  return val;
}

function normalizeBloodGroup(val) {
  if (!val) return "Unknown";
  return val.replace(/\s+/g, " ").trim();
}

function computeAge(dobStr) {
  if (!dobStr) return null;
  // Supports DD-MM-YYYY or DD/MM/YYYY
  const match = dobStr.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (!match) return null;
  const day = parseInt(match[1], 10);
  const month = parseInt(match[2], 10) - 1;
  const year = parseInt(match[3], 10);
  const dob = new Date(year, month, day);
  if (isNaN(dob.getTime())) return null;

  const now = new Date();
  let age = now.getFullYear() - dob.getFullYear();
  const m = now.getMonth() - dob.getMonth();
  if (m < 0 || (m === 0 && now.getDate() < dob.getDate())) {
    age--;
  }
  return age >= 0 && age <= 120 ? age : null;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
