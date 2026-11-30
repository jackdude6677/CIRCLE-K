/* Dec 5 Downtown Campbell sign-up backend.
   One-time setup: script.google.com > New project > paste this > Deploy > New deployment >
   Web app > Execute as: Me > Who has access: Anyone > Deploy > copy the URL.
   The sheet is created automatically in your Drive on the first signup. */

const SHEET_TITLE = "Dec 5 Downtown Campbell Circle K Sign-Ups";
const HEADERS = ["Timestamp", "First Name", "Last Name", "Attendance", "Times Coming"];
const ATTENDANCE_OPTIONS = ["Yes", "Yes, but not the whole time", "No"];

function doGet() {
  return json_({ ok: true, message: "Sign-up endpoint is running." });
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const first = clean_(data.firstName);
    const last = clean_(data.lastName);
    const attendance = clean_(data.attendance);
    const needsTimes = attendance === "Yes, but not the whole time";
    const times = needsTimes ? clean_(data.times) : "";

    if (!first || !last) return json_({ ok: false, error: "name_required" });
    if (ATTENDANCE_OPTIONS.indexOf(attendance) === -1) return json_({ ok: false, error: "bad_attendance" });
    if (needsTimes && !times) return json_({ ok: false, error: "times_required" });

    getSheet_().appendRow([new Date(), first, last, attendance, times]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/* Finds the signup sheet by ID saved in script properties, or creates it once. */
function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty("SHEET_ID");
  let ss = id ? SpreadsheetApp.openById(id) : null;
  if (!ss) {
    ss = SpreadsheetApp.create(SHEET_TITLE);
    props.setProperty("SHEET_ID", ss.getId());
  }
  const sheet = ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/* Trims text and stops values like =FORMULA from running inside the sheet. */
function clean_(value) {
  let s = String(value == null ? "" : value).trim().slice(0, 300);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
