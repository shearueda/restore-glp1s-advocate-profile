/**
 * Restore GLP-1s Advocate Profile (action version)
 *
 * 1. Receives each form submission and adds it as a row in the "Responses" tab.
 * 2. Builds the one-page Advocate Profile with that person's answers, turns it
 *    into a PDF, and emails it to the address they entered.
 *
 * Setup: paste this into Extensions > Apps Script in the "Advocate Profile Action
 * Responses" Sheet, run testProfileEmail once to approve the permissions, then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * After later changes: Deploy > Manage deployments > Edit > Version: New version.
 */

const SHEET_NAME = "Responses";

// Who the email comes from (display name) and an optional reply-to address.
const SENDER_NAME = "Restore GLP-1s";
const REPLY_TO = ""; // e.g. "team@restoreglp1s.org"; leave blank to reply to the sheet owner

// [form field name, column header]
const COLUMNS = [
  ["timestamp", "Submitted at"],
  ["name", "Name"],
  ["email", "Email"],
  ["phone", "Phone"],
  ["zip", "Zip code"],
  ["city", "City"],
  ["advocate_type", "Advocate type"],
  ["cut_picked", "Cut: What happened"],
  ["cut_more", "Cut: In my words"],
  ["improves_picked", "GLP-1s: What changed"],
  ["improves_more", "GLP-1s: In my words"],
  ["support_picked", "Support: Why"],
  ["support_more", "Support: In my words"],
  ["message", "30-second message"],
  ["lobby_attend", "Lobby Day: Can attend"],
  ["activities", "Lobby Day: Activities"],
  ["looking_forward", "Lobby Day: Looking forward to"],
  ["attendance_needs", "Lobby Day: Needs to attend"],
  ["profile_status", "Profile emailed"]
];
// Each outreach contact gets its own columns: "Outreach 1: Relationship", and so on.
const OUTREACH_PARTS = [["rel", "Relationship"], ["name", "Name"], ["why", "Why they'd care"], ["how", "How I'll reach them"]];

function doPost(e) {
  const p = (e && e.parameter) || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let rowNumber, sheet;
  try {
    sheet = getSheet_();
    rowNumber = appendResponse_(sheet, p);
  } catch (err) {
    lock.releaseLock();
    return json_({ ok: false, error: String(err) });
  }
  lock.releaseLock();

  // Email the profile. A failure here never loses the saved answers.
  let status;
  try {
    status = sendProfile_(p);
  } catch (err) {
    status = "Error: " + String(err).slice(0, 200);
  }
  try { setCell_(sheet, rowNumber, "Profile emailed", status); } catch (err) { /* ignore */ }
  return json_({ ok: true });
}

/** Run this once from the editor to approve permissions and see a sample in your own inbox. */
function testProfileEmail() {
  const me = Session.getActiveUser().getEmail();
  const status = sendProfile_(sampleAnswers_(me));
  Logger.log("Sent to " + me + ": " + status);
}

function sampleAnswers_(email) {
  return {
    name: "Sample Advocate", first_name: "Sample", email: email, phone: "(916) 555-1234", zip: "95814", city: "Sacramento",
    cut_picked: "I had to stop my GLP-1; My blood sugar or blood pressure went up",
    cut_more: "I lost coverage in July. My A1C is back up.",
    improves_picked: "Better blood sugar; More energy; Able to work and stay active",
    improves_more: "",
    message: "My name is Sample and I live in Sacramento. When Medi-Cal stopped covering GLP-1s, I had to stop my treatment and my blood sugar and blood pressure went back up. GLP-1s kept my blood sugar in check and gave me more energy. I'm asking you to restore Medi-Cal coverage of GLP-1s so people like me can get the care we need.",
    lobby_attend: "Yes",
    activities: "Speaking with reporters; Group photo on the Capitol steps",
    looking_forward: "Meeting other advocates", attendance_needs: "Wheelchair-accessible hotel room",
    outreach_count: "2",
    out1_rel: "Family", out1_name: "Ana", out1_why: "Takes or needs a GLP-1", out1_how: "Call",
    out2_rel: "Faith community", out2_name: "St. Mary's health ministry", out2_why: "Leads a group or community", out2_how: "In person"
  };
}

// ---------- Sheet ----------

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(COLUMNS.map(([, header]) => header));
    sheet.getRange(1, 1, 1, COLUMNS.length).setFontWeight("bold").setWrap(true);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function headerMap_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { if (h) map[String(h).trim()] = i + 1; });
  return map;
}

function ensureHeader_(sheet, map, header) {
  if (map[header]) return map[header];
  const col = sheet.getLastColumn() + 1;
  sheet.getRange(1, col).setValue(header).setFontWeight("bold").setWrap(true);
  map[header] = col;
  return col;
}

// Writes each answer under the column with the matching header, adding any missing headers at the end.
function appendResponse_(sheet, p) {
  const values = {};
  COLUMNS.forEach(([key, header]) => {
    if (key === "timestamp") values[header] = new Date();
    else if (key !== "profile_status") values[header] = clean_(p[key]);
  });
  outreach_(p).forEach((c, i) => {
    OUTREACH_PARTS.forEach(([k, label]) => { values["Outreach " + (i + 1) + ": " + label] = clean_(c[k]); });
  });

  const map = headerMap_(sheet);
  Object.keys(values).forEach(h => ensureHeader_(sheet, map, h));
  const width = sheet.getLastColumn();
  const row = new Array(width).fill("");
  Object.keys(values).forEach(h => { row[map[h] - 1] = values[h]; });
  sheet.appendRow(row);
  return sheet.getLastRow();
}

function setCell_(sheet, row, header, value) {
  const map = headerMap_(sheet);
  sheet.getRange(row, ensureHeader_(sheet, map, header)).setValue(value);
}

// Keeps text from being read as a formula when it lands in the Sheet.
function clean_(v) {
  const s = String(v == null ? "" : v).trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function outreach_(p) {
  const n = Math.min(parseInt(p.outreach_count, 10) || 0, 20);
  const out = [];
  for (let i = 1; i <= n; i++) {
    const c = { rel: p["out" + i + "_rel"] || "", name: p["out" + i + "_name"] || "", why: p["out" + i + "_why"] || "", how: p["out" + i + "_how"] || "" };
    if (String(c.name).trim()) out.push(c);
  }
  return out;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- Email ----------

function nextSteps_(attend) {
  const steps = [];
  if (attend === "Yes") steps.push("Our team will reach out to you about Lobby Day on February 10.");
  else if (attend === "Maybe") steps.push("Our team will follow up with Lobby Day details. Travel and one hotel night are covered if you can make it.");
  else steps.push("You can still make a difference from home. We'll let you know about ways to help before and on February 10.");
  steps.push("Reach out to the people on your outreach list this week and invite them to make their own profile.");
  steps.push("Practice your 30-second message out loud so it's ready when you meet a legislator.");
  return steps;
}

function sendProfile_(p) {
  const email = String(p.email || "").trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return "Skipped: no valid email";
  const name = String(p.name || "").trim() || "Advocate";
  const firstName = String(p.first_name || "").trim() || name.split(/\s+/)[0];

  const pdf = Utilities.newBlob(buildProfileHtml_(p), "text/html", "profile.html")
    .getAs("application/pdf")
    .setName("Advocate Profile - " + name.replace(/[^\w .-]/g, "") + ".pdf");

  const steps = nextSteps_(String(p.lobby_attend || ""));
  const body =
    '<div style="font-family:Arial,sans-serif;font-size:15px;color:#1F2937;line-height:1.5">' +
    "<p>Hi " + esc_(firstName) + ",</p>" +
    "<p>Thank you for adding your voice to the fight to restore Medi-Cal coverage of GLP-1s.</p>" +
    "<p>Your Advocate Profile is attached. It brings together your story, your 30-second message to legislators, " +
    "and your plan to bring others into the campaign.</p>" +
    "<p><b>Your next steps</b></p><ul>" + steps.map(s => "<li>" + esc_(s) + "</li>").join("") + "</ul>" +
    "<p>Lobby Day is February 10, 2027, at the State Capitol in Sacramento.</p>" +
    "<p>Thank you,<br>The Restore GLP-1s team</p></div>";

  const options = { name: SENDER_NAME, htmlBody: body, attachments: [pdf] };
  if (REPLY_TO) options.replyTo = REPLY_TO;
  MailApp.sendEmail(email, "Your Restore GLP-1s Advocate Profile", "Your Advocate Profile is attached.", options);
  return "Sent " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMM d, h:mm a");
}

// ---------- Profile (HTML, converted to PDF) ----------
// Built with tables and inline styles so Google's PDF converter lays it out reliably.
// print-color-adjust keeps the background colors, which the converter drops otherwise.

function esc_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function buildProfileHtml_(p) {
  const NAVY = "#132A36", TEAL = "#0F766E", AMBER = "#F2B544", CREAM = "#FDF1D6", SOFT = "#E3F2EF", MUTED = "#5B6472", LINE = "#E5E7EB";
  const KEEP = "-webkit-print-color-adjust:exact;print-color-adjust:exact;";
  const lbl = t => '<div style="font-size:7.5pt;font-weight:bold;color:' + TEAL + ';text-transform:uppercase;letter-spacing:0.5px">' + t + "</div>";
  const h2 = t => '<div style="font-size:13pt;font-weight:bold;color:' + NAVY + ';margin:10pt 0 5pt">' + t + "</div>";
  const none = '<span style="color:#9CA3AF">Not answered</span>';
  const bullets = (picked, more) => {
    const items = String(picked || "").split(";").map(s => s.trim()).filter(Boolean);
    const extra = String(more || "").trim();
    if (!items.length && !extra) return '<div style="font-size:10pt">' + none + "</div>";
    let html = items.map(i => '<div style="font-size:10pt;margin-top:2pt">&bull;&nbsp; ' + esc_(i) + "</div>").join("");
    if (extra) html += '<div style="font-size:10pt;margin-top:4pt;font-style:italic;color:#374151">' + esc_(extra).replace(/\n/g, "<br>") + "</div>";
    return html;
  };
  const contact = (label, value) => '<td style="vertical-align:top;padding:9pt 8pt 7pt 0">' + lbl(label) +
    '<div style="font-size:10.5pt;margin-top:2pt">' + (String(value || "").trim() ? esc_(value) : none) + "</div></td>";

  const attend = String(p.lobby_attend || "").trim();
  const lobbyYes = attend === "Yes" || attend === "Maybe";
  const acts = String(p.activities || "").split(";").map(s => s.trim()).filter(Boolean);
  const statusText = { "Yes": "Interested in attending", "Maybe": "Maybe", "Not this time": "Not this time" }[attend] || attend || "Not answered";
  let lobby = lbl("Attending") + '<div style="font-size:10.5pt;font-weight:bold;margin:2pt 0 6pt">' + esc_(statusText) + "</div>";
  if (lobbyYes) {
    lobby += lbl("Interested in") + (acts.length
      ? acts.map(a => '<div style="font-size:10pt;margin-top:2pt">' + esc_(a) + "</div>").join("")
      : '<div style="font-size:10pt">' + none + "</div>");
    if (String(p.looking_forward || "").trim()) lobby += '<div style="margin-top:6pt">' + lbl("Looking forward to most") + '<div style="font-size:10pt;margin-top:2pt">' + esc_(p.looking_forward) + "</div></div>";
    if (String(p.attendance_needs || "").trim()) lobby += '<div style="margin-top:6pt">' + lbl("Needs to attend") + '<div style="font-size:10pt;margin-top:2pt">' + esc_(p.attendance_needs) + "</div></div>";
  }

  const contacts = outreach_(p);
  while (contacts.length < 3) contacts.push({ rel: "", name: "", why: "", how: "" });
  const th = t => '<td style="' + KEEP + "background:" + SOFT + ";color:" + TEAL + ';font-size:8pt;font-weight:bold;padding:4pt 5pt">' + t + "</td>";
  const td = t => '<td style="border-bottom:1px solid ' + LINE + ';font-size:9.5pt;padding:5pt;vertical-align:top">' + t + "</td>";
  const rows = contacts.map(c => "<tr>" +
    td(esc_(c.name) + (c.rel ? '<br><span style="font-size:8pt;color:' + MUTED + '">' + esc_(c.rel) + "</span>" : "&nbsp;")) +
    td(esc_(c.why)) + td(esc_(c.how)) + "</tr>").join("");

  const box = (title, inner) => '<td style="width:50%;vertical-align:top;padding:9pt 10pt;border:1px solid ' + LINE + '">' +
    '<div style="font-size:8.5pt;font-weight:bold;color:' + NAVY + ';margin-bottom:3pt">' + title + "</div>" + inner + "</td>";

  const supporter = String(p.advocate_type || "") === "Supporter";
  const steps = nextSteps_(attend);
  const place = [p.city, p.zip].map(s => String(s || "").trim()).filter(Boolean).join(" ");

  return '<html><head><meta charset="utf-8"><style>@page{size:8.5in 11in;margin:0.45in 0.5in}' +
    "*{-webkit-print-color-adjust:exact;print-color-adjust:exact}" +
    "body{font-family:Arial,sans-serif;color:#1F2937;margin:0}table{border-collapse:collapse;width:100%}</style></head><body>" +
    // Header
    '<table><tr><td style="' + KEEP + "background:" + NAVY + ';padding:15pt 18pt">' +
    '<div style="font-size:8pt;font-weight:bold;letter-spacing:1.5px;color:#9FD8CF">RESTORE GLP-1S</div>' +
    '<div style="font-size:23pt;font-weight:bold;color:#FFFFFF;margin-top:2pt">Advocate Profile</div>' +
    '<div style="font-size:10pt;font-weight:bold;color:' + AMBER + ';margin-top:3pt">Lobby Day &middot; February 10, 2027 &middot; Sacramento</div>' +
    "</td></tr></table>" +
    // Contact row
    '<table style="border-bottom:1px solid ' + LINE + '"><tr>' +
    contact("Name", p.name) + contact("Phone", p.phone) + contact("Email", p.email) + contact("Location", place) +
    "</tr></table>" +
    // Story
    h2(supporter ? "Why I'm Speaking Up" : "My Story") +
    (supporter
      ? '<table><tr><td style="vertical-align:top;padding:9pt 10pt;border:1px solid ' + LINE + '">' +
        '<div style="font-size:8.5pt;font-weight:bold;color:' + NAVY + ';margin-bottom:3pt">Why I support restoring coverage</div>' +
        bullets(p.support_picked, p.support_more) + "</td></tr></table>"
      : "<table><tr>" + box("How the coverage cut affected me or my loved one", bullets(p.cut_picked, p.cut_more)) +
        box("How access to GLP-1s improves my life", bullets(p.improves_picked, p.improves_more)) + "</tr></table>") +
    // Message
    '<table style="margin-top:9pt"><tr><td style="' + KEEP + "background:" + CREAM + ';padding:10pt 14pt">' +
    '<div style="font-size:8.5pt;font-weight:bold;color:' + NAVY + '"><span style="font-family:Georgia,serif;font-size:18pt;color:' + AMBER +
    ';vertical-align:-4pt;margin-right:4pt">&ldquo;</span>My 30-second message to legislators</div>' +
    '<div style="font-size:11.5pt;line-height:1.45;color:' + NAVY + ';margin-top:3pt">' + (String(p.message || "").trim() ? esc_(p.message) : none) + "</div>" +
    "</td></tr></table>" +
    // Lobby Day + outreach
    '<table style="margin-top:4pt"><tr>' +
    '<td style="width:36%;vertical-align:top;padding-right:14pt">' + h2("Lobby Day") + lobby + "</td>" +
    '<td style="width:64%;vertical-align:top">' + h2("Outreach Plan") +
    "<table><tr>" + th("Who") + th("Why they'd care") + th("How I'll reach them") + "</tr>" + rows + "</table></td>" +
    "</tr></table>" +
    // Next steps
    '<table style="margin-top:12pt"><tr><td style="' + KEEP + "background:" + SOFT + ';padding:10pt 14pt">' +
    '<div style="font-size:10.5pt;font-weight:bold;color:' + TEAL + ';margin-bottom:3pt">My next steps</div>' +
    steps.map((s, i) => '<div style="font-size:9.5pt;margin-top:2pt"><b style="color:' + TEAL + '">' + (i + 1) + ".</b>&nbsp; " + esc_(s) + "</div>").join("") +
    "</td></tr></table>" +
    '<div style="margin-top:12pt;font-size:8pt;color:#8A93A3">Restore GLP-1s &middot; Restoring Medi-Cal coverage of GLP-1s</div>' +
    "</body></html>";
}
