/**
 * Imayam Promoters enquiry receiver (Google Apps Script).
 *
 * For every enquiry sent from the website form it:
 *   1. saves a new row in the "Enquiries" tab of a Google Sheet (the enquiry register);
 *   2. emails the enquiry to NOTIFY_EMAIL (the sales team);
 *   3. if the visitor gave an email address, sends them an automatic thank-you reply.
 *
 * No passwords or API keys are needed: it runs inside the Google account that deploys it.
 *
 * Setup (about 5 minutes, once):
 *   1. Open sheets.google.com, make a new sheet "Imayam enquiries".
 *   2. Extensions > Apps Script. Delete the sample code and paste this whole file. Save.
 *   3. Choose testSetup in the function list, press Run, allow the permissions.
 *      A test row and a test email arrive.
 *   4. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone. Deploy.
 *   5. Copy the web-app address (ends in /exec) into FORM_ENDPOINT in imayampromoters/index.html.
 */
const NOTIFY_EMAIL = "admin@imayampromoters.com";   // who receives the enquiries
const COMPANY = "Imayam Promoters";
const SALES_PHONE = "+91 88808 88495";
const SHEET_NAME = "Enquiries";
const COLUMNS = ["Received", "Name", "Phone", "Email", "Interested in", "Site visit date", "Best time", "Message", "Shortlist", "Language", "Page", "Came from", "Device"];
const KEYS = [null, "name", "phone", "email", "prop", "date", "time", "msg", "shortlist", "lang", "page", "referrer", "device"];

function doPost(e) {
  try { return json(saveEnquiry(JSON.parse((e && e.postData && e.postData.contents) || "{}"))); }
  catch (err) { return json({ ok: false, error: String(err) }); }
}

function saveEnquiry(d) {
  if (d.website_hp) return { ok: true };                                   // spam bots only
  const phoneOk = /^[+\d][\d\s-]{7,16}$/.test(String(d.phone || "").trim());
  const emailOk = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(d.email || "").trim());
  if (!String(d.name || "").trim()) return { ok: false, error: "Name is needed." };
  if (!phoneOk && !emailOk) return { ok: false, error: "A phone number or an email address is needed." };

  const clean = (v) => String(v == null ? "" : v).slice(0, 3000).replace(/^[=+\-@]/, "'$&");  // no formulas
  const row = KEYS.map((k) => (k ? clean(d[k]) : new Date()));
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ss = getSpreadsheet(), sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) { sh.appendRow(COLUMNS); sh.setFrozenRows(1); sh.getRange(1, 1, 1, COLUMNS.length).setFontWeight("bold"); }
    sh.appendRow(row);
  } finally { lock.releaseLock(); }

  const esc = (v) => String(v == null ? "" : v).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const rows = COLUMNS.map((l, i) => `<tr><td style="padding:6px 12px;color:#667;vertical-align:top;white-space:nowrap">${esc(l)}</td><td style="padding:6px 12px">${esc(i ? row[i] : new Date().toString()).replace(/\n/g, "<br>")}</td></tr>`).join("");
  const mail = {
    to: NOTIFY_EMAIL,
    subject: `New website enquiry: ${clean(d.name)}${d.prop ? " (" + clean(d.prop) + ")" : ""}`,
    htmlBody: `<div style="font-family:Arial,sans-serif;font-size:14px"><h2 style="color:#1E4D2B;margin:0 0 12px">New enquiry from the website</h2><table style="border-collapse:collapse">${rows}</table>` +
      (phoneOk ? `<p><a href="tel:${esc(d.phone)}">Call ${esc(d.name)}</a> · <a href="https://wa.me/${esc(String(d.phone).replace(/\D/g, "").replace(/^(\d{10})$/, "91$1"))}">WhatsApp</a></p>` : "") +
      `<p style="color:#889">Saved in the "${SHEET_NAME}" sheet.${emailOk ? " Reply to this email to answer the visitor." : ""}</p></div>`,
    name: `${COMPANY} website`,
  };
  if (emailOk) mail.replyTo = d.email;
  MailApp.sendEmail(mail);

  if (emailOk) {   // automatic thank-you to the visitor
    MailApp.sendEmail({
      to: d.email, replyTo: NOTIFY_EMAIL, name: COMPANY,
      subject: `Thank you for your enquiry, ${COMPANY}`,
      htmlBody: `<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.55;color:#222">
        <p>Dear ${esc(d.name)},</p>
        <p>Thank you for contacting ${COMPANY}. We have received your enquiry${d.prop ? " about <b>" + esc(d.prop) + "</b>" : ""}${d.date ? " and your site visit request for <b>" + esc(d.date) + " " + esc(d.time || "") + "</b>" : ""}.</p>
        <p>Our team will call you soon. For anything urgent, call or WhatsApp us on <b>${SALES_PHONE}</b>.</p>
        <p>Regards,<br>${COMPANY}<br>No.42, Arockiyasamy Nagar, (Near CUB Head Office-Gandhi Nagar) Kumbakonam, Thanjavur-612001</p>
        <p style="color:#888;font-size:13px">வணக்கம்! உங்கள் விசாரணை எங்களுக்குக் கிடைத்தது. எங்கள் குழு விரைவில் உங்களைத் தொடர்பு கொள்ளும்.</p></div>`,
    });
  }
  return { ok: true };
}

function getSpreadsheet() {
  let ss = null; try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ss) return ss;
  const props = PropertiesService.getScriptProperties(), id = props.getProperty("SHEET_ID");
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  ss = SpreadsheetApp.create("Imayam enquiries"); props.setProperty("SHEET_ID", ss.getId()); return ss;
}
function doGet() { return json({ ok: true, message: "Imayam Promoters enquiry receiver is running." }); }
function testSetup() {
  saveEnquiry({ name: "Test visitor", phone: "0000000000", email: NOTIFY_EMAIL, prop: "Test", msg: "If you can read this, website enquiries will reach you." });
  Logger.log("Test row saved in: " + getSpreadsheet().getUrl() + ". Emails left today: " + MailApp.getRemainingDailyQuota());
}
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
