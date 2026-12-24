/* MPC Delivery Request - Outlook add-in
 * ---- Settings: change these in one place ---- */
var SHIPPING_EMAIL = "shipping@mpcmech.com";
var GREETING = "Shipping,";
var SUBJECT_LINE = "Delivery request";
var EMAIL_DOMAIN = "mpcmech.com";   // requester's email = first initial + last name @ this domain
/* -------------------------------------------- */

var DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
var REQUIRED = [
  ["requestedBy", "Requested by"],
  ["deliveryDate", "Delivery date"],
  ["jobName", "Job name"],
  ["jobNumber", "Job number"],
  ["material", "Material / equipment"]
];

function $(id) { return document.getElementById(id); }
function val(id) { return $(id).value.trim(); }

function esc(s) {
  return String(s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/\r?\n/g, "<br>");
}

/* "2026-11-24" -> "Tuesday 11.24.2026" (parsed as a local date, no time-zone shift) */
function formatDate(iso) {
  var p = iso.split("-");
  if (p.length !== 3) return null;
  var d = new Date(+p[0], +p[1] - 1, +p[2]);
  if (isNaN(d.getTime())) return null;
  return DAYS[d.getDay()] + " " + (d.getMonth() + 1) + "." + d.getDate() + "." + d.getFullYear();
}

/* "6am" -> " at 6am", "am" -> " am" */
function formatTime(t) {
  if (!t) return "";
  return /^\d/.test(t) ? " at " + t : " " + t;
}


/* "Jim Suterko" -> "jsuterko@mpcmech.com" (MPC's address pattern).
 * Middle names/initials are ignored; returns "" if only one name is given. */
function emailFromName(name) {
  var parts = name.replace(/\(.*?\)/g, "").trim().split(/\s+/).filter(Boolean);
  if (parts.length < 2) return "";
  var first = parts[0].replace(/[^a-z]/gi, "");
  var last = parts[parts.length - 1].replace(/[^a-z]/gi, "");
  if (!first || !last) return "";
  return (first.charAt(0) + last).toLowerCase() + "@" + EMAIL_DOMAIN;
}

function buildEmail() {
  var requester = val("requestedBy");
  var when = formatDate(val("deliveryDate")) + formatTime(val("deliveryTime"));
  var contact = val("contact") || requester;
  var notes = val("instructions");

  var lines =
    "Job&#8212;" + esc(val("jobName") + " " + val("jobNumber")) + "<br>" +
    "Contact&#8212;" + esc(contact) + "<br>" +
    "Material&#8212;" + esc(val("material"));
  if (notes) lines += "<br>Instructions&#8212;" + esc(notes);

  var html =
    '<div style="font-family:Aptos,Calibri,sans-serif;font-size:11pt">' +
    "<p>" + esc(GREETING) + "</p>" +
    "<p>" + esc(requester) + " is requesting a delivery for " + esc(when) + ".</p>" +
    "<p>" + lines + "</p><p>&nbsp;</p></div>";

  var to = [SHIPPING_EMAIL];
  var cc = emailFromName(requester);
  if (cc && cc.toLowerCase() !== SHIPPING_EMAIL) to.push(cc);

  return { to: to, subject: SUBJECT_LINE, html: html };
}

function validate() {
  var missing = [];
  document.querySelectorAll(".invalid").forEach(function (el) { el.classList.remove("invalid"); });
  REQUIRED.forEach(function (f) {
    if (!val(f[0])) { missing.push(f[1]); $(f[0]).classList.add("invalid"); }
  });
  if (missing.length) return "Please fill in: " + missing.join(", ") + ".";
  if (!formatDate(val("deliveryDate"))) { $("deliveryDate").classList.add("invalid"); return "Please pick a valid delivery date."; }
  return null;
}

function showMessage(text, kind) {
  var m = $("message");
  m.textContent = text;
  m.className = kind;
  m.hidden = !text;
}

function isCompose(item) {
  return item && item.subject && typeof item.subject.setAsync === "function";
}

function callAsync(fn) {
  return new Promise(function (resolve, reject) {
    fn(function (r) {
      if (!r || r.status === Office.AsyncResultStatus.Succeeded) resolve(r);
      else reject(r.error);
    });
  });
}


/* ---------- pop-up window mode (opened from the ribbon button) ---------- */
var IN_DIALOG = /[?&]dialog=1/.test(window.location.search);
function qp(name) {
  var m = new RegExp("[?&]" + name + "=([^&]*)").exec(window.location.search);
  return m ? decodeURIComponent(m[1].replace(/\+/g, " ")) : "";
}
function sendToOutlook(email) {
  Office.context.ui.messageParent(JSON.stringify({ action: "create", email: email }));
}
function cancelDialog() {
  if (IN_DIALOG) Office.context.ui.messageParent(JSON.stringify({ action: "cancel" }));
}
function myProfile() {
  if (IN_DIALOG) return { displayName: qp("name"), emailAddress: qp("email") };
  return Office.context.mailbox.userProfile;
}

function createEmail(e) {
  if (e) e.preventDefault();
  var problem = validate();
  if (problem) { showMessage(problem, "error"); return; }

  var email = buildEmail();
  if (IN_DIALOG) { sendToOutlook(email); return; }
  var mailbox = Office.context.mailbox;
  var item = mailbox.item;

  if (isCompose(item)) {
    /* Writing a new email: fill this one in, above any signature */
    var to = email.to.map(function (a) { return { emailAddress: a, displayName: a }; });
    Promise.all([
      callAsync(function (cb) { item.to.addAsync(to, cb); }),
      callAsync(function (cb) { item.subject.setAsync(email.subject, cb); }),
      callAsync(function (cb) { item.body.prependAsync(email.html, { coercionType: Office.CoercionType.Html }, cb); })
    ]).then(function () {
      showMessage("Done. The request is filled in on this email. Check it and click Send.", "ok");
    }).catch(function (err) {
      showMessage("Couldn't fill in this email: " + (err && err.message ? err.message : "unknown error"), "error");
    });
  } else {
    /* Reading an email: open a new message window */
    mailbox.displayNewMessageForm({
      toRecipients: email.to,
      subject: email.subject,
      htmlBody: email.html
    });
    showMessage("Done. Your email is open in a new window. Check it and click Send.", "ok");
  }
}

function clearForm() {
  $("form").reset();
  document.querySelectorAll(".invalid").forEach(function (el) { el.classList.remove("invalid"); });
  showMessage("", "");
  $("requestedBy").focus();
}

function fillMe() {
  var p = myProfile();
  $("requestedBy").value = p.displayName || "";
}

Office.onReady(function () {
  $("form").addEventListener("submit", createEmail);
  ["input", "change"].forEach(function (ev) {
    $("form").addEventListener(ev, function (e) { if (e.target.classList) e.target.classList.remove("invalid"); });
  });
  $("clearBtn").addEventListener("click", clearForm);
  if (IN_DIALOG) {
    document.body.classList.add("dialog");
    $("cancelBtn").hidden = false;
    $("cancelBtn").addEventListener("click", cancelDialog);
  }
  $("meBtn").addEventListener("click", fillMe);
});
