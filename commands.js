/* Ribbon button: opens the form (taskpane.html) in a pop-up window,
 * then builds the email from what the form sends back. */
var DIALOG_HEIGHT = 75;   // % of screen
var DIALOG_WIDTH  = 30;   // % of screen

Office.onReady(function () {});

function notify(text) {
  try {
    Office.context.mailbox.item.notificationMessages.replaceAsync("mpcMsg", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: text.slice(0, 150), icon: "Icon16", persistent: false
    });
  } catch (e) { /* not supported here - ignore */ }
}

function isCompose(item) { return item && item.subject && typeof item.subject.setAsync === "function"; }

function callAsync(fn) {
  return new Promise(function (resolve, reject) {
    fn(function (r) {
      if (!r || r.status === Office.AsyncResultStatus.Succeeded) resolve(r); else reject(r.error);
    });
  });
}

function rec(list) { return (list || []).map(function (a) { return { emailAddress: a, displayName: a }; }); }

function buildInOutlook(email) {
  var mailbox = Office.context.mailbox, item = mailbox.item;
  if (isCompose(item)) {
    var jobs = [
      callAsync(function (cb) { item.to.addAsync(rec(email.to), cb); }),
      callAsync(function (cb) { item.subject.setAsync(email.subject, cb); }),
      callAsync(function (cb) { item.body.prependAsync(email.html, { coercionType: Office.CoercionType.Html }, cb); })
    ];
    if (email.cc && email.cc.length) jobs.push(callAsync(function (cb) { item.cc.addAsync(rec(email.cc), cb); }));
    return Promise.all(jobs);
  }
  mailbox.displayNewMessageForm({ toRecipients: email.to, ccRecipients: email.cc || [], subject: email.subject, htmlBody: email.html });
  return Promise.resolve();
}

function openForm(event) {
  var p = Office.context.mailbox.userProfile || {};
  var url = window.location.href.split("?")[0].replace(/commands\.html$/i, "taskpane.html") +
            "?dialog=1&name=" + encodeURIComponent(p.displayName || "") +
            "&email=" + encodeURIComponent(p.emailAddress || "") + "&v=" + Date.now();
  var finished = false;
  function finish() { if (!finished) { finished = true; event.completed(); } }

  Office.context.ui.displayDialogAsync(url, { height: DIALOG_HEIGHT, width: DIALOG_WIDTH, displayInIframe: false }, function (res) {
    if (res.status !== Office.AsyncResultStatus.Succeeded) {
      notify("Couldn't open the form: " + (res.error && res.error.message ? res.error.message : "unknown error"));
      finish();
      return;
    }
    var dlg = res.value;
    dlg.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
      var msg;
      try { msg = JSON.parse(arg.message); } catch (e) { msg = {}; }
      if (msg.action === "create") {
        dlg.close();
        buildInOutlook(msg.email).then(finish).catch(function (err) {
          notify("Couldn't create the email: " + (err && err.message ? err.message : "unknown error"));
          finish();
        });
      } else {
        dlg.close();
        finish();
      }
    });
    dlg.addEventHandler(Office.EventType.DialogEventReceived, finish);  // user closed the window
  });
}

/* Make the function visible to Outlook (classic + new) */
window.openForm = openForm;
if (Office.actions && Office.actions.associate) {
  Office.onReady(function () { Office.actions.associate("openForm", openForm); });
}
