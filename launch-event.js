// Runs when someone presses Send. Outlook loads this file on its own, so it stays plain JavaScript with no imports.
// vite.config.ts fills in the two settings from .env.local and serves the result as /launch-event.js.
var REMINDER = "external"; // all, external or off
var INTERNAL_DOMAINS = "btsgb.com"; // comma separated
var JOB_NUMBER = /\bJ\d{6}\b/i; // same rule as lib/job-number.ts

function isOutside(address) {
  var domain = String(address || "").toLowerCase().split("@")[1];
  // Some internal groups have no normal address.
  if (!domain) return false;
  return INTERNAL_DOMAINS.toLowerCase().split(/[\s,]+/).indexOf(domain) === -1;
}

function onMessageSendHandler(event) {
  var item = Office.context.mailbox.item;
  var allow = function () {
    event.completed({ allowEvent: true });
  };
  var remind = function () {
    event.completed({
      allowEvent: false,
      errorMessage: "This email has no job number in the subject. Add one, or send it anyway if it isn't about a job.",
      cancelLabel: "Add job number", // 20 characters at most
      commandId: "composeButton", // the button in the manifest that opens the pane
    });
  };
  // Anything that can't be read lets the email go: the reminder must never hold it up.
  var read = function (field, next) {
    field.getAsync(function (result) {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return allow();
      next(result.value);
    });
  };

  if (REMINDER !== "all" && REMINDER !== "external") return allow();
  read(item.subject, function (subject) {
    if (JOB_NUMBER.test(subject)) return allow();
    if (REMINDER === "all") return remind();
    read(item.to, function (to) {
      read(item.cc, function (cc) {
        read(item.bcc, function (bcc) {
          var outside = to.concat(cc, bcc).some(function (person) {
            return isOutside(person.emailAddress);
          });
          if (outside) remind();
          else allow();
        });
      });
    });
  });
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
