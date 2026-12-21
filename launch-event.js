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

var GIVE_UP_MS = 5000; // Outlook waits on this handler, so it must always answer

function onMessageSendHandler(event) {
  var answered = false;
  var finish = function (options) {
    if (answered) return;
    answered = true;
    try {
      event.completed(options);
    } catch (e) {
      // Nothing more can be done: Outlook offers Send Anyway after its own wait.
    }
  };
  // Anything that fails or is slow lets the email go: the reminder must never hold it up.
  var allow = function () {
    finish({ allowEvent: true });
  };
  var remind = function () {
    var options = {
      allowEvent: false,
      errorMessage: "This email has no job number in the subject. Add one, or send it anyway if it isn't about a job.",
    };
    // The button that opens the pane needs Mailbox 1.14. Older versions show only the standard buttons.
    if (Office.context.requirements && Office.context.requirements.isSetSupported("Mailbox", "1.14")) {
      options.cancelLabel = "Add job number"; // 20 characters at most
      options.commandId = "composeButton"; // the button in the manifest that opens the pane
    }
    finish(options);
  };
  var read = function (field, next) {
    if (!field || typeof field.getAsync !== "function") return allow();
    field.getAsync(function (result) {
      try {
        if (!result || result.status !== Office.AsyncResultStatus.Succeeded) return allow();
        next(result.value);
      } catch (e) {
        allow();
      }
    });
  };

  if (typeof setTimeout === "function") setTimeout(allow, GIVE_UP_MS);
  try {
    if (REMINDER !== "all" && REMINDER !== "external") return allow();
    var item = Office.context.mailbox.item;
    read(item.subject, function (subject) {
      if (JOB_NUMBER.test(subject || "")) return allow();
      if (REMINDER === "all") return remind();
      read(item.to, function (to) {
        read(item.cc, function (cc) {
          read(item.bcc, function (bcc) {
            var everyone = [].concat(to || [], cc || [], bcc || []);
            var outside = everyone.some(function (person) {
              return isOutside(person && person.emailAddress);
            });
            if (outside) remind();
            else allow();
          });
        });
      });
    });
  } catch (e) {
    allow();
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
