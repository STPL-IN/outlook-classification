/*
 * Email Classification add-in for Outlook.
 *
 * - The "Classify" menu puts a tag at the start of the subject, e.g. "[Confidential] Q4 plan",
 *   and sets the internet header X-Classification so mail flow rules can act on it.
 * - New emails, replies and forwards start as [Internal] unless they already have a tag.
 * - On send, emails without a tag are blocked, and so are emails marked Internal that have
 *   recipients outside the company.
 *
 * Written without async/await so it also runs in classic Outlook for Windows,
 * which loads this file directly in its JavaScript-only runtime.
 */

var LEVELS = ["Public", "Internal", "External", "Confidential"];
var HEADER_NAME = "X-Classification";
// A tag at the start of the subject, optionally after reply/forward prefixes such as "RE: " or "FW: ".
// Group 1 = the prefixes, group 2 = the classification.
var TAG_PATTERN = /^((?:\s*(?:RE|FW|FWD|AW|WG)\s*:\s*)*)\s*\[(Public|Internal|External|Confidential)\]\s*/i;
var NOTICE_KEY = "classificationNotice";

// What each classification means. Shown in the banner at the top of the email (max ~150 characters).
var MEANINGS = {
  Public: "approved for anyone to see, including the public.",
  Internal: "for people inside Seit\u00f4n only.",
  External: "can be shared with people outside Seit\u00f4n.",
  Confidential: "sensitive information. Share only with named recipients who need it."
};

function meaningNotice(level, note) {
  return "Classified as " + level + (note ? " (" + note + ")" : "") + ": " + MEANINGS[level];
}

function getSubject() {
  return new Promise(function (resolve, reject) {
    Office.context.mailbox.item.subject.getAsync(function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value || "");
      } else {
        reject(result.error);
      }
    });
  });
}

function setSubject(subject) {
  return new Promise(function (resolve, reject) {
    Office.context.mailbox.item.subject.setAsync(subject, function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(result.error);
      }
    });
  });
}

// The header is a bonus for mail flow rules; failing to set it never stops the user.
function setHeader(level) {
  return new Promise(function (resolve) {
    var item = Office.context.mailbox.item;
    if (!item.internetHeaders) {
      resolve();
      return;
    }
    var headers = {};
    headers[HEADER_NAME] = level;
    item.internetHeaders.setAsync(headers, function () {
      resolve();
    });
  });
}

function showNotice(text) {
  return new Promise(function (resolve) {
    Office.context.mailbox.item.notificationMessages.replaceAsync(
      NOTICE_KEY,
      {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: text,
        icon: "Icon.16",
        persistent: false
      },
      function () {
        resolve();
      }
    );
  });
}

function levelFromSubject(subject) {
  var match = TAG_PATTERN.exec(subject || "");
  if (!match) {
    return null;
  }
  // Normalise the casing, e.g. "[confidential]" -> "Confidential".
  for (var i = 0; i < LEVELS.length; i++) {
    if (LEVELS[i].toLowerCase() === match[2].toLowerCase()) {
      return LEVELS[i];
    }
  }
  return null;
}

function applyLevel(level, event) {
  getSubject()
    .then(function (subject) {
      // Remove any existing tag (keeping "RE: " etc.), then put the new tag first.
      var withoutTag = subject.replace(TAG_PATTERN, "$1");
      var newSubject = ("[" + level + "] " + withoutTag).trim();
      return setSubject(newSubject);
    })
    .then(function () {
      return setHeader(level);
    })
    .then(function () {
      return showNotice(meaningNotice(level));
    })
    .catch(function (error) {
      return showNotice("Couldn't apply the classification: " + (error && error.message ? error.message : "unknown error"));
    })
    .then(function () {
      event.completed();
    });
}

function classifyPublic(event) {
  applyLevel("Public", event);
}

function classifyInternal(event) {
  applyLevel("Internal", event);
}

function classifyExternal(event) {
  applyLevel("External", event);
}

function classifyConfidential(event) {
  applyLevel("Confidential", event);
}

// Email domains that count as inside the company. Add more if Seiton uses other domains.
var INTERNAL_DOMAINS = ["seitontech.com"];

function isInternalAddress(address) {
  var email = (address || "").toLowerCase().trim();
  var at = email.lastIndexOf("@");
  if (at < 0) {
    // No domain (e.g. an internal contact or group) counts as inside the company.
    return true;
  }
  var domain = email.slice(at + 1);
  for (var i = 0; i < INTERNAL_DOMAINS.length; i++) {
    var d = INTERNAL_DOMAINS[i];
    if (domain === d || domain.slice(-(d.length + 1)) === "." + d) {
      return true;
    }
  }
  return false;
}

function getRecipients(field) {
  return new Promise(function (resolve, reject) {
    var item = Office.context.mailbox.item;
    if (!item[field] || !item[field].getAsync) {
      resolve([]);
      return;
    }
    item[field].getAsync(function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value || []);
      } else {
        reject(result.error);
      }
    });
  });
}

function getOutsideRecipients() {
  return Promise.all([getRecipients("to"), getRecipients("cc"), getRecipients("bcc")]).then(function (lists) {
    var outside = [];
    lists.forEach(function (list) {
      list.forEach(function (r) {
        if (!isInternalAddress(r.emailAddress)) {
          outside.push(r.emailAddress);
        }
      });
    });
    return outside;
  });
}

// Runs when a new email, reply or forward is opened: tags it [Internal] unless it already has a tag,
// and shows what the classification means.
function onNewMessageComposeHandler(event) {
  getSubject()
    .then(function (subject) {
      var existing = levelFromSubject(subject);
      if (existing) {
        return showNotice(meaningNotice(existing) + " To change it, use Apps > Email Classification.");
      }
      return setSubject(("[Internal] " + subject).trim())
        .then(function () {
          return setHeader("Internal");
        })
        .then(function () {
          return showNotice(meaningNotice("Internal", "default") + " To change it, use Apps > Email Classification.");
        });
    })
    .catch(function () {
      // If the default can't be applied, the send check still asks the user to classify.
    })
    .then(function () {
      event.completed();
    });
}

function onMessageSendHandler(event) {
  getSubject()
    .then(function (subject) {
      var level = levelFromSubject(subject);
      if (!level) {
        event.completed({
          allowEvent: false,
          errorMessage:
            "Please classify this email before sending. Choose Email Classification (under Apps on the ribbon) and pick Public, Internal, External or Confidential."
        });
        return;
      }
      var check = Promise.resolve([]);
      if (level === "Internal") {
        // If the recipients can't be read, don't block the email.
        check = getOutsideRecipients().catch(function () {
          return [];
        });
      }
      return check.then(function (outside) {
        if (outside.length > 0) {
          event.completed({
            allowEvent: false,
            errorMessage:
              "This email is marked Internal but is going to people outside Seiton (" +
              outside.slice(0, 3).join(", ") +
              (outside.length > 3 ? " and others" : "") +
              "). Change the classification to External, Public or Confidential before sending."
          });
          return;
        }
        // The user may have typed the tag by hand, so make sure the header matches it.
        return setHeader(level).then(function () {
          event.completed({ allowEvent: true });
        });
      });
    })
    .catch(function () {
      // If Outlook can't read the subject, let the email go rather than block mail.
      event.completed({ allowEvent: true });
    });
}

// Register the functions named in manifest.xml. This file is also loaded by help.html,
// where registering isn't needed, so errors here are ignored.
try {
  if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
    Office.actions.associate("classifyPublic", classifyPublic);
    Office.actions.associate("classifyInternal", classifyInternal);
    Office.actions.associate("classifyExternal", classifyExternal);
    Office.actions.associate("classifyConfidential", classifyConfidential);
    Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
    Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
  }
} catch (e) {}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(function () {});
}
