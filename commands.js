/*
 * Email Classification add-in for Outlook.
 *
 * - The "Classify" menu puts a tag at the start of the subject, e.g. "[Confidential] Q4 plan",
 *   and sets the internet header X-Classification so mail flow rules can act on it.
 * - On send, emails without a tag are blocked with a message asking the user to classify.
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
      return showNotice("This email is classified as " + level + ".");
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

function onMessageSendHandler(event) {
  getSubject()
    .then(function (subject) {
      var level = levelFromSubject(subject);
      if (!level) {
        event.completed({
          allowEvent: false,
          errorMessage:
            "Please classify this email before sending. Choose Classify > Public, Internal, External or Confidential on the ribbon."
        });
        return;
      }
      // The user may have typed the tag by hand, so make sure the header matches it.
      return setHeader(level).then(function () {
        event.completed({ allowEvent: true });
      });
    })
    .catch(function () {
      // If Outlook can't read the subject, let the email go rather than block mail.
      event.completed({ allowEvent: true });
    });
}

// Register the functions named in manifest.xml.
if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
  Office.actions.associate("classifyPublic", classifyPublic);
  Office.actions.associate("classifyInternal", classifyInternal);
  Office.actions.associate("classifyExternal", classifyExternal);
  Office.actions.associate("classifyConfidential", classifyConfidential);
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(function () {});
}
