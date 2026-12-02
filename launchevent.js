/*
 * Trail Check - Outlook add-in (new Outlook, classic Outlook, Outlook on the web)
 *
 * On Send: scans the subject and your new text (not the quoted thread) for
 * "trail"/"trails". If found, Outlook shows a "did you mean trial?" prompt with
 * "Send Anyway" / "Don't Send" buttons.
 *
 * Ribbon button "Check trail/trial": runs the same check while drafting.
 *
 * Everything runs inside Outlook - no email content is sent anywhere.
 * Written in plain ES5 so it also runs in classic Outlook's JavaScript-only runtime.
 */

// If one of these words comes directly before "trail", it's treated as intentional.
var ALLOWED_PRECEDING = ["audit", "paper", "data", "nature", "walking", "hiking",
                         "coastal", "cycle", "heritage"];

function findTrails(text) {
  var hits = [];
  if (!text) return hits;
  var re = /\btrails?\b/gi;
  var m;
  while ((m = re.exec(text)) !== null) {
    var before = text.slice(Math.max(0, m.index - 40), m.index);
    var pw = before.match(/([A-Za-z]+)[^A-Za-z]*$/);
    if (pw && ALLOWED_PRECEDING.indexOf(pw[1].toLowerCase()) !== -1) continue;
    var start = Math.max(0, m.index - 25);
    var snippet = text.slice(start, m.index + m[0].length + 25).replace(/\s+/g, " ");
    hits.push(snippet.replace(/^\s+|\s+$/g, ""));
  }
  return hits;
}

// Drop the quoted reply/forward thread so other people's text isn't checked.
function stripQuotedThread(text) {
  if (!text) return "";
  var re = /(^|\n)[ \t]*(From:[^\n]*\r?\n[ \t]*(Sent|Date):|_{10,}|-{2,}[ \t]*Original Message[ \t]*-{2,})/i;
  var m = re.exec(text);
  return m ? text.slice(0, m.index) : text;
}

function scanItem(callback) {
  var item = Office.context.mailbox.item;
  item.subject.getAsync(function (s) {
    var subject = s.status === Office.AsyncResultStatus.Succeeded ? (s.value || "") : "";
    item.body.getAsync(Office.CoercionType.Text, function (b) {
      var body = b.status === Office.AsyncResultStatus.Succeeded ? (b.value || "") : "";
      callback(findTrails(subject).concat(findTrails(stripQuotedThread(body))));
    });
  });
}

function onMessageSendHandler(event) {
  try {
    scanItem(function (hits) {
      try {
        if (hits.length === 0) {
          event.completed({ allowEvent: true });
          return;
        }
        var msg = 'Found ' + hits.length + ' use(s) of "trail" - did you mean "trial"?';
        for (var i = 0; i < hits.length && i < 3; i++) {
          msg += '\n "...' + hits[i] + '..."';
        }
        if (hits.length > 3) msg += "\n (+" + (hits.length - 3) + " more)";
        if (msg.length > 500) msg = msg.slice(0, 497) + "...";
        event.completed({ allowEvent: false, errorMessage: msg });
      } catch (e) {
        event.completed({ allowEvent: true }); // never block sending because of a bug
      }
    });
  } catch (e) {
    event.completed({ allowEvent: true });
  }
}

function checkNow(event) {
  var done = function () { event.completed(); };
  try {
    scanItem(function (hits) {
      var item = Office.context.mailbox.item;
      var details;
      if (hits.length === 0) {
        details = {
          type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
          message: 'No "trail" found - all clear.',
          icon: "Icon.16x16",
          persistent: false
        };
      } else {
        var m = hits.length + ' x "trail" - did you mean "trial"? e.g. "...' + hits[0] + '..."';
        if (m.length > 150) m = m.slice(0, 147) + "...";
        details = {
          type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
          message: m
        };
      }
      item.notificationMessages.replaceAsync("trailCheck", details, done);
    });
  } catch (e) {
    done();
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
Office.actions.associate("checkNow", checkNow);
