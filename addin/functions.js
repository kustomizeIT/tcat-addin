// tcat Mail-Flag (Outlook Web Add-in, ExecuteFunction).
// Klick auf "An tcat übergeben" in der Verfassen-Maske:
//   - Kategorie "tcat" NICHT vorhanden  -> setzen (Mail wird an tcat übergeben)
//   - Kategorie "tcat" schon vorhanden  -> entfernen (Toggle)
// Die Kategorie wandert mit der Mail in die gesendeten Objekte; der tcat
// Sent-Items-Scan (klassifiziere, Regel 0) nimmt geflaggte Mails IMMER als
// Vorschlag in den Capture-Feed, unabhängig von Blacklist und Zeitfenster.
// Kein Netzwerk-Call, keine tcat-Anmeldedaten, nur Office.js im eigenen Postfach.

var TCAT_KATEGORIE = "tcat";

function _tcatMeldung(text) {
  try {
    Office.context.mailbox.item.notificationMessages.addAsync("tcatflag", {
      type: "informationalMessage",
      message: text,
      persistent: false
    });
  } catch (e) {
    // Notification ist Kosmetik: ohne sie trotzdem sauber abschliessen.
  }
}

function flagTcat(event) {
  var item = Office.context.mailbox.item;

  if (!item.categories || !item.categories.addAsync) {
    _tcatMeldung("Kategorie-API in diesem Outlook nicht verfügbar.");
    event.completed({ allowEvent: true });
    return;
  }

  item.categories.getAsync(function (res) {
    if (res.status !== Office.AsyncResultStatus.Succeeded) {
      _tcatMeldung("Kategorien konnten nicht gelesen werden.");
      event.completed({ allowEvent: true });
      return;
    }
    var vorhanden = (res.value || []).some(function (k) {
      return String(k).toLowerCase() === TCAT_KATEGORIE;
    });

    if (vorhanden) {
      item.categories.removeAsync([TCAT_KATEGORIE], function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) {
          _tcatMeldung("tcat-Flag entfernt.");
        } else {
          _tcatMeldung("tcat-Flag konnte nicht entfernt werden.");
        }
        event.completed({ allowEvent: true });
      });
    } else {
      item.categories.addAsync([TCAT_KATEGORIE], function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) {
          _tcatMeldung("tcat-Flag gesetzt — Mail wird an tcat übergeben.");
        } else {
          _tcatMeldung("tcat-Flag konnte nicht gesetzt werden.");
        }
        event.completed({ allowEvent: true });
      });
    }
  });
}
