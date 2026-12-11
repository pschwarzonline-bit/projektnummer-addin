/*
 * Projektnummer-Prüfung für Outlook (Smart Alerts, OnMessageSend) – Version 1.2
 * Prüft beim Senden, ob im Betreff eine Projektnummer steht:
 *   B oder H, gefolgt von 5 oder 6 Ziffern, z. B. B236191, H07117
 * Fehlt sie, fragt Outlook nach: zurück zum Entwurf oder trotzdem senden.
 *
 * Neu in 1.1:
 *  - Die Prüfung wird nie mehr hängen bleiben: Kommt Outlook nicht innerhalb
 *    von 4 Sekunden mit dem Betreff zurück, wird die Mail durchgelassen.
 *  - Jeder Fehler im Skript lässt die Mail ebenfalls durch, statt zu blockieren.
 *  - Jede Mail wird genau einmal freigegeben oder angehalten (kein Doppelaufruf).
 */

var PROJEKTNUMMER = /(^|[^A-Za-z0-9])[BbHh]\d{5,6}(?!\d)/;
var MAX_WARTEZEIT_MS = 4000;

function onMessageSendHandler(event) {
  var erledigt = false;

  function abschliessen(optionen) {
    if (erledigt) return;
    erledigt = true;
    try {
      event.completed(optionen);
    } catch (e) {
      /* nichts mehr zu tun */
    }
  }

  // Notbremse: wenn Outlook zu lange braucht, Mail durchlassen
  var timer = setTimeout(function () {
    abschliessen({ allowEvent: true });
  }, MAX_WARTEZEIT_MS);

  try {
    Office.context.mailbox.item.subject.getAsync(function (result) {
      clearTimeout(timer);
      try {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          abschliessen({ allowEvent: true });
          return;
        }
        var betreff = result.value || "";
        if (PROJEKTNUMMER.test(betreff)) {
          abschliessen({ allowEvent: true });
        } else {
          abschliessen({
            allowEvent: false,
            errorMessage:
              "Im Betreff steht keine Projektnummer (z. B. B236191 oder H07117). " +
              "Möchtest du eine eintragen? Sonst kannst du die Mail trotzdem senden."
          });
        }
      } catch (e) {
        abschliessen({ allowEvent: true });
      }
    });
  } catch (e) {
    clearTimeout(timer);
    abschliessen({ allowEvent: true });
  }
}

// Registrierung direkt beim Laden (so verlangt es Microsoft) ...
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
// ... und zur Sicherheit noch einmal, sobald Office bereit ist
Office.onReady(function () {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
});
