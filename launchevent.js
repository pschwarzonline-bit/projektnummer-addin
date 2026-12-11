/*
 * Projektnummer-Prüfung für Outlook (Smart Alerts, OnMessageSend)
 * Prüft beim Senden, ob im Betreff eine Projektnummer steht:
 *   B oder H, gefolgt von 5 oder 6 Ziffern, z. B. B236191, H07117
 * Fehlt sie, fragt Outlook nach: zurück zum Entwurf oder trotzdem senden.
 */

// Muster: B oder H + 5-6 Ziffern, nicht Teil eines längeren Worts/einer längeren Zahl
var PROJEKTNUMMER = /(^|[^A-Za-z0-9])[BbHh]\d{5,6}(?!\d)/;

function onMessageSendHandler(event) {
  Office.context.mailbox.item.subject.getAsync(
    { asyncContext: event },
    function (result) {
      var ev = result.asyncContext;
      var betreff =
        result.status === Office.AsyncResultStatus.Succeeded ? result.value || "" : "";

      if (PROJEKTNUMMER.test(betreff)) {
        ev.completed({ allowEvent: true });
      } else {
        ev.completed({
          allowEvent: false,
          errorMessage:
            "Im Betreff steht keine Projektnummer (z. B. B236191 oder H07117). " +
            "Möchtest du eine eintragen? Sonst kannst du die Mail trotzdem senden."
        });
      }
    }
  );
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
