# Projektnummer-Prüfung für das neue Outlook

Beim Klick auf **Senden** prüft das Add-in, ob im Betreff eine Projektnummer steht:
**B oder H, dann 5 oder 6 Ziffern** (z. B. B236191, H07117).

- Nummer vorhanden → die Mail geht normal raus.
- Keine Nummer → Outlook zeigt einen Hinweis mit zwei Knöpfen:
  - **Nicht senden** → zurück zum Entwurf, Nummer eintragen
  - **Trotzdem senden** → die Mail geht ohne Nummer raus

## Dateien

| Datei | Zweck |
|---|---|
| manifest.xml | Wird in Outlook installiert |
| commands.html, launchevent.js, icon-*.png | Müssen im Internet liegen (https) |

## 1. Dateien online stellen (GitHub Pages, kostenlos)

1. Auf github.com ein neues **öffentliches** Repository mit dem Namen **projektnummer-addin** anlegen.
2. Die Dateien **commands.html, launchevent.js** und alle **icon-*.png** hochladen („Add file“ → „Upload files“).
3. Im Repository: **Settings → Pages** → Source „Deploy from a branch“, Branch **main**, Ordner **/ (root)** → Save.
4. Nach etwa einer Minute prüfen, ob sich diese Adresse öffnet:
   https://pschwarzonline-bit.github.io/projektnummer-addin/commands.html

Liegen die Dateien woanders (z. B. auf einem Firmenserver), in der manifest.xml alle Adressen
`https://pschwarzonline-bit.github.io/projektnummer-addin` durch die neue Adresse ersetzen.

## 2. Add-in im neuen Outlook installieren

1. Im Browser **https://aka.ms/olksideload** öffnen (mit dem Firmenkonto angemeldet).
   Es öffnet sich Outlook im Web mit dem Fenster „Add-Ins für Outlook“.
2. Links **Meine Add-Ins** wählen, ganz unten bei „Benutzerdefinierte Add-Ins“
   auf **+ Benutzerdefiniertes Add-In hinzufügen → Aus Datei hinzufügen…** klicken.
3. Die **manifest.xml** auswählen und bestätigen.
4. Outlook neu starten. Das Add-in gilt dann auch im neuen Outlook auf dem Rechner.

Fehlt der Punkt „Benutzerdefiniertes Add-In hinzufügen“, hat die IT das gesperrt.
Dann kann die IT die manifest.xml im **Microsoft 365 Admin Center → Einstellungen →
Integrierte Apps → Benutzerdefinierte Apps hochladen** für dich oder alle verteilen.

## 3. Testen

- Neue Mail ohne Nummer im Betreff → Senden → der Hinweis muss kommen.
- Neue Mail mit „B236191“ im Betreff → Senden → die Mail geht ohne Rückfrage raus.

## Muster ändern

In der launchevent.js steht in der Zeile `var PROJEKTNUMMER = ...` das Prüfmuster:
`[BbHh]\d{5,6}`. Für weitere Buchstaben diese in die eckigen Klammern schreiben,
z. B. `[BbHhVv]`. Danach die Datei auf GitHub neu hochladen.
