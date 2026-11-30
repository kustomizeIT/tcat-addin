# tcat Mail-Flag (Outlook Web Add-in)

Beim Schreiben einer Mail Button **"An tcat übergeben"** klicken:
`Office.js` setzt die Kategorie `tcat` auf den Entwurf (erneuter Klick = Flag entfernen).
Die Kategorie wandert mit der Mail in die gesendeten Objekte. Der tcat-Sent-Items-Scan
(`sentitems.py`, Regel 0) nimmt geflaggte Mails **immer** als Vorschlag (A_AUFGABE) in den
Capture-Feed — unabhängig von Blacklist-Regeln und Zeitfenster (Extra-Scan ohne Datumsfilter).

Kein Netzwerk-Call, keine tcat-Anmeldedaten: nur Office.js im eigenen Postfach.

## Dateien
- `addin/manifest.xml` — Manifest v1, MessageComposeCommandSurface (ExecuteFunction `flagTcat`)
- `addin/functions.js` — FunctionFile: Kategorie setzen/entfernen + Benachrichtigung
- `addin/placeholder.html` — nur für FormSettings (kein Taskpane nötig)

## Hosting
Dieses Repo ist absichtlich ÖFFENTLICH (Outlook muss Add-in-Dateien ohne Anmeldung per
HTTPS laden). URLs im Manifest:
`https://raw.githubusercontent.com/kustomizeIT/tcat-addin/main/addin/…`
Icons kommen vom jsDelivr-CDN (Twemoji-Flagge).

## Installation (Outlook im Browser / OWA)
1. `manifest.xml` lokal herunterladen (Repro auf Code-Ansicht → Raw/Download).
2. In Outlook Web: **Zahnrad → Einstellungen → Add-Ins** (bzw. "Integrierte Apps" →
   "Meine Add-Ins").
3. **+ Benutzerdefiniertes Add-In hinzufügen → Aus Datei hinzufügen** und die lokale
   `manifest.xml` hochladen.
4. Beim **Schreiben** einer Mail erscheint unten im Fenster (Tab "Nachricht") die Gruppe
   **tcat** mit dem Button **"An tcat übergeben"**.

### Voraussetzungen
- Exchange Online / M365 (gegeben bei Daves Tenant).
- "Benutzerdefinierte Add-Ins" müssen erlaubt sein (persönliches Sideloading; bei
  gesperrter Richtlinie im Microsoft 365 Admin Center unter
  "Integrierte Apps" → Bereitstellung eigener Apps aktivieren).
- Outlook im Browser benutzt automatisch die neueste Web-Plattform (Kategorie-API
  `item.categories` verfügbar).

### Optional: Master-Kategorie mit Farbe
Damit geflaggte Mails im Postausgang farblich sichtbar sind, einmalig in OWA
(Einstellungen → Postfach → Kategorien) die Kategorie **tcat** anlegen (z.B. Cyan).
Ohne Master-Kategorie funktioniert das Flag trotzdem (Graph liest die Item-Kategorie).

## Backend (tcat, Repo kustomizeIT/tcat — privat)
- `sentitems.py`: `klassifiziere(..., kategorien=...)` — Regel 0 vor Blacklist:
  Flag gewinnt bewusst (Dave hat beim Schreiben entschieden).
- `SentItemsScanner.lies_flagged()`: Graph-Filter `categories/any(c:c eq 'tcat')`,
  kein Zeitfenster, Fehler isoliert.
- `scanne()`: Flag-Scan wird zugemischt, Dubletten nach id, Seen-Logik unverändert.
