# Paperless – Belege, Rechnungen & Finanzen für Kleinunternehmer

Eine Web-App (PWA) für Handy, Tablet und PC. Sie lässt sich wie eine normale App auf dem Startbildschirm installieren und funktioniert auch offline, zum Beispiel auf dem Flohmarkt.

## Funktionen

- **📷 Belege fotografieren oder als PDF hochladen:** Foto direkt mit der Handykamera aufnehmen oder Rechnungen als PDF (z. B. aus E-Mails) bzw. als Bild hochladen. Der Beleg wird gleich mit einer Buchung verknüpft. Du kannst Belege auch erst fotografieren und später zuordnen.
- **📒 Buchungen:** Einnahmen und Ausgaben mit Kategorie, Zahlungsart und Belegen erfassen. Mit Filter, Suche und Hinweis auf „Ausgaben ohne Beleg“.
- **🧾 Rechnungen:** Positionen eingeben, Summe wird automatisch berechnet. Drucken als **Bon** (Thermodrucker 58/80 mm) oder auf **A4** bzw. als PDF speichern. Bezahlte Rechnungen werden automatisch als Einnahme gebucht.
  - Hinweis nach § 19 UStG, fortlaufende Rechnungsnummern, Leistungsdatum
  - Jedes Gerät hat ein eigenes Kürzel (A, B, …). So bleiben die Nummern eindeutig, auch wenn mehrere Geräte gleichzeitig offline verkaufen.
  - Rechnungen lassen sich nach dem Erstellen nicht mehr ändern (GoBD). Bei Fehlern stornierst du und erstellst eine neue.
- **📊 Finanzübersicht:** Einnahmen, Ausgaben, Gewinn, Monatsverlauf, Ausgaben nach Kategorie, Kleinunternehmergrenzen (25.000 € / 100.000 €).
- **☁️ OneDrive-Sync:** Alle Daten und Belegfotos liegen im Ordner `Apps/Paperless` deines OneDrive und werden auf allen Geräten abgeglichen.
- **🗂️ Export:** CSV für die EÜR, ZIP-„Steuer-Paket“ mit CSV, allen Belegen (sinnvoll benannt) und Rechnungen sowie ein JSON-Komplett-Backup.

## 1. Online stellen (nötig für Kamera-App-Modus & OneDrive)

Die App besteht nur aus statischen Dateien. Sie muss über **HTTPS** erreichbar sein. Am einfachsten geht das kostenlos mit GitHub Pages:

1. Neues GitHub-Repository anlegen, z. B. `paperless`, und alle Dateien aus diesem Ordner hochladen.
2. Im Repository: *Settings → Pages → Branch: main / root → Save*.
3. Nach etwa einer Minute ist die App unter `https://DEIN-NAME.github.io/paperless/` erreichbar.

Alternativ gehen auch Netlify, Cloudflare Pages oder jeder andere Webspace mit HTTPS.

**Auf dem Handy installieren:** Seite öffnen. Auf dem iPhone in Safari *Teilen → Zum Home-Bildschirm*, auf Android in Chrome *⋮ → App installieren*.

## 2. OneDrive einrichten (einmalig, ca. 5 Minuten)

Microsoft verlangt für jede App, die auf OneDrive zugreift, eine eigene, kostenlose „App-Registrierung“:

1. <https://entra.microsoft.com> öffnen und mit deinem Microsoft-Konto anmelden. Dann *Anwendungen → App-Registrierungen → Neue Registrierung*.
2. Name: `Paperless`.
   Unterstützte Kontotypen: **„Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten“**.
3. Umleitungs-URI: Plattform **„Single-Page-Anwendung (SPA)“**, Adresse = die URL deiner App, z. B. `https://DEIN-NAME.github.io/paperless/`. Diese URL wird dir in der App unter *Mehr → OneDrive* auch angezeigt.
4. *Registrieren*, dann die **Anwendungs-ID (Client-ID)** kopieren.
5. In der App unter *Mehr → OneDrive-Synchronisierung* die Client-ID einfügen und auf **Mit OneDrive verbinden** tippen.
6. Auf jedem weiteren Gerät: App öffnen, dieselbe Client-ID eintragen, mit demselben Microsoft-Konto anmelden und ein **anderes Geräte-Kürzel** wählen (B, C, …).

Die App bekommt nur Zugriff auf ihren eigenen Ordner `Apps/Paperless`, nicht auf deine übrigen Dateien. Der Ordnername entspricht dem Namen der App-Registrierung bei Microsoft.

**So funktioniert der Sync:** Jede Änderung wird nach wenigen Sekunden hochgeladen, außerdem beim Öffnen der App und alle 5 Minuten. Offline erfasste Daten werden automatisch übertragen, sobald wieder Internet da ist. Bei Konflikten gewinnt der neuere Stand pro Eintrag.
Hinweis: Microsoft beschränkt die Anmeldung bei solchen Browser-Apps auf 24 Stunden. Danach erscheint oben „🔑 Neu anmelden“. Ein Tipp genügt, deine Daten bleiben erhalten.

## 3. Drucken auf dem Flohmarkt

- **Bon-Drucker (58/80 mm):** Funktioniert mit Druckern, die das Handy als normalen Drucker erkennt, also über AirPrint (iPhone) oder Mopria bzw. eine Druck-Plugin-App (Android). Die Papierbreite stellst du unter *Mehr → Dieses Gerät* ein.
- **A4 / PDF:** „A4 drucken / PDF“ nutzen und im Druckdialog „Als PDF speichern“ wählen. Das PDF kannst du dann z. B. per E-Mail oder Messenger verschicken.

## Rechtlicher Hinweis

Die App hilft bei der Belegablage und der Einnahmen-Überschuss-Rechnung. Sie ersetzt keine Steuerberatung und ist **keine zertifizierte Kasse** (TSE). Wenn du ein elektronisches Kassensystem brauchst, kläre das bitte mit deiner Steuerberatung. Belege und Rechnungen müssen in der Regel 8 bis 10 Jahre aufbewahrt werden. Mach deshalb zusätzlich ab und zu ein Backup.

## Dateien

| Datei | Inhalt |
|---|---|
| `index.html` | Grundgerüst |
| `app.js` | Gesamte Logik: Datenbank, Ansichten, Rechnungen, OneDrive-Sync, Export |
| `styles.css` | Design inkl. Druck-Layouts (A4 & Bon) |
| `sw.js` | Offline-Modus |
| `manifest.webmanifest`, `icons/` | App-Installation |
