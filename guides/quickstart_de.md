# AutoBericht Schnellstart (DE)

## Selbstbeurteilung v2

Wähle beim Anlegen eines Projekts Deutsch. Die 125 Fragen stehen auf einer Seite. Du kannst direkt im Browser antworten oder die Excel-Datei der Firma über **Excel-Fragebogen importieren** einlesen. Ein erneuter Import ordnet die Antworten anhand der Frage-Nr. zu.

- **Firma** wählt Ja, Nein oder N/A. **Suva** bewertet in 25-%-Schritten von 0 % bis 100 % oder mit N/A. Offene und nicht anwendbare Fragen zählen nicht zum Mittelwert. Die ISO-Frage dient als Betriebsangabe.
- Öffne bei einer Frage **Notizen und Zuordnungen** für Belege, Gesprächshilfe, EKAS-Einstufung, FK-Index und Präventionskultur. Im PhotoSorter wählst du oben rechts eines oder mehrere der zehn Berichtskapitel. Schulung und Beobachtungen bleiben separat.
- Unter **Kapitelwerte justieren** kannst du den Suva-Kapitelwert anpassen und begründen. Die beiden Spinnen zeigen die Kapitel 1–11 und 1–13.
- Schreibe das Management Summary in Kapitel 0. In den Kapiteln 1–10 findest du die Fragen der Selbstbeurteilung. Markiere fertige Texte mit **Include** und **Done**. Interne Notizen bleiben im Projekt. Die **Beobachtungen** bearbeitest du unter Kapitel 4.
- Trage vereinbarte Massnahmen unter **Aktionsplan** ein. Erfasse Priorität, Verantwortliche, Termin und Wirkungskontrolle.
- Die Projektansicht erstellt Word-Bericht, PowerPoint-Präsentation und Excel-Aktionsplan im Projektordner unter `outputs/`. Antworten, Notizen und Fotozuordnungen werden in der lokalen `project_sidecar.json` gespeichert.

Wähle in **Project** unter **Word Export** oder **PowerPoint Export** das gemeinsame Berichtsformat. **A** stellt die Feststellungen mit Lösungsansätzen und Prioritäten in einer Tabelle gegenüber. Die Fragen bleiben im Editor. **B** gliedert die freigegebenen Texte in positive Feststellungen, Verbesserungspotenzial und Lösungsvorschläge. Unter **B – Kapiteltext** kannst du die einzelnen Punkte übernehmen und zusammenfassen. Mit **Include** und **Done** gibst du die beiden neuen Texte für B frei. Die Einträge für A bleiben erhalten. Die Vorschau folgt deiner Auswahl. Die Dateien enden auf `-A.docx` und `-B.docx`.

Beide Formate verwenden die Word-Vorlage im Projektordner `templates/`, die zehnstufigen Skalen und die Tabelle **Beobachtungen** in Kapitel 4. [Einfügemarken der Word-Vorlage](../templates/README.md)

Die Berichtsbesprechung übernimmt die V01-Vorlage mit allen Folien vor und nach `EXPORT$$`. A zeigt die nummerierten Feststellungen, B die positiven Feststellungen und das Verbesserungspotenzial im Kapiteltext. Die Lösungsvorschläge stehen im Word-Bericht. Das erste Bild aus dem PhotoSorter steht neben der Beobachtung. Weitere Bilder folgen mit derselben Nummer. **Report IDMS** lässt die Projektbilder weg.

Die folgenden Abschnitte zeigen die englischen Bedienelemente der gemeinsamen Projektwerkzeuge und der bisherigen Kapitelansicht.

## 1) Repo und Projektordner anlegen
1. Lege einen Repo-Ordner an, z. B. `C:\AutoBericht`.
2. Lege einen leeren Projektordner an, z. B. `C:\Projekt_X`.
3. Kopiere das komplette Repo nach `C:\AutoBericht`.
4. Starte `start-autobericht.cmd` im Repo-Root.

## 2) Projektordner wählen
- Im Startdialog auf **Open Project Folder** klicken.

![Startdialog](screenshots/annotated/01-first-run-modal.png)

## 3) Projekt initialisieren (Sprache/Metadaten)
1. Auf der linken Seite **Project** öffnen.
2. Im Feld **Language** die Berichtssprache wählen (`DE`, `FR`, `IT`).
3. Moderator/Firma eintragen.

Rote Markierungen: Language, Import Self-Assessment, Word/PPT Export.

![Project Seite](screenshots/annotated/02-project-page-overview.png)

## 4) Foto-Workflow vorbereiten
1. Originalfotos und -videos in `photos/raw/pm1`, `photos/raw/pm2`, `photos/raw/pm3` ablegen.
2. In der App auf **PhotoSorter** wechseln.
3. Oben: **Import / Export Photos**.

Rote Markierungen: Import/Export, Edit tags, Save sidecar, Show Unsorted, Clear Filters, `U`.

![PhotoSorter Übersicht](screenshots/annotated/06-photosorter-main.png)

## 5) Fotos importieren/exportieren
- **Import photos**: Bildkopien werden nach `photos/resized` verkleinert (lange Seite max. 1920 px); Videos werden nach `photos/videos` kopiert. Die Originale in `photos/raw` bleiben unverändert erhalten.
- **Rescan photos**: nur neu einlesen.
- **Export tagged folders**: exportiert in `photos/export` je Tag/Kategorie.

![Import/Export Dialog](screenshots/annotated/08-photosorter-import-export-modal.png)

## 6) Filter und Unsorted nutzen
- **Show Unsorted**: nur ungetaggte Bilder.
- Filter-Icon unten rechts am Bild: aktive Filter zurücksetzen.

![Filter aktiv](screenshots/annotated/07-photosorter-filter-active.png)

## 7) Beobachtungs-Tags pflegen
- **Edit tags** öffnen.
- Tags bei Bedarf ergänzen/entfernen.
- **Save debug log** für Supportfälle.

![Edit Tags](screenshots/annotated/09-photosorter-edit-tags-modal.png)

## 8) Bericht im AutoBericht bearbeiten
1. Kapitel links wählen.
2. Texte in **Finding** / **Recommendation** bearbeiten.
3. Mit **Include**, **Done**, Priorität und Sidebar-Filtern arbeiten.
4. Pro Zeile **Library Off / Append / Replace** bewusst setzen:
   - **Off**: nicht in die Library schreiben.
   - **Append**: aktuellen Text an vorhandenen Library-Text anhängen.
   - **Replace**: vorhandenen Library-Text komplett ersetzen.

![Kapitelbearbeitung 4.8](screenshots/annotated/04-chapter-48-editing.png)

## 9) Kapitel 4.8 ordnen
- In Kapitel 4.8 auf **Organize 4.8**.
- Reihenfolge/Filter prüfen, dann **Apply**.

![Organize 4.8](screenshots/annotated/05-organize-48-modal.png)

## 10) Word, PowerPoint und Library
- Auf der **Project**-Seite:
  - **Word Export**
  - **PowerPoint Export (Report)** / **PowerPoint Export (Training)**
  - **Generate / Update Library**
  - **Export Library Excel**

## 11) Datenlogik (wichtig)
- `project_sidecar.json`: Projektzustand (Antworten, Auswahl, Reihenfolge, Fototags, editierte Texte und gewählte Library-Aktion je Zeile).
- `library_*.json`: wiederverwendbare Inhalte (Textbausteine/Tag-Wissen über Projekte hinweg).
- `Append`/`Replace` wird erst wirksam, wenn du auf **Generate / Update Library** klickst.
