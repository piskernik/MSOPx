# MSOPx – Kurzanleitung

MSOPx gleicht einen Plan aus Microsoft Project mit einem Projekt in OpenProject ab. Es schreibt erst, wenn du es bestätigst, und löscht nie etwas in OpenProject.

| Richtung | Inhalt |
|---|---|
| **Senden** (Project → OpenProject) | Vorgänge, Gliederung, Termine, Meilensteine, Beziehungen |
| **Holen** (OpenProject → Project) | Status und Fortschritt |

Ressourcen, Kosten, Basispläne und Kalender überträgt MSOPx nicht.

## Voraussetzungen

- Microsoft Project Desktop für Windows. Getestet mit Project 2024
- .NET Framework 4.8
- OpenProject, erreichbar über `https` mit TLS 1.2. Getestet mit 17.1.0
- Ein OpenProject-Konto, das im Projekt Arbeitspakete und Beziehungen anlegen und bearbeiten darf

## Installieren

1. Beende Project und starte `MSOPx-Setup-….exe`. Administratorrechte sind nicht nötig.
2. Das Setup ist noch nicht signiert. Windows kann deshalb vor einem unbekannten Herausgeber warnen. Fahre nur fort, wenn die Datei aus der offiziellen Quelle stammt.
3. Starte Project. Es fragt einmal nach, ob die Anpassung installiert werden soll, und nennt einen unbekannten Verleger. Klicke auf **Installieren**.

Entfernen kannst du MSOPx in den Windows-Einstellungen unter **Apps**. Das gespeicherte Token löschst du bei Bedarf in der Anmeldeinformationsverwaltung (Eintrag `MSOPx:…`), das Protokoll im Ordner `%LOCALAPPDATA%\MSOPx`.

## OpenProject einmalig vorbereiten

Dafür sind Administratorrechte nötig:

1. Lege für Arbeitspakete ein benutzerdefiniertes Feld mit dem Namen **MSP GUID** und dem Format **Text** an (nicht „Langer Text“).
2. Aktiviere es für das Projekt und für alle Typen, die du verwendest, zum Beispiel Aufgabe, Meilenstein und Phase.

An diesem Feld erkennt MSOPx, welches Arbeitspaket zu welchem Vorgang gehört.

## Verbinden

1. Erzeuge in OpenProject unter **Mein Konto > Zugangs-Token** ein API-Token.
2. Öffne den Plan in Project und klicke auf der Registerkarte **MSOPx** auf **Verbinden**.
3. Trage Adresse und Token ein und klicke auf **Verbindung prüfen**.
4. Wähle das Projekt und je einen Typ für Vorgänge, Meilensteine und Sammelvorgänge.
5. Klicke auf **Verbinden** und speichere den Plan.

MSOPx belegt drei Textfelder je Vorgang, voreingestellt `Text28` bis `Text30`. Verwendest du sie schon, wähle andere Nummern. Das Token liegt in der Windows-Anmeldeinformationsverwaltung, nicht im Plan.

## Senden

1. **Vorschau** zeigt alle Änderungen, ohne etwas zu schreiben.
2. **Senden** zeigt dieselbe Tabelle mit Kontrollkästchen. Wähle ab, was nicht übertragen werden soll, und klicke auf **Senden**.
3. Speichere danach den Plan, damit die Verknüpfungen erhalten bleiben.

Große Pläne brauchen einige Minuten. Du kannst jederzeit abbrechen und später erneut senden, es entstehen keine Dubletten.

| Aktion | Bedeutung |
|---|---|
| Konflikt | Das Arbeitspaket wurde auch in OpenProject geändert. Beim Senden gewinnt Project, außer du wählst die Zeile ab. |
| In OpenProject nicht gefunden | Das Arbeitspaket wurde gelöscht oder verschoben. MSOPx sendet diese Zeile nicht. Markiere sie unter **Senden** und klicke auf **Verknüpfung lösen**, dann bietet MSOPx an, das Arbeitspaket neu anzulegen. |
| Nicht in diesem Plan | Das Arbeitspaket hat keinen Vorgang mehr oder gehört zu einem anderen Plan. MSOPx ändert es nicht. |

## Holen

**Holen** zeigt Status und Fortschritt aus OpenProject. **Übernehmen** schreibt die gewählten Zeilen in den Plan, **Strg+Z** nimmt alles in einem Schritt zurück.

Würden sich dadurch Termine verschieben, nimmt MSOPx die Übernahme zurück und wählt die betroffenen Zeilen ab.

OpenProject berechnet den Fortschritt aus Aufwand oder Status, Project aus der Dauer. Dieselbe Zahl kann also Unterschiedliches bedeuten.

## Wenn etwas nicht klappt

- **Anmeldung fehlgeschlagen:** Token abgelaufen oder falsch. Unter **Verbinden** ein neues eintragen.
- **Feld „MSP GUID“ fehlt:** Das Feld ist für den gewählten Typ oder das Projekt nicht aktiviert.
- **Protokoll:** Im Dialog **Verbinden** unten links auf **Protokolldatei zeigen** klicken. Die Datei enthält Zeiten, Anzahlen, Nummern von Arbeitspaketen und Fehlerarten, aber weder Token noch Serveradresse noch Vorgangsnamen.
