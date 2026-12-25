# MSOPx – Kurzanleitung

MSOPx gleicht einen Plan aus Microsoft Project mit einem Projekt in OpenProject ab. Es schreibt erst, wenn du es bestätigst, und löscht nie etwas in OpenProject.

| Richtung | Inhalt |
|---|---|
| **Senden** (Project → OpenProject) | Vorgänge, Gliederung, Termine, Meilensteine, Beziehungen, Aufwand, zugewiesene Person |
| **Holen** (OpenProject → Project) | Status, Fortschritt, gebuchte Zeiten |

**Der Plan wird in Project geführt.** Gibt es das Projekt schon in OpenProject, kannst du es einmal in einen leeren Plan importieren.

Kosten, Basispläne und Kalender überträgt MSOPx nicht.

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

MSOPx belegt drei Textfelder je Vorgang, voreingestellt `Text28` bis `Text30`, und für gebuchte Zeiten das Zahlenfeld `Zahl20`. Verwendest du sie schon, wähle andere Nummern. Mit 0 beim Zahlenfeld holt MSOPx keine Zeiten. Das Token liegt in der Windows-Anmeldeinformationsverwaltung, nicht im Plan.

## Ein bestehendes Projekt importieren

1. Lege in Project einen neuen, leeren Plan an und klicke auf **Holen**. Verbinde den Plan, falls nötig.
2. MSOPx zeigt alle Arbeitspakete. Wähle aus, was in den Plan soll, und klicke auf **Importieren**. Übergeordnete und untergeordnete Zeilen werden zusammen aus- und abgewählt.
3. Speichere den Plan.

Übernommen werden Gliederung, Termine, Meilensteine, Status, Fortschritt und Beziehungen vom Typ „Nachfolger von“. In OpenProject ändert der Import nur zwei Dinge: Die Arbeitspakete bekommen die „MSP GUID“ und werden manuell geplant.

- **Termine bleiben gleich.** Würde Project einen Vorgang verschieben, zum Beispiel vom Wochenende weg, wird er manuell geplant.
- **Nicht vorausgewählt** sind Arbeitspakete ohne Termine und solche, die schon zu einem anderen Plan gehören. Übernimmst du Letztere, verliert der andere Plan die Zuordnung.
- **Rückgängig:** Strg+Z entfernt die Vorgänge aus dem Plan. Die „MSP GUID“ bleibt in OpenProject stehen. Für einen neuen Versuch klicke auf **Alle auswählen**.
- **Abgebrochen?** Speichere den Plan und klicke auf **Senden**, das vervollständigt die Verknüpfung.

## Senden

1. Klicke im Menüband auf **Senden**. MSOPx zeigt alle Änderungen und schreibt noch nichts. Willst du nur nachsehen, klicke auf **Schließen**.
2. Wähle ab, was nicht übertragen werden soll, und klicke im Dialog auf **Senden**.
3. Speichere danach den Plan, damit die Verknüpfungen erhalten bleiben.

Große Pläne brauchen einige Minuten. Du kannst jederzeit abbrechen und später erneut senden, es entstehen keine Dubletten.

| Aktion | Bedeutung |
|---|---|
| Konflikt | Das Arbeitspaket wurde auch in OpenProject geändert. Beim Senden gewinnt Project, außer du wählst die Zeile ab oder stellst es unter **Einstellungen** anders ein. |
| In OpenProject nicht gefunden | Das Arbeitspaket wurde gelöscht oder verschoben. MSOPx sendet diese Zeile nicht. Markiere sie unter **Senden** und klicke auf **Verknüpfung lösen**, dann bietet MSOPx an, das Arbeitspaket neu anzulegen. |
| Nicht in diesem Plan | Das Arbeitspaket hat keinen Vorgang mehr oder gehört zu einem anderen Plan. MSOPx ändert es nicht. Diese Zeilen blendest du mit dem Kontrollkästchen unter der Tabelle ein. |

**Gehört inzwischen zu einem anderen Plan:** Das passiert, wenn du dieselben Arbeitspakete in einen zweiten Plan importierst. MSOPx wählt solche Zeilen nicht aus. Wählst du sie selbst aus und sendest, gehören die Arbeitspakete wieder zu diesem Plan, und der andere verliert die Zuordnung.

**In OpenProject öffnen** zeigt das Arbeitspaket des markierten Vorgangs im Browser.

### Aufwand

**Senden** überträgt die Arbeit (`Arbeit`) jedes Vorgangs als Aufwand. Vorgänge ohne Arbeit und Sammelvorgänge ändern den Aufwand in OpenProject nicht.

OpenProject lässt bei geändertem Aufwand die schon geleisteten Stunden stehen und rechnet den Fortschritt neu aus: 50 % von 16 h werden bei 32 h zu 25 %. **Holen** kann danach also einen neuen Fortschritt anzeigen.

### Ressourcen

1. Klicke auf **Ressourcen** und wähle zu jeder Ressource den Benutzer in OpenProject. Bei gleichem Namen macht MSOPx einen Vorschlag, den du mit **Vorschläge übernehmen** einträgst.
2. Klicke auf **Speichern** und speichere den Plan.

Ab dann trägt **Senden** den Benutzer als zugewiesene Person ein.

- OpenProject kennt nur eine zugewiesene Person. Bei mehreren Ressourcen zählt die mit der meisten Arbeit.
- Hat diese Ressource keinen Benutzer, bleibt die Zuweisung in OpenProject unverändert.
- Material- und Kostenressourcen sowie Ressourcen an Sammelvorgängen überträgt MSOPx nicht.
- Zur Auswahl stehen nur Benutzer, die im Projekt zugewiesen werden dürfen.

## Holen

**Holen** zeigt Status, Fortschritt und gebuchte Zeiten aus OpenProject für Vorgänge, die du schon gesendet oder importiert hast. In einem Plan mit Vorgängen legt es keine neuen an. **Übernehmen** schreibt die gewählten Zeilen in den Plan, **Strg+Z** nimmt alles in einem Schritt zurück.

Würden sich dadurch Termine verschieben, nimmt MSOPx die Übernahme zurück und wählt die betroffenen Zeilen ab.

OpenProject berechnet den Fortschritt aus Aufwand oder Status, Project aus der Dauer. Dieselbe Zahl kann also Unterschiedliches bedeuten.

Gebuchte Zeiten stehen als Stunden im gewählten Zahlenfeld. MSOPx nennt es **Gebuchte Zeit (OpenProject)**, außer du hast ihm schon einen eigenen Namen gegeben. Zum Anzeigen klicke in der Tabelle auf **Neue Spalte hinzufügen** und wähle diesen Namen. Bei übergeordneten Arbeitspaketen sind die untergeordneten eingerechnet. Die Ist-Arbeit in Project ändert MSOPx nicht. Hast du den Plan mit einer Version vor 0.11 verbunden, öffne einmal **Verbinden** und wähle ein Zahlenfeld. Dein OpenProject-Konto muss die Zeiten sehen dürfen.

## Einstellungen

Unter **Einstellungen** legst du für jedes Feld fest, ob MSOPx es abgleicht und wer bei Konflikten gewinnt. Die Einstellungen gelten für diesen Plan und werden mit ihm gespeichert. Speichere den Plan danach.

- **Abgleichen aus:** Das Feld bleibt auf beiden Seiten unverändert. Neue Arbeitspakete bekommen trotzdem Name, Typ und Gliederung, aber zum Beispiel keine Termine, wenn diese ausgeschaltet sind.
- **OpenProject gewinnt:** Wurde der Wert dort geändert, bleibt er stehen. Auch der Plan ändert sich nicht, unter **Senden** steht ein Hinweis. Die übrigen Felder sendet MSOPx wie gewohnt.
- **Beziehungen brauchen Termine:** Schaltest du Termine aus, schalte auch Beziehungen aus.
- **Gebuchte Zeiten** schaltest du unter **Verbinden** mit dem Zahlenfeld ab.

Senden und Holen zeigen an, was von den Vorgaben abweicht. **Vorgaben wiederherstellen** und **Speichern** setzt alles zurück.

## Wenn etwas nicht klappt

- **Anmeldung fehlgeschlagen:** Token abgelaufen oder falsch. Unter **Verbinden** ein neues eintragen.
- **Feld „MSP GUID“ fehlt:** Das Feld ist für den gewählten Typ oder das Projekt nicht aktiviert.
- **Protokoll:** Im Dialog **Verbinden** unten links auf **Protokolldatei zeigen** klicken. Die Datei enthält Zeiten, Anzahlen, Nummern von Arbeitspaketen und Fehlerarten, aber weder Token noch Serveradresse noch Namen von Vorgängen oder Personen.
