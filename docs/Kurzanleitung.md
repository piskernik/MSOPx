# MSOPx – Kurzanleitung

MSOPx gleicht einen Plan aus Microsoft Project mit einem Projekt in OpenProject ab. Es schreibt erst, wenn du es bestätigst, und löscht nie etwas in OpenProject.

| Richtung | Inhalt |
|---|---|
| **Senden** (Project → OpenProject) | Vorgänge, Gliederung, Termine, Meilensteine, Beziehungen, Aufwand, zugewiesene Person |
| **Holen** (OpenProject → Project) | Status, Fortschritt, gebuchte Zeiten, neue Arbeitspakete. Auf Wunsch auch Namen, Termine, Aufwand und Personen, die in OpenProject geändert wurden |

**Der Plan wird in Project geführt.** Was in OpenProject geändert wurde, kommt nur in den Plan, wenn du es auswählst. Gibt es das Projekt schon in OpenProject, kannst du es einmal in einen leeren Plan importieren.

Auf Wunsch berechnet MSOPx aus gebuchten Zeiten die Ist-Kosten für eine [Earned-Value-Analyse](#earned-value-analyse). Nach OpenProject überträgt es keine Kosten. Basispläne und Kalender überträgt es nicht.

## Voraussetzungen

- Microsoft Project Desktop für Windows. Getestet mit Project 2024
- .NET Framework 4.8
- OpenProject, erreichbar über `https` mit TLS 1.2. Getestet mit 17.1.0
- Ein OpenProject-Konto, das im Projekt Arbeitspakete und Beziehungen anlegen und bearbeiten darf

## Installieren

1. Beende Project und starte `MSOPx-Setup-….exe`. Administratorrechte sind nicht nötig.
2. Das Setup ist noch nicht signiert. Windows kann deshalb vor einem unbekannten Herausgeber warnen. Fahre nur fort, wenn die Datei aus der offiziellen Quelle stammt.
3. Starte Project. Es fragt einmal nach, ob die Anpassung installiert werden soll, und nennt einen unbekannten Verleger. Klicke auf **Installieren**.

Entfernen kannst du MSOPx in den Windows-Einstellungen unter **Apps**. Gespeicherte Tokens löschst du bei Bedarf in der Anmeldeinformationsverwaltung (Einträge `MSOPx:…`), das Protokoll im Ordner `%LOCALAPPDATA%\MSOPx`.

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

**Weitere Pläne** beginnen mit derselben Adresse und demselben Token. Du wählst dann nur noch das Projekt.

**Andere Verbindung für einen Plan:** Trage Adresse oder Token ein und schalte **Als Standard für alle Pläne verwenden** aus. Die anderen Pläne behalten ihre Verbindung. Soll der Plan später wieder den Standard verwenden, trage das Token dafür ein und schalte das Kontrollkästchen ein. Fehlt das eigene Token, zum Beispiel auf einem anderen Rechner, fragt MSOPx danach.

## Ein bestehendes Projekt importieren

1. Lege in Project einen neuen, leeren Plan an und verbinde ihn.
2. Klicke auf **Holen**. MSOPx zeigt alle Arbeitspakete. Wähle aus, was in den Plan soll. Übergeordnete und untergeordnete Zeilen werden zusammen aus- und abgewählt.
3. Soll die Reihenfolge einer Ansicht aus OpenProject entsprechen, wähle sie unter der Tabelle.
4. Sollen die zugewiesenen Personen mitkommen, klicke auf **Fehlende Personen anlegen** und wähle sie aus.
5. Klicke auf **Importieren**. Die Vorgänge erscheinen nach und nach im Plan. **Abbrechen** entfernt sie wieder. Solange der Import läuft, speichert Project den Plan nicht automatisch.
6. Speichere den Plan. In ihm stehen die Verknüpfungen zu den Arbeitspaketen.

Übernommen werden Gliederung, Termine, Meilensteine, Aufwand, zugewiesene Person, Status, Fortschritt und Beziehungen vom Typ „Nachfolger von“. In OpenProject ändert der Import nichts. Die „MSP GUID“ bekommt ein Arbeitspaket erst, wenn du zum ersten Mal eine Änderung daran sendest.

- **Termine bleiben gleich.** Würde Project einen Vorgang verschieben, zum Beispiel vom Wochenende weg, wird er manuell geplant.
- **Reihenfolge:** Die Gliederung kommt immer aus OpenProject, die Ansicht ordnet die Vorgänge innerhalb jeder Ebene. Fehlen in ihr Arbeitspakete, zum Beispiel wegen eines Filters, warnt MSOPx und nennt die Anzahl. Sie stehen dann am Ende ihrer Ebene. Ohne Ansicht zählt die Nummer.
- **Personen** übernimmt MSOPx nur, wenn sie eine Ressource haben. Fehlen welche, steht das unter der Tabelle. Du kannst sie auch nach dem Import in **Holen** oder unter **Ressourcen** anlegen. Ohne Aufwand wird die Person beim Import nicht zugewiesen, weil Project sonst selbst einen Aufwand einträgt. **Holen** bietet sie dann an.
- **Nicht vorausgewählt** sind Arbeitspakete ohne Termine und solche, die schon zu einem anderen Plan gehören. Übernimmst du Letztere und sendest später Änderungen daran, verliert der andere Plan die Zuordnung.
- **Rückgängig:** Strg+Z entfernt die Vorgänge und die dabei angelegten Ressourcen aus dem Plan. Danach kannst du neu importieren.

## Senden

Wurden Vorgänge in OpenProject geändert, weist **Senden** darauf hin. **Zuerst holen** öffnet dann **Holen**, ohne etwas zu senden. Sendest du trotzdem, überschreibt MSOPx die Änderungen von dort, außer du wählst die Konflikte ab.

1. Klicke im Menüband auf **Senden**. MSOPx zeigt alle Änderungen und schreibt noch nichts. Willst du nur nachsehen, klicke auf **Schließen**.
2. Wähle ab, was nicht übertragen werden soll, und klicke im Dialog auf **Senden**.
3. Speichere danach den Plan, damit die Verknüpfungen erhalten bleiben.

Große Pläne brauchen einige Minuten. Du kannst jederzeit abbrechen und später erneut senden, es entstehen keine Dubletten.

| Aktion | Bedeutung |
|---|---|
| Konflikt | Das Arbeitspaket wurde auch in OpenProject geändert. Beim Senden gewinnt Project, außer du übernimmst den Wert vorher mit **Holen**, wählst die Zeile ab oder stellst es unter **Einstellungen** anders ein. |
| In OpenProject nicht gefunden | Das Arbeitspaket wurde gelöscht oder verschoben. MSOPx sendet diese Zeile nicht. Markiere sie unter **Senden** und klicke auf **Verknüpfung lösen**, dann bietet MSOPx an, das Arbeitspaket neu anzulegen. |
| Neu in OpenProject | Das Arbeitspaket kam in OpenProject dazu und war nie in diesem Plan. MSOPx ändert es nicht. Mit **Holen** übernimmst du es in den Plan. |
| Im Plan gelöscht | Den Vorgang gibt es im Plan nicht mehr, das Arbeitspaket schon. MSOPx löscht es nicht. Entferne es bei Bedarf selbst in OpenProject. |
| Nicht in diesem Plan | Das Arbeitspaket gehört zu einem anderen Plan. MSOPx ändert es nicht. |

Die letzten drei blendest du mit dem Kontrollkästchen unter der Tabelle ein. Dort steht auch, wie viele es sind. MSOPx merkt sich dafür im Plan, welche Arbeitspakete er schon enthielt. Vorgänge, die du vor Version 0.14 gelöscht hast, kann es nicht als gelöscht erkennen.

**Plan unter anderem Namen gespeichert:** Die Verknüpfungen bleiben erhalten. Hast du den Plan vor Version 0.14 unter anderem Namen gespeichert, fragt MSOPx einmal nach. Arbeite nur mit einer der beiden Dateien weiter.

**Gehört inzwischen zu einem anderen Plan:** Das passiert, wenn du dieselben Arbeitspakete in einen zweiten Plan importierst und von dort sendest. MSOPx wählt solche Zeilen nicht aus. Wählst du sie selbst aus und sendest, gehören die Arbeitspakete wieder zu diesem Plan, und der andere verliert die Zuordnung.

**In OpenProject öffnen** zeigt das Arbeitspaket des markierten Vorgangs im Browser.

### Aufwand

**Senden** überträgt die Arbeit (`Arbeit`) jedes Vorgangs als Aufwand. Vorgänge ohne Arbeit und Sammelvorgänge ändern den Aufwand in OpenProject nicht.

OpenProject lässt bei geändertem Aufwand die schon geleisteten Stunden stehen und rechnet den Fortschritt neu aus: 50 % von 16 h werden bei 32 h zu 25 %. **Holen** kann danach also einen neuen Fortschritt anzeigen.

### Ressourcen

1. Klicke auf **Ressourcen** und wähle zu jeder Ressource den Benutzer in OpenProject. Bei gleichem Namen macht MSOPx einen Vorschlag, den du mit **Vorschläge übernehmen** einträgst.
2. Klicke auf **Speichern** und speichere den Plan.

**Fehlende Personen anlegen** erspart dir das Anlegen von Hand, auch in einem leeren Plan. Wähle aus, wer eine Ressource bekommt. Als Hilfe siehst du, wie viele Arbeitspakete jeder Person zugewiesen sind. Angelegt werden die Ressourcen erst mit **Speichern**, gleich mit der passenden Zuordnung. Denselben Knopf gibt es beim Import und in **Holen**, wenn zugewiesene Personen fehlen. Dort entstehen die Ressourcen zusammen mit den gewählten Zeilen.

- Gruppen und Platzhalter sind nicht vorausgewählt.
- Gibt es schon eine nicht zugeordnete Ressource mit gleichem Namen, legt MSOPx keine zweite an. Ordne sie mit **Vorschläge übernehmen** zu.
- Heißen zwei Personen gleich, bekommt der Name die Nummer aus OpenProject dazu, zum Beispiel „Anna Muster (#21)“. Zeichen, die Project nicht erlaubt, ersetzt MSOPx.
- Den Standardsatz trägst du selbst ein. Du brauchst ihn nur für Earned Value.
- **Strg+Z** entfernt die neuen Ressourcen wieder.
- **Umbenannt in OpenProject:** **Holen** bietet den neuen Namen für die Ressource an. Hieß sie im Plan schon vorher anders, ist die Zeile nicht vorausgewählt. Namen aus dem Plan sendet MSOPx nie.

Ab dann trägt **Senden** den Benutzer als zugewiesene Person ein.

- OpenProject kennt nur eine zugewiesene Person. Bei mehreren Ressourcen zählt die mit der meisten Arbeit.
- Hat diese Ressource keinen Benutzer, bleibt die Zuweisung in OpenProject unverändert.
- Material- und Kostenressourcen sowie Ressourcen an Sammelvorgängen überträgt MSOPx nicht.
- Zur Auswahl stehen nur Benutzer, die im Projekt zugewiesen werden dürfen.

## Holen

**Holen** zeigt Status, Fortschritt und gebuchte Zeiten aus OpenProject für Vorgänge, die du schon gesendet oder importiert hast. Dazu zeigt es geänderte Namen, Termine, Aufwände und Personen sowie Arbeitspakete, die in OpenProject neu sind. **Übernehmen** schreibt die gewählten Zeilen in den Plan, **Strg+Z** nimmt alles in einem Schritt zurück.

Würden sich durch Fortschritt, Aufwand oder Personen Termine verschieben, nimmt MSOPx die Übernahme zurück und wählt die betroffenen Zeilen ab.

### Änderungen aus OpenProject übernehmen

Wurden Name, Termine, Aufwand oder zugewiesene Person seit dem letzten Abgleich in OpenProject geändert, steht jede Änderung in einer eigenen Zeile. Was du nicht übernimmst, zeigt **Senden** als Konflikt.

- **Auch im Plan geändert:** Die Zeile ist nicht vorausgewählt. Übernimmst du sie, ersetzt sie den Wert im Plan.
- **Termine** wählst du immer selbst aus. Verschieben sich dadurch andere Vorgänge, zeigt MSOPx sie vorher und fragt nach. Lässt Project einen Termin nicht zu, zum Beispiel wegen eines Vorgängers, übernimmt MSOPx nichts und wählt die Zeile ab. Der Vorgang bekommt die Einschränkung „Anfang nicht früher als“. Bei begonnenen Vorgängen änderst du Termine selbst im Plan.
- **Aufwand** ändert die Dauer nicht, neue Termine ändern den Aufwand nicht. Bei Meilensteinen und Sammelvorgängen übernimmt MSOPx keinen Aufwand.
- **Personen** übernimmt MSOPx, wenn die Person unter **Ressourcen** genau einer Ressource zugeordnet ist und der Vorgang höchstens eine Ressource hat. Arbeit und Dauer bleiben. Hat der Vorgang keinen Aufwand, trägt Project selbst einen ein (Dauer × 100 %). Deshalb ist diese Zeile nicht vorausgewählt.
- **Gliederung:** Wurde ein Arbeitspaket in OpenProject verschoben, meldet MSOPx das nur. Verschiebe den Vorgang selbst im Plan, sonst stellt **Senden** die alte Zuordnung wieder her.
- Geänderte Typen und Beziehungen holt MSOPx nicht.

Fragt MSOPx nach oder lehnt es eine Zeile ab, probiert es die Änderung vorher aus und nimmt sie zurück. Project kann dann beim Schließen fragen, ob du den Plan speichern willst, auch wenn nichts übernommen wurde.

### Neue Arbeitspakete in den Plan übernehmen

Neue Arbeitspakete stehen am Ende der Tabelle und sind nicht vorausgewählt. Wähle einzelne aus oder klicke auf **Neue auswählen**, dann auf **Übernehmen**. Speichere danach den Plan. In OpenProject ändert sich dabei nichts.

- **Platz im Plan:** unter dem übergeordneten Vorgang als letzter, sonst am Ende des Plans.
- **Vorhandene Vorgänge behalten ihre Termine.** Würde ein neuer Vorgang sie verschieben, übernimmt MSOPx nichts und wählt die störenden Zeilen ab. Eine Beziehung, die einen vorhandenen Vorgang verschieben würde, lässt es weg und meldet das.
- **„Neue auswählen“ überspringt** unter anderem Arbeitspakete ohne Termine, solche mit dem Namen eines noch nicht gesendeten Vorgangs und solche, die einen Vorgang erst zum Sammelvorgang machen würden. Der Grund steht unter **Hinweis**. Du kannst sie selbst auswählen.
- **Gelöschte Vorgänge zurückholen:** Blende sie mit dem Kontrollkästchen unter der Tabelle ein. Auch nach **Strg+Z** findest du die Arbeitspakete dort.
- **Aufwand und zugewiesene Person** kommen mit. Die Person nur, wenn sie unter **Ressourcen** zugeordnet ist und das Arbeitspaket einen Aufwand hat, denn Project würde sonst selbst einen eintragen.

OpenProject berechnet den Fortschritt aus Aufwand oder Status, Project aus der Dauer. Dieselbe Zahl kann also Unterschiedliches bedeuten.

Gebuchte Zeiten stehen als Stunden im gewählten Zahlenfeld. MSOPx nennt es **Gebuchte Zeit (OpenProject)**, außer du hast ihm schon einen eigenen Namen gegeben. Zum Anzeigen klicke in der Tabelle auf **Neue Spalte hinzufügen** und wähle diesen Namen. Bei übergeordneten Arbeitspaketen sind die untergeordneten eingerechnet. Die Ist-Arbeit in Project ändert MSOPx nicht. Hast du den Plan mit einer Version vor 0.11 verbunden, öffne einmal **Verbinden** und wähle ein Zahlenfeld. Dein OpenProject-Konto muss die Zeiten sehen dürfen.

## Earned-Value-Analyse

MSOPx kann Ist-Kosten und Fertigstellungsgrad so in den Plan holen, dass die Earned-Value-Tabellen von Project damit rechnen. Vorgabe ist aus.

**Einmal einrichten**

1. Trage in der Ansicht **Ressource: Tabelle** bei jeder Ressource den **Standardsatz** ein.
2. Ordne unter **Ressourcen** jeder Ressource den Benutzer in OpenProject zu.
3. Prüfe, ob die Vorgänge Arbeit und Ressourcen haben, und speichere in Project den **Basisplan**. MSOPx legt nie selbst einen an.
4. Schalte unter **Einstellungen** **Earned Value** ein. MSOPx fragt, ob es die Project-Option „Ist-Kosten werden immer von Project berechnet“ ausschalten darf. Das gilt für den ganzen Plan: Auch bei Vorgängen ohne Arbeitspaket trägst du Ist-Kosten dann selbst ein.

**Bei jeder Auswertung**

1. Setze in Project das **Statusdatum** (Registerkarte **Projekt**).
2. Klicke auf **Holen** und **Übernehmen**. Auch nach jedem neuen Statusdatum, sonst stimmen die Werte nicht.
3. Öffne die Earned-Value-Tabelle in Project.

**So rechnet MSOPx**

- **Ist-Kosten:** gebuchte Stunden × Standardsatz der Person am Tag der Buchung, bis zum Statusdatum. Ohne Statusdatum gilt heute. Bisherige Ist-Kosten des Vorgangs werden ersetzt, bei Vorgängen ohne Buchungen durch 0.
- **Fertigstellungswert:** Der Fortschritt aus OpenProject kommt in **Physisch % abgeschlossen**, die Earned-Value-Methode des Vorgangs wird darauf umgestellt. Es ist immer der heutige Fortschritt, auch bei einem früheren Statusdatum.
- **Unverändert bleiben die Ist-Kosten,** wenn eine Person nicht zugeordnet ist, ein Satz fehlt, Buchungen für dich nicht sichtbar sind oder der Vorgang feste Kosten, Material- oder Kostenressourcen hat. Der Grund steht unter **Hinweis**.
- Zeiten, die direkt auf einen Sammelvorgang gebucht sind, fehlen in den Ist-Kosten. MSOPx meldet sie.

Stundensätze stehen lesbar in der Plandatei. Achte darauf, wem du sie gibst.

Schaltest du Earned Value wieder aus, bleiben Werte und Project-Option, wie sie sind.

## Einstellungen

Unter **Einstellungen** legst du für jedes Feld fest, ob MSOPx es abgleicht und wer bei Konflikten gewinnt. Die Einstellungen gelten für diesen Plan und werden mit ihm gespeichert. Speichere den Plan danach.

- **Abgleichen aus:** Das Feld bleibt auf beiden Seiten unverändert. Neue Arbeitspakete bekommen trotzdem Name, Typ und Gliederung, aber zum Beispiel keine Termine, wenn diese ausgeschaltet sind.
- **OpenProject gewinnt:** Wurde der Wert dort geändert, bleibt er beim Senden stehen, unter **Senden** steht ein Hinweis. In den Plan kommt er nur, wenn du ihn mit **Holen** übernimmst. Die übrigen Felder sendet MSOPx wie gewohnt.
- **Beziehungen brauchen Termine:** Schaltest du Termine aus, schalte auch Beziehungen aus.
- **Gebuchte Zeiten** schaltest du unter **Verbinden** mit dem Zahlenfeld ab.
- **Earned Value** holt Ist-Kosten und physischen Fortschritt, siehe [Earned-Value-Analyse](#earned-value-analyse). Versionen vor 0.16 lehnen einen Plan mit dieser Einstellung ab.

Senden und Holen zeigen an, was von den Vorgaben abweicht. **Vorgaben wiederherstellen** und **Speichern** setzt alles zurück.

## Wenn etwas nicht klappt

- **Anmeldung fehlgeschlagen:** Token abgelaufen oder falsch. Unter **Verbinden** ein neues eintragen.
- **Feld „MSP GUID“ fehlt:** Das Feld ist für den gewählten Typ oder das Projekt nicht aktiviert.
- **Protokoll:** Im Dialog **Verbinden** unten links auf **Protokolldatei zeigen** klicken. Die Datei enthält Zeiten, Anzahlen, Nummern von Arbeitspaketen und Fehlerarten, aber weder Token noch Serveradresse noch Namen von Vorgängen oder Personen.
