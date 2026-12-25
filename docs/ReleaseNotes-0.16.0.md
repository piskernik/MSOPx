# MSOPx 0.16.0 (pre-release)

**Earned value analysis with data from OpenProject.** Get can now bring actual costs and completion into the plan, so that the earned value tables of Project show useful values.

- **Actual costs from booked time:** hours × standard rate of the person, up to the status date. Until now, Project derived them from the progress.
- **Completion from OpenProject** goes to "Physical % Complete", which does not depend on the duration.
- **Nothing is guessed.** If a rate, a person or the baseline is missing, MSOPx tells you. Without a rate or person, the actual costs stay as they are.
- **Off by default.** Switch it on per plan under **Settings**. MSOPx asks before it changes the Project option for actual costs. The quick guide explains the setup.

MSOPx sends no costs or rates to OpenProject. Versions before 0.16 refuse a plan that has earned value switched on.

To update, close Project and run `MSOPx-Setup-0.16.0.exe`. Your connection, links and settings are kept. The setup is still not signed, so Windows and Project may warn about an unknown publisher.

---

**Earned-Value-Analyse mit Daten aus OpenProject.** Holen kann jetzt Ist-Kosten und Fertigstellungsgrad in den Plan übernehmen, sodass die Earned-Value-Tabellen von Project brauchbare Werte zeigen.

- **Ist-Kosten aus gebuchten Zeiten:** Stunden × Standardsatz der Person, bis zum Statusdatum. Bisher leitete Project sie aus dem Fortschritt ab.
- **Der Fortschritt aus OpenProject** kommt in „Physisch % abgeschlossen“ und hängt damit nicht von der Dauer ab.
- **Nichts wird geraten.** Fehlt ein Satz, eine Person oder der Basisplan, meldet MSOPx das. Ohne Satz oder Person bleiben die Ist-Kosten unverändert.
- **Vorgabe ist aus.** Du schaltest es je Plan unter **Einstellungen** ein. Bevor MSOPx die Project-Option für Ist-Kosten ändert, fragt es nach. Die Kurzanleitung erklärt die Einrichtung.

MSOPx sendet keine Kosten oder Stundensätze an OpenProject. Versionen vor 0.16 lehnen einen Plan mit eingeschaltetem Earned Value ab.

Zum Aktualisieren beende Project und starte `MSOPx-Setup-0.16.0.exe`. Verbindung, Verknüpfungen und Einstellungen bleiben erhalten. Das Setup ist weiterhin nicht signiert, Windows und Project können deshalb vor einem unbekannten Herausgeber warnen.
