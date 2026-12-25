# MSOPx 0.14.0 (pre-release)

**Important fix:** in earlier versions, a plan lost its links when it was saved under another name (**Save As**). Send then offered to create all work packages again. Links are now kept. If a plan was already saved that way, MSOPx asks once whether to keep them.

- **Import takes seconds and changes nothing in OpenProject.** The links are stored in the plan, so save it afterwards. A work package gets its "MSP GUID" when you first send a change to it.
- **Add new work packages to your plan.** Get shows what was added in OpenProject. Select what you want, and MSOPx creates the tasks below the right parent. Existing tasks keep their dates.
- **Deleted from the plan.** Send lists work packages whose task you deleted. Nothing is deleted in OpenProject.
- **Progress while loading.** Import, Send and Get show how many work packages are loaded.

Tasks deleted before this version cannot be recognized as deleted.

To update, close Project and run `MSOPx-Setup-0.14.0.exe`. Your connection, links and settings are kept. The setup is still not signed, so Windows and Project may warn about an unknown publisher.

---

**Wichtige Korrektur:** In früheren Versionen verlor ein Plan seine Verknüpfungen, wenn er mit **Speichern unter** einen neuen Namen bekam. Senden bot dann an, alle Arbeitspakete noch einmal anzulegen. Jetzt bleiben die Verknüpfungen erhalten. Bei Plänen, die schon so gespeichert wurden, fragt MSOPx einmal nach.

- **Der Import dauert nur Sekunden und ändert in OpenProject nichts.** Die Verknüpfungen stehen im Plan, speichere ihn also danach. Die „MSP GUID“ bekommt ein Arbeitspaket, wenn du zum ersten Mal eine Änderung daran sendest.
- **Neue Arbeitspakete in den Plan übernehmen.** Holen zeigt, was in OpenProject dazugekommen ist. Wähle aus, und MSOPx legt die Vorgänge an der richtigen Stelle an. Vorhandene Vorgänge behalten ihre Termine.
- **Im Plan gelöscht.** Senden listet Arbeitspakete auf, deren Vorgang du gelöscht hast. In OpenProject wird nichts gelöscht.
- **Fortschritt beim Laden.** Import, Senden und Holen zeigen, wie viele Arbeitspakete schon geladen sind.

Vorgänge, die vor dieser Version gelöscht wurden, erkennt MSOPx nicht als gelöscht.

Zum Aktualisieren beende Project und starte `MSOPx-Setup-0.14.0.exe`. Verbindung, Verknüpfungen und Einstellungen bleiben erhalten. Das Setup ist weiterhin nicht signiert, Windows und Project können deshalb vor einem unbekannten Herausgeber warnen.
