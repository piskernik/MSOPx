# MSOPx 0.18.1 (pre-release)

**A cancelled import leaves an empty plan, even if Project saves automatically.**

- **Fixed:** If Project saved the plan automatically during an import, **Cancel** left a part of the tasks behind and Ctrl+Z no longer worked. MSOPx now holds automatic saving back until the import is done.
- Only plans that had been saved before the import were affected. OpenProject was not.

To update, close Project and run `MSOPx-Setup-0.18.1.exe`. Your connection, links and settings are kept. The setup is still not signed, so Windows and Project may warn about an unknown publisher.

---

**Ein abgebrochener Import hinterlässt einen leeren Plan, auch wenn Project automatisch speichert.**

- **Behoben:** Speicherte Project den Plan während eines Imports automatisch, ließ **Abbrechen** einen Teil der Vorgänge stehen, und Strg+Z ging nicht mehr. MSOPx hält das automatische Speichern jetzt zurück, bis der Import fertig ist.
- Betroffen waren nur Pläne, die vor dem Import schon gespeichert waren. OpenProject war nicht betroffen.

Zum Aktualisieren beende Project und starte `MSOPx-Setup-0.18.1.exe`. Verbindung, Verknüpfungen und Einstellungen bleiben erhalten. Das Setup ist weiterhin nicht signiert, Windows und Project können deshalb vor einem unbekannten Herausgeber warnen.
