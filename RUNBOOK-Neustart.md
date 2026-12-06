# RUNBOOK – Sauberer Neustart in Google + Stabilitätsmaßnahmen (2026-11-24)

Status lokal (alles vorbereitet, **nichts gepusht**):
- `Code-download/` – gefixter Code (s. Bugliste unten), alle `node --check` OK, RPC-/Menü-Check OK (26 RPCs, 46 Menüeinträge, alle definiert)
- `Trainingslog - Mona_2.xlsx` – frisch geladene Trainerdatei mit Änderungen: Tab `Trainingsplan- REGEN-RA` (23 Zeichen, XLSX-sicher), IST-Zellen mit Stagebuch abgeglichen (5.369 Zellen)
- `Trainingstagebuch _ Clean V5 (1).xlsx` – User-Datei gefixt: Tab-Referenzen umbenannt, 213 TR719-Session-IDs geleert, 170 REGEN-Sätze auf Plan-IDs remappt

## Teil 1 – Beide Dateien neu in Google laden

1. **Backup**: beide aktuellen Google-Dateien kopieren (Drive → Kopie, Ordner `Backup 2026-11-24`) + lokal als XLSX exportieren.
2. **Neu hochladen**: frische Google Sheets anlegen und die vorbereiteten Upload-Dateien hochladen (Drive → Datei hochladen → "In Google Sheets öffnen"):
   - `Upload_Trainingslog_Mona.xlsx` → Trainerdatei (Tab `Trainingsplan- REGEN-RA`, reparierte Formeln, abgeglichene IST-Werte)
   - `Upload_Trainingstagebuch_Clean.xlsx` → Stagebuch (21 Tabs; tote Audit-Tabs entfernt, 74 Set-Dubletten deaktiviert, 14 leere Sessions geschlossen; Archiv der entfernten Tabs: `archiv-alte-audit-tabs.json`)
   - **Neue Datei-IDs notieren** (aus der URL). Aktueller Stand (von Mona gemeldet, 24.11.):
     - Stagebuch / Userdatei „Trainingsapp-Mona": **`1UW31EbTc2COSbyxEEnb7hzs1R1pelbFWRc4a-8X1m-8`** → Script-Property `V5_SPREADSHEET_ID`
     - Trainerdatei „Trainingslog - Mona": **`1oiePyNhiiDC_EvDYanE1H1Pd80cUV2mKKxIzgsAwyiM`** → Script-Property `ORIGINAL_SYNC_V77_TARGET_ID`
     - Hinweis: beide neuen IDs sind aktuell NICHT mit classmann.mail@gmail.com geteilt (Drive-API 404) – das Script läuft aber als Mona (owner) und sieht sie. Zum Gegenprüfen durch mich: beide Dateien mit classmann.mail@gmail.com (Lesen) teilen.
3. **Script aufsetzen** – neues container-gebundenes Script in der neuen Stagebuch: **`1AVmpAAlTVLZ2RxG46j0ndcRnGgzcy38gPea-yPMGhd9PpMvDlAqTGJht`** (in `Code-download/.clasp.json` bereits eingetragen; Backup des alten `1rCx9H8X…` liegt als `.clasp.json.bak-1rCx9H8X`). Push: `clasp push --user mona` aus `Code-download/`.
   - Die neuen Datei-IDs sind bereits im Code hinterlegt (`Config.js`: `V5.SPREADSHEET_ID`, `ORIGINAL_SYNC_V77.TARGET_ID`) und werden als Fallback automatisch genutzt; zusätzlich legt `installedSpreadsheet_()` bei Bedarf `V5_INSTALLATION_ID`/`V5_VERSION` selbst an.
   - Menü „**Datei-IDs eintragen (neue Dateien 24.11.2026)**" (`SETUP_FILE_IDS_V729`) schreibt alle nötigen Skript-Properties explizit: `V5_SPREADSHEET_ID`, `V5_INSTALLATION_ID`, `V5_VERSION`, `ORIGINAL_SYNC_V77_TARGET_ID`.
   - Trainer-Verbinden (`SYNC_ORIGINAL_SETUP_V77`) nimmt leeres Eingabefeld jetzt automatisch die Default-ID.
   - In neuer Stagebuch: Erweiterungen → Apps Script → Projektdateien leeren → `clasp push --user mona` aus `Code-download/` (`.clasp.json` vorher auf neue scriptId richten: `clasp clone` leeres Projekt oder `clasp create`)
   - Alternative: bestehendes Script behalten und nur Properties re-pointen (SETUP-Menü).
4. **Verbinden & registrieren** (im Menü der neuen Stagebuch, Reihenfolge!):
   1. SETUP/Installation ausführen (setzt `V5_SPREADSHEET_ID`, `V5_INSTALLATION_ID`)
   2. Trainerdatei verbinden → setzt `ORIGINAL_SYNC_V77_TARGET_ID` = neue Trainer-ID
   3. Plan → „Trainingspläne aus Trainerdatei importieren“ (erkennt `Trainingsplan- REGEN-RA` als REGEN-RA)
   4. Trainer-Sync → „Alles jetzt synchronisieren (empfohlen)" – löst Abhängigkeiten (z. B. Ready-Marker W>10) per Self-Healing automatisch; oder einzeln: „Schritt 2: Trainer-Änderungen jetzt übernehmen" → „Schritt 3: Trainings-Istwerte einlesen" → „Schritt 4: Plan an Trainerdatei senden"
5. **Web-App bereitstellen**: neue Bereitstellung (executeAs deployer, access = nur ich), dann Menü „Web-App-Link registrieren" (`WebApp_URL`), **„Version: Neu" nicht vergessen** – sonst läuft die alte Version (war die Ursache des leeren Formulars).
6. **Verifikation**: Re-Clone + `diff -rq`, QA_Systemtest, Web-App öffnen (4 Dropdowns müssen sich füllen), eine Test-Session starten/beenden/löschen, `PLAN_DEBUG_SYNC_V729` (nur Editor) loggt JSON.

## Teil 1b – Formeln in der Trainerdatei repariert (`Trainingslog - Mona_2.xlsx`)

Diagnose (aus dem XLSX gelesen): zwei Fehlertypen in allen 3 Plan-Tabs.
- **#REF!** (BL/BN/EA/EC-Spalten, Zeilen 42/88/…/388): Delta-Formeln wie `=(BJ378-#REF!)` – eine ehemals referenzierte Spalte wurde gelöscht. Reparatur: `#REF!` → `0` in allen Formeln; 2.063 gecachte Fehlerwerte geleert.
- **#VALUE!** (Satzzahl-Zeilen): `SUMPRODUCT(IF(K…="Brust",1,0),J…,W…)` als **Nicht-Array-Formel** gespeichert – in Excel ohne CSE kaputt. Reparatur: 2.730× ersetzt durch `SUMIF(K…,"Brust",W…)` (J-Spalte ist überall 1, also identisch) – läuft in Excel UND Google Sheets ohne Array-Eingabe.
- `fullCalcOnLoad="1"` in workbook.xml gesetzt → Excel/Google rechnen beim Öffnen alles neu.
- Verifiziert: 0 verbleibende #REF!/#VALUE!, Datei lädt sauber.

## Teil 2 – Fehlerbehebung (bereits im Code umgesetzt in Code-download/)

| Bug | Fix |
|---|---|
| Leeres Formular: extra `}` in `load()` in TRAINING.html → SyntaxError, kein RPC | Klammer entfernt, Script parst wieder |
| `moveSession_` fehlte → ReferenceError im Menü | `moveSession_` in Training.js implementiert (Lock, Sessions+Sätze verschieben, Audit-Log) |
| `progressionWeekComplete_` blockierte Woche N für ALLE Pläne (offene Session ohne Plan-Filter) | Plan-Filter `planNormalize_(s.Trainingsplan_ID)===planId` ergänzt |
| `originalSyncResetRecreatedBlock_` löschte MAIN-Keys statt plan-scoped | planId-Parameter, alle Keys plan-scoped (`originalSyncConflictKey_` etc.) |
| `TrainerActualBacksync.js:189` falsche Plan-Spalte (Status+1 statt Plan_ID) | `map.Plan_ID` zuerst |
| `trainerActualStoreDirty_([week])` ohne planId (3 Stellen) | planId durchgereicht |
| `PLAN_DEBUG_SYNC_V729` per Web-App aufrufbar | `requireMenuContext_()` ergänzt |
| `Coach.js:206` `indexOf(...)||-1`-Kollaps | sauberer Index-Check |
| RepetitionsText-Template-Erkennung griff bei Bindestrich-Namen nie | tolerantes Regex wie Sync.js |
| Tab-Namen >31 Zeichen (XLSX-Truncation) | `V5.TAB_NAME_MAX=31` + Validierung in `PLAN_ANLEGEN_V729` |

## Teil 3 – Vermeidung / Prozess-Stabilität

- **Single Source of Truth**: Code nur in `Code-download/`, Änderungen nur per `clasp push`; nie direkt im Online-Editor.
- **Pre-Push-Gates (Pflicht)**: `node --check` je Datei, RPC-Check (HTML→JS), Menü-Check, dann push. Nie blind mit `open(path,'w')` schreiben (Lesson Dateikorruption).
- **Post-Push-Verify (Pflicht)**: Re-Clone nach `/tmp/verifyXX` + `diff -rq` gegen `Code-download/`; Web-App „Version: Neu" der bestehenden Bereitstellung (URL bleibt).
- **Backups vor strukturellen Aktionen**: Sheet-Kopie + Versionsverlauf + XLSX-Export; vor Neu-Upload immer Backup-Ordner.
- **Tab-Namen-Regel**: ≤31 Zeichen, kanonisch (`Trainingsplan- …`), kein Trailing Space; Vergleiche nur über `trainerPlanTabKey_`/Registry, nie exakt.
- **Locking/Idempotenz beibehalten**: `withLock_`/Lease 35 min nie manuell löschen; Idempotenz-Keys (Plan_ID+Woche+Einheit+Position); Post-Write-Verify; Dry-Run vor Execute.
- **Konflikte**: KONFLIKT-Marker nie automatisch löschen; RECONCILE-Menü + manueller Review (5 offene Konflikte aus dem alten Stand klären).
- **Web-App-Sicherheit**: `access=MYSELF` nie auf ANYONE stellen; TODO: Token auch für mutierende Training-RPCs (aktuell nur Coach geschützt).
- **Monitoring**: `logRuntime_`-JSON-Logs + Stackdriver, QA_Systemtest nach jedem Push, Wochenreport.
- **Wochen-Semantik dokumentieren**: Woche = Iteration (wie oft trainiert), NICHT Kalenderwoche; Kalenderwoche nur für Reports (`weekForDate_`).

## Bereinigung (offline erledigt, in den Upload-Dateien enthalten)
- **Entfernte tote Tabs** (0 Code-Referenzen, Inhalt archiviert in `archiv-alte-audit-tabs.json`): `Session_Delete_Backup/Audit`, `Session_Cleanup_Backup/Audit` (doppelte Audit-Schemata), `Progression_Repair_Audit` (nur DRY_RUN, nie EXECUTE). Stagebuch: 26 → 21 Tabs.
- **74 doppelte aktive Trainingssätze** deaktiviert (`Aktiv=False`, `Qualitaetsflags=DUPLIKAT_BEREINIGT`; jeweils neueste/beste Quelle bleibt aktiv) – beseitigt die „Mehrere aktive Sätze"-KONFLIKTE.
- **14 leere `IN_BEARBEITUNG`-Sessions** (Okt., W7–W9, ohne Sätze) auf `ABGESCHLOSSEN` gesetzt → Progression nicht mehr blockiert.
- **Bewusst NICHT entfernt**: Trainer-Plan-Tabs mit 675 Spalten (Trainerdatei strukturell frozen), `ChartData` (Chart-Quelle), `Trainer_Istwerte_Abgleich`/`Trainer_Plan_Aenderungen` (Audit-Logs, im Code referenziert), START-Menü-„Dubletten" (sind echte Alternativ-Ziele Web-App vs. Sheets).

## Offene TODOs (bewusst nicht umgesetzt)
- Token-Pflicht für `saveExerciseV51`/`finishSessionV51`/Video-Chunks (größerer Eingriff, Web-App-Token-Flow nötig)
- Doppelter `onEdit` (System.js + EventSync.js) konsolidieren
- ~110 Zeilen duplizierter Chart-/Filter-Code in COACH.html/HISTORY.html per `<?!= include(...) ?>` auslagern (konnte offline nicht gegen HtmlService getestet werden)
- `state.maxWeek`-Überschreibung in `getTrainingStateV52` semantisch klären (maxWeek vs unlockedWeek)
- Tages-Sync im Worker zusätzlich mit Maintenance-Lease versehen (EventSync.js:79)
