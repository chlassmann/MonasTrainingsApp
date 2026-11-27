# Offline-Abgleich Trainer-Datei ↔ User-Datei – 2026-11-24

Gilt für die Offline-Kopien in `C:\Mistral\Mona's Trainingsplan\`. Live-Sheets und Push wurden nicht verändert (per Anweisung).

## 1. Tab-Namen gekürzt (XLSX-kompatibel, ≤31 Zeichen)
- Trainer-Datei: `Trainingsplan- Regeneration Rec` (bzw. live 41 Zeichen) → **`Trainingsplan- REGEN-RA`** (23 Zeichen)
- `Trainingsplan- Template - Mona` (30) und `Trainingsplan- Woche 11-20` (25) passen bereits.
- Referenzen in der User-Datei aktualisiert (Zellwerte): `Trainingsplaene.Template_Tab`, `Trainer_Plan_Aenderungen.Trainerblatt` (64), `Trainer_Istwerte_Abgleich.Trainerblatt` (150: 81 REGEN + 69 „Woche 11-20" ohne Bindestrich → normalisiert auf `Trainingsplan- Woche 11-20`), `Trainingssessions.Trainer_Plantab`.
- Code angepasst (`Code-download/`):
  - `Config.js`: `V5.TAB_NAME_MAX = 31` + `VERSION: '7.29.20'`
  - `PlanRaum.js` `PLAN_ANLEGEN_V729`: Tab-Name wird auf ≤31 Zeichen validiert; Beispieltext aktualisiert
  - `RepetitionsText.js:138`: Template-Erkennung per tolerantem Regex (`Trainingsplan- Template …` mit/ohne Bindestrich) statt Prefix-Match – der alte Code griff bei der Bindestrich-Konvention nie
  - Alle `node --check` bestanden. Matching danach registry-basiert + `trainerPlanTabKey_` (tolerant), d. h. `Trainingsplan- REGEN-RA` wird von `trainerPlanTabs_` (`/^Trainingsplan-/i`), `planBaseSheet_` und `planClassifySheet_` korrekt erkannt.

## 2. Daten-Abgleich (offline)
- **Trainingssessions ↔ Trainingssaetze**: 213 Sätze hatten `TR719-…` (Abgleich-Quellschlüssel) in `Session_ID` statt einer echten Session → geleert. Danach: **0** orphaned Set→Session-Referenzen. Verbleibend: 14 Sessions ohne Sätze (allesamt alte `IN_BEARBEITUNG` aus Okt, W7–W9) – fachlich zu klären, nicht gelöscht.
- **REGEN-Sätze remappt**: 170 `TRAINER_V719`-Sätze unter REGEN hatten MAIN-Uebung-IDs (`EX-…`) – Folge des v7.29.9-Routing-Bugs. Wurden per (Woche/Einheit/Position) auf die REGEN-Plan-IDs (`E-…`) gemappt.
- **IST-Werte**: Trainer-Tabs (Template, Woche 11-20, REGEN-RA) per Zip-Surgery mit den geloggten Sätzen der User-Datei abgeglichen (141 Zellen). Verifikation danach: MAIN 816/829 IST-Werte match, REGEN 99/118 match. Restliche 32 Mismatches = die bekannten Konflikt-/Phantom-Zonen (W1-B, W9-D, W10-B/C, W12-C; s. a. 5 KONFLIKT im Abgleich).
- Abgleich-Tab: 999 Zeilen (IDENTISCH 827 / UEBERNOMMEN 117 / GELOEST 50 / KONFLIKT 5), Tabnamen normalisiert.

## 3. Wochen-Synchronisation beim Plan-Wechsel – Ursachen (verifiziert im Code)
1. **`progressionWeekComplete_` (Progression.js) filtert offene Sessions NICHT nach Plan**: `hasOpenSession = sessions.some(Woche===week && Status==='IN_BEARBEITUNG')` – ohne `Trainingsplan_ID`-Filter. Eine offene Session in Woche N blockiert Woche N für ALLE Pläne. Mit 29 hängenden `IN_BEARBEITUNG`-Sessions (W7–W9) bleibt `unlockedWeek` für jeden Plan künstlich niedrig. Fix: `planNormalize_(s.Trainingsplan_ID)===planId` in den Filter.
2. **`getTrainingStateV52` überschreibt `state.maxWeek = access.unlockedWeek`** (Training.js) → Wochen-Dropdown zeigt nur bis zur freigeschalteten Iteration; durch (1) ist die Anzeige beim Plan-Wechsel inkonsistent.
3. **Gemischte Wochen-Semantik**: Progression nutzt Iterations-Woche (dein Modell: Woche = wie oft trainiert), aber `weekForDate_` (Kalenderwoche) wird in `activeWeek_`, Tagesdaten, Feedback-Formular und Wochenreport verwendet – gleiche Nummer, andere Bedeutung.
4. **Historie**: v7.29.9-Routing-Bug (`planIsMain_(plan.Plan_ID)` statt `Trainingsplan_ID`) routete Nicht-Main-Pläne auf MAIN-Blätter → REGEN-Werte landeten im MAIN-Template (Phantom-W1-Zellen, blockierte Wochen, KONFLIKT-Marker). Im Code gefixt; Datenbereinigung ist der obige Offline-Abgleich + live noch offen (Handoff §5A).

## 4. Nächste Schritte (live, nach Freigabe)
- Code-Push inkl. `TRAINING.html`-Klammerfix (extra `}` in `load()`), dann Web-App „Version: Neu" der bestehenden Bereitstellung.
- Live: `PLAN_RAUM_RESET_IMPORTS_V729` + Re-Import + RECONCILE (per Handoff §5A), dann 5 KONFLIKT-Zeilen und 14 leere Sessions fachlich klären.
- `progressionWeekComplete_` um Plan-Filter ergänzen.
