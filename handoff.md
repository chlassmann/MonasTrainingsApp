.md

\# HANDOFF – Trainingsplan-App (Google Sheets + Apps Script), Stand 24.11.2026



\## 1. Auftrag \& Ziele



1\. Google-Sheets-Trainingsanwendung (2 Dateien: Trainerfile + Mona-File), Synchronisation via Apps Script, Web-Frontend über HtmlService.

2\. Refactoring (Versions-Suffixes, tote Pfade, Umbenennungen, UI aus UIAssets in eigene HTML-Dateien) – abgeschlossen (v7.27–7.28.2).

3\. Funktions-Audit + priorisierte Verbesserungen (Audit S1–S4) – abgeschlossen.

4\. \*\*Hauptanforderung: echte Hierarchie „Trainingsplan / Woche / Tag (Einheit) / Übung / Satz"\*\* – umgesetzt in v7.29.x, validiert am zweiten Plan REGEN-RA, produktiv.

&#x20;  - Wochen zählen global, Progressions-Freigabe je Plan, Big Bang, Pläne datengetrieben (Registry), Trainerfile-Setup unveränderbar (Plan = Tab, max 10 Wochen/Tab → Wochenblöcke).

5\. Neue Pläne werden NUR registriert (nie angelegt): Menü Plan → registrieren / „Trainingspläne aus Trainerdatei importieren" (Auto-Erkennung).



\## 2. Zugang \& Werkzeuge



\- \*\*clasp v3.4.1\*\*: `/workspace/tools/node\_modules/.bin/clasp`, OAuth-Login als \*\*monalassmann2205@gmail.com\*\*, `\~/.clasprc.json` persistiert.

\- Script-Projekt-ID: `1rCx9H8XRaaTBikL1IwdqXFny7EEM7fnASyQGf7gBT2kw\_TEgqi49SKHE`

\- Arbeitsverzeichnis: `/workspace/app` (push mit `clasp push` aus diesem Ordner).

\- Trainerdatei-ID: `1IWSOFG4lSmqI2tryg5N5-PAywxcgoLd0SsTfH7nvFUo`

\- \*\*Verifikations-Workflow nach jedem Push\*\*: Re-Clone nach `/tmp/verifyXX` (`cd /tmp/verifyXX \&\& clasp clone <ID>`) + `diff -rq /workspace/app /tmp/verifyXX --exclude=appsscript.json`.

\- Statische Checks: `node tools/check\_rpc.js app` (Client→Server-Calls), `node tools/check\_entries.js app` (Menü/Trigger), `node --check` pro Datei. \*\*WICHTIG (Lesson von 2 Dateikorruptionen): keine Python-Skripte mit blindem `open(path,'w')` auf Projektdateien; immer read-then-single-write mit Assert.\*\*

\- Menü-Läufe nutzen immer den neuesten gepushten Code; \*\*Web-App braucht manuell „Bereitstellungen verwalten → Stift → Version: Neu"\*\* der BESTEHenden Bereitstellung (URL bleibt, keine neue Bereitstellung!).

\- `clasp run` funktioniert nicht (Apps-Script-API NOT\_FOUND) – Remote-Diagnose nur über menü-/editorseitige Funktionen mit `Logger.log`.

\- Backup (alter Stand v7.26.2): `/workspace/app\_v7262\_backup/`.



\## 3. Datenmodell v7.29



\- Neue Dimension \*\*`Trainingsplan\_ID`\*\* (= Registry-ID) in Trainingsplan\_Coach, Trainingssaetze, Trainingssessions, Trainingsstatus, Trainer\_Istwerte\_Abgleich (Review), Trainer\_Plan\_Aenderungen (Audit). \*\*Leer/fehlt ≡ 'MAIN'\*\* (Rückwärtskompatibilität). `Plan\_ID` bleibt Planzeilen-ID (P-uuid) – NICHT umbenannt.

\- Registry: verstecktes Sheet `Trainingsplaene`, Header `\['Trainingsplan\_ID','Code','Bezeichnung','Template\_Tab','Aktiv','Erstellt']`; `plans\_(ss)` liefert MAIN-Virtualeintrag. Property-Keys: MAIN ohne Suffix, andere via `planScopedKey\_(key,planId)`.

\- MAIN: `PLAN-…`-unabhängig, Wochenblöcke „Trainingsplan(− )Woche N−M" (tolerante Regex). Andere Pläne: Template-Tab aus Registry (via `planBaseSheet\_`), Blöcke „TP-<CODE> Woche N-M".

\- Progression/Sessions/History/Status: alle plan-gefiltert; SNAPshot-Keys plan-prefixiert.



\## 4. Version v7.29.19 – was heute final lief (push verifiziert, Remote=Lokal)



\### Behobene Bugs (alle mit Postmortem-Logik im Code kommentiert)

1\. \*\*v7.29.5\*\*: `planResolveId\_` (Registry-ID ↔ Code ↔ Template-Tab-Name tolerant) + MIGRATE remappt Sessions nach `Trainer\_Plantab` und Sätze per `Session\_ID`-Join, wenn Plan-Stempel fehlt/MAIN.

2\. \*\*v7.29.7\*\*: `trainerBacksyncMergeWeek\_` schreibt ADDED-Planzeilen jetzt mit `Trainingsplan\_ID: planId` (vorher leer → fälschlich MAIN).

3\. \*\*v7.29.8/9\*\*: Waisen-Reparatur in MIGRATE (`planRaumOrphanRepair\_` – nur LEERE Stempel + `planRaumOrphanUndo\_` – Rücknahme über MN-Signatur `Wochentag==='' \&\& Einheitsname==Einheit`). Lehre: Inhalts-Gleichheit ist bei gespiegelten Plänen kein Kriterium.

4\. \*\*v7.29.9 (KERN-BUG!)\*\*: `planBaseSheet\_/planWeekSheetName\_/planWeekSheetRegex\_/planFindWeekSheet\_/planClassifySheet\_` prüften `planIsMain\_(plan.Plan\_ID)` – Registry-Zeilen haben kein Plan\_ID → \*\*alle Nicht-Main-Pläne wurden auf MAIN-Blätter geroutet\*\*. Fix: `planIsMain\_(plan.Trainingsplan\_ID)`. Folge des Bugs: REGEN-RA-Syncs schrieben ins MAIN-Template; REGEN-Planzeilen waren MAIN-Spiegel (37/Woche); gelber Tab blieb leer.

5\. \*\*v7.29.18/19\*\*: Reparatur-Funktion `PLAN\_RAUM\_RESET\_IMPORTS\_V729` (Menü Plan → „Plan-Reparatur…") löscht falsch importierte Daten je Nicht-Main-Plan (Planzeilen, TR719-Sätze, TR719-Sessions; echte WEBAPP-Daten bleiben).

6\. Parser-Toleranzen in `trainerActualParsePosition\_`: „kg"-Label und „x"-Markierung in Gewichtszellen = kein Gewicht; Fehlermeldungen geben Zellinhalt aus.

7\. `originalSyncSetsFor\_`: 3. Fallback Match über Position + normalisierten Übungsnamen (historische Sessions mit alten IDs finden);

8\. Körpergewichts-Sätze (Gewicht leer) werden im Vorwärtsabgleich als eigene Gruppe geschrieben statt übersprungen.

9\. Result-Transparenz: `perPlan` mit message/worksheets/warnings, `saetze`-Diagnose je Übungszeile (row, saetze, gewichte, wdh), `syncOriginalRun\_` loggt + UI-Alert; `SYNC\_ORIGINAL\_STATUS\_V77` mit perPlan. `PLAN\_DEBUG\_SYNC\_V729` = read-only Diagnose (editorseitig lauffähig, loggt JSON).



\### Aktueller Betriebstatus (24.11.)

\- \*\*REGEN-RA (PLAN-20665887-4a91-4de5-b9f7-ec6c657e4c2f, „Trainingsplan- Regeneration Rechter Arm "): ok:true, 1012 Zellen ins gelbe Blatt, 0 Warnungen.\*\* Vollständiger Zyklus produktiv: Planzeilen-Import (Traineränderungen einlesen), Istwerte-Import (Baseline), Vorwärtsabgleich (SOLL+IST), echte Session 96fe2c77 (WEBAPP\_V718-Sätze) wird korrekt zugeordnet.

\- \*\*MAIN: blockiert W1–W10 + W12\*\* mit 11 identischen Warnungen („Offene oder ausstehende Trainer-Istwerte") – Ursache: \*\*eingefrorene Legacy-Konflikt-Map (Property `TRAINER\_ACTUAL...conflicts`, Keys nur Wochennummern)\*\*. \*\*Der RECONCILE-Lauf wurde noch nie erfolgreich ausgeführt\*\* (früherer Absturz W12 ist seit v7.28.2 durch tolerateMissingSheets behoben).



\## 5. Offene Arbeiten (nächster Session-Start hier)



\### A. MAIN-Konflikt-Bereinigung (aktuellster Blocker – Anleitung an User bereits gegeben):

1\. User führt \*\*Trainer-Sync → „Trainer-Istwerte: veraltete Konfliktmarker bereinigen"\*\* (RECONCILE\_TRAINER\_IST\_KONFLIKTE\_V7262) aus → Result-JSON (before/after/skippedWeeks) abwarten und prüfen.

2\. Datenbereinigung (User, manuell):

&#x20;  - \*\*W1/Einheit-B-Phantom\*\* im MAIN-Template („Trainingsplan- Template - Mona", Zeilen \~98–114, Woche-1-Block): Ist-Zellen (Gewicht + WDH) leeren – das sind REGEN-Values, die der Routing-Bug dorthin schrieb. SOLL-Spalten NICHT anfassen.

&#x20;  - \*\*W7/B Hyperextensions (30kg 10/9) + W10/C T-Bar\*\*: echte Trainer-Änderung vs. App → inhaltliche Entscheidung (App-sätze anpassen oder Trainerzellen leeren).

&#x20;  - \*\*W9/C Seitheben KH + W12/C ISO Lateral Row\*\*: Dubletten in Trainingssaetze („Mehrere aktive Saetze") → überzählige Zeilen `Aktiv=FALSE` setzen.

3\. Erneut RECONCILE → dann „Originalvorlage jetzt abgleichen" → MAIN schreibt korrekte Werte zurück, `blockedWeeks` schrumpft.

4\. Kontrolle: CHECK\_SYSTEM\_STATUS\_V727 – auch alte lastError-Meldung „Wochen 8" (vom 18.11.) sollte verschwinden.

\*\*Merken\*\*: Die Konflikt-Map ist property-basiert – Status-Edits im Review-Tab allein entsperren NICHTS. Nur Wiederimport (RECONCILE/Istwerte-Einlesen) bewegt die Map.



\### B. Revision-Historie nachholen

\- Änderungen v7.29.4–7.29.19 sind nur gepusht; letzte dokumentierte Version war 7.29.3. Bei Bedarf Change-Log aus dieser Historie schreiben. Remote stand = 7.29.19 (verified by re-clone).



\### C. Dokumentierte, bewusste Grenzen (nur bei User-Wunsch angehen)

\- Coach-Web-App (COACH\_GET\_PLAN\_V64) und Google-Formulare: MAIN-only.

\- Auslieferung über Web-App erfordert jeweils manuell „Version: Neu" der bestehenden Bereitstellung.



\## 6. Verhaltensregeln für die nächste Session



\- Vor jedem Push: `node --check` + beide check-Tools; nach jedem Push: Re-Clone-Diff (Workflow s.o.).

\- Apps-Script-Menü-Code ist nach Push sofort aktiv; Web-App nicht.

\- Lease/Busy-Meldungen („Synchronisierung läuft bereits", MAINTENANCE\_BUSY) sind Schutz, keine Fehler; abgestürzte Leases laufen nach 35 Min automatisch ab – NICHT manuell löschen.

\- Bei REGEN-RA-Reset/Reparatur: `PLAN\_RAUM\_RESET\_IMPORTS\_V729` gefolgt von Traineränderungen-einlesen → Istwerte-einlesen → Abgleich.

\- Neue Pläne: nur registrieren/importieren; niemals Pläne oder Blattstrukturen anlegen.

\- Anitore-Konventionen im Trainerfile: Gewichtszellen können „kg", „x", „70/80" (→ zwei Gewichtsgruppenzeilen nutzen!) enthalten; nichtnumerische Zellen werden sauber mit Zellinhalt in der Fehlermeldung gemeldet.

\- Der Trainer benennt Tabs mit Bindestrich-Varianten und Leerzeichen am Ende („Trainingsplan- Regeneration Rechter Arm ") – alle Vergleiche laufen über `trainerPlanTabKey\_`/`planNormalize\_`, niemals exakt.



\## 7. Quick-Referenz (Menüpfade für den User)



| Aktion | Menü |

|---|---|

| Migration/Waisen-Reparatur | Plan → Plan-Raum-Setup/Migration ausführen |

| Falsch importierte Plandaten löschen | Plan → Plan-Reparatur: falsch importierte Daten entfernen |

| Pläne aus Trainerfile importieren | Plan → Trainingspläne aus Trainerdatei importieren |

| Vorwärtsabgleich (alle Pläne) | Trainer-Sync → Originalvorlage jetzt abgleichen |

| Planzeilen-Import je Plan | Trainer-Sync → Traineränderungen jetzt einlesen (Kurzcode-Prompt) |

| Istwerte-Import je Plan/Woche | Trainer-Sync → Trainer-Istwerte jetzt einlesen (Woche) |

| Legacy-Konflikte bereinigen | Trainer-Sync → Trainer-Istwerte: veraltete Konfliktmarker bereinigen |

| Istwerte-Status/Konflikte | Trainer-Sync → Trainer-Istwerte: Konflikte und Status |

| Diagnose (read-only) | Editor: PLAN\_DEBUG\_SYNC\_V729 → Ausführen → Log |



