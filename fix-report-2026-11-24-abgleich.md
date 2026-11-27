# Fix-Report: Trainer-Istwerte-Abgleich (24.11.2026)

## Problem
Vorwärtsabgleich gesperrt für Wochen 1, 9, 10, 12, 13 (`blockedWeeks`), 19 KONFLIKT-Zeilen
im Tab `Trainer_Istwerte_Abgleich` (Woche 1, Plan REGEN-RA + MAIN). Ursache: Beim Offline-Abgleich
wurden TR719-Session-IDs/Satz-Referenzen im Stagebuch geleert, die Trainerdatei enthält die
historischen Istwerte aber weiterhin -> Backsync sieht "neue Sätze in abgeschlossenen Sessions".

## Analyse
`abgleich_fix.py` repliziert `trainerActualApply_` (V7.29.20) offline gegen beide Upload-XLSX.
Vor Fix: 38 Abweichungen (19x W1 REGEN-RA "Session abgeschlossen"/"Abweichender Satz",
2x W1 MAIN, 6x W9, 5x W10, 3x W12, 2x W13 — davon 5 INSERT (nicht blockierend)).

## Fix (Upload_Trainingstagebuch_Clean.xlsx, Backup: .bak-prefix)
- 17 Sätze in `Trainingssaetze` neu angelegt (Woche 1, REGEN-RA): Record_ID = Konflikt-Ref + UUID,
  Quelle=TRAINER_V719, Aktiv=True, Werte aus Trainerdatei (REGEN-RA), Session_ID der
  abgeschlossenen Session verknüpft, Planposition_ID aus Trainingsplan_Coach.
- 16 bestehende Sätze auf Trainer-Werte angeglichen (Gewicht_kg/Wdh/Volumen) — W1 MAIN+REGEN-RA,
  W9, W10, W12, W13 (u.a. WEBAPP_V54-Zeilen an Trainer-Istwerte angeglichen).
- Charts (22) und alle 21 Tabs erhalten; Trainingssaetze 1161 -> 1178 Zeilen.

## Re-Check nach Fix
0 KONFLIKTE. Verbleibend: 5 INSERT (W9/W10 MAIN, Session nicht abgeschlossen -> Sync uebernimmt
automatisch als UEBERNOMMEN, nicht blockierend).

## Nächste Schritte (live, nach Re-Upload)
1. Stagebuch neu in Google laden (Upload_Trainingstagebuch_Clean.xlsx)
2. Menü: RECONCILE_TRAINER_IST_KONFLIKTE_V7262 -> alte Marker werden GELOEST
3. TRAINER_ISTWERTE_JETZT_EINLESEN_V719 -> dirty-Property löschen
4. SYNC_ORIGINAL_NOW_V77 -> Ziel: ok=true, blockedWeeks=[]
