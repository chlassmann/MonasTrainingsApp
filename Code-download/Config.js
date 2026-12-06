// =================== Config.gs ===================

const V5 = Object.freeze({
  VERSION: '7.29.20',
  TZ: 'Europe/Berlin',
  FILE_NAME: 'Trainingstagebuch | Clean V5',
  // XLSX-Export limitiert Blattnamen auf 31 Zeichen; laengere Namen werden abgeschnitten.
  TAB_NAME_MAX: 31,
  // Neue Userdatei (Trainingsapp-Mona), hochgeladen 24.11.2026 – Default, bis Property gesetzt.
  SPREADSHEET_ID: '1UW31EbTc2COSbyxEEnb7hzs1R1pelbFWRc4a-8X1m-8',
  // Deployed Web-App-URL (exec). ACHTUNG: nach jedem NEUEN clasp-Deployment aktualisieren,
  // wenn die Web-App-Bereitstellung nicht per "bestehende bearbeiten" auf die neue Version gestellt wird.
  WEBAPP_EXEC_URL: 'https://script.google.com/macros/s/AKfycbzzxFLEDDVDM9TavDxaX_7KEEwWd92o1iFx-ofK3sconkLylGXA_09FF-tmVLzaNTQV/exec',
  VISIBLE_SHEETS: ['START','Datentracker','Datenvisualisierung','Wochenreport','Trainingsplan_Coach','Zielvorgaben','Trainingsfeedback','Datenqualitaet','QA_Systemtest','Linkpruefung','Konfiguration'],
  SYSTEM_SHEETS: ['Tagesdaten','Trainingssaetze','Trainingsstatus','ChartData','Trainer_Plan_Aenderungen'],
  COLORS: Object.freeze({navy:'#17365D',blue:'#D9EAF7',green:'#E2F0D9',orange:'#FCE4D6',red:'#F4CCCC',gray:'#E7E6E6',white:'#FFFFFF'})
});

const HEADERS_V5 = Object.freeze({
  Tagesdaten: ['Record_ID','Datum','Gewicht_kg','Uhrzeit','Protein_g','Kohlenhydrate_g','Fett_g','Ballaststoffe_g','Protein_Feedings','Saettigung','Schritte','Schlaf_h','Energie','Cardio_min','Cardio_Typ','Einheit','Ziel','Ernaehrungsaenderung','Notizen','Quelle','Datenstatus','Qualitaetsflags','Kalorien_kcal','Taille_cm','Brust_cm','Huefte_cm','Oberarm_cm','Oberschenkel_cm'],
  Trainingsplan_Coach: ['Plan_ID','Woche','Einheit','Wochentag','Einheitsname','Uebung_ID','Position','Muskelgruppe','Uebung','Saetze_SOLL','Wdh_SOLL','Gewicht_SOLL_kg','RIR_SOLL','Technik','Plan_Notiz','Aktiv','Qualitaetsflags','Planposition_ID','Trainingsplan_ID'],
  Trainingssaetze: ['Record_ID','Datum','Woche','Einheit','Uebung_ID','Uebung','Muskelgruppe','Satz_Nr','Gewicht_kg','Wiederholungen','RIR','Notiz','Quelle','Datumstyp','Qualitaetsflags','Aktiv','Volumen_kg','Position','Planposition_ID'],
  Zielvorgaben: ['Woche','Gewicht_SOLL_kg','Kalorien_SOLL','Protein_SOLL_g','Kohlenhydrate_SOLL_g','Fett_SOLL_g','Ballaststoffe_SOLL_g','Feedings_SOLL','Saettigung_SOLL','Schritte_SOLL','Cardio_SOLL_min','Coach_Notizen'],
  Trainingsfeedback: ['Datum','Woche','Einheit','Schlaf_h','Stress','Trainingslust','Session_RIR','Regeneration','Bewertung','Quelle'],
  Datenqualitaet: ['Prioritaet','Typ','Datensatz','Feld','Originalwert','Behandlung'],
  Wochenreport: ['Woche','Von','Bis','Checkins','Gewicht_IST_kg','Gewicht_Delta_kg','Kalorien_IST','Protein_IST_g','Kohlenhydrate_IST_g','Fett_IST_g','Ballaststoffe_IST_g','Feedings_IST','Saettigung_IST','Schritte_IST','Schlaf_IST_h','Cardio_IST_min','Trainingssaetze_IST','Trainingsvolumen_kg','Gewichtstage','Makrotage','Datenqualitaet','Gewicht_SOLL_kg','Kalorien_SOLL','Protein_SOLL_g','Kohlenhydrate_SOLL_g','Fett_SOLL_g','Ballaststoffe_SOLL_g','Feedings_SOLL','Saettigung_SOLL','Schritte_SOLL','Cardio_SOLL_min'],
  Trainingsstatus: ['Trainingsplan_ID','Woche','Einheit','Position','Plan_ID','Uebung','Saetze_SOLL','Saetze_erfasst','Status_Uebung','Status_Einheit','Letztes_Datum','Qualitaetsflags']
});

const DAILY_MEASURE_FORM_V711=Object.freeze([
  {title:'Taille (cm)',key:'Taille_cm',min:20,max:250},
  {title:'Brust (cm)',key:'Brust_cm',min:20,max:250},
  {title:'Hüfte (cm)',key:'Huefte_cm',min:20,max:250},
  {title:'Oberarm (cm)',key:'Oberarm_cm',min:10,max:100},
  {title:'Oberschenkel (cm)',key:'Oberschenkel_cm',min:15,max:150}
]);

// V8.0-ID: Spalte Rev (ID-Schema, siehe IdSchema.gs) — bei Ueberschreiben bleibt die ID, Rev+1.
const SESSION_HEADERS_V51 = ['Session_ID','Woche','Einheit','Trainer_Plantab','Beginn','Ende','Status','Dauer_min','Anstrengung','Energie','Zufriedenheit','Feedback','Aktualisiert','Rev'];

const HISTORY_HEADERS_V52=['Woche','Trainingsplan','Übung','Übungs-ID','Position','Satz #','Gewicht (kg)','Wiederholungen','RIR','Datum','Session-ID','Quelle','Volumen (kg)','Tendenz','Δ Volumen (%)'];

/** LAST_ROW (V7.20.1): einzige Quelle fuer die letzte vom Layout genutzte Zeile
 * (STARTS[6]=340, Position 13 = Zeile 364, zweite Gewichtszeile = 365). */
const ORIGINAL_SYNC_V77=Object.freeze({
  PROP:'ORIGINAL_SYNC_V77_TARGET_ID',HANDLER:'SYNC_ORIGINAL_SCHEDULED_V77',
  // Neue Trainerdatei (Trainingslog - Mona), hochgeladen 24.11.2026 – Default, bis Property gesetzt.
  TARGET_ID:'1oiePyNhiiDC_EvDYanE1H1Pd80cUV2mKKxIzgsAwyiM',
  BASE:'Trainingsplan Template',
  STARTS:[50,98,146,195,244,292,340],
  LAST_ROW:365,
  WEEK_STRIDE:67,
  INPUT_OFFSETS:Object.freeze({muscle:0,exercise:4,sets:12,repsGoal:15,rir:19,technique:21,note:26,weight:29,repStart:32})
});

const CHECKIN_ARCHIVE_HEADERS_V711=Object.freeze([
 'Quelle_Datei_ID','Datum','Record_ID','Gewicht_kg','Uhrzeit','Kalorien_kcal',
 'Protein_g','Kohlenhydrate_g','Fett_g','Ballaststoffe_g','Protein_Feedings',
 'Saettigung','Schritte','Schlaf_h','Energie','Cardio_min','Cardio_Typ',
 'Einheit','Ziel','Ernaehrungsaenderung','Notizen',
 'Taille_cm','Brust_cm','Huefte_cm','Oberarm_cm','Oberschenkel_cm',
 'Quelle','Datenstatus','Qualitaetsflags'
]);

/** V7.20.1: Freitextspalten, die nie als Formel interpretiert werden duerfen. */
const TEXT_FIELDS_V7201=Object.freeze(['Notiz','Notizen','Bewertung','Feedback','Technik','Plan_Notiz','Muskelgruppe','Uebung','Einheitsname','Cardio_Typ','Ernaehrungsaenderung','Ziel','Coach_Notizen']);

/** V8.2: Konflikt-Verwaltung fuer Trainer-Istwerte (Pop-up + Trotzdem-Sync).
 * adminKey schuetzt den doGet-Wartungszugriff (status|resolve|override). */
const SYNC_CONFLICT_V81=Object.freeze({adminKey:'bc31fe11-2551-46f7-a470-affe93dd6168'});
