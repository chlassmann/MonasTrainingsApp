// =================== System.gs ===================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu('Trainingstagebuch');

  menu.addItem('Coach-Passphrase einrichten', 'COACH_SET_PASSPHRASE_V64');

  menu.addSubMenu(ui.createMenu('Plan')
    .addItem('Planverwaltung öffnen', 'UI_PLAN_OPEN_V63')
    .addSeparator()
    .addItem('Existierenden Plan-Tab registrieren', 'PLAN_ANLEGEN_V729')
    .addItem('Trainingspläne aus Trainerdatei importieren', 'PLAN_RAUM_AUTO_IMPORT_V729')
    .addItem('Trainingspläne anzeigen', 'PLAN_LISTE_V729')
    .addItem('Plan-Raum-Setup/Migration ausführen', 'MIGRATE_PLAN_RAUM_V729')
    .addItem('ID-Schema V8.0: Datenbestand migrieren (Session-/Satz-IDs)', 'MIGRATE_IDS_V8')
    .addItem('Plan-Reparatur: falsch importierte Daten entfernen', 'PLAN_RAUM_RESET_IMPORTS_V729')
    .addItem('Wochen 11-20 von MAIN auf Ziel-Plan umhaengen (V8.3)', 'PLAN_MIGRATE_W11_20_V83')
    .addItem('Neue Übung hinzufügen', 'UI_PLAN_ADD_V63')
    .addItem('Neue Einheit anlegen', 'UI_UNIT_ADD_V63')
    .addItem('Trainingswoche kopieren', 'UI_WEEK_COPY_V63')
    .addItem('Ausgewählte Übung deaktivieren', 'UI_PLAN_DISABLE_V63')
    .addItem('Planzeilen prüfen und IDs ergänzen', 'UI_PLAN_CHECK_V63')
    .addItem('Nächste Trainingswoche prüfen', 'CHECK_NEXT_WEEK_V76')
    .addSeparator()
    .addItem('Sessions öffnen', 'UI_SESSION_OPEN_V63')
    .addItem('Ausgewählte Session wieder öffnen', 'UI_SESSION_REOPEN_V63')
    .addItem('Ausgewählte Session verschieben', 'UI_SESSION_MOVE_V63')
    .addItem('Session endgültig löschen (Session-ID …)', 'UI_SESSION_DELETE_V51'));

  menu.addSeparator();
  menu.addItem('Berichte jetzt aktualisieren', 'REFRESH_REPORTS_NOW_V54');
  menu.addItem('Betriebsdiagnose', 'AUDIT_RUNTIME_V6');

  menu.addSubMenu(ui.createMenu('Trainer-Sync')
    .addItem('Alles jetzt synchronisieren (empfohlen: Trainer-Änderungen übernehmen, Istwerte einlesen, Plan senden)', 'SYNC_ALL_NOW_V82')
    .addSeparator()
    .addItem('Schritt 1: Trainerdatei verbinden', 'SYNC_ORIGINAL_SETUP_V77')
    .addItem('Schritt 2: Trainer-Änderungen jetzt übernehmen (Rücksynchronisierung)', 'TRAINER_PLAN_BACKSYNC_NOW_V714')
    .addItem('Schritt 3: Trainings-Istwerte aus Trainerdatei einlesen (Woche)', 'TRAINER_ISTWERTE_JETZT_EINLESEN_V719')
    .addItem('Schritt 4: Plan an Trainerdatei senden (aktualisieren)', 'SYNC_ORIGINAL_NOW_V77')
    .addItem('Plan komplett neu an Trainerdatei senden (überschreibt)', 'SYNC_ORIGINAL_FORCE_V79')
    .addSeparator()
    .addItem('Status: Sync, Übernahme und ausstehende Wochen', 'SYNC_ORIGINAL_STATUS_V77')
    .addItem('Status: ausstehende Trainer-Änderungen', 'CHECK_TRAINER_BACKSYNC_V714')
    .addItem('Status: Istwerte-Konflikte', 'CHECK_TRAINER_ISTWERTE_V719')
    .addSeparator()
    .addItem('Automatische Übernahme von Trainer-Änderungen aktivieren', 'ENABLE_TRAINER_BACKSYNC_V714')
    .addItem('Trainerdatei trennen', 'SYNC_ORIGINAL_STOP_UI_V7201')
    .addSeparator()
    .addItem('Diagnose: veraltete Istwert-Konfliktmarker bereinigen', 'RECONCILE_TRAINER_IST_KONFLIKTE_V7262')
    .addItem('Diagnose: Sync-Sperre aufheben (abgeschlossene App-Session ist führend)', 'RESOLVE_SYNC_CONFLICTS_UI_V81')
    .addItem('Diagnose: Trotz Konflikt synchronisieren', 'SYNC_CONFLICT_OVERRIDE_UI_V81')
    .addItem('Diagnose: Blätter und Pläne in Trainerdatei prüfen', 'VERIFY_TRAINER_LAYOUT_V715')
    .addItem('Diagnose: Wiederholungen als Text prüfen und reparieren', 'REPARIERE_WIEDERHOLUNGEN_TEXT_V717')
    .addItem('Bereinigen: Legacy-/Orphan-Sätze deaktivieren (V8.3)', 'BEREINIGE_LEGACY_IDS_V83'));

  menu.addSubMenu(ui.createMenu('Formulare & Automatisierung')
    .addItem('Aktualisierung bei neuen Einträgen aktivieren', 'ENABLE_EVENT_UPDATES_V713')
    .addItem('Ausstehende Änderungen jetzt verarbeiten', 'PROCESS_CHANGE_EVENTS_V713')
    .addItem('Ereignis-Synchronisierung prüfen', 'CHECK_EVENT_UPDATES_V713')
    .addSeparator()
    .addItem('Tages-Check-in um Körpermaße erweitern', 'UPDATE_DAILY_CHECKIN_V711')
    .addItem('Formular-Verbindung prüfen', 'CHECK_FORM_CONNECTIONS_V7121')
    .addItem('Tages-Check-in-Formular verbinden', 'CONNECT_DAILY_FORM_V7121')
    .addItem('Trainingsfeedback-Formular verbinden', 'CONNECT_FEEDBACK_FORM_V7121')
    .addItem('Formular-Einheiten synchronisieren', 'SYNC_FORM_UNITS_V65'));

  menu.addSubMenu(ui.createMenu('Wartung')
    .addItem('Wartungs- und Synchronisationsstatus', 'CHECK_WARTUNG_V718')
    .addItem('Konsolidierter Systemstatus', 'CHECK_SYSTEM_STATUS_V727')
    .addItem('Web-App-Link registrieren', 'REGISTER_WEBAPP_V5')
    .addItem('START-Links aktualisieren', 'UPDATE_START_LINKS_V70')
    .addItem('Systemtabs anzeigen', 'SYSTEMTABS_ANZEIGEN_V5')
    .addItem('Systemtabs ausblenden', 'SYSTEMTABS_AUSBLENDEN_V5')
    .addSeparator()
    .addItem('Datei-IDs & Installation eintragen (neue Dateien 24.11.2026)', 'SETUP_FILE_IDS_V729')
    .addItem('Neue Person einrichten (nur leere Datei)', 'SETUP_NEW_PERSON_V6'));

  menu.addToUi();
}

/** V7.20.1 (H2): Administrative Funktionen nur aus dem Tabellenmenue.
 * Aus der Web-App (google.script.run) steht kein Spreadsheet-UI zur Verfuegung. */
function requireMenuContext_() {
  try { SpreadsheetApp.getUi(); }
  catch (e) { throw new Error('Diese Funktion ist nur aus dem Tabellenmenü ausführbar.'); }
}

/** V7.20.1 (H4): Formelinjektion verhindern. Fuehrendes = + - @ wird neutralisiert. */
function safeText_(v) { const s=String(v==null?'':v); return /^[=+\-@]/.test(s)?'\u200B'+s:s; }

function cell_(key,value) {
  return (typeof value==='string'&&TEXT_FIELDS_V7201.indexOf(key)>=0)?safeText_(value):value;
}

function REGISTER_WEBAPP_V5() {
  requireMenuContext_();
  return withLock_(function(){
    const ss = installedSpreadsheet_();
    const url = ScriptApp.getService().getUrl();
    if (!url) throw new Error('Die Web-App ist noch nicht bereitgestellt. Zuerst Bereitstellen > Neue Bereitstellung > Web-App ausführen.');
    setConfig_(ss,'WebApp_URL',url);
    UPDATE_START_LINKS_INTERNAL_(ss);
    buildLinks_(ss);
    return AUDIT_RUNTIME_V6();
  });
}

function SYSTEMTABS_ANZEIGEN_V5() { V5.SYSTEM_SHEETS.forEach(function(n){const s=installedSpreadsheet_().getSheetByName(n);if(s)s.showSheet();}); }

function SYSTEMTABS_AUSBLENDEN_V5() { hideSystem_(installedSpreadsheet_()); }

function doGet(e) {
  const params=(e&&e.parameter)||{};
  /* V8.2: wartungsseitiger Zugriff (status|resolve|override) - geschuetzt per adminKey. */
  if(params.action==='V81'&&params.key===SYNC_CONFLICT_V81.adminKey){
    let out={ok:true,cmd:String(params.cmd||'status'),at:new Date().toISOString()};
    try{
      if(out.cmd==='resolve')Object.assign(out,RESOLVE_SYNC_CONFLICTS_V81());
      else if(out.cmd==='override')Object.assign(out,SYNC_CONFLICT_OVERRIDE_V81());
      else if(out.cmd==='status')Object.assign(out,GET_SYNC_CONFLICTS_V81());
      else throw new Error('Unbekannter Befehl: '+out.cmd);
    }catch(error){out.ok=false;out.error=String(error&&error.message||error);}
    Logger.log('V81_ADMIN: '+JSON.stringify(out).slice(0,3000));
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }
  const view = e && e.parameter && e.parameter.view;
  const isHistory = view === 'history';
  const isCoach = view === 'coach';
  const htmlOutput = HtmlService.createHtmlOutputFromFile(isCoach ? 'COACH' : (isHistory ? 'HISTORY' : 'TRAINING'));
  const openCharts=isHistory && e.parameter.tab==='charts';
  if(openCharts) {
    htmlOutput.append('<script>window.addEventListener("load",function(){var b=document.getElementById("tab-charts");if(b)b.click();});</script>');
  }
  return htmlOutput
    .setTitle(isCoach ? 'Coach · Trainingsplanung' : (isHistory ? 'Trainingshistorie & Visualisierung' : 'Training erfassen'))
    .addMetaTag('viewport','width=device-width,initial-scale=1');
}

function ensureDailyColumns_(ss){
  const sheet=requireSheet_(ss,'Tagesdaten'),existing=headers_(sheet);
  const missing=['Kalorien_kcal'].concat(DAILY_MEASURE_FORM_V711.map(x=>x.key)).filter(k=>existing.indexOf(k)<0);
  if(missing.length){const last=sheet.getLastColumn();if(sheet.getMaxColumns()<last+missing.length)sheet.insertColumnsAfter(sheet.getMaxColumns(),last+missing.length-sheet.getMaxColumns());sheet.getRange(1,last+1,1,missing.length).setValues([missing]);}
  return missing.length;
}

function UPDATE_DAILY_CHECKIN_V711(){
  const ss=installedSpreadsheet_();
  const addedColumns=ensureDailyColumns_(ss);
  const connected=resolveExistingForm_(ss,formSpecs_()[0]);
  if(!connected.form)throw new Error('Das bestehende Tages-Check-in-Formular ist nicht erreichbar. Bitte im Menü „Tages-Check-in-Formular verbinden“ den Bearbeitungslink hinterlegen.');
  const formId=connected.id,form=connected.form;
  const existing=new Set(form.getItems().map(x=>x.getTitle()));
  const fields=[{title:'Kalorien (kcal)',min:0,max:15000}].concat(DAILY_MEASURE_FORM_V711);
  let addedItems=0;
  fields.forEach(function(field){
    if(existing.has(field.title))return;
    addNumber_(form,field.title,field.min,field.max,false);
    addedItems++;
  });
  const result={formId:formId,addedFormFields:addedItems,addedSheetColumns:addedColumns,
    note:'Bestehender Formular-Link und Antworten bleiben erhalten. Fehlende Werte bleiben leer.'};
  Logger.log(JSON.stringify(result));return result;
}

/** M3 (V7.20.1): Zweistufiger Refresh.
 * full=false (ereignisgesteuert): Wochenreport, Trainingsstatus, Datentracker, Historie.
 * full=true (manuell oder Diagramme aelter als 24 h): zusaetzlich Sheets-Diagramme und
 * Spaltenbreiten. Jede Quelltabelle wird genau einmal gelesen. */
function refreshInternal_(ss,full) {
  const started=Date.now();logRuntime_('INFO','REFRESH_START',{full:!!full});
  const daily=readObjects_(ss,'Tagesdaten'), plan=readObjects_(ss,'Trainingsplan_Coach'), sets=readObjects_(ss,'Trainingssaetze'), goals=readObjects_(ss,'Zielvorgaben');
  const sessions=ss.getSheetByName('Trainingssessions')?readObjects_(ss,'Trainingssessions'):[];
  const idx=setIndex_(sets),planByWeek=groupRows_(plan,p=>Number(p.Woche));
  const chartHash=digest_([daily,sets,goals,plan]);
  const chartKey='V722_CHART_HASH_'+ss.getId();
  const chartsDirty=PropertiesService.getScriptProperties().getProperty(chartKey)!==chartHash;
  if(chartsDirty)logRuntime_('INFO','CHARTS_DIRTY',{});
  const maxWeek=Math.max(1,...plan.map(function(p){return Number(p.Woche)||0;}));
  const weekly=weeklyReport_(daily,sets,goals,getConfig_(ss,'Startdatum'),maxWeek);
  writeReportDiff_(ss,'Wochenreport',HEADERS_V5.Wochenreport,weekly,['Von','Bis']);
  const status=[];
  plans_(ss).forEach(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const planRows=(plan||[]).filter(function(p){return planNormalize_(p.Trainingsplan_ID)===planId;});
    for(let w=1;w<=maxWeek;w++){
      const rows=planRows.filter(function(p){return Number(p.Woche)===w;});
      if(!rows.length)continue;
      const rows2=statusForWeek_(rows,w,sessions.filter(function(x){return planNormalize_(x.Trainingsplan_ID)===planId;}),idx,planId);
      rows2.forEach(function(r){r.Trainingsplan_ID=planId;});
      Array.prototype.push.apply(status,rows2);
    }
  });
  writeReportDiff_(ss,'Trainingsstatus',HEADERS_V5.Trainingsstatus,status,['Letztes_Datum']);
  buildDatentracker_(ss,daily,weekly,status,plan);
  if(full)buildVisuals_(ss,weekly,daily);
  // START is a persistent navigation page; never rebuild it during report refresh.
  formatTables_(ss,!!full);
  const historyKey='V722_HISTORY_HASH_'+ss.getId(),historyHash=digest_(sets);
  if(PropertiesService.getScriptProperties().getProperty(historyKey)!==historyHash||!ss.getSheetByName('Trainingshistorie')){buildHistory_(ss,sets);PropertiesService.getScriptProperties().setProperty(historyKey,historyHash);}
  setConfig_(ss,'Letzte_Aktualisierung',new Date());
  if(full)PropertiesService.getScriptProperties().setProperty('V7203_CHARTS_AT',String(Date.now()));
  if(full){SpreadsheetApp.flush();PropertiesService.getScriptProperties().setProperty(chartKey,chartHash);}
  logRuntime_('INFO','REFRESH_END',{durationMs:Date.now()-started,dailyRows:daily.length,setRows:sets.length,planRows:plan.length,full:!!full});
}

/** Diagramme gelten nach 24 Stunden als veraltet (oder wenn noch nie gebaut). */
function chartsStale_() {
  const at=Number(PropertiesService.getScriptProperties().getProperty('V7203_CHARTS_AT')||0);
  return !(at>0)||Date.now()-at>24*3600*1000;
}

/** Index der Saetze: einmal O(S) aufbauen, danach O(1) je Uebung statt O(S).
 * Die Schluessel bilden exakt die bisherigen Vergleiche nach (byEx getrimmt wie in
 * previousRound_, byWeekUnit ungetrimmt wie in statusForWeek_/exerciseState_). */
function setIndex_(sets) {
  const byEx=new Map(),byWeekUnit=new Map();
  (sets||[]).forEach(function(s){
    const plan=planNormalize_(s.Trainingsplan_ID);
    const k1=plan+'|'+String(s.Einheit).trim()+'|'+String(s.Uebung_ID).trim();
    const k2=plan+'|'+Number(s.Woche)+'|'+String(s.Einheit);
    let a=byEx.get(k1);if(!a){a=[];byEx.set(k1,a);}a.push(s);
    let b=byWeekUnit.get(k2);if(!b){b=[];byWeekUnit.set(k2,b);}b.push(s);
  });
  return {byEx:byEx,byWeekUnit:byWeekUnit};
}

/** V8.1 Performance: CacheService-Snapshot fuer LESENDE Zugriffe (bisher las jeder google.script.run
 * alle drei Blaetter komplett). Key enthaelt einen Stamp, der bei jedem Schreibzugriff
 * (withLock_/markReportsDirty_) neu gewuerfelt wird — nach writes ist der Cache sofort ungueltig.
 * Zusaetzlich kurze TTL als Schranke gegen Out-of-Band-Aenderungen direkt im Blatt.
 * Payload wird in Chunks <= 80 KB abgelegt (CacheService-Limit 100 KB pro Key). */
const SNAP_CACHE_TTL_V8=300,SNAP_CACHE_CHUNK_V8=64*1024; // 64 KB Zeichen pro Chunk: bleibt auch bei Multibyte-Zeichen unter dem 100-KB-Cache-Limit
function bumpSnapshotCache_(){
  try{PropertiesService.getScriptProperties().setProperty('V8_SNAP_STAMP',String(Date.now())+'-'+Utilities.getUuid());}catch(e){}
}
function cachePutChunked_(cache,key,value,ttl){
  const n=Math.max(1,Math.ceil(value.length/SNAP_CACHE_CHUNK_V8));
  cache.put(key,'n='+n,ttl);
  for(let i=0;i<n;i++)cache.put(key+'#'+i,value.substr(i*SNAP_CACHE_CHUNK_V8,SNAP_CACHE_CHUNK_V8),ttl);
}
function cacheGetChunked_(cache,key){
  const head=cache.get(key);
  if(head==null)return null;
  const n=Number(String(head).replace(/^n=/,''));
  if(!Number.isInteger(n)||n<1||n>2000)return null;
  let out='';
  for(let i=0;i<n;i++){const part=cache.get(key+'#'+i);if(part==null)return null;out+=part;}
  return out;
}
/** Cache-aside-Variante von readSnapshot_ fuer read-only Endpunkte. Schreibpfade lesen weiter readSnapshot_ (frisch). */
function readSnapshotCached_(ss){
  const p=PropertiesService.getScriptProperties(),stamp=String(p.getProperty('V8_SNAP_STAMP')||'0');
  const cache=CacheService.getScriptCache(),key='snapv8_'+ss.getId()+'_'+stamp;
  const hit=cacheGetChunked_(cache,key);
  if(hit!=null){
    try{
      const o=JSON.parse(hit);
      if(o&&Array.isArray(o.plan)&&Array.isArray(o.sets)&&Array.isArray(o.sessions))
        return {plan:o.plan,sets:o.sets,sessions:o.sessions,idx:setIndex_(o.sets)};
    }catch(e){}
  }
  const snap=readSnapshot_(ss);
  try{cachePutChunked_(cache,key,JSON.stringify({plan:snap.plan,sets:snap.sets,sessions:snap.sessions}),SNAP_CACHE_TTL_V8);}
  catch(e){try{Logger.log('V8.1 snapshot cache put fehlgeschlagen: '+e);}catch(e2){}}
  return snap;
}

/** Ein Lesevorgang je Aufruf: Plan, Saetze, Sessions und Index. Nach Schreibzugriffen neu erzeugen. */
function readSnapshot_(ss) {
  const plan=readObjects_(ss,'Trainingsplan_Coach'),sets=readObjects_(ss,'Trainingssaetze');
  const sessions=ss.getSheetByName('Trainingssessions')?readObjects_(ss,'Trainingssessions'):[];
  return {plan:plan,sets:sets,sessions:sessions,idx:setIndex_(sets)};
}

/** H6 (V7.20.1): Kalorien ueber v5Number_ (leere Zellen sind '' und nicht null). */
function weeklyReport_(daily,sets,goals,startDate,maxWeeks) {
  const dailyByWeek=groupRows_(daily,r=>weekForDate_(r.Datum,startDate));
  const setsByWeek=groupRows_(sets.filter(r=>v5Bool_(r.Aktiv)),r=>Number(r.Woche));
  const gm={};goals.forEach(function(g){gm[Number(g.Woche)]=g;});const out=[];let prev=null;
  for(let w=1;w<=maxWeeks;w++){const from=addDays_(startDate,(w-1)*7),to=addDays_(from,6);const d=(dailyByWeek.get(w)||[]),s=(setsByWeek.get(w)||[]),g=gm[w]||{};const weight=mean_(d.map(function(x){return x.Gewicht_kg;})),cal=mean_(d.map(function(x){return wellnessCal_(x);}));const volume=sum_(s.map(function(x){const stored=v5Number_(x.Volumen_kg),kg=v5Number_(x.Gewicht_kg),rp=v5Number_(x.Wiederholungen);return stored!=null?stored:(kg!=null&&rp!=null?kg*rp:null);}));const flags=d.concat(s).map(function(x){return String(x.Qualitaetsflags||'');}).filter(Boolean);out.push({Woche:w,Von:from,Bis:to,Checkins:new Set(d.map(function(x){return v5Iso_(x.Datum);})).size,Gewicht_IST_kg:v5Round_(weight,2),Gewicht_Delta_kg:weight!=null&&prev!=null?v5Round_(weight-prev,2):null,Kalorien_IST:v5Round_(cal,0),Protein_IST_g:v5Round_(mean_(d.map(function(x){return x.Protein_g;})),1),Kohlenhydrate_IST_g:v5Round_(mean_(d.map(function(x){return x.Kohlenhydrate_g;})),1),Fett_IST_g:v5Round_(mean_(d.map(function(x){return x.Fett_g;})),1),Ballaststoffe_IST_g:v5Round_(mean_(d.map(function(x){return x.Ballaststoffe_g;})),1),Feedings_IST:v5Round_(mean_(d.map(function(x){return x.Protein_Feedings;})),1),Saettigung_IST:v5Round_(mean_(d.map(function(x){return x.Saettigung;})),1),Schritte_IST:v5Round_(mean_(d.map(function(x){return x.Schritte;})),0),Schlaf_IST_h:v5Round_(mean_(d.map(function(x){return x.Schlaf_h;})),1),Cardio_IST_min:v5Round_(sum_(d.map(function(x){return x.Cardio_min;})),0),Trainingssaetze_IST:s.length,Trainingsvolumen_kg:v5Round_(volume,1),Gewichtstage:d.filter(function(x){return v5Number_(x.Gewicht_kg)!=null;}).length,Makrotage:d.filter(function(x){return calories_(x.Protein_g,x.Kohlenhydrate_g,x.Fett_g)!=null;}).length,Datenqualitaet:[...new Set(flags)].join(' | ').slice(0,45000),Gewicht_SOLL_kg:v5Number_(g.Gewicht_SOLL_kg),Kalorien_SOLL:v5Number_(g.Kalorien_SOLL),Protein_SOLL_g:v5Number_(g.Protein_SOLL_g),Kohlenhydrate_SOLL_g:v5Number_(g.Kohlenhydrate_SOLL_g),Fett_SOLL_g:v5Number_(g.Fett_SOLL_g),Ballaststoffe_SOLL_g:v5Number_(g.Ballaststoffe_SOLL_g),Feedings_SOLL:v5Number_(g.Feedings_SOLL),Saettigung_SOLL:v5Number_(g.Saettigung_SOLL),Schritte_SOLL:v5Number_(g.Schritte_SOLL),Cardio_SOLL_min:v5Number_(g.Cardio_SOLL_min)});if(weight!=null)prev=weight;}
  return out;
}

/** M2 (V7.20.1): Startdatum einmalig lesen statt je Tageszeile. */
function buildDatentracker_(ss,daily,weekly,status,planIn) {
  const startDate=getConfig_(ss,'Startdatum');
  const sh=requireSheet_(ss,'Datentracker');resetSheet_(sh,140,16);const week=activeWeek_(ss,planIn||readObjects_(ss,'Trainingsplan_Coach')),cur=weekly.find(function(x){return Number(x.Woche)===week;})||{},cs=status.filter(function(x){return Number(x.Woche)===week;}),done=[...new Set(cs.map(function(x){return x.Einheit;}))].filter(function(u){const r=cs.filter(function(x){return x.Einheit===u;});return r.length&&r.every(function(x){return x.Status_Uebung==='ABGESCHLOSSEN';});}).length;
  sh.getRange('A1').setValue('Datentracker | Coach').setFontSize(18).setFontWeight('bold').setFontColor(V5.COLORS.navy);sh.getRange('A2').setValue('Aktualisiert: '+Utilities.formatDate(new Date(),V5.TZ,'dd.MM.yyyy HH:mm')+' · Woche '+week).setFontColor('#666666');
  const h=['Kennzahl','SOLL','IST','Abweichung','Einheit','Datenbasis','Status'];sh.getRange(4,1,1,h.length).setValues([h]);styleHeader_(sh.getRange(4,1,1,h.length));function diff(a,t){a=v5Number_(a);t=v5Number_(t);return a==null||t==null?null:v5Round_(a-t,2);}function st(a,t,tol){a=v5Number_(a);t=v5Number_(t);if(a==null)return'FEHLT';if(t==null)return'INFO';return Math.abs(a-t)<=tol?'OK':'PRUEFEN';}
  const rows=[['Gewicht',cur.Gewicht_SOLL_kg,cur.Gewicht_IST_kg,diff(cur.Gewicht_IST_kg,cur.Gewicht_SOLL_kg),'kg',(cur.Gewichtstage||0)+' Messtage',st(cur.Gewicht_IST_kg,cur.Gewicht_SOLL_kg,.5)],['Kalorien',cur.Kalorien_SOLL,cur.Kalorien_IST,diff(cur.Kalorien_IST,cur.Kalorien_SOLL),'kcal/Tag',(cur.Makrotage||0)+' Makrotage',st(cur.Kalorien_IST,cur.Kalorien_SOLL,150)],['Protein',cur.Protein_SOLL_g,cur.Protein_IST_g,diff(cur.Protein_IST_g,cur.Protein_SOLL_g),'g/Tag',(cur.Makrotage||0)+' Makrotage',st(cur.Protein_IST_g,cur.Protein_SOLL_g,10)],['Kohlenhydrate',cur.Kohlenhydrate_SOLL_g,cur.Kohlenhydrate_IST_g,diff(cur.Kohlenhydrate_IST_g,cur.Kohlenhydrate_SOLL_g),'g/Tag',(cur.Makrotage||0)+' Makrotage',st(cur.Kohlenhydrate_IST_g,cur.Kohlenhydrate_SOLL_g,25)],['Fett',cur.Fett_SOLL_g,cur.Fett_IST_g,diff(cur.Fett_IST_g,cur.Fett_SOLL_g),'g/Tag',(cur.Makrotage||0)+' Makrotage',st(cur.Fett_IST_g,cur.Fett_SOLL_g,10)],['Schritte',cur.Schritte_SOLL,cur.Schritte_IST,diff(cur.Schritte_IST,cur.Schritte_SOLL),'pro Tag',cur.Checkins+' Check-ins',st(cur.Schritte_IST,cur.Schritte_SOLL,1500)],['Schlaf','',cur.Schlaf_IST_h,'','h/Tag',cur.Checkins+' Check-ins',cur.Schlaf_IST_h==null?'FEHLT':'INFO'],['Cardio',cur.Cardio_SOLL_min,cur.Cardio_IST_min,diff(cur.Cardio_IST_min,cur.Cardio_SOLL_min),'min/Woche',cur.Checkins+' Check-ins',st(cur.Cardio_IST_min,cur.Cardio_SOLL_min,15)],['Check-ins',7,cur.Checkins,(cur.Checkins||0)-7,'Tage','Kalenderwoche',(cur.Checkins||0)>=5?'OK':'PRUEFEN'],['Trainingsplaene',4,done,done-4,'Einheiten','A-D',done===4?'OK':'OFFEN'],['Trainingsvolumen','',cur.Trainingsvolumen_kg,'','kg',cur.Trainingssaetze_IST+' Sätze',cur.Trainingsvolumen_kg==null?'FEHLT':'INFO']];sh.getRange(5,1,rows.length,h.length).setValues(rows.map(function(r){return r.map(blank_);}));sh.getRange(5,2,rows.length,3).setNumberFormat('0.0');rows.forEach(function(r,i){sh.getRange(5+i,7).setBackground(r[6]==='OK'?V5.COLORS.green:(r[6]==='INFO'||r[6]==='OFFEN'?V5.COLORS.orange:V5.COLORS.red)).setFontWeight('bold');});
  const dh=['Datum','Woche','Gewicht kg','Kalorien kcal','Protein g','Kohlenhydrate g','Fett g','Ballaststoffe g','Feedings','Saettigung','Schritte','Schlaf h','Cardio min','Einheit','Energie','Qualitaet'],sr=22;sh.getRange(sr,1,1,dh.length).setValues([dh]);styleHeader_(sh.getRange(sr,1,1,dh.length));const dr=daily.slice().sort(function(a,b){return v5Date_(b.Datum)-v5Date_(a.Datum);}).map(function(d){return [v5Date_(d.Datum),weekForDate_(d.Datum,startDate),d.Gewicht_kg,d.Kalorien_kcal,d.Protein_g,d.Kohlenhydrate_g,d.Fett_g,d.Ballaststoffe_g,d.Protein_Feedings,d.Saettigung,d.Schritte,d.Schlaf_h,d.Cardio_min,d.Einheit,d.Energie,d.Qualitaetsflags].map(blank_);});if(dr.length)sh.getRange(sr+1,1,dr.length,dh.length).setValues(dr);sh.getRange(sr+1,1,Math.max(1,dr.length),1).setNumberFormat('dd.MM.yyyy');sh.getRange(sr+1,3,Math.max(1,dr.length),1).setNumberFormat('0.00');sh.getRange(sr+1,4,Math.max(1,dr.length),1).setNumberFormat('0');sh.getRange(sr+1,5,Math.max(1,dr.length),6).setNumberFormat('0.0');sh.getRange(sr+1,11,Math.max(1,dr.length),1).setNumberFormat('0');sh.getRange(sr+1,12,Math.max(1,dr.length),2).setNumberFormat('0.0');sh.setFrozenRows(sr);sh.setColumnWidths(1,dh.length,105);sh.setColumnWidth(16,260);if(dr.length)sh.getRange(sr,1,dr.length+1,dh.length).createFilter();
}

function buildVisuals_(ss,weekly,dailyIn) {
  const daily=dailyIn||readObjects_(ss,'Tagesdaten');
  const data=requireSheet_(ss,'ChartData'),sh=requireSheet_(ss,'Datenvisualisierung');
  if(data.isSheetHidden())data.showSheet();
  resetSheet_(data,Math.max(80,daily.length+5,weekly.length+5),110);resetSheet_(sh,250,18);
  sh.getRange('A1').setValue('Datenvisualisierung | Coach').setFontSize(18).setFontWeight('bold').setFontColor(V5.COLORS.navy);
  sh.getRange('A2').setValue('Diagramme zeigen nur tatsächlich erfasste Zeiträume. Gewichte: 0,00 kg.').setFontColor('#666666');
  const originals=[
    ['Gewichtsveränderung pro Woche','Gewicht_Delta_kg',null,Charts.ChartType.COLUMN,'kg','0.00'],
    ['Schritte im Wochenschnitt','Schritte_IST','Schritte_SOLL',Charts.ChartType.COLUMN,'Schritte','0'],
    ['Kalorienaufnahme','Kalorien_IST','Kalorien_SOLL',Charts.ChartType.LINE,'kcal','0'],
    ['Proteinaufnahme','Protein_IST_g','Protein_SOLL_g',Charts.ChartType.LINE,'g','0.0'],
    ['Kohlenhydrataufnahme','Kohlenhydrate_IST_g','Kohlenhydrate_SOLL_g',Charts.ChartType.LINE,'g','0.0'],
    ['Fettaufnahme','Fett_IST_g','Fett_SOLL_g',Charts.ChartType.LINE,'g','0.0'],
    ['Protein-Feedings','Feedings_IST','Feedings_SOLL',Charts.ChartType.COLUMN,'Anzahl','0.0'],
    ['Sättigung im Wochenschnitt','Saettigung_IST','Saettigung_SOLL',Charts.ChartType.COLUMN,'Skala','0.0'],
    ['Körpergewicht','Gewicht_IST_kg','Gewicht_SOLL_kg',Charts.ChartType.LINE,'kg','0.00'],
    ['Schlaf im Wochenschnitt','Schlaf_IST_h',null,Charts.ChartType.LINE,'h','0.0'],
    ['Trainingsvolumen','Trainingsvolumen_kg',null,Charts.ChartType.COLUMN,'kg','0.0'],
    ['Ballaststoffe','Ballaststoffe_IST_g','Ballaststoffe_SOLL_g',Charts.ChartType.LINE,'g','0.0'],
    ['Cardio','Cardio_IST_min','Cardio_SOLL_min',Charts.ChartType.COLUMN,'Min.','0']
  ];
  let col=1,chartNumber=0;
  originals.forEach(function(spec){
    const observed=weekly.map(function(r){return {week:r.Woche,actual:v5Number_(r[spec[1]]),target:spec[2]?v5Number_(r[spec[2]]):null};})
      .filter(function(x){return x.actual!==null && isFinite(x.actual) && x.week;});
    if(!observed.length)return;
    const n=spec[2]?3:2;
    data.getRange(1,col,1,n).setValues([n===3?['Woche','IST','SOLL']:['Woche','IST']]);
    const rows=observed.map(function(x){return n===3?['W'+x.week,x.actual,blank_(x.target)]:['W'+x.week,x.actual];});
    data.getRange(2,col,rows.length,n).setValues(rows);
    data.getRange(2,col+1,rows.length,n-1).setNumberFormat(spec[5]);
    const range=data.getRange(1,col,rows.length+1,n);
    const builder=sh.newChart().setChartType(spec[3]).addRange(range).setNumHeaders(1)
      .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
      .setPosition(4+Math.floor(chartNumber/2)*18,1+(chartNumber%2)*8,0,0)
      .setOption('title',spec[0]).setOption('legend',{position:spec[2]?'bottom':'none'})
      .setOption('width',590).setOption('height',300);
    if(spec[5]==='0.00')builder.setOption('vAxis',{format:'0.00'});
    sh.insertChart(builder.build());
    col+=n+1;chartNumber++;
  });
  const extras=[['Gewicht täglich','Gewicht_kg','kg','0.00'],['Kalorien täglich','Kalorien_kcal','kcal','0'],['Protein täglich','Protein_g','g','0.0'],['Kohlenhydrate täglich','Kohlenhydrate_g','g','0.0'],['Fett täglich','Fett_g','g','0.0'],['Schritte täglich','Schritte','Schritte','0'],['Schlaf täglich','Schlaf_h','h','0.0'],['Ballaststoffe täglich','Ballaststoffe_g','g','0.0'],['Protein-Feedings täglich','Protein_Feedings','Anzahl','0.0'],['Sättigung täglich','Saettigung','Skala','0.0'],['Cardio täglich','Cardio_min','Min.','0']];
  extras.forEach(function(spec){
    const observed=daily.map(function(r){return {date:v5Date_(r.Datum),value:spec[1]==='Kalorien_kcal'?(v5Number_(r.Kalorien_kcal)!=null?v5Number_(r.Kalorien_kcal):calories_(r.Protein_g,r.Kohlenhydrate_g,r.Fett_g)):v5Number_(r[spec[1]])};})
      .filter(function(x){return x.date && x.value!==null && isFinite(x.value);}).sort(function(a,b){return a.date-b.date;});
    if(!observed.length)return;
    data.getRange(1,col,1,2).setValues([['Datum','IST']]);
    data.getRange(2,col,observed.length,2).setValues(observed.map(function(x){return [x.date,x.value];}));
    data.getRange(2,col,observed.length,1).setNumberFormat('dd.MM.yyyy');
    data.getRange(2,col+1,observed.length,1).setNumberFormat(spec[3]);
    const builder=sh.newChart().setChartType(Charts.ChartType.LINE).addRange(data.getRange(1,col,observed.length+1,2)).setNumHeaders(1)
      .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
      .setPosition(4+Math.floor(chartNumber/2)*18,1+(chartNumber%2)*8,0,0)
      .setOption('title',spec[0]).setOption('legend',{position:'none'}).setOption('width',590).setOption('height',300);
    if(spec[3]==='0.00')builder.setOption('vAxis',{format:'0.00'});
    sh.insertChart(builder.build());col+=3;chartNumber++;
  });
  data.hideSheet();
}

function buildStart_(ss) { UPDATE_START_LINKS_INTERNAL_(ss); }

function UPDATE_START_LINKS_V70() {
  return withLock_(function(){
    const ss=installedSpreadsheet_();
    return UPDATE_START_LINKS_INTERNAL_(ss);
  });
}

/** V8.1: gemeinsame Link-Helfer (Start-Tab + Burger-Menue der Web-App). */
function webAppBase_(ss){
  /* V8.1 Fix: Die vom Deployment TATSaeCHLICH bediente exec-URL bevorzugen (ScriptApp.getService().getUrl() — in einer Web-App immer die exec-URL der aktiven Bereitstellung, nie /dev). Erst danach Config-Konstante V5.WEBAPP_EXEC_URL, dann WebApp_URL-Config — sonst landen veraltete Links eines alten Deployments im Menue. */
  let web='';
  try{web=String(ScriptApp.getService().getUrl()||'').trim();}catch(e){web='';}
  if(!/\/macros\/s\//.test(web)||/\/dev/.test(web))web='';
  if(!web)web=String((typeof V5!=='undefined'&&V5.WEBAPP_EXEC_URL)||'').trim();
  if(!web)web=String(getConfig_(ss,'WebApp_URL')||'').trim();
  return web?web.replace(/([?&])view=[^&#]*/g,'$1').replace(/[?&]$/,''):'';
}
function webAppRoute_(base,view,tab){
  return !base?'':base+(base.indexOf('?')>=0?'&':'?')+'view='+view+(tab?'&tab='+tab:'');
}
function formPublishedUrl_(idKey){
  const id=PropertiesService.getScriptProperties().getProperty(idKey);
  if(!id)return '';
  try{return FormApp.openById(id).getPublishedUrl()||'';}catch(e){return '';}
}
function sheetGidLink_(ss,name){
  const target=ss.getSheetByName(name);
  return target?ss.getUrl()+'#gid='+target.getSheetId():'';
}
/** V8.1 Burger-Menue der Web-App: die Web-App-Funktionen wie auf dem START-Tab.
 *  Web-App-Routen als absolute URLs ueber webAppBase_ (bevorzugt exec-URL der aktiven Bereitstellung via ScriptApp.getService().getUrl()).
 *  NICHT clientseitig gegen location aufloesen: die App laeuft im googleusercontent-userCodeAppPanel-iframe,
 *  dort ist location.href die iframe-URL, nicht die exec-URL. */
function GET_APP_MENU_V8(){
  const ss=installedSpreadsheet_(),base=webAppBase_(ss);
  return [
    {label:'Training erfassen',url:base},
    {label:'Trainingshistorie (Web-App)',url:webAppRoute_(base,'history')},
    {label:'Visualisierung (Web-App)',url:webAppRoute_(base,'history','charts')},
    {label:'Coach-Verwaltung (Web-App)',url:webAppRoute_(base,'coach')},
    {label:'Tages-Check-in (Formular)',url:formPublishedUrl_('V5_DAILY_FORM_ID')},
    {label:'Trainingsfeedback (Formular)',url:formPublishedUrl_('V5_FEEDBACK_FORM_ID')},
    {label:'Körperdateneingabe / Datentracker (Sheets)',url:sheetGidLink_(ss,'Datentracker')},
    {label:'Dashboard / Datenvisualisierung (Sheets)',url:sheetGidLink_(ss,'Datenvisualisierung')},
    {label:'Einstellungen / Konfiguration (Sheets)',url:sheetGidLink_(ss,'Konfiguration')},
    {label:'Wochenreport (Sheets)',url:sheetGidLink_(ss,'Wochenreport')},
    {label:'Trainingsplan bearbeiten (Sheets)',url:sheetGidLink_(ss,'Trainingsplan_Coach')},
    {label:'Ernährungsziele (Sheets)',url:sheetGidLink_(ss,'Zielvorgaben')},
    {label:'Trainingshistorie (Sheets)',url:sheetGidLink_(ss,'Trainingshistorie')},
    {label:'Systemtest (Sheets)',url:sheetGidLink_(ss,'QA_Systemtest')}
  ];
}

function UPDATE_START_LINKS_INTERNAL_(ss) {
  const sh=requireSheet_(ss,'START');
  const base=webAppBase_(ss);
  const route=(view,tab)=>webAppRoute_(base,view,tab);
  const formLink=formPublishedUrl_;
  const sheetLink=(name)=>sheetGidLink_(ss,name);
  const links=[
    ['Training erfassen',base],
    ['Trainingshistorie (Web-App)',route('history')],
    ['Visualisierung (Web-App)',route('history','charts')],
    ['Coach-Verwaltung (Web-App)',route('coach')],
    ['Tages-Check-in (Formular)',formLink('V5_DAILY_FORM_ID')],
    ['Trainingsfeedback (Formular)',formLink('V5_FEEDBACK_FORM_ID')],
    ['Datentracker (Coach)',sheetLink('Datentracker')],
    ['Datenvisualisierung (Sheets)',sheetLink('Datenvisualisierung')],
    ['Trainingsplan bearbeiten (Sheets)',sheetLink('Trainingsplan_Coach')],
    ['Ernährungsziele (Sheets)',sheetLink('Zielvorgaben')],
    ['Wochenreport',sheetLink('Wochenreport')],
    ['Trainingshistorie (Sheets)',sheetLink('Trainingshistorie')],
    ['Systemtest',sheetLink('QA_Systemtest')]
  ];
  // Only A1:B16 is managed. Cells outside this area remain untouched.
  const title='Trainingstagebuch | Start';
  if(sh.getRange('A1').getValue()!==title)sh.getRange('A1').setValue(title);
  sh.getRange('A1').setFontSize(20).setFontWeight('bold').setFontColor(V5.COLORS.navy);
  if(sh.getRange('A3').getValue()!=='Funktion')sh.getRange('A3').setValue('Funktion');
  if(sh.getRange('B3').getValue()!=='Link')sh.getRange('B3').setValue('Link');
  sh.getRange('A3:B3').setFontWeight('bold').setBackground('#17365d').setFontColor('#ffffff');
  links.forEach(function(item,i){
    const row=i+4,cell=sh.getRange(row,2),label=sh.getRange(row,1);
    if(label.getValue()!==item[0])label.setValue(item[0]);
    if(item[1]){
      const old=cell.getRichTextValue();
      if(!old || old.getText()!=='Öffnen' || old.getLinkUrl()!==item[1]){
        cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText('Öffnen').setLinkUrl(item[1]).build());
      }
      cell.setFontColor('#1155cc').setFontWeight('bold');
    }else if(cell.getDisplayValue()!=='Noch nicht verfügbar'){
      cell.setValue('Noch nicht verfügbar').setFontWeight('normal').setFontColor('#7b8794');
    }
  });
  if(sh.getColumnWidth(1)<260)sh.setColumnWidth(1,290);
  if(sh.getColumnWidth(2)<250)sh.setColumnWidth(2,430);
  return {status:'OK',links:links.filter(x=>x[1]).length,gesamt:links.length,webAppVorhanden:!!base};
}

function buildLinks_(ss) {
  const sh=requireSheet_(ss,'Linkpruefung');
  function safeLink(spec){
    const found=resolveExistingForm_(ss,spec);
    if(!found.form)return '';
    try{return found.form.getPublishedUrl()||'';}catch(e){return '';}
  }
  const specs=formSpecs_();
  const items=[['Training Web-App',getConfig_(ss,'WebApp_URL')],
    ['Tages-Check-in',safeLink(specs[0])],['Trainingsfeedback',safeLink(specs[1])],['Datenbasis',ss.getUrl()]];
  writeObjects_(ss,'Linkpruefung',['Objekt','URL','Status'],items.map(function(x){return {Objekt:x[0],URL:x[1],Status:x[1]?'PASS':'OFFEN'};}),[]);
}

function createForms_(ss) { const daily=FormApp.create('Trainingstagebuch | Tages-Check-in',true);daily.setDescription('Mobile Erfassung. Leere optionale Felder bleiben leer.').setConfirmationMessage('Check-in gespeichert.');daily.addDateItem().setTitle('Datum').setRequired(true);addNumber_(daily,'Gewicht (kg)',30,300,false);daily.addTextItem().setTitle('Uhrzeit der Einwaage (HH:MM)').setRequired(false).setValidation(FormApp.createTextValidation().setHelpText('Format HH:MM').requireTextMatchesPattern('^([01]?[0-9]|2[0-3]):[0-5][0-9]$').build());addNumber_(daily,'Protein (g)',0,500,false);addNumber_(daily,'Kohlenhydrate (g)',0,1000,false);addNumber_(daily,'Fett (g)',0,500,false);addNumber_(daily,'Ballaststoffe (g)',0,200,false);addNumber_(daily,'Protein-Feedings',0,10,false);daily.addScaleItem().setTitle('Sättigung (1-5)').setBounds(1,5).setLabels('niedrig','hoch').setRequired(false);addNumber_(daily,'Schritte',0,100000,false);addNumber_(daily,'Schlaf (Stunden)',0,24,false);daily.addMultipleChoiceItem().setTitle('Energie').setChoiceValues(['1 - sehr niedrig','2 - niedrig','3 - normal','4 - gut','5 - sehr gut']).setRequired(false);addNumber_(daily,'Cardio (Minuten)',0,600,false);daily.addTextItem().setTitle('Cardio-Art').setRequired(false);daily.addListItem().setTitle('Trainingseinheit').setChoiceValues(['Kein Training']).setRequired(false);daily.addParagraphTextItem().setTitle('Notizen').setRequired(false);addNumber_(daily,'Kalorien (kcal)',0,15000,false);DAILY_MEASURE_FORM_V711.forEach(function(f){addNumber_(daily,f.title,f.min,f.max,false);});
  const feedback=FormApp.create('Trainingstagebuch | Trainingsfeedback',true);feedback.setDescription('Kurzes Feedback nach einer Einheit.').setConfirmationMessage('Feedback gespeichert.');feedback.addDateItem().setTitle('Datum').setRequired(true);feedback.addListItem().setTitle('Einheit').setChoiceValues(['Bitte zuerst Trainingsplan anlegen']).setRequired(false);addNumber_(feedback,'Schlaf (Stunden)',0,24,false);feedback.addScaleItem().setTitle('Stress (1-5)').setBounds(1,5).setLabels('niedrig','hoch').setRequired(false);feedback.addScaleItem().setTitle('Trainingslust (1-5)').setBounds(1,5).setLabels('niedrig','hoch').setRequired(false);addNumber_(feedback,'Session RIR',0,10,false);feedback.addMultipleChoiceItem().setTitle('Regeneration (-2 bis 2)').setChoiceValues(['-2','-1','0','1','2']).setRequired(false);feedback.addParagraphTextItem().setTitle('Bewertung / Notizen').setRequired(false);
  const props=PropertiesService.getScriptProperties();props.setProperties({V5_DAILY_FORM_ID:daily.getId(),V5_FEEDBACK_FORM_ID:feedback.getId()},false);setConfig_(ss,'Daily_Form_ID',daily.getId());setConfig_(ss,'Feedback_Form_ID',feedback.getId()); }

function addNumber_(form,title,min,max,required) { const v=FormApp.createTextValidation().setHelpText('Zahl zwischen '+min+' und '+max).requireNumberBetween(min,max).build();form.addTextItem().setTitle(title).setRequired(!!required).setValidation(v); }

function createTriggers_() { removeManagedTriggers_();const p=PropertiesService.getScriptProperties();ScriptApp.newTrigger('handleDailySubmitV5').forForm(FormApp.openById(p.getProperty('V5_DAILY_FORM_ID'))).onFormSubmit().create();ScriptApp.newTrigger('handleFeedbackSubmitV5').forForm(FormApp.openById(p.getProperty('V5_FEEDBACK_FORM_ID'))).onFormSubmit().create(); }

function removeManagedTriggers_() { ScriptApp.getProjectTriggers().forEach(function(t){if(['handleDailySubmitV5','handleFeedbackSubmitV5'].indexOf(t.getHandlerFunction())>=0)ScriptApp.deleteTrigger(t);}); }

/** M14 (V7.20.1): vorhandenen Schutz wiederverwenden statt bei jedem Aufruf einen neuen anzulegen. */
function hideSystem_(ss) {
  V5.SYSTEM_SHEETS.forEach(function(n){
    const s=ss.getSheetByName(n);if(!s)return;
    const has=s.getProtections(SpreadsheetApp.ProtectionType.SHEET).some(function(x){return x.getDescription()==='Systemtab';});
    if(!has)s.protect().setDescription('Systemtab').setWarningOnly(true);
    s.hideSheet();
  });
}

function formatTables_(ss,full) { ['Tagesdaten','Trainingsplan_Coach','Trainingssaetze','Zielvorgaben','Trainingsfeedback','Datenqualitaet','Wochenreport','Trainingsstatus'].forEach(function(n){const sh=ss.getSheetByName(n);if(!sh)return;styleHeader_(sh.getRange(1,1,1,sh.getLastColumn()));sh.setFrozenRows(1);if(sh.getLastRow()>1&&!sh.getFilter())sh.getRange(1,1,sh.getLastRow(),sh.getLastColumn()).createFilter();if(full)sh.autoResizeColumns(1,Math.min(20,sh.getLastColumn()));});const d=requireSheet_(ss,'Tagesdaten');d.getRange(2,2,Math.max(1,d.getLastRow()-1),1).setNumberFormat('dd.MM.yyyy');const fb=requireSheet_(ss,'Trainingsfeedback');fb.getRange(2,1,Math.max(1,fb.getLastRow()-1),1).setNumberFormat('dd.MM.yyyy');const s=requireSheet_(ss,'Trainingssaetze');s.getRange(2,2,Math.max(1,s.getLastRow()-1),1).setNumberFormat('dd.MM.yyyy HH:mm');const history=ss.getSheetByName('Trainingshistorie');if(history&&history.getLastRow()>1)history.getRange(2,1,history.getLastRow()-1,1).setNumberFormat('0');const w=requireSheet_(ss,'Wochenreport');w.getRange(2,2,Math.max(1,w.getLastRow()-1),2).setNumberFormat('dd.MM.yyyy');w.getRange(2,5,Math.max(1,w.getLastRow()-1),2).setNumberFormat('0.00');w.getRange(2,7,Math.max(1,w.getLastRow()-1),1).setNumberFormat('0');w.getRange(2,8,Math.max(1,w.getLastRow()-1),8).setNumberFormat('0.0');w.getRange(2,14,Math.max(1,w.getLastRow()-1),1).setNumberFormat('0');w.getRange(2,18,Math.max(1,w.getLastRow()-1),1).setNumberFormat('0.0'); }

/** H4: Schreibpfad bereinigt Freitextfelder. */
function upsert_(ss,name,key,keyValue,obj) { const sh=requireSheet_(ss,name),h=headers_(sh),map=headerMap_(h),rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,h.length).getValues():[],idx=rows.findIndex(function(r){return String(r[map[key]])===String(keyValue);}),row=idx>=0?rows[idx].slice():Array(h.length).fill('');h.forEach(function(k,i){if(Object.prototype.hasOwnProperty.call(obj,k)&&obj[k]!=null)row[i]=cell_(k,obj[k]);});sh.getRange(idx>=0?idx+2:sh.getLastRow()+1,1,1,h.length).setValues([row]); }

function formMap_(e) { if(!e||!e.response)throw new Error('Formular-Ereignis fehlt.');const o={};e.response.getItemResponses().forEach(function(x){o[x.getItem().getTitle()]=x.getResponse();});return o; }

function writeObjects_(ss,name,headers,objects,dateFields) { const sh=requireSheet_(ss,name);resetSheet_(sh,Math.max(100,objects.length+5),Math.max(10,headers.length));sh.getRange(1,1,1,headers.length).setValues([headers]);const rows=objects.map(function(o){return headers.map(function(h){let v=o[h];if(dateFields.indexOf(h)>=0&&v)v=v5Date_(v);return blank_(v);});});if(rows.length)sh.getRange(2,1,rows.length,headers.length).setValues(rows); }

function appendObjects_(ss,name,objects) { if(!objects.length)return;const sh=requireSheet_(ss,name),h=headers_(sh),rows=objects.map(function(o){return h.map(function(k){return cell_(k,blank_(o[k]));});});sh.getRange(sh.getLastRow()+1,1,rows.length,h.length).setValues(rows); }

/** H1 (V7.20.1): withRow=true liefert __row (Sheet-Zeilennummer). Leerzeilen werden
 * weiterhin uebersprungen, die Zeilennummer bleibt aber korrekt. */
function readObjects_(ss,name,withRow) {
  const sh=requireSheet_(ss,name),h=headers_(sh);
  if(sh.getLastRow()<2)return[];
  const out=[];
  sh.getRange(2,1,sh.getLastRow()-1,h.length).getValues().forEach(function(r,i){
    if(!r.some(function(v){return v!=='';}))return;
    const o={};h.forEach(function(k,j){o[k]=r[j];});
    if(withRow)o.__row=i+2;
    out.push(o);
  });
  return out;
}

function headers_(sh) { return sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String); }

function headerMap_(h) { const m={};h.forEach(function(x,i){m[x]=i;});return m; }

function requireSheet_(ss,n) { const sh=ss.getSheetByName(n);if(!sh)throw new Error('Tab fehlt: '+n);return sh; }

function resetSheet_(sh,rows,cols) { if(sh.getFilter())sh.getFilter().remove();sh.getCharts().forEach(function(c){sh.removeChart(c);});sh.clear();sh.clearConditionalFormatRules();if(sh.getMaxRows()<rows)sh.insertRowsAfter(sh.getMaxRows(),rows-sh.getMaxRows());if(sh.getMaxColumns()<cols)sh.insertColumnsAfter(sh.getMaxColumns(),cols-sh.getMaxColumns());sh.setHiddenGridlines(true); }

function styleHeader_(r) { r.setBackground(V5.COLORS.navy).setFontColor(V5.COLORS.white).setFontWeight('bold').setHorizontalAlignment('center'); }

function blank_(v) { return v==null?'':v; }

function setConfig_(ss,key,value) {
  const config=loadConfig_(ss),k=String(key),row=config.rows.get(k);
  if(row)config.sheet.getRange(row,2).setValue(value);
  else{const next=config.sheet.getLastRow()+1;config.sheet.getRange(next,1,1,3).setValues([[key,value,'']]);config.rows.set(k,next);}
  config.values.set(k,value);
}

function getConfig_(ss,key) {
  const config=loadConfig_(ss);return config.values.has(String(key))?config.values.get(String(key)):'';
}

function activeWeek_(ss,plan) { let w=v5Number_(getConfig_(ss,'Aktive_Woche_Override'));if(w==null)w=weekForDate_(new Date(),getConfig_(ss,'Startdatum'));const max=Math.max(1,...plan.map(function(p){return Number(p.Woche)||0;}));return Math.max(1,Math.min(max,Math.floor(w||1))); }

function installedSpreadsheet_() {
  const p=PropertiesService.getScriptProperties();
  // Fallback auf die in Config.js hinterlegte Datei-ID; Installation wird bei Bedarf automatisch registriert.
  const id=p.getProperty('V5_SPREADSHEET_ID')||V5.SPREADSHEET_ID||'';
  if(!id)throw new Error('Keine Installation vorhanden. Menü Wartung → „Datei-IDs & Installation eintragen“ (SETUP_FILE_IDS_V729) ausführen.');
  if(!p.getProperty('V5_INSTALLATION_ID'))p.setProperty('V5_INSTALLATION_ID',Utilities.getUuid());
  if(!p.getProperty('V5_VERSION'))p.setProperty('V5_VERSION',V5.VERSION);
  return SpreadsheetApp.openById(id);
}

/** Trägt die Datei-IDs der neuen Dateien (24.11.2026) als Skript-Properties ein.
 * Idempotent: bestehende Werte werden nur auf Aufforderung überschrieben. */
function SETUP_FILE_IDS_V729(){
  requireMenuContext_();
  const ui=SpreadsheetApp.getUi(),p=PropertiesService.getScriptProperties();
  const before={spreadsheet:p.getProperty('V5_SPREADSHEET_ID')||'',installation:!!p.getProperty('V5_INSTALLATION_ID'),trainer:trainerFileId_(p)||''};
  p.setProperty('V5_SPREADSHEET_ID',V5.SPREADSHEET_ID);
  if(!p.getProperty('V5_INSTALLATION_ID'))p.setProperty('V5_INSTALLATION_ID',Utilities.getUuid());
  p.setProperty('V5_VERSION',V5.VERSION);
  p.setProperty(ORIGINAL_SYNC_V77.PROP,ORIGINAL_SYNC_V77.TARGET_ID);
  const after={spreadsheet:p.getProperty('V5_SPREADSHEET_ID'),installation:p.getProperty('V5_INSTALLATION_ID'),trainer:trainerFileId_(p)};
  logRuntime_('INFO','SETUP_FILE_IDS',{before:before,after:after});
  ui.alert('Datei-IDs eingetragen',
    'Stagebuch (V5_SPREADSHEET_ID): '+after.spreadsheet+'\n'+
    'Trainerdatei (ORIGINAL_SYNC_V77_TARGET_ID): '+after.trainer+'\n'+
    'V5_INSTALLATION_ID: '+(before.installation?'bestehend':'neu')+'\n'+
    'Weiter: Formulare verbinden (CONNECT_DAILY_FORM_V7121 / CONNECT_FEEDBACK_FORM_V7121), Plan importieren, Web-App bereitstellen + WebApp_URL registrieren.', ui.ButtonSet.OK);
  return {before:before,after:after};
}

/** Short lock ONLY for source mutations, not for analytics or coach-file replication. */
function withLock_(fn) {
  if(RUNTIME__.lockDepth>0)return fn();
  const lock=LockService.getScriptLock(),at=Date.now();
  if(!lock.tryLock(8000))throw new Error('Das Trainingstagebuch ist kurzzeitig belegt. Bitte nach einigen Sekunden erneut versuchen.');
  RUNTIME__.lockDepth++;
  logRuntime_('INFO','LOCK_ACQUIRED',{waitMs:Date.now()-at});
  try{return fn();}finally{RUNTIME__.lockDepth--;if(RUNTIME__.lockDepth===0)bumpSnapshotCache_();lock.releaseLock();} // V8.1: Snapshot-Cache nach Schreib-Lock ungueltig
}

/** V7.22: Properties mutations require a lock; nested calls reuse the outer lock. */
function withPropsLock_(fn) {
  if(RUNTIME__.lockDepth>0)return fn();
  const lock=LockService.getScriptLock();
  let got=false;
  for(let i=0;i<3&&!got;i++){
    got=lock.tryLock(1500);
    if(!got&&i<2)Utilities.sleep(100+Math.floor(Math.random()*150));
  }
  if(!got){logRuntime_('WARN','PROPERTIES_LOCK_TIMEOUT',{});throw new Error('PROPERTIES_BUSY: Bitte erneut versuchen. Es wurde kein ungesperrter Schreibzugriff ausgefuehrt.');}
  RUNTIME__.lockDepth++;
  try{return fn();}finally{RUNTIME__.lockDepth--;lock.releaseLock();}
}

/** A durable maintenance lease. The global Apps Script lock is held only while
 * claiming/releasing a token, never during multi-sheet and multi-file I/O.
 * A stale token expires after 35 minutes. DO NOT clear an active lease manually. */
function acquireMaintenanceLease_(kind){
  const guard=LockService.getScriptLock();
  if(!guard.tryLock(5000))return null;
  try{
    const props=PropertiesService.getScriptProperties();
    const key='V718_MAINTENANCE_LEASE',raw=props.getProperty(key);
    if(raw){
      let held=null;try{held=JSON.parse(raw);}catch(_error){}
      if(held&&Number.isFinite(Number(held.at))&&Date.now()-Number(held.at)<35*60*1000)return null;
      Logger.log('V7.18: Abgelaufene Wartungsreservierung erkannt: '+String(held&&held.kind||'unbekannt'));
    }
    const token=Utilities.getUuid();
    props.setProperty(key,JSON.stringify({token:token,kind:String(kind),at:Date.now()}));
    return token;
  }finally{guard.releaseLock();}
}
/** V7.22: Release only under lock; on timeout leave lease to expire. */
function releaseMaintenanceLease_(token){
  if(!token)return;
  const guard=LockService.getScriptLock();
  let locked=false;
  for(let i=0;i<3&&!locked;i++){try{locked=guard.tryLock(5000);}catch(e){locked=false;}}
  if(!locked){logRuntime_('WARN','LEASE_RELEASE_DEFERRED',{});return;}
  try{
    const props=PropertiesService.getScriptProperties(),key='V718_MAINTENANCE_LEASE';
    const raw=props.getProperty(key);let held=null;
    try{held=raw?JSON.parse(raw):null;}catch(_error){}
    if(held&&held.token===token)props.deleteProperty(key);
  }catch(e){Logger.log('Wartungsreservierung konnte nicht freigegeben werden: '+String(e));}
  finally{if(locked){try{guard.releaseLock();}catch(e){}}}
}
/** Nur Metadaten des Wartungs-Lease (Kind, Alter, Restlaufzeit) — keine Secrets. */
function maintenanceLeaseStatus_(){
  const raw=PropertiesService.getScriptProperties().getProperty('V718_MAINTENANCE_LEASE');
  if(!raw)return {held:false};
  let held=null;try{held=JSON.parse(raw);}catch(_e){return {held:true,invalid:true};}
  const at=Number(held&&held.at);
  const ageMin=Number.isFinite(at)?Math.max(0,Math.round((Date.now()-at)/60000)):null;
  return {held:true,kind:String(held&&held.kind||'?'),ageMin:ageMin,
    expiresInMin:Number.isFinite(at)?Math.max(0,35-ageMin):null};
}
/** Lesbarer Hinweis, wer die Wartungssperre haelt (oder dass nur der Lock busy war). */
function maintenanceLeaseInfoText_(){
  const st=maintenanceLeaseStatus_();
  if(!st.held)return 'der Script-Lock war 5 s nicht verfuegbar (kurzzeitig — bitte erneut versuchen)';
  if(st.invalid)return 'ein ungueltiger Lease-Eintrag ist hinterlegt (laeuft nach 35 min automatisch ab)';
  return 'gehalten von '+st.kind+' (seit '+(st.ageMin==null?'?':st.ageMin)+' min'+
    (st.expiresInMin!=null?', auto-Expiry noch '+st.expiresInMin+' min':'')+')';
}

function CHECK_WARTUNG_V718(){
  const p=PropertiesService.getScriptProperties();
  const raw=p.getProperty('V718_MAINTENANCE_LEASE');
  let maintenance=null;
  try{maintenance=raw?JSON.parse(raw):null;}catch(_error){maintenance={invalid:true,raw:raw};}
  const triggers={};
  ScriptApp.getProjectTriggers().forEach(function(t){
    const handler=t.getHandlerFunction();
    triggers[handler]=(triggers[handler]||0)+1;
  });
  const trainerId=trainerFileId_(p)||'';
  const result={
    version:V5.VERSION,
    maintenance:maintenance,
    dailyFormTrigger:(triggers.handleDailySubmitV5||0)>0,
    eventSyncEnabled:p.getProperty(EVENT_SYNC_V713.enabled)==='true',
    eventEditTriggers:triggers[EVENT_SYNC_V713.edit]||0,
    queuedWorkers:triggers[EVENT_SYNC_V713.worker]||0,
    trainerConnected:!!trainerId,
    trainerTargetId:trainerId,
    originalSyncActivated:p.getProperty('SYNC_V79_ACTIVATED')==='true',
    syncDirty:p.getProperty(EVENT_SYNC_V713.syncDirty)||'',
    reportDirty:p.getProperty('V54_DIRTY_AT')||'',
    lastOriginalSync:p.getProperty('SYNC_ORIGINAL_V79_LAST')||'',
    lastReportRefresh:p.getProperty('V54_LAST_REFRESH')||'',
    lastError:p.getProperty(EVENT_SYNC_V713.error)||'',
    lastScheduleError:p.getProperty('V713_LAST_SCHEDULE_ERROR')||''
  };
  Logger.log(JSON.stringify(result));return result;
}

function v5Bool_(v) { return v===true||String(v).toLowerCase()==='true'||String(v).toLowerCase()==='wahr'||String(v)==='1'; }

function v5Number_(v) { if(v==null||v==='')return null;if(typeof v==='number')return isFinite(v)?v:null;let s=String(v).trim().replace(/\s/g,'');if(!s)return null;if(s.indexOf(',')>=0)s=s.replace(/\./g,'').replace(',','.');const n=Number(s);return isFinite(n)?n:null; }

function v5Date_(v) { if(v instanceof Date)return new Date(v.getFullYear(),v.getMonth(),v.getDate(),12);if(!v)return null;const s=String(v).trim();let m=s.match(/^(\d{4})-(\d{2})-(\d{2})/);if(m)return new Date(Number(m[1]),Number(m[2])-1,Number(m[3]),12);m=s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);if(m)return new Date(Number(m[3]),Number(m[2])-1,Number(m[1]),12);const d=new Date(v);return isNaN(d.getTime())?null:new Date(d.getFullYear(),d.getMonth(),d.getDate(),12); }

function v5Iso_(v) { const d=v5Date_(v);return d?[d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-'):''; }

function addDays_(v,n) { const d=v5Date_(v);if(!d)return null;d.setDate(d.getDate()+Number(n||0));return d; }

function weekForDate_(v,start) { const d=v5Date_(v),s=v5Date_(start);if(!d||!s)return null;const a=Date.UTC(d.getFullYear(),d.getMonth(),d.getDate()),b=Date.UTC(s.getFullYear(),s.getMonth(),s.getDate());return Math.floor((a-b)/86400000/7)+1; }

function mean_(a) { const v=a.map(v5Number_).filter(function(x){return x!=null;});return v.length?v.reduce(function(x,y){return x+y;},0)/v.length:null; }

function sum_(a) { const v=a.map(v5Number_).filter(function(x){return x!=null;});return v.length?v.reduce(function(x,y){return x+y;},0):null; }

function v5Round_(v,d) { return v==null?null:Math.round((Number(v)+Number.EPSILON)*Math.pow(10,d))/Math.pow(10,d); }

function calories_(p,c,f) { p=v5Number_(p);c=v5Number_(c);f=v5Number_(f);return p==null||c==null||f==null?null:v5Round_(p*4.1+c*4.1+f*9.3,0); }

function parseWeights_(raw,count) { const n=Math.max(1,Number(count||1));if(raw==null||String(raw).trim()==='')return Array(n).fill(null);if(typeof raw==='number')return Array(n).fill(raw);const p=String(raw).split(/[|/;]/).map(v5Number_),valid=p.filter(function(x){return x!=null;});if(!valid.length)return Array(n).fill(null);if(valid.length===1)return Array(n).fill(valid[0]);const out=[];for(let i=0;i<n;i++)out.push(p[i]!=null?p[i]:null);return out; }

function buildHistory_(ss,setsIn){
 let sh=ss.getSheetByName('Trainingshistorie');if(!sh)sh=ss.insertSheet('Trainingshistorie');
 const rows=historyData_(ss,setsIn).map(function(x){return [x.week,x.unit,x.exercise,x.exerciseId,x.position,x.set,x.weight==null?'':x.weight,x.reps==null?'':x.reps,x.rir==null?'':x.rir,x.date,x.sessionId,x.source,x.volume==null?'':x.volume,x.trend,x.trendPct==null?'':x.trendPct];});
 if(sh.getFilter())sh.getFilter().remove();sh.clear();
 sh.getRange(1,1,1,HISTORY_HEADERS_V52.length).setValues([HISTORY_HEADERS_V52]);
 if(rows.length)sh.getRange(2,1,rows.length,HISTORY_HEADERS_V52.length).setValues(rows);
 sh.getRange(1,1,1,HISTORY_HEADERS_V52.length).setBackground('#17365d').setFontColor('white').setFontWeight('bold');
 if(rows.length)sh.getRange(1,1,rows.length+1,HISTORY_HEADERS_V52.length).createFilter();
 sh.setFrozenRows(1);sh.setFrozenColumns(3);sh.setColumnWidth(3,230);
 if(rows.length){sh.getRange(2,1,rows.length,1).setNumberFormat('0');sh.getRange(2,7,rows.length,1).setNumberFormat('0.0');sh.getRange(2,15,rows.length,1).setNumberFormat('0.0');}
 return {rows:rows.length};
}

/** Mark original sync + reports dirty. Enqueue only after a real data change. */
function markReportsDirty_(skipSchedule,forceSchedule){
  const p=PropertiesService.getScriptProperties();
  bumpSnapshotCache_(); // V8.1: Snapshot-Cache nach Schreibzugriff ungueltig machen
  const stamp=String(Date.now())+'-'+Utilities.getUuid();
  p.setProperties({'V54_DIRTY_AT':stamp,'V713_SYNC_DIRTY':stamp},false);
  p.deleteProperty('V713_RETRY_COUNT');
  const eventEnabled=p.getProperty(EVENT_SYNC_V713.enabled)==='true';
  if(skipSchedule!==true&&(forceSchedule===true||eventEnabled)){
    try{
      scheduleOneShotUpdate_();
      p.deleteProperty('V713_LAST_SCHEDULE_ERROR');
    }catch(error){
      p.setProperty('V713_LAST_SCHEDULE_ERROR',String(error&&error.message||error));
      Logger.log('Ereignis-Verarbeitung konnte nicht vorgemerkt werden: '+String(error));
    }
  }
}

function PROCESS_PENDING_REPORTS_V54(){
  const props=PropertiesService.getScriptProperties();
  const marker=props.getProperty('V54_DIRTY_AT');
  if(!marker)return {status:'SKIPPED',reason:'NO_NEW_DATA'};
  const lease=acquireMaintenanceLease_('REPORTS');
  if(!lease)return {status:'SKIPPED',reason:'MAINTENANCE_BUSY'};
  try{
    refreshInternal_(installedSpreadsheet_(),chartsStale_());
    if(props.getProperty('V54_DIRTY_AT')===marker)props.deleteProperty('V54_DIRTY_AT');
    props.setProperty('V54_LAST_REFRESH',new Date().toISOString());
    return {status:'REFRESHED',at:props.getProperty('V54_LAST_REFRESH')};
  }finally{releaseMaintenanceLease_(lease);}
}

function REFRESH_REPORTS_NOW_V54(){
  const lease=acquireMaintenanceLease_('MANUAL_REPORTS');
  if(!lease)throw new Error('Synchronisierung oder Berichtserstellung läuft bereits — '+maintenanceLeaseInfoText_()+'.');
  try{
    const ss=installedSpreadsheet_(),props=PropertiesService.getScriptProperties();
    const marker=props.getProperty('V54_DIRTY_AT');
    refreshInternal_(ss,true);
    if(props.getProperty('V54_DIRTY_AT')===marker)props.deleteProperty('V54_DIRTY_AT');
    props.setProperty('V54_LAST_REFRESH',new Date().toISOString());
    return {status:'REFRESHED',at:props.getProperty('V54_LAST_REFRESH')};
  }finally{releaseMaintenanceLease_(lease);}
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet=e.range.getSheet(), name=sheet.getName();
  if (name==='Trainingsplan_Coach' && e.range.getRow()>1) {
    // Fill immutable keys when the coach adds a row directly to Sheets.
    const h=headerMap_(headers_(sheet));
    const first=e.range.getRow(),last=e.range.getLastRow();
    const edited=sheet.getRange(first,1,last-first+1,sheet.getLastColumn()).getValues();
    for(let r=first;r<=last;r++){
      const data=edited[r-first];
      if(!String(data[h.Uebung]||'').trim())continue;
      if(!data[h.Plan_ID])sheet.getRange(r,h.Plan_ID+1).setValue('P-'+Utilities.getUuid());
      if(!data[h.Uebung_ID])sheet.getRange(r,h.Uebung_ID+1).setValue('E-'+Utilities.getUuid());
      if(h.Planposition_ID!==undefined&&!data[h.Planposition_ID])sheet.getRange(r,h.Planposition_ID+1).setValue('PP-'+Utilities.getUuid());
      if(data[h.Aktiv]==='')sheet.getRange(r,h.Aktiv+1).setValue(true);
    }
  }
  if (['Trainingsplan_Coach','Zielvorgaben','Trainingssaetze','Trainingssessions','Tagesdaten','Trainingsfeedback'].indexOf(name)<0)return;
  if(PropertiesService.getScriptProperties().getProperty('V713_EVENT_ENABLED')!=='true')markReportsDirty_(true);
}

function AUDIT_RUNTIME_V6() {
  const ss=installedSpreadsheet_();
  const required=['START','Datentracker','Datenvisualisierung','Wochenreport','Trainingsplan_Coach','Zielvorgaben','Tagesdaten','Trainingssaetze','Trainingssessions','Trainingsfeedback'];
  const missing=required.filter(function(n){return !ss.getSheetByName(n);});
  const plan=ss.getSheetByName('Trainingsplan_Coach');
  const allPlans=plan ? readObjects_(ss,'Trainingsplan_Coach') : [];
  const bad=allPlans.filter(function(p){return v5Bool_(p.Aktiv) && (!v5Number_(p.Saetze_SOLL)||!String(p.Wdh_SOLL||'').trim());});
  const idSet=new Set();const dup=[];
  allPlans.forEach(function(p){const id=String(p.Plan_ID||'');if(idSet.has(id))dup.push(id);idSet.add(id);});
  const triggers={};ScriptApp.getProjectTriggers().forEach(function(t){const k=t.getHandlerFunction();triggers[k]=(triggers[k]||0)+1;});
  let tzWarning='';
  try{if(Session.getScriptTimeZone()!==V5.TZ)tzWarning='Skript-Zeitzone '+Session.getScriptTimeZone()+' weicht von '+V5.TZ+' ab.';}catch(e){}
  return {version:V5.VERSION,missingSheets:missing,invalidActivePlans:bad.map(function(p){return p.Plan_ID;}),duplicatePlanIds:dup,
    sessions: ss.getSheetByName('Trainingssessions')?Math.max(0,ss.getSheetByName('Trainingssessions').getLastRow()-1):0,
    triggers:triggers, dirty:!!PropertiesService.getScriptProperties().getProperty('V54_DIRTY_AT'),
    lastRefresh:PropertiesService.getScriptProperties().getProperty('V54_LAST_REFRESH')||'',
    timezoneWarning:tzWarning,
    status:missing.length||bad.length||dup.length?'CHECK':'OK'};
}

function SETUP_NEW_PERSON_V6() {
  return withLock_(function(){
    const props=PropertiesService.getScriptProperties(),ss=SpreadsheetApp.getActiveSpreadsheet();
    if(props.getProperty('V5_INSTALLATION_ID'))throw new Error('Dieses Projekt ist bereits installiert.');
    if(ss.getSheets().some(function(s){return s.getLastRow()>1||String(s.getRange('A1').getValue()||'')!=='';}))throw new Error('Nur in einer neuen, vollständig leeren Tabelle ausführen. Für eine bereits befüllte Datei: Wartung → „Datei-IDs & Installation eintragen“ (SETUP_FILE_IDS_V729).');
    const names=V5.VISIBLE_SHEETS.concat(V5.SYSTEM_SHEETS).concat(['Trainingssessions','Trainingshistorie']);
    names.forEach(function(n){if(!ss.getSheetByName(n))ss.insertSheet(n);});
    const emptyMap={Tagesdaten:HEADERS_V5.Tagesdaten,Trainingsplan_Coach:HEADERS_V5.Trainingsplan_Coach,Trainingssaetze:HEADERS_V5.Trainingssaetze,
      Zielvorgaben:HEADERS_V5.Zielvorgaben,Trainingsfeedback:HEADERS_V5.Trainingsfeedback,Datenqualitaet:HEADERS_V5.Datenqualitaet,
      Wochenreport:HEADERS_V5.Wochenreport,Trainingsstatus:HEADERS_V5.Trainingsstatus,Trainingssessions:SESSION_HEADERS_V51};
    Object.keys(emptyMap).forEach(function(n){const sh=ss.getSheetByName(n),h=emptyMap[n];sh.getRange(1,1,1,h.length).setValues([h]);styleHeader_(sh.getRange(1,1,1,h.length));sh.setFrozenRows(1);});
    ensureSessionStructure_(ss);ensureVideoSheet_(ss);
    repsTextRepairSource_(ss);
    const today=new Date();today.setHours(12,0,0,0);
    const config=[['Schluessel','Wert','Hinweis'],['Version',V5.VERSION,'Runtime'],['Startdatum',today,'Anpassbar: Woche 1'],['Startgewicht_kg','','Optional'],
      ['Aktive_Woche_Override','','Leer = aus Startdatum'],['WebApp_URL','','Nach Web-App-Deployment registrieren'],['Daily_Form_ID','',''],['Feedback_Form_ID','',''],['Letzte_Aktualisierung','','']];
    ss.getSheetByName('Konfiguration').getRange(1,1,config.length,3).setValues(config);
    createForms_(ss);
    props.setProperties({V5_INSTALLATION_ID:Utilities.getUuid(),V5_SPREADSHEET_ID:ss.getId(),V5_VERSION:V5.VERSION},false);
    createTriggers_();enableEventUpdates_();buildStart_(ss);buildLinks_(ss);
    return {status:'CREATED',spreadsheet:ss.getUrl(),next:'Coach erstellt Pläne im Tab Trainingsplan_Coach und Ziele in Zielvorgaben; dann REFRESH_REPORTS_NOW_V54, Web-App bereitstellen, REGISTER_WEBAPP_V5.'};
  });
}

function getWellnessChartsV61() {
  const ss=installedSpreadsheet_();
  const days=readObjects_(ss,'Tagesdaten').filter(function(r){return !!v5Date_(r.Datum);})
    .sort(function(a,b){return v5Date_(a.Datum)-v5Date_(b.Datum);});
  const goals=readObjects_(ss,'Zielvorgaben');
  const goalIndex={};goals.forEach(function(g){const n=Number(g.Woche);if(Number.isInteger(n)&&n>0)goalIndex[n]=g;});
  const startDate=getConfig_(ss,'Startdatum');
  const bucket={};
  days.forEach(function(d){
    const w=weekForDate_(d.Datum,startDate);
    if(!Number.isInteger(w)||w<1)return;
    if(!bucket[w])bucket[w]=[];
    bucket[w].push(d);
  });
  const weekKeys=Object.keys(bucket).map(Number).sort(function(a,b){return a-b;});
  const weekFields={
    Kalorien_IST:'Kalorien_kcal',Protein_IST_g:'Protein_g',Kohlenhydrate_IST_g:'Kohlenhydrate_g',
    Fett_IST_g:'Fett_g',Gewicht_IST_kg:'Gewicht_kg',Schritte_IST:'Schritte',
    Schlaf_IST_h:'Schlaf_h',Ballaststoffe_IST_g:'Ballaststoffe_g',Feedings_IST:'Protein_Feedings',
    Saettigung_IST:'Saettigung',Cardio_IST_min:'Cardio_min'
  };
  return wellnessSpecs_().map(function(spec){
    const points=spec.period==='day'?days.map(function(r){
      const actual=spec.key==='Kalorien_kcal' ? wellnessCal_(r) : v5Number_(r[spec.key]);
      const targetRow=goalIndex[weekForDate_(r.Datum,startDate)]||{};
      return {label:v5Iso_(r.Datum),actual:actual,target:spec.goal?v5Number_(targetRow[spec.goal]):null};
    }):weekKeys.map(function(w){
      const rr=bucket[w],field=weekFields[spec.key];
      const observed=rr.map(function(d){return field==='Kalorien_kcal'?wellnessCal_(d):v5Number_(d[field]);}).filter(function(v){return v!==null;});
      const actual=observed.length?(spec.key==='Cardio_IST_min'?sum_(observed):mean_(observed)):null;
      return {label:'W'+w,actual:actual,target:spec.goal?v5Number_((goalIndex[w]||{})[spec.goal]):null};
    });
    return {title:spec.title,unit:spec.unit,period:spec.period,digits:spec.digits,
      points:points.filter(function(p){return p.label&&p.actual!==null&&Number.isFinite(p.actual);})};
  });
}

function wellnessCal_(r){
  const c=v5Number_(r.Kalorien_kcal);
  return c!==null?c:calories_(r.Protein_g,r.Kohlenhydrate_g,r.Fett_g);
}

function wellnessSpecs_(){return [
  {title:'Kalorienaufnahme',key:'Kalorien_IST',goal:'Kalorien_SOLL',unit:'kcal / Tag (Wochenschnitt)',period:'week',digits:0},
  {title:'Proteinaufnahme',key:'Protein_IST_g',goal:'Protein_SOLL_g',unit:'g / Tag (Wochenschnitt)',period:'week',digits:1},
  {title:'Kohlenhydrataufnahme',key:'Kohlenhydrate_IST_g',goal:'Kohlenhydrate_SOLL_g',unit:'g / Tag (Wochenschnitt)',period:'week',digits:1},
  {title:'Fettaufnahme',key:'Fett_IST_g',goal:'Fett_SOLL_g',unit:'g / Tag (Wochenschnitt)',period:'week',digits:1},
  {title:'Körpergewicht',key:'Gewicht_IST_kg',goal:'Gewicht_SOLL_kg',unit:'kg',period:'week',digits:2},
  {title:'Schritte',key:'Schritte_IST',goal:'Schritte_SOLL',unit:'Schritte / Tag (Wochenschnitt)',period:'week',digits:0},
  {title:'Schlaf',key:'Schlaf_IST_h',unit:'Stunden / Tag (Wochenschnitt)',period:'week',digits:1},
  {title:'Ballaststoffe',key:'Ballaststoffe_IST_g',goal:'Ballaststoffe_SOLL_g',unit:'g / Tag (Wochenschnitt)',period:'week',digits:1},
  {title:'Protein-Feedings',key:'Feedings_IST',goal:'Feedings_SOLL',unit:'Anzahl / Tag (Wochenschnitt)',period:'week',digits:1},
  {title:'Sättigung',key:'Saettigung_IST',goal:'Saettigung_SOLL',unit:'Skala 1–5',period:'week',digits:1},
  {title:'Cardio',key:'Cardio_IST_min',goal:'Cardio_SOLL_min',unit:'Minuten / Woche',period:'week',digits:0},
  {title:'Kalorien täglich',key:'Kalorien_kcal',goal:'Kalorien_SOLL',unit:'kcal',period:'day',digits:0},
  {title:'Körpergewicht täglich',key:'Gewicht_kg',unit:'kg',period:'day',digits:2},
  {title:'Protein täglich',key:'Protein_g',goal:'Protein_SOLL_g',unit:'g',period:'day',digits:1},
  {title:'Kohlenhydrate täglich',key:'Kohlenhydrate_g',goal:'Kohlenhydrate_SOLL_g',unit:'g',period:'day',digits:1},
  {title:'Fett täglich',key:'Fett_g',goal:'Fett_SOLL_g',unit:'g',period:'day',digits:1},
  {title:'Schritte täglich',key:'Schritte',unit:'Schritte',period:'day',digits:0},
  {title:'Schlaf täglich',key:'Schlaf_h',unit:'Stunden',period:'day',digits:1},
  {title:'Ballaststoffe täglich',key:'Ballaststoffe_g',unit:'g',period:'day',digits:1},
  {title:'Cardio täglich',key:'Cardio_min',unit:'Minuten',period:'day',digits:0}
]}

function CHECK_NEXT_WEEK_V76(){
  const ss=installedSpreadsheet_();
  const perPlan=plans_(ss).map(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const access=progressionAccess_(ss,null,planId),status=trainingState_(ss,access.unlockedWeek,null,planId);
    return {planId:planId,code:String(planRow.Code||planId),bezeichnung:String(planRow.Bezeichnung||planId),
      recommendedWeek:access.unlockedWeek,unlockedWeek:access.unlockedWeek,
      completedWeeks:access.completedWeeks,maxDefinedWeek:access.maxDefinedWeek,
      units:status.units.map(u=>({unit:u.code,status:u.status}))};
  });
  const mainAccess=perPlan.filter(p=>p.planId===PLAN_RAUM_V729.MAIN)[0]||perPlan[0]||{};
  const result={recommendedWeek:mainAccess.recommendedWeek,unlockedWeek:mainAccess.recommendedWeek,
    completedWeeks:mainAccess.completedWeeks||[],maxDefinedWeek:mainAccess.maxDefinedWeek||0,
    units:mainAccess.units||[],perPlan:perPlan};
  Logger.log(JSON.stringify(result));return result;
}

function CHECK_SYSTEM_STATUS_V727(){
  requireMenuContext_();
  const result={
    version:V5.VERSION,
    wartung:CHECK_WARTUNG_V718(),
    eventSync:CHECK_EVENT_UPDATES_V713(),
    originalSync:SYNC_ORIGINAL_STATUS_V77(),
    trainerPlan:CHECK_TRAINER_BACKSYNC_V714(),
    trainerIstwerte:CHECK_TRAINER_ISTWERTE_V719(),
    formulare:CHECK_FORM_CONNECTIONS_V7121(),
    naechsteWoche:CHECK_NEXT_WEEK_V76()
  };
  Logger.log(JSON.stringify(result));return result;
}
