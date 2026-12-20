// =================== Training.gs ===================

function upsertDailyByDate_(ss,rec){
  const sh=requireSheet_(ss,'Tagesdaten');
  const h=headers_(sh),dateCol=h.indexOf('Datum'),idCol=h.indexOf('Record_ID');
  if(dateCol<0||idCol<0)throw new Error('Tagesdaten benötigt Datum und Record_ID.');
  const n=Math.max(0,sh.getLastRow()-1),dates=n?sh.getRange(2,dateCol+1,n,1).getValues():[];
  const matching=[];dates.forEach(function(row,i){if(v5Iso_(row[0])===v5Iso_(rec.Datum))matching.push(i+2);});
  if(matching.length>1)throw new Error('Mehrfache Tagesdaten am '+v5Iso_(rec.Datum)+'. Bitte vorhandene Einträge zunächst prüfen.');
  if(!matching.length)return upsert_(ss,'Tagesdaten','Record_ID',rec.Record_ID,rec);
  const rowNumber=matching[0],values=sh.getRange(rowNumber,1,1,h.length).getValues()[0];
  h.forEach(function(key,i){
    if(key==='Record_ID'&&values[i])return;
    const v=rec[key];if(v!==undefined&&v!==null&&v!=='')values[i]=cell_(key,v);
  });
  sh.getRange(rowNumber,1,1,h.length).setValues([values]);
}

function handleDailySubmitV5(e){
  return withLock_(function(){
    const ss=installedSpreadsheet_();
    ensureDailyColumns_(ss);
    const m=formMap_(e), date=v5Date_(m['Datum']);
    if(!date)throw new Error('Datum fehlt.');
    const rec={Record_ID:'D-'+v5Iso_(date),Datum:date,Quelle:'FORM',Datenstatus:'ERFASST'};
    const numeric={
      'Gewicht (kg)':'Gewicht_kg','Protein (g)':'Protein_g','Kohlenhydrate (g)':'Kohlenhydrate_g',
      'Fett (g)':'Fett_g','Ballaststoffe (g)':'Ballaststoffe_g','Protein-Feedings':'Protein_Feedings',
      'Sättigung (1-5)':'Saettigung','Schritte':'Schritte','Schlaf (Stunden)':'Schlaf_h',
      'Cardio (Minuten)':'Cardio_min','Kalorien (kcal)':'Kalorien_kcal'
    };
    DAILY_MEASURE_FORM_V711.forEach(function(f){numeric[f.title]=f.key;});
    Object.keys(numeric).forEach(function(title){
      const raw=m[title];if(raw==null||String(raw).trim()==='')return;
      const value=v5Number_(raw);
      if(value==null)throw new Error('Ungültiger Zahlenwert: '+title);
      if(title==='Kalorien (kcal)'&&(value<0||value>15000))throw new Error('Kalorien außerhalb des gültigen Bereichs.');
      const measure=DAILY_MEASURE_FORM_V711.find(x=>x.title===title);
      if(measure&&(value<measure.min||value>measure.max))throw new Error('Körpermaß außerhalb des zulässigen Bereichs: '+title);
      rec[numeric[title]]=value;
    });
    const text={'Uhrzeit der Einwaage (HH:MM)':'Uhrzeit','Energie':'Energie',
      'Cardio-Art':'Cardio_Typ','Trainingseinheit':'Einheit','Notizen':'Notizen'};
    Object.keys(text).forEach(function(title){
      const raw=m[title];if(raw==null||String(raw).trim()==='')return;
      const value=String(raw).trim();
      if(title==='Trainingseinheit'&&value==='Kein Training')return;
      rec[text[title]]=value; // Freitext wird in upsert/append bereinigt (cell_)
    });
    if(!Object.prototype.hasOwnProperty.call(rec,'Kalorien_kcal')){
      const existing=readObjects_(ss,'Tagesdaten').find(x=>v5Iso_(x.Datum)===v5Iso_(date))||{};
      const priorCalories=v5Number_(existing.Kalorien_kcal);
      const p=rec.Protein_g!=null?rec.Protein_g:existing.Protein_g;
      const c=rec.Kohlenhydrate_g!=null?rec.Kohlenhydrate_g:existing.Kohlenhydrate_g;
      const f=rec.Fett_g!=null?rec.Fett_g:existing.Fett_g;
      const kcal=calories_(p,c,f);
      if(kcal!=null&&priorCalories==null)rec.Kalorien_kcal=kcal;
    }
    upsertDailyByDate_(ss,rec);
    // V7.21.1: Ein Formular-Check-in muss den Worker auch dann vormerken,
    // wenn der dauerhafte Event-Modus versehentlich deaktiviert wurde.
    // Der Check-in bleibt gespeichert; Sync-Fehler werden vom Worker mit Retry behandelt.
    markReportsDirty_(false,true);
  });
}

function handleFeedbackSubmitV5(e){
 return withLock_(function(){
  const ss=installedSpreadsheet_(),m=formMap_(e),d=v5Date_(m['Datum']);
  if(!d)throw new Error('Datum fehlt.');
  appendObjects_(ss,'Trainingsfeedback',[{Datum:d,Woche:weekForDate_(d,getConfig_(ss,'Startdatum')),Einheit:String(m['Einheit']||''),Schlaf_h:v5Number_(m['Schlaf (Stunden)']),Stress:v5Number_(m['Stress (1-5)']),Trainingslust:v5Number_(m['Trainingslust (1-5)']),Session_RIR:v5Number_(m['Session RIR']),Regeneration:v5Number_(m['Regeneration (-2 bis 2)']),Bewertung:String(m['Bewertung / Notizen']||''),Quelle:'FORM'}]);
  markReportsDirty_();
 });
}

function trainingState_(ss,selectedWeek,snap,planId) {
  snap=snap||readSnapshot_(ss);
  planId=planNormalize_(planId);
  const allPlanRows=snap.plan,
    plan=snap.plan.filter(function(p){return planNormalize_(p.Trainingsplan_ID)===planId;}),
    sets=snap.sets,
    sessionsForStatusV73_=snap.sessions.filter(function(x){return planNormalize_(x.Trainingsplan_ID)===planId;}),
    idx=snap.idx;
  const maxWeek=Math.max(1,...allPlanRows.map(function(p){return Number(p.Woche)||0;}));
  let week=selectedWeek==null?v5Number_(getConfig_(ss,'Aktive_Woche_Override')):v5Number_(selectedWeek);
  if(week==null)week=weekForDate_(new Date(),getConfig_(ss,'Startdatum'));
  week=Math.max(1,Math.min(maxWeek,Math.floor(week||1)));
  const units=[];
  const weekPlan=plan.filter(function(p){return Number(p.Woche)===week&&v5Bool_(p.Aktiv);});
  unitCodes_(plan,week).forEach(function(code){
    const unitPlan=weekPlan.filter(function(p){return String(p.Einheit)===code;})
      .sort(function(a,b){return Number(a.Position)-Number(b.Position);});
    const exercises=unitPlan.map(function(p){
      // Mehrere Planzeilen duerfen dieselbe Uebungs-ID tragen (z. B. zwei schwere Saetze
      // plus ein separater Finisher). Ihre Historie wird dann zusaetzlich ueber die Position getrennt.
      const duplicate=unitPlan.some(function(other){return other!==p&&String(other.Uebung_ID)===String(p.Uebung_ID);});
      return exerciseState_(p,sets,week,duplicate,idx);
    });
    if(exercises.length){const finished=exercises.filter(function(e){return e.completed;}).length;units.push({code:code,exercises:exercises,completed:finished,total:exercises.length,status:sessionStatus_(sessionsForStatusV73_,week,code)==='ABGESCHLOSSEN'?'ABGESCHLOSSEN':(finished===exercises.length?'ABGESCHLOSSEN':(finished?'IN_BEARBEITUNG':'OFFEN'))});}
  });
  attachOpenSessions_(units,sessionsForStatusV73_,week);
  const open=units.filter(function(u){return u.status!=='ABGESCHLOSSEN';});
  let recommended=open.length?open[0].code:'';
  const completed=units.filter(function(u){return u.status==='ABGESCHLOSSEN';});
  if(completed.length&&open.length){const last=completed[completed.length-1].code;const order=units.map(function(u){return u.code;});for(let i=1;i<=order.length;i++){const next=order[(order.indexOf(last)+i)%order.length];if(open.some(function(u){return u.code===next;})){recommended=next;break;}}}
  units.forEach(function(u){u.recommended=u.code===recommended;});
  return {week:week,maxWeek:maxWeek,recommendedUnit:recommended,units:units,allComplete:open.length===0,updatedAt:Utilities.formatDate(new Date(),V5.TZ,'dd.MM.yyyy HH:mm')};
}

function exerciseState_(p,sets,week,strictPlanPosition,idx) {
  const previous=previousRound_(sets,p,week,strictPlanPosition,idx),planned=parseWeights_(p.Gewicht_SOLL_kg,Number(p.Saetze_SOLL));
  const current=(idx?(idx.byWeekUnit.get(planNormalize_(p.Trainingsplan_ID)+'|'+week+'|'+String(p.Einheit))||[]):sets).filter(function(x){return v5Bool_(x.Aktiv)&&Number(x.Woche)===week&&String(x.Einheit)===String(p.Einheit)&&samePlanPosition_(x,p)&&String(x.Uebung_ID)===String(p.Uebung_ID);}).sort(function(a,b){return Number(a.Satz_Nr)-Number(b.Satz_Nr);});
  const existing=current.map(function(x){return {set:Number(x.Satz_Nr),weight:v5Number_(x.Gewicht_kg),reps:v5Number_(x.Wiederholungen),rir:v5Number_(x.RIR),note:String(x.Notiz||'')};});
  const count=Math.max(1,Number(p.Saetze_SOLL)),suggested=[];let hasPlan=false;
  for(let i=0;i<count;i++){const pw=planned[i],old=previous&&previous.sets[i]?previous.sets[i].weight:null;if(pw!=null)hasPlan=true;suggested.push(pw!=null?pw:old);}
  return {planId:String(p.Plan_ID),planPositionId:String(p.Planposition_ID||''),position:Number(p.Position),exerciseId:String(p.Uebung_ID),exercise:String(p.Uebung),muscleGroup:String(p.Muskelgruppe||''),setsPlanned:count,repTarget:repsTarget_(p.Wdh_SOLL),rirTarget:v5Number_(p.RIR_SOLL),technique:String(p.Technik||''),note:String(p.Plan_Notiz||''),previousRound:previous,prescribedWeights:planned,suggestedWeights:suggested,weightSource:hasPlan?'Coach-Vorgabe':(previous?'vorherige Runde':'keine Vorgabe'),currentSets:existing,completed:existing.length>=count};
}

function previousRound_(sets,p,week,strictPlanPosition,idx) {
  function eligible(s) {
    const flags=String(s.Qualitaetsflags||'').toUpperCase();
    const source=String(s.Quelle||'').toUpperCase();
    if(/ERSETZT|DURCH_NEUE_ERFASSUNG/.test(flags))return false;
    if(v5Bool_(s.Aktiv))return true;
    return source==='IMPORT' &&
      flags.indexOf('DATUM_NUR_ABGELEITET_NACH_STICHTAG')>=0;
  }
  const planId=planNormalize_(p.Trainingsplan_ID);
  const pool=(idx?(idx.byEx.get(planId+'|'+String(p.Einheit).trim()+'|'+String(p.Uebung_ID).trim())||[]):sets);
  const base=function(s){
    return eligible(s) &&
      planNormalize_(s.Trainingsplan_ID)===planId &&
      Number(s.Woche)>0 && Number(s.Woche)<Number(week) &&
      String(s.Einheit).trim()===String(p.Einheit).trim();
  };
  const posOk=function(s){
    return (String(s.Planposition_ID||'')&&String(p.Planposition_ID||'') ? String(s.Planposition_ID)===String(p.Planposition_ID) : (!strictPlanPosition || Number(s.Position)===Number(p.Position)));
  };
  let candidates=pool.filter(function(s){
    return base(s) && String(s.Uebung_ID).trim()===String(p.Uebung_ID).trim() && posOk(s);
  });
  if(!candidates.length){
    // V8.0-Fix: Uebung_ID/Planposition_ID werden pro Wochen-Import neu vergeben (z. B. REGEN-RA
    // je Woche eigene IDs) — dann ueber ALLE Saetze des Plans per normalisiertem Uebungsnamen +
    // Position matchen (nicht nur den byEx-Pool der aktuellen Uebung_ID).
    const nameKey=trainerBacksyncNameKey_(String(p.Uebung||''));
    if(nameKey) candidates=sets.filter(function(s){
      return base(s) && trainerBacksyncNameKey_(String(s.Uebung||''))===nameKey && Number(s.Position)===Number(p.Position);
    });
  }
  if(!candidates.length)return null;
  const latestWeek=Math.max.apply(null,candidates.map(function(s){return Number(s.Woche);}));
  const inWeek=candidates.filter(function(s){return Number(s.Woche)===latestWeek;});
  function groupKey(s){
    const session=String(s.Session_ID||'').trim();
    if(session)return 'SESSION:'+session;
    const d=v5Date_(s.Datum);
    return 'DAY:'+(d?v5Iso_(d):'OHNE_DATUM');
  }
  const groups=new Map();
  inWeek.forEach(function(s){const k=groupKey(s);if(!groups.has(k))groups.set(k,[]);groups.get(k).push(s);});
  const rounds=[...groups.values()];
  function latestDate(rows){return Math.max.apply(null,rows.map(function(s){const d=v5Date_(s.Datum);return d&&!isNaN(d.getTime())?d.getTime():0;}));}
  rounds.sort(function(a,b){
    const time=latestDate(b)-latestDate(a);
    if(time)return time;
    return b.filter(function(s){return v5Bool_(s.Aktiv);}).length-a.filter(function(s){return v5Bool_(s.Aktiv);}).length;
  });
  const selected=rounds[0];
  const bySet=new Map();
  selected.forEach(function(s){
    const n=Number(s.Satz_Nr);if(!Number.isInteger(n)||n<1)return;
    const old=bySet.get(n);
    if(!old || (v5Bool_(s.Aktiv)&&!v5Bool_(old.Aktiv)) ||
      (v5Bool_(s.Aktiv)===v5Bool_(old.Aktiv)&&latestDate([s])>=latestDate([old])))bySet.set(n,s);
  });
  const dates=selected.map(function(s){return v5Date_(s.Datum);}).filter(Boolean).sort(function(a,b){return b-a;});
  return {week:latestWeek,date:dates.length?v5Iso_(dates[0]):'',sets:[...bySet.values()].sort(function(a,b){return Number(a.Satz_Nr)-Number(b.Satz_Nr);}).map(function(s){return {set:Number(s.Satz_Nr),weight:v5Number_(s.Gewicht_kg),reps:v5Number_(s.Wiederholungen),rir:v5Number_(s.RIR)};})};
}

function sessionStatus_(sessions,week,unit) {
  const matches=(sessions||[]).filter(function(s){return Number(s.Woche)===Number(week)&&String(s.Einheit)===String(unit);});
  if(!matches.length)return '';
  return matches.some(function(s){return String(s.Status||'').trim().toUpperCase()==='ABGESCHLOSSEN';})?'ABGESCHLOSSEN':'IN_BEARBEITUNG';
}

function statusForWeek_(planRows,week,sessions,idx,planId) {
  planId=planNormalize_(planId);
  const rows=[];planRows.filter(function(p){return Number(p.Woche)===Number(week)&&v5Bool_(p.Aktiv);}).forEach(function(p){const m=(idx?(idx.byWeekUnit.get(planId+'|'+Number(week)+'|'+String(p.Einheit))||[]):[]).filter(function(s){return v5Bool_(s.Aktiv)&&Number(s.Woche)===Number(week)&&String(s.Einheit)===String(p.Einheit)&&samePlanPosition_(s,p)&&String(s.Uebung_ID)===String(p.Uebung_ID);});const nums=new Set(m.map(function(s){return Number(s.Satz_Nr);}).filter(function(n){return isFinite(n)&&n>=1;}));let done=true;for(let i=1;i<=Number(p.Saetze_SOLL);i++)if(!nums.has(i))done=false;const dates=m.map(function(s){return v5Date_(s.Datum);}).filter(Boolean).sort(function(a,b){return b-a;});rows.push({Trainingsplan_ID:planId,Plan_ID:String(p.Plan_ID),Woche:Number(week),Einheit:String(p.Einheit),Position:Number(p.Position),Uebung:String(p.Uebung),Saetze_SOLL:Number(p.Saetze_SOLL),Saetze_erfasst:nums.size,Status_Uebung:done?'ABGESCHLOSSEN':(nums.size?'UNVOLLSTAENDIG':'OFFEN'),Status_Einheit:'',Letztes_Datum:dates.length?dates[0]:null,Qualitaetsflags:String(p.Qualitaetsflags||'')});});
  [...new Set(rows.map(function(r){return r.Einheit;}))].forEach(function(u){const ur=rows.filter(function(r){return r.Einheit===u;});const done=ur.length&&ur.every(function(r){return r.Status_Uebung==='ABGESCHLOSSEN';});ur.forEach(function(r){r.Status_Einheit=sessionStatus_(sessions,week,u)==='ABGESCHLOSSEN'?'ABGESCHLOSSEN':(done?'ABGESCHLOSSEN':(ur.some(function(x){return x.Saetze_erfasst>0;})?'IN_BEARBEITUNG':'OFFEN'));});});return rows;
}


function ensureSessionStructure_(ss) {
  let sh = ss.getSheetByName('Trainingssessions');
  if (!sh) {
    sh = ss.insertSheet('Trainingssessions');
    sh.getRange(1,1,1,SESSION_HEADERS_V51.length).setValues([SESSION_HEADERS_V51]);
    styleHeader_(sh.getRange(1,1,1,SESSION_HEADERS_V51.length));
    sh.setFrozenRows(1);
  } else {
    const headers = headers_(sh);
    SESSION_HEADERS_V51.forEach(function(h){if(headers.indexOf(h)<0)sh.getRange(1,sh.getLastColumn()+1).setValue(h);});
  }
  const sets = requireSheet_(ss,'Trainingssaetze');
  // V8.0-ID: Rev (Ueberschreiben erhoeht Rev, ID bleibt) + Request_ID (Idempotenz des Webclients).
  idColumns_(sets,['Session_ID','Rev','Request_ID']);
  const fb = requireSheet_(ss,'Trainingsfeedback');
  idColumns_(fb,['Session_ID']);
}

function sessions_(ss){return readObjects_(ss,'Trainingssessions');}

function getSession_(ss,id) { const s=sessions_(ss).find(function(x){return String(x.Session_ID)===String(id);});if(!s)throw new Error('Session nicht gefunden. Bitte neu öffnen.');return s; }

/** V7.30: Entgültiges Löschen einer Session inklusive aller zugehörigen Sätze und Feedback-Einträge.
 * Parameter: sessionId (Session_ID aus dem Tab Trainingssessions). Wirft, wenn die Session nicht existiert. */
function DELETE_SESSION_V51(sessionId){
 const ss=installedSpreadsheet_();
 const id=String(sessionId||'').trim();
 if(!id)throw new Error('Session_ID fehlt.');
 const session=sessions_(ss).find(function(x){return String(x.Session_ID)===id;});
 if(!session)throw new Error('Session '+id+' nicht gefunden.');
 const report={sessionId:id,session:{week:Number(session.Woche),unit:String(session.Einheit),status:String(session.Status||''),planId:planNormalize_(session.Trainingsplan_ID)},setsDeleted:0,feedbackDeleted:0,sessionsDeleted:0};
 function dropWhere_(sheetName,match){
  const sh=ss.getSheetByName(sheetName);
  if(!sh)return 0;
  const h=headers_(sh),map=headerMap_(h),n=sh.getLastRow();
  if(n<2)return 0;
  const rows=sh.getRange(2,1,n-1,h.length).getValues();
  let deleted=0;
  for(let i=rows.length-1;i>=0;i--){if(match(rows[i],map)){sh.deleteRows(i+2,1);deleted++;}}
  return deleted;
 }
 report.setsDeleted=dropWhere_('Trainingssaetze',function(r,m){return String(r[m.Session_ID]||'')===id;});
 report.feedbackDeleted=dropWhere_('Trainingsfeedback',function(r,m){return String(r[m.Session_ID]||'')===id;});
 report.sessionsDeleted=dropWhere_('Trainingssessions',function(r,m){return String(r[m.Session_ID]||'')===id;});
 if(report.sessionsDeleted===0)throw new Error('Session-Zeile konnte nicht gelöscht werden: '+id);
 markReportsDirty_(true);
 syncFormUnitChoicesSafe_();
 logRuntime_('WARN','SESSION_DELETED',{sessionId:id,week:report.session.week,unit:report.session.unit,sets:report.setsDeleted,feedback:report.feedbackDeleted});
 return report;
}

function trainerPlanTabKey_(name){
  return String(name||'')
    .replace(/[‐‑‒–—−]/g,'-')
    .replace(/\s+/g,' ')
    .replace(/\s*-\s*/g,'-')
    .trim()
    .toLocaleLowerCase('de');
}
function requireTrainerPlanTab_(name){
  const selected=String(name||'').trim();
  if(!selected||!/^Trainingsplan\s*-/i.test(selected))throw new Error('Bitte vor dem Sessionstart einen gültigen Trainer-Plantab auswählen.');
  const id=trainerFileId_();
  if(!id)throw new Error('Trainerdatei ist nicht verbunden.');
  const target=SpreadsheetApp.openById(id);
  const exact=target.getSheetByName(selected);
  if(exact&&/^Trainingsplan\s*-/i.test(exact.getName()))return exact.getName();
  const key=trainerPlanTabKey_(selected);
  const matches=target.getSheets().filter(function(sheet){
    return /^Trainingsplan\s*-/i.test(sheet.getName())&&trainerPlanTabKey_(sheet.getName())===key;
  });
  if(matches.length===1)return matches[0].getName();
  if(matches.length>1)throw new Error('Der ausgewählte Trainer-Plantab ist nicht eindeutig. Bitte doppelte oder nahezu gleich benannte Tabs bereinigen.');
  throw new Error('Der ausgewählte Trainer-Plantab ist nicht mehr vorhanden. Bitte Liste aktualisieren.');
}
function withSessionStartLock_(fn){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1500))throw new Error('SESSION_START_BUSY');
  try{return fn();}finally{lock.releaseLock();bumpSnapshotCache_();} // V8.1 Fix: Session-Start invalidiert Snapshot-Cache (sonst sieht ein anderes Geraet bis TTL die Session nicht -> "Session nicht gefunden")
}
function openSessionV51(unit,selectedWeek,trainerPlanTab,preparedState,preparedSs,planId) {
  planId=planNormalize_(planId);
  // V7.21.3: teure Validierungen und Zustandsberechnung erfolgen nur einmal vor dem Lock.
  const selectedTab=requireTrainerPlanTab_(trainerPlanTab);
  const ss=preparedSs||installedSpreadsheet_();
  const state=preparedState||trainingState_(ss,selectedWeek,null,planId);
  if(!state.units.some(function(x){return x.code===unit;}))throw new Error('Einheit ist in dieser Woche nicht im Trainingsplan vorhanden.');
  const id=withSessionStartLock_(function(){
    ensureSessionStructure_(ss);
    const allSessions=sessions_(ss);
    const active=allSessions.filter(function(x){return Number(x.Woche)===Number(state.week)&&String(x.Einheit)===String(unit)&&String(x.Status)==='IN_BEARBEITUNG'&&planNormalize_(x.Trainingsplan_ID)===planId;});
    if(active.length){
      const existing=active[active.length-1],bound=String(existing.Trainer_Plantab||'').trim();
      if(bound&&trainerPlanTabKey_(bound)!==trainerPlanTabKey_(selectedTab))throw new Error('Für diese Woche und Einheit ist bereits eine offene Session mit dem Trainer-Plantab „'+bound+'“ vorhanden. Bitte diese Session öffnen oder zuerst abschließen.');
      // V8.0-ID: Session-Eintrag wird ueberschrieben -> ID bleibt gleich, Rev+1.
      if(!bound)upsertByIdRev_(ss,'Trainingssessions','Session_ID',String(existing.Session_ID),{Trainer_Plantab:selectedTab,Aktualisiert:new Date()});
      return String(existing.Session_ID);
    }
    // V8.0-ID: Session-ID = <PLAN>_<woche>_<PLAN>_<einheit>, z. B. REGEN-RA_1_REGEN-RA_A.
    const newId=sessionId_(planCodeOf_(ss,planId),state.week,unit);
    const slotTaken=allSessions.find(function(x){return String(x.Session_ID)===newId;});
    if(slotTaken){
      // Fuer Woche+Einheit existiert bereits eine Session (z. B. ABGESCHLOSSEN): gleicher
      // logischer Slot -> Eintrag wird ueberschrieben, ID bleibt, Rev+1.
      upsertByIdRev_(ss,'Trainingssessions','Session_ID',newId,{Trainingsplan_ID:planId,Woche:state.week,Einheit:unit,Trainer_Plantab:selectedTab,Beginn:new Date(),Ende:'',Status:'IN_BEARBEITUNG',Dauer_min:'',Anstrengung:'',Energie:'',Zufriedenheit:'',Feedback:'',Aktualisiert:new Date()});
      return newId;
    }
    appendObjects_(ss,'Trainingssessions',[{Session_ID:newId,Rev:1,Trainingsplan_ID:planId,Woche:state.week,Einheit:unit,Trainer_Plantab:selectedTab,Beginn:new Date(),Status:'IN_BEARBEITUNG',Aktualisiert:new Date()}]);
    return newId;
  });
  // Der Client verwendet beim Start nur Session-ID und Plantab. Keine zweite Vollberechnung.
  return {sessionId:id,trainerPlanTab:selectedTab,state:state};
}

function getSessionSummaryV51(sessionId){return sessionSummary_(installedSpreadsheet_(),sessionId);}

function sessionSummary_(ss,id,snap){
 const s=snap?(snap.sessions.find(function(x){return String(x.Session_ID)===String(id);})||getSession_(ss,id)):getSession_(ss,id), all=snap?snap.sets:readObjects_(ss,'Trainingssaetze'), plan=(snap?snap.plan:readObjects_(ss,'Trainingsplan_Coach')).filter(function(p){return Number(p.Woche)===Number(s.Woche)&&String(p.Einheit)===String(s.Einheit)&&v5Bool_(p.Aktiv)&&planNormalize_(p.Trainingsplan_ID)===planNormalize_(s.Trainingsplan_ID);});
 const sets=all.filter(function(x){return v5Bool_(x.Aktiv)&&String(x.Session_ID||'')===String(id);});
 const exercises=plan.sort(function(a,b){return Number(a.Position)-Number(b.Position);}).map(function(p){
  const data=sets.filter(function(x){return samePlanPosition_(x,p)&&String(x.Uebung_ID)===String(p.Uebung_ID);});
  return {name:String(p.Uebung),planId:String(p.Plan_ID),planned:Number(p.Saetze_SOLL),actual:data.length,completed:data.length>0,volume:v5Round_(sum_(data.map(function(x){return v5Number_(x.Volumen_kg);})),1)||0};
 });
 const volume=v5Round_(sum_(sets.map(function(x){return x.Volumen_kg;})),1)||0;
 return {sessionId:id,week:Number(s.Woche),unit:String(s.Einheit),trainerPlanTab:String(s.Trainer_Plantab||''),status:String(s.Status),start:s.Beginn instanceof Date?s.Beginn.toISOString():String(s.Beginn),end:s.Ende instanceof Date?s.Ende.toISOString():'',durationMin:s.Dauer_min||null,exercises:exercises,plannedSets:exercises.reduce(function(n,x){return n+x.planned;},0),actualSets:sets.length,volume:volume,doneExercises:exercises.filter(function(x){return x.completed;}).length,feedback:String(s.Feedback||'')};
}

/** V8.0-ID Save-Semantik: Satz-ID (Record_ID) = <Session>_<UebungsSlug>_<SatzNr> bleibt stabil.
 * Wird ein Satz ueberschrieben, wird der Eintrag ersetzt und Rev um 1 erhoeht (ID bleibt gleich).
 * requestId ist nur noch Idempotenz-Schluessel (Spalte Request_ID) und nicht mehr Teil der ID.
 * H4: Notiz wird vor dem Vergleich bereinigt, damit Wiederholungen idempotent bleiben. */
function saveExerciseV51(payload){
  if(!payload||!payload.sessionId||!payload.planId)throw new Error('Session oder Übung fehlt. Bitte Trainingsansicht neu laden.');
  const requestId=String(payload.requestId||'');
  if(requestId&&!/^[A-Za-z0-9_-]{10,100}$/.test(requestId))throw new Error('Ungültige Speicherkennung. Bitte Seite neu öffnen.');
  // V8.0-ID: Record_ID wird unten aus der Satz-ID gebildet (siehe IdSchema.gs); requestId landet in Request_ID.
  const saved=withLock_(function(){
    const ss=installedSpreadsheet_(),session=getSession_(ss,payload.sessionId);
    if(String(session.Status)!=='IN_BEARBEITUNG')throw new Error('Abgeschlossene Session erst wieder öffnen, bevor du sie bearbeitest.');
    const plan=readObjects_(ss,'Trainingsplan_Coach').find(function(p){return String(p.Plan_ID)===String(payload.planId)&&planNormalize_(p.Trainingsplan_ID)===planNormalize_(session.Trainingsplan_ID)&&Number(p.Woche)===Number(session.Woche)&&String(p.Einheit)===String(session.Einheit)&&v5Bool_(p.Aktiv);});
    if(!plan){
      Logger.log('V7.18 PLAN_MISMATCH session='+String(session.Session_ID)+' week='+session.Woche+' unit='+session.Einheit+' plan='+String(payload.planId));
      throw new Error('Trainingsplan wurde geändert oder die Auswahl ist veraltet. Bitte Trainingsansicht neu laden.');
    }
    if(!Array.isArray(payload.sets)||payload.sets.length<1||payload.sets.length>20)throw new Error('Zwischen 1 und 20 Sätze eingeben.');
    const rawRir=payload.rir==null?'':String(payload.rir).trim(),rir=rawRir?v5Number_(rawRir):null;
    if(rawRir&&(rir==null||rir<0||rir>10))throw new Error('RIR muss zwischen 0 und 10 liegen.');
    const noteText=safeText_(String(payload.note||'').slice(0,2000));
    // V8.1: Satz-IDs basieren auf der Plan_ID (eindeutig pro Planzeile) — dieselbe Uebung darf mehrfach im Plan vorkommen.
    const sessionIdStr=String(session.Session_ID),exerciseId=exerciseId_(sessionIdStr,satzExerciseSegment_(plan));
    const now=new Date(),rows=payload.sets.map(function(item,i){
      const rawWeight=item.weight==null?'':String(item.weight).trim(),kg=rawWeight?v5Number_(rawWeight):null,reps=v5Number_(item.reps);
      if(rawWeight&&kg==null)throw new Error('Satz '+(i+1)+': Ungültiges Gewicht.');
      if(reps==null||reps<1||reps>100||Math.floor(reps)!==reps)throw new Error('Satz '+(i+1)+': Wiederholungen müssen ganze Zahlen von 1 bis 100 sein.');
      if(kg!=null&&(kg<0||kg>1000))throw new Error('Satz '+(i+1)+': Gewicht außerhalb 0 bis 1000 kg.');
      return {Record_ID:satzId_(exerciseId,i+1),Request_ID:requestId||'',Rev:1,Datum:now,Trainingsplan_ID:planNormalize_(session.Trainingsplan_ID),Woche:Number(plan.Woche),Einheit:String(plan.Einheit),Uebung_ID:String(plan.Uebung_ID),Uebung:String(plan.Uebung),Muskelgruppe:String(plan.Muskelgruppe||''),Satz_Nr:i+1,Gewicht_kg:kg,Wiederholungen:reps,RIR:rir,Notiz:noteText,Quelle:'WEBAPP_V718',Datumstyp:'TATSAECHLICH_ERFASST',Qualitaetsflags:kg==null?'GEWICHT_LEER_ODER_KOERPERGEWICHT':'',Aktiv:true,Volumen_kg:kg==null?null:v5Round_(kg*reps,2),Position:Number(plan.Position),Session_ID:sessionIdStr,Planposition_ID:String(plan.Planposition_ID||'')};
    });
    const sheet=requireSheet_(ss,'Trainingssaetze');
    idColumns_(sheet,['Rev','Request_ID']); // V8.0-ID
    const headers=headers_(sheet),map=headerMap_(headers);
    if(['Session_ID','Aktiv','Planposition_ID','Record_ID','Woche','Einheit','Position','Uebung_ID','Quelle','Qualitaetsflags','Rev','Request_ID'].some(function(k){return map[k]===undefined;}))throw new Error('Tab Trainingssaetze: notwendige Spalte fehlt.');
    const count=sheet.getLastRow()-1;
    const existing=count>0?sheet.getRange(2,1,count,headers.length).getValues():[];
    const candidates=[],own=[];
    const newIds=rows.map(function(r){return String(r.Record_ID);});
    existing.forEach(function(r,i){
      const id=String(r[map.Record_ID]||'');
      const isOwn=newIds.indexOf(id)>=0;
      if(isOwn){
        // V8.1: Satz-ID bettet Session + Plan_ID ein — bei identischer Satz-ID muessen Session,
        // Woche und Einheit uebereinstimmen (Plan_ID ist im ID-Segment kodiert). Uebung_ID /
        // Planposition_ID duerfen sich durch Re-Imports geaendert haben und werden nicht mehr
        // hart geprueft; doppelte Uebungen im Plan erzeugen eigene Satz-IDs (satzIdForPlanRow_).
        if(String(r[map.Session_ID])!==sessionIdStr||Number(r[map.Woche])!==Number(plan.Woche)||
           String(r[map.Einheit])!==String(plan.Einheit))
           throw new Error('Satz-ID '+id+' gehört bereits zu einer anderen Session/Übung. Bitte Seite neu laden.');
        const setNumber=Number(r[map.Satz_Nr]),expected=rows[setNumber-1];
        if(!expected||String(expected.Record_ID)!==id)
           throw new Error('Satz-Nummer passt nicht zur Satz-ID. Bitte Seite neu laden.');
        if(requestId&&String(r[map.Request_ID]||'')===requestId&&!sameSetValuesV8_(r,expected,map))
           throw new Error('Speicherkennung wurde mit anderen Satzwerten wiederverwendet. Bitte Seite neu laden.');
        own.push({index:i+2,row:r,expected:expected,active:v5Bool_(r[map.Aktiv])});
        return;
      }
      if(requestId&&String(r[map.Request_ID]||'')===requestId)
        throw new Error('Speicherkennung wurde bereits für andere Sätze verwendet. Bitte Seite neu laden.');
      if(!v5Bool_(r[map.Aktiv])||Number(r[map.Woche])!==Number(plan.Woche)||String(r[map.Einheit])!==String(plan.Einheit)||
         !samePlanPosition_({Position:r[map.Position],Uebung_ID:r[map.Uebung_ID],Planposition_ID:r[map.Planposition_ID],Trainingsplan_ID:r[map.Trainingsplan_ID]},plan)||
         String(r[map.Uebung_ID])!==String(plan.Uebung_ID))return;
      const matchingSession=String(r[map.Session_ID]||'')===sessionIdStr;
      if(matchingSession)candidates.push({index:i+2,flag:String(r[map.Qualitaetsflags]||'')});
    });
    // V8.0-ID: Overwrite pro Satz-ID — ID bleibt gleich, Rev+1; identische Werte auf aktivem Satz = idempotent (kein Rev).
    const ownById={};own.forEach(function(o){ownById[String(o.expected.Record_ID)]=o;});
    rows.forEach(function(expected){
      const id=String(expected.Record_ID),o=ownById[id];
      if(!o){appendObjects_(ss,'Trainingssaetze',[expected]);return;} // Neuanlage: Rev=1
      if(o.active&&sameSetValuesV8_(o.row,expected,map))return;       // idempotente Wiederholung
      const row=o.row.slice();
      headers.forEach(function(k,i){
        if(k==='Record_ID'||k==='Rev')return;                          // ID bleibt stabil, Rev wird unten gesetzt
        if(Object.prototype.hasOwnProperty.call(expected,k))row[i]=cell_(k,expected[k]);
      });
      row[map.Rev]=(Number(o.row[map.Rev])||0)+1;                      // Rev erhoeht sich
      sheet.getRange(o.index,1,1,headers.length).setValues([row]);
    });
    if(candidates.length){
      sheet.getRangeList(candidates.map(function(c){return sheet.getRange(c.index,map.Aktiv+1).getA1Notation();})).setValue(false);
      candidates.forEach(function(c){sheet.getRange(c.index,map.Qualitaetsflags+1).setValue((c.flag?c.flag+' | ':'')+'ERSETZT_V718');});
    }
    markReportsDirty_(true);
    return {sessionId:sessionIdStr,week:Number(plan.Woche)};
  });
  try{scheduleOneShotUpdate_();}catch(error){Logger.log('V7.18: Synchronisationsplanung: '+String(error));}
  const ss=installedSpreadsheet_(),snap=readSnapshotCached_(ss),planId=planNormalize_(getSession_(ss,saved.sessionId).Trainingsplan_ID); // V8.1: frischer Read nach Write, direkt wieder cachen
  return {ok:true,planId:planId,summary:sessionSummary_(ss,saved.sessionId,snap),state:trainingState_(ss,saved.week,snap,planId)};
}

function finishSessionV51(payload){
 payload=payload||{};
 return withLock_(function(){
  const ss=installedSpreadsheet_(),session=getSession_(ss,payload.sessionId);
  const checks=['effort','energy','satisfaction'].map(function(key){return v5Number_(payload[key]);}),note=safeText_(String(payload.note||'').slice(0,2000));
  if(checks.some(function(n){return n==null||n<1||n>5||Math.floor(n)!==n}))throw new Error('Anstrengung, Energie und Zufriedenheit von 1 bis 5 angeben.');
  if(String(session.Status)!=='IN_BEARBEITUNG'){
   if(String(session.Status)==='ABGESCHLOSSEN'){
    const matches=v5Number_(session.Anstrengung)===checks[0]&&v5Number_(session.Energie)===checks[1]&&v5Number_(session.Zufriedenheit)===checks[2]&&String(session.Feedback==null?'':session.Feedback)===note;
    if(!matches)throw new Error('FINISH_CONFLICT: Die Session wurde bereits mit anderem Feedback abgeschlossen.');
    upsert_(ss,'Trainingsfeedback','Session_ID',session.Session_ID,{Datum:session.Ende||session.Aktualisiert||new Date(),Woche:session.Woche,Einheit:session.Einheit,Session_RIR:checks[0],Trainingslust:checks[1],Bewertung:note,Quelle:'WEBAPP_V51',Session_ID:session.Session_ID});
    markReportsDirty_();
    return sessionSummary_(ss,session.Session_ID);
   }
   throw new Error('Training wurde bereits abgeschlossen.');
  }
  const summary=sessionSummary_(ss,session.Session_ID);
  if(!summary.actualSets)throw new Error('Ohne gespeicherte Sätze kann das Training nicht abgeschlossen werden.');
  const end=new Date(),beg=session.Beginn instanceof Date?session.Beginn:v5Date_(session.Beginn),duration=beg?Math.max(0,Math.round((end-beg)/60000)):null;
  const sh=requireSheet_(ss,'Trainingssessions');
  idColumns_(sh,['Rev']); // V8.0-ID
  const h=headers_(sh),map=headerMap_(h),records=sh.getRange(2,1,sh.getLastRow()-1,h.length).getValues(),index=records.findIndex(function(r){return String(r[map.Session_ID])===String(session.Session_ID);});
  if(index<0)throw new Error('Session-Datensatz fehlt.');
  const row=records[index];
  // V8.0-ID: Abschluss = Ueberschreiben des Session-Eintrags -> ID bleibt, Rev+1.
  [['Ende',end],['Status','ABGESCHLOSSEN'],['Dauer_min',duration],['Anstrengung',checks[0]],['Energie',checks[1]],['Zufriedenheit',checks[2]],['Feedback',note],['Aktualisiert',end],['Rev',(Number(row[map.Rev])||0)+1]].forEach(function(pair){row[map[pair[0]]]=pair[1];});
  sh.getRange(index+2,1,1,h.length).setValues([row]);
  upsert_(ss,'Trainingsfeedback','Session_ID',session.Session_ID,{Datum:end,Woche:session.Woche,Einheit:session.Einheit,Session_RIR:checks[0],Trainingslust:checks[1],Bewertung:note,Quelle:'WEBAPP_V51',Session_ID:session.Session_ID});
  markReportsDirty_();
  return sessionSummary_(ss,session.Session_ID);
 });
}

function reopenSessionV51(sessionId){
 return withLock_(function(){
  const ss=installedSpreadsheet_(),s=getSession_(ss,sessionId),sh=requireSheet_(ss,'Trainingssessions');
  idColumns_(sh,['Rev']); // V8.0-ID
  const h=headers_(sh),map=headerMap_(h),rows=sh.getRange(2,1,sh.getLastRow()-1,h.length).getValues();
  const idx=rows.findIndex(function(x){return String(x[map.Session_ID])===String(sessionId);});if(idx<0)throw new Error('Session fehlt');
  // V8.0-ID: Reopen = Ueberschreiben des Session-Eintrags -> ID bleibt, Rev+1.
  rows[idx][map.Status]='IN_BEARBEITUNG';rows[idx][map.Rev]=(Number(rows[idx][map.Rev])||0)+1;rows[idx][map.Aktualisiert]=new Date();sh.getRange(idx+2,1,1,h.length).setValues([rows[idx]]);
  return {state:trainingState_(ss,s.Woche,null,s.Trainingsplan_ID),sessionId:sessionId};
 });
}

/** Verschiebt eine Session samt ihrer Saetze auf eine andere Woche/Einheit.
 *  Ohne targetPlanId innerhalb desselben Plans; mit targetPlanId planuebergreifend
 *  (V8.3: Session-ID, Trainingsplan_ID, Trainer_Plantab und die Satz-IDs/Uebungszuordnung
 *  werden auf den Ziel-Plan neu gebildet). */
function moveSession_(sessionId,week,unit,targetPlanId){
 week=Number(week);unit=String(unit||'').trim();
 if(!Number.isInteger(week)||week<1)throw new Error('Ungueltige Zielwoche.');
 if(!unit)throw new Error('Zieleinheit fehlt.');
 return withLock_(function(){
  const ss=installedSpreadsheet_(),s=getSession_(ss,sessionId);
  const planId=planNormalize_(s.Trainingsplan_ID);
  const targetId=planNormalize_(targetPlanId||planId);
  const crossPlan=targetId!==planId;
  const targetTemplateTab=crossPlan?String((plans_(ss).find(function(p){return planNormalize_(p.Trainingsplan_ID)===targetId;})||{}).Template_Tab||''):String(s.Trainer_Plantab||'');
  const sh=requireSheet_(ss,'Trainingssessions');
  idColumns_(sh,['Rev']); // V8.0-ID
  const h=headers_(sh),map=headerMap_(h);
  const rows=sh.getRange(2,1,sh.getLastRow()-1,h.length).getValues();
  const idx=rows.findIndex(function(x){return String(x[map.Session_ID])===String(sessionId);});
  if(idx<0)throw new Error('Session fehlt');
  const from={week:s.Woche,unit:s.Einheit};
  // V8.0-ID: Session-ID ist komposit aus Plan+Woche+Einheit — beim Verschieben aendert sich die ID
  // (neuer logischer Slot), Rev+1; Satz-IDs werden aus der neuen Session-ID neu gebildet.
  const newSessionId=sessionId_(planCodeOf_(ss,planId),week,unit);
  if(rows.some(function(x,i){return i!==idx&&String(x[map.Session_ID])===newSessionId;}))
    throw new Error('Ziel-Session '+newSessionId+' existiert bereits. Verschieben nicht moeglich.');
  rows[idx][map.Session_ID]=newSessionId;rows[idx][map.Woche]=week;rows[idx][map.Einheit]=unit;rows[idx][map.Rev]=(Number(rows[idx][map.Rev])||0)+1;
  if(crossPlan){rows[idx][map.Trainingsplan_ID]=targetId;rows[idx][map.Trainer_Plantab]=targetTemplateTab;}
  sh.getRange(idx+2,1,1,h.length).setValues([rows[idx]]);
  const zs=requireSheet_(ss,'Trainingssaetze'),hz=headers_(zs),mz=headerMap_(hz);
  const zrows=zs.getRange(2,1,zs.getLastRow()-1,hz.length).getValues();
  // V8.1: Ziel-Planzeilen der neuen Woche/Einheit laden, damit Satz-IDs ueber die Plan_ID
  // neu gebildet werden (doppelte Uebungen kollidieren sonst auf uebungsnamen-basierten IDs).
  const targetPlan=readObjects_(ss,'Trainingsplan_Coach').filter(function(p){
    return Number(p.Woche)===week&&String(p.Einheit)===unit&&planNormalize_(p.Trainingsplan_ID)===targetId&&v5Bool_(p.Aktiv);
  });
  if(crossPlan&&!targetPlan.length)throw new Error('Der Ziel-Plan '+targetId+' hat keine aktiven Planzeilen fuer Woche '+week+' Einheit '+unit+'. Zuerst den Plan des Trainers importieren (Menue Plan -> "Trainingsplaene aus Trainerdatei importieren").');
  const dirty=[];let unmatched=0;
  zrows.forEach(function(r,i){
   if(String(r[mz.Session_ID])===String(sessionId)){
     r[mz.Session_ID]=newSessionId;r[mz.Woche]=week;r[mz.Einheit]=unit;
     if(crossPlan)r[mz.Trainingsplan_ID]=targetId;
     const pr=targetPlan.find(function(p){return samePlanPosition_({Position:r[mz.Position],Uebung_ID:r[mz.Uebung_ID],Planposition_ID:r[mz.Planposition_ID],Trainingsplan_ID:r[mz.Trainingsplan_ID]},p)&&String(p.Uebung_ID)===String(r[mz.Uebung_ID]);})
            ||targetPlan.find(function(p){return Number(p.Position)===Number(r[mz.Position])&&trainerBacksyncNameKey_(String(p.Uebung))===trainerBacksyncNameKey_(String(r[mz.Uebung]));});
     if(crossPlan){
       if(pr){r[mz.Uebung_ID]=String(pr.Uebung_ID||r[mz.Uebung_ID]);r[mz.Planposition_ID]=String(pr.Planposition_ID||pr.Plan_ID||'');}
       else unmatched++;
     }
     // Fallback ohne Ziel-Planzeile: synthetische Planzeile aus Uebung+Position -> satzExerciseSegment_ haengt die Position an (kollisionsfrei bei Dup-Uebungen).
     r[mz.Record_ID]=satzIdForPlanRow_(newSessionId,pr||{Uebung:String(r[mz.Uebung]),Position:Number(r[mz.Position])},Number(r[mz.Satz_Nr]));
     dirty.push(i);
   }
  });
  writeChangedBlocks_(zs,2,zrows,dirty);
  logRuntime_('INFO','SESSION_MOVED',{sessionId:sessionId,newSessionId:newSessionId,planId:planId,targetPlanId:targetId,from:from,to:{week:week,unit:unit},sets:dirty.length,unmatchedPlanRows:unmatched});
  return {sessionId:newSessionId,from:from,to:{week:week,unit:unit},planId:targetId,movedSets:dirty.length,unmatchedPlanRows:unmatched};
 });
}

function recentSessionsV51(unit){
 const ss=installedSpreadsheet_();
 if(!ss.getSheetByName('Trainingssessions'))return [];
 return readSnapshotCached_(ss).sessions.filter(function(s){return !unit||String(s.Einheit)===String(unit);}) // V8.1: Lese-Cache
   .sort(function(a,b){return new Date(b.Beginn)-new Date(a.Beginn);})
   .slice(0,10).map(function(s){return {sessionId:String(s.Session_ID),unit:String(s.Einheit),week:Number(s.Woche),planId:planNormalize_(s.Trainingsplan_ID),trainerPlanTab:String(s.Trainer_Plantab||''),status:String(s.Status),begin:s.Beginn instanceof Date?Utilities.formatDate(s.Beginn,V5.TZ,'dd.MM.yyyy HH:mm'):String(s.Beginn)};});
}

function repsTarget_(value) {
  if(value instanceof Date && !isNaN(value.getTime())) {
    const a=value.getMonth()+1,b=value.getDate();
    return a<=b ? String(a)+'-'+String(b) : String(b)+'-'+String(a);
  }
  const str=String(value==null?'':value).trim();
  const m=str.match(/^\w{3}\s+\w{3}\s+\d+\s+\d{4}/);
  if(m){const d=new Date(str);if(!isNaN(d.getTime()))return repsTarget_(d);}
  const iso=str.match(/^\d{4}-(\d{2})-(\d{2})/);
  if(iso)return String(Math.min(+iso[1],+iso[2]))+'-'+String(Math.max(+iso[1],+iso[2]));
  return str;
}







/** M10 (V7.20.1): Ein lesender Aufruf legt hoechstens EINE neue Woche an.
 * Der Clientparameter kann den Plan nicht mehr um bis zu 104 Wochen erweitern. */

function getTrainingStateV52(week,planId) {
  planId=planNormalize_(planId);
  const ss=installedSpreadsheet_();
  let snap=readSnapshotCached_(ss); // V8.1: Lese-Cache (bei Schreibzugriff via Stamp ungueltig)
  const access=progressionAccess_(ss,snap,planId);
  const requested=Number(week);
  // Ohne explizite Woche wird die aktive Woche (Aktive_Woche_Override bzw. Startdatum)
  // geladen, begrenzt auf die hoechste definierte Woche des Plans — nicht auf unlockedWeek.
  // Die Sperre gegen zu fruehes Starten greift ohnehin in openSessionV52 (TRAINING_WEEK_LOCKED).
  const target=Number.isInteger(requested)&&requested>=1?Math.min(requested,access.unlockedWeek):Math.min(activeWeek_(ss,snap.plan),access.maxDefinedWeek||access.unlockedWeek);
  const state=trainingState_(ss,target,snap,planId);
  state.maxWeek=Math.max(access.unlockedWeek,access.maxDefinedWeek||0,state.week);
  state.planId=planId;
  state.unlockedWeek=access.unlockedWeek;
  state.completedWeeks=access.completedWeeks;
  return state;
}
function openSessionV52(unit,week,trainerPlanTab,planId){
  planId=planNormalize_(planId);
  const ss=installedSpreadsheet_(),snap=readSnapshot_(ss),access=progressionAccess_(ss,snap,planId); // V8.1 Review: Wochen-Sperre (Security) bewusst FRISCH lesen, nicht aus Cache
  const requested=Number(week);
  if(!Number.isInteger(requested)||requested<1)throw new Error('TRAINING_WEEK_INVALID: Bitte eine gueltige Trainingswoche auswaehlen.');
  if(requested>access.unlockedWeek)throw new Error('TRAINING_WEEK_LOCKED: Woche '+requested+' ist noch nicht freigegeben. Bitte zuerst Woche '+access.unlockedWeek+' vollstaendig abschliessen.');
  // V7.29.21: Wird kein Plantab übergeben, löst der Server ihn aus Plan + Woche auf
  // (Basis-Tab für Wochen 1-10, Wochenbereichs-Tab für 11-20) — siehe Trainingsplaene.Template_Tab.
  if(!String(trainerPlanTab||'').trim()){
    const tid=trainerFileId_();
    if(!tid)throw new Error('Trainerdatei ist nicht verbunden. Bitte zuerst im Trainingstagebuch-Menü verbinden.');
    const info=trainerBacksyncSheetForWeek_(SpreadsheetApp.openById(tid),requested,planId);
    if(!info||!info.sheet)throw new Error('Kein Trainer-Plantab für Woche '+requested+' und Plan '+planId+' gefunden.');
    trainerPlanTab=info.sheet.getName();
  }
  const state=trainingState_(ss,requested,snap,planId);
  const target=requested;
  return openSessionV51(unit,target,trainerPlanTab,state,ss,planId);
}

function historyData_(ss,setsIn) {
 const sets=(setsIn||readObjects_(ss,'Trainingssaetze')).filter(function(x){return v5Bool_(x.Aktiv)&&Number(x.Woche)>0&&Number(x.Satz_Nr)>0;});
 const grouped={};
 sets.forEach(function(s){
  const key=planNormalize_(s.Trainingsplan_ID)+'|'+String(s.Einheit)+'|'+String(s.Uebung_ID)+'|'+Number(s.Woche);
  const g=grouped[key]||(grouped[key]={week:Number(s.Woche),unit:String(s.Einheit),exercise:String(s.Uebung_ID),planId:planNormalize_(s.Trainingsplan_ID),volume:0,hasVolume:false});
  const v=v5Number_(s.Volumen_kg);
  if(v!=null){g.volume+=v;g.hasVolume=true;}
 });
 const byExercise={};Object.keys(grouped).forEach(function(k){const g=grouped[k],ekey=g.planId+'|'+g.unit+'|'+g.exercise;(byExercise[ekey]||(byExercise[ekey]=[])).push(g);});
 const trend={};Object.keys(byExercise).forEach(function(key){
  const arr=byExercise[key].sort(function(a,b){return a.week-b.week;});
  arr.forEach(function(g,i){const prev=i>0?arr[i-1]:null;let pct=null,label='—';
   if(prev&&g.hasVolume&&prev.hasVolume&&prev.volume>0){pct=Math.round((g.volume/prev.volume-1)*1000)/10;label=pct>2?'↑':pct< -2?'↓':'→';}
   trend[key+'|'+g.week]={label:label,pct:pct};
  });
 });
 return sets.sort(function(a,b){return Number(a.Woche)-Number(b.Woche)||String(a.Einheit).localeCompare(String(b.Einheit))||Number(a.Position)-Number(b.Position)||Number(a.Satz_Nr)-Number(b.Satz_Nr);}).map(function(s){
  const tr=trend[planNormalize_(s.Trainingsplan_ID)+'|'+String(s.Einheit)+'|'+String(s.Uebung_ID)+'|'+Number(s.Woche)]||{label:'—',pct:null};
  return {week:Number(s.Woche),planId:planNormalize_(s.Trainingsplan_ID),unit:String(s.Einheit),exercise:String(s.Uebung),exerciseId:String(s.Uebung_ID),position:Number(s.Position),set:Number(s.Satz_Nr),weight:v5Number_(s.Gewicht_kg),reps:v5Number_(s.Wiederholungen),rir:v5Number_(s.RIR),date:v5Iso_(s.Datum),sessionId:String(s.Session_ID||''),source:String(s.Quelle||''),volume:v5Number_(s.Volumen_kg),trend:tr.label,trendPct:tr.pct};
 });
}

function getTrainingHistoryV52(filters){
 const ss=installedSpreadsheet_(),f=filters||{};
 return historyData_(ss,readSnapshotCached_(ss).sets).filter(function(x){return (!f.planId||planNormalize_(f.planId)===x.planId)&&(!f.week||Number(f.week)===x.week)&&(!f.unit||String(f.unit)===x.unit)&&(!f.exerciseId||String(f.exerciseId)===x.exerciseId);});
}

function getHistoryAppUrlV53() {
  const url = ScriptApp.getService().getUrl();
  if (!url) return '';
  return url + (url.indexOf('?') === -1 ? '?' : '&') + 'view=history';
}

function getSessionExerciseRowsV74(sessionId,planId) {
  const ss=installedSpreadsheet_();
  const snap=readSnapshotCached_(ss); // V8.1: Lese-Cache
  const session=(snap.sessions||[]).find(function(x){return String(x.Session_ID)===String(sessionId);});
  if(!session)throw new Error('Session nicht gefunden. Bitte neu öffnen.');
  const plan=(snap.plan||[]).find(function(p){
    return String(p.Plan_ID)===String(planId)&&Number(p.Woche)===Number(session.Woche)&&String(p.Einheit)===String(session.Einheit)&&planNormalize_(p.Trainingsplan_ID)===planNormalize_(session.Trainingsplan_ID);
  });
  if(!plan){
    Logger.log('V7.18 EXERCISE_MISMATCH session='+String(sessionId)+' week='+session.Woche+' unit='+session.Einheit+' plan='+String(planId));
    throw new Error('Die Übung passt nicht mehr zur geöffneten Session. Bitte Trainingsansicht neu laden.');
  }
  const matching=(snap.sets||[]).filter(function(s){
    return v5Bool_(s.Aktiv)&&String(s.Session_ID||'')===String(sessionId)&&
      Number(s.Woche)===Number(session.Woche)&&String(s.Einheit)===String(session.Einheit)&&
      String(s.Uebung_ID)===String(plan.Uebung_ID)&&samePlanPosition_(s,plan);
  });
  const byNumber=new Map();
  matching.forEach(function(s){const n=Number(s.Satz_Nr);if(n>=1&&n<=20)byNumber.set(n,s);});
  const sets=Array.from(byNumber.keys()).sort(function(a,b){return a-b;}).map(function(n){
    const s=byNumber.get(n);
    return {set:n,weight:v5Number_(s.Gewicht_kg),reps:v5Number_(s.Wiederholungen),rir:v5Number_(s.RIR),note:String(s.Notiz||'')};
  });
  return {sessionId:String(sessionId),planId:String(planId),sets:sets,ignoredOtherSessions:true};
}

/** V8.0-ID: Wertevergleich Satz-Zeile <-> erwartet (Gewicht/Wdh/RIR/Notiz) fuer Idempotenz vs. Overwrite. */
function sameSetValuesV8_(r,expected,map){
  return v5Number_(r[map.Gewicht_kg])===expected.Gewicht_kg&&
         v5Number_(r[map.Wiederholungen])===expected.Wiederholungen&&
         v5Number_(r[map.RIR])===expected.RIR&&
         String(r[map.Notiz]||'')===String(expected.Notiz||'');
}

function samePlanPosition_(set,plan){
  if(planNormalize_(set.Trainingsplan_ID)!==planNormalize_(plan.Trainingsplan_ID))return false;
  const a=String(set.Planposition_ID||''),b=String(plan.Planposition_ID||'');
  if(a&&b)return a===b;
  return Number(set.Position)===Number(plan.Position)&&String(set.Uebung_ID)===String(plan.Uebung_ID);
}

/** M7 (V7.20.1): Trainer-importierte Saetze (TRAINER_V719) zaehlen ebenfalls als Trainingsfortschritt. */






/** Read-only session metadata: started sessions remain visible even before the first set. */
function attachOpenSessions_(units,sessions,week){
  units.forEach(function(unit){
    unit.openSessions=(sessions||[]).filter(function(s){return Number(s.Woche)===Number(week)&&String(s.Einheit)===String(unit.code)&&String(s.Status)==='IN_BEARBEITUNG';})
      .map(function(s){return {sessionId:String(s.Session_ID),trainerPlanTab:String(s.Trainer_Plantab||''),begin:s.Beginn instanceof Date?s.Beginn.toISOString():String(s.Beginn||'')};})
      .sort(function(a,b){return b.begin.localeCompare(a.begin)||a.sessionId.localeCompare(b.sessionId);});
    if(unit.openSessions.length)unit.status='GESTARTET';
  });return units;
}
/** Resume without changing status, start time, bound tab or stored sets. */
function resumeOpenSessionV723(sessionId,week,unit){
  const ss=installedSpreadsheet_(),session=readSnapshotCached_(ss).sessions.find(function(x){return String(x.Session_ID)===String(sessionId);}); // V8.1: Lese-Cache
  if(!session)throw new Error('Session nicht gefunden. Bitte neu öffnen.');
  if(String(session.Status)!=='IN_BEARBEITUNG')throw new Error('SESSION_NOT_OPEN: Diese Session ist nicht mehr gestartet. Bitte neu laden.');
  if(Number(session.Woche)!==Number(week)||String(session.Einheit)!==String(unit))throw new Error('SESSION_SELECTION_CHANGED: Woche oder Einheit stimmen nicht mit der Session ueberein.');
  return {sessionId:String(session.Session_ID),week:Number(session.Woche),unit:String(session.Einheit),trainerPlanTab:String(session.Trainer_Plantab||'')};
}
