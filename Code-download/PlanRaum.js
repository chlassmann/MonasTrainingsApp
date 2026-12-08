// =================== PlanRaum.gs ===================
// V7.29: Hierarchie Trainingsplan > Woche > Tag (Einheit) > Uebung > Satz.
// Wochen zaehlen global ueber alle Plaene; die Progressionsfreigabe gilt je Plan.
// Fehlende oder leere Plan_ID bedeutet immer den Hauptplan ('MAIN').
// Bestandsdaten bleiben ohne Nacharbeit gueltig (Migration nur: Spalten + Registry anlegen).

const PLAN_RAUM_V729 = Object.freeze({
  SHEET: 'Trainingsplaene',
  MAIN: 'MAIN',
  headers: ['Trainingsplan_ID','Code','Bezeichnung','Template_Tab','Aktiv','Erstellt']
});

function planNormalize_(value){ return String(value==null?'':value).trim() || PLAN_RAUM_V729.MAIN; }
function planIsMain_(planId){ return planNormalize_(planId)===PLAN_RAUM_V729.MAIN; }

function planRegistrySheet_(ss){
  let sh=ss.getSheetByName(PLAN_RAUM_V729.SHEET);
  if(!sh){
    sh=ss.insertSheet(PLAN_RAUM_V729.SHEET);
    sh.getRange(1,1,1,PLAN_RAUM_V729.headers.length).setValues([PLAN_RAUM_V729.headers]);
    styleHeader_(sh.getRange(1,1,1,PLAN_RAUM_V729.headers.length));
    sh.setFrozenRows(1);
  } else {
    idColumns_(sh,PLAN_RAUM_V729.headers);
  }
  if(!sh.isSheetHidden())sh.hideSheet();
  return sh;
}

/** Aktive Plaeene als Objekte; Hauptplan immer vorhanden. */
function plans_(ss){
  const sh=ss.getSheetByName(PLAN_RAUM_V729.SHEET);
  const rows=sh?readObjects_(ss,PLAN_RAUM_V729.SHEET):[];
  rows.forEach(function(r){if(!r.Trainingsplan_ID)r.Trainingsplan_ID=String(r.Plan_ID||'');});
  const plans=rows.filter(function(p){return v5Bool_(p.Aktiv)===true||String(p.Aktiv).toLowerCase()==='true';});
  if(!plans.some(function(p){return planNormalize_(p.Trainingsplan_ID)===PLAN_RAUM_V729.MAIN;})){
    plans.unshift({Trainingsplan_ID:PLAN_RAUM_V729.MAIN,Code:PLAN_RAUM_V729.MAIN,Bezeichnung:'Hauptplan',Template_Tab:'',Aktiv:true});
  }
  return plans;
}

function planById_(ss,planId){
  const wanted=planNormalize_(planId);
  return plans_(ss).find(function(p){return planNormalize_(p.Trainingsplan_ID)===wanted;}) || null;
}

/** Basisblatt (Wochen 1-10) eines Plans in der Trainerdatei.
 * MAIN: klassische Vorlage (Template-Regex). Andere: registrierter Template-Tab, tolerant verglichen. */
function planBaseSheet_(target,plan){
  if(!plan||planIsMain_(plan.Trainingsplan_ID))return originalSyncOriginalSheet_(target);
  const wanted=trainerPlanTabKey_(plan.Template_Tab);
  const exact=String(plan.Template_Tab||'').trim()?target.getSheetByName(String(plan.Template_Tab).trim()):null;
  if(exact)return exact;
  const match=target.getSheets().find(function(sh){return trainerPlanTabKey_(sh.getName())===wanted;});
  if(!match)throw new Error('Template-Tab des Plans fehlt in der Trainerdatei: '+String(plan.Template_Tab||plan.Bezeichnung));
  return match;
}

/** Wochenblockname eines Plans (Wochen > 10). MAIN behaelt den historischen Namen. */
function planWeekSheetName_(plan,first){
  const last=first+9;
  if(!plan||planIsMain_(plan.Trainingsplan_ID))return originalSyncTenWeekName_(first);
  return 'TP-'+String(plan.Code||plan.Plan_ID)+' Woche '+first+'-'+last;
}

function planWeekSheetRegex_(plan,first){
  const last=first+9;
  if(!plan||planIsMain_(plan.Trainingsplan_ID))return originalSyncWeekSheetRegex_(first);
  const code=String(plan.Code||plan.Plan_ID).replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
  return new RegExp('^TP-'+code+'\\s*[-\\u2013]?\\s*Woche\\s+'+first+'\\s*[-\\u2013]\\s*'+last+'$','i');
}

function planFindWeekSheet_(target,plan,first){
  if(!plan||planIsMain_(plan.Trainingsplan_ID))return originalSyncFindWeekSheet_(target,first);
  const canonical=planWeekSheetName_(plan,first);
  const exact=target.getSheetByName(canonical);
  if(exact)return {sheet:exact,name:exact.getName()};
  const re=planWeekSheetRegex_(plan,first);
  const match=target.getSheets().find(function(sh){return re.test(String(sh.getName()).trim());});
  return match?{sheet:match,name:match.getName()}:null;
}

/** Klassifiziert ein Trainerblatt: (planId, ersteWoche des Blocks) oder null.
 * String-Vergleich basisiert auf der Plan-Registry;<main> erkennt Vorlage und Wochenblöcke. */
function planClassifySheet_(target,ss,sheet){
  const name=String(sheet.getName()||'').trim();
  const plans=plans_(ss);
  for(var i=0;i<plans.length;i++){
    const plan=plans[i];
    if(planIsMain_(plan.Trainingsplan_ID)){
      if(originalSyncOriginalSheet_(target).getSheetId()===sheet.getSheetId())return {planId:PLAN_RAUM_V729.MAIN,first:1};
      const m=name.match(/^Trainingsplan\s*-?\s*Woche\s+(\d+)\s*[-\u2013]\s*(\d+)$/i);
      if(m&&Number(m[2])===Number(m[1])+9)return {planId:PLAN_RAUM_V729.MAIN,first:Number(m[1])};
    } else {
      if(planBaseSheet_(target,plan).getSheetId()===sheet.getSheetId())return {planId:planNormalize_(plan.Trainingsplan_ID),first:1};
      const generic=new RegExp('^TP-'+String(plan.Code||plan.Plan_ID).replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+'\\s*[-\\u2013]?\\s*Woche\\s+(\\d+)\\s*[-\\u2013]\\s*(\\d+)$','i');
      const m3=name.match(generic);
      if(m3&&Number(m3[2])===Number(m3[1])+9)return {planId:planNormalize_(plan.Trainingsplan_ID),first:Number(m3[1])};
    }
  }
  return null;
}

/** Plan-ID-Suffix fuer Property-Keys. MAIN bleibt ohne Suffix (Bestandsdaten). */
function planPropSuffix_(planId){
  return planIsMain_(planId)?'':'__'+planNormalize_(planId);
}

function planScopedKey_(key,planId){
  return key+planPropSuffix_(planId);
}

function GET_PLANS_V728(){
  const ss=installedSpreadsheet_();
  const snap=(function(){try{return readSnapshotCached_(ss);}catch(e){return null;}})();
  const lastByPlan={};
  (snap&&snap.sets||[]).forEach(function(s){
    if(!v5Bool_(s.Aktiv))return;
    const d=s.Datum instanceof Date?s.Datum:new Date(s.Datum);
    const t=(d&&!isNaN(d.getTime()))?d.getTime():0;
    const id=planNormalize_(s.Trainingsplan_ID);
    if(t&&(!lastByPlan[id]||t>lastByPlan[id]))lastByPlan[id]=t;
  });
  return plans_(ss).map(function(p){
    const planId=planNormalize_(p.Trainingsplan_ID),t=lastByPlan[planId];
    return {planId:planId,code:String(p.Code||''),label:String(p.Bezeichnung||p.Code||p.Plan_ID),templateTab:String(p.Template_Tab||''),lastActivity:t?new Date(t).toISOString():''};
  });
}

function PLAN_ANLEGEN_V729(){
  requireMenuContext_();
  const ui=SpreadsheetApp.getUi();
  ui.alert('Plan registrieren','Dieser Menuepunkt erstellt KEINEN neuen Trainingsplan. Er verknuepft einen bereits in der Trainerdatei vorhandenen Tab als eigenen Plan-Raum. Bevorzugt: "Trainingsplaene aus Trainerdatei importieren".',ui.ButtonSet.OK);
  // V8.0-ID: Kurzcode ohne Unterstrich — "_" ist Trennzeichen im ID-Schema (IdSchema.gs) und wuerde IDs mehrdeutig machen.
  const code=uiPrompt_('Plan-Kurzcode','Nur Grossbuchstaben, Zahlen oder Minus; 2-20 Zeichen, z. B. REGEN-RA (kein Unterstrich: kollidiert mit dem ID-Trennzeichen "_")');
  if(!/^[A-Z0-9-]{2,20}$/.test(code))throw new Error('Ungueltiger Kurzcode: nur Grossbuchstaben, Zahlen, Minus (2-20 Zeichen, kein Unterstrich).');
  const label=uiPrompt_('Bezeichnung des Plans','Z. B. Regeneration Rechter Arm');
  if(!label)throw new Error('Bezeichnung fehlt.');
  const tab=uiPrompt_('Vorhandener Tab in der Trainerdatei','Exakter Name des bereits existierenden Blatts, z. B. Trainingsplan- REGEN-RA (max. '+V5.TAB_NAME_MAX+' Zeichen, sonst XLSX-kompatibel kurz halten). Der Tab muss bereits vorhanden sein; nichts wird angelegt.');
  if(!tab)throw new Error('Tab fehlt.');
  if(String(tab).trim().length>V5.TAB_NAME_MAX)throw new Error('Tab-Name zu lang ('+String(tab).trim().length+' Zeichen). Maximal '+V5.TAB_NAME_MAX+' Zeichen, damit XLSX-Exporte den Namen nicht abschneiden.');
  const ss=installedSpreadsheet_();
  const existing=plans_(ss);
  if(existing.some(function(p){return String(p.Code||'').toUpperCase()===code.toUpperCase()||planNormalize_(p.Trainingsplan_ID)===code.toUpperCase();}))
    throw new Error('Kurzcode existiert bereits.');
  planRegistrySheet_(ss);
  appendObjects_(ss,PLAN_RAUM_V729.SHEET,[{Trainingsplan_ID:'PLAN-'+Utilities.getUuid(),Code:code,Bezeichnung:label,Template_Tab:tab,Aktiv:true,Erstellt:new Date()}]);
  return {status:'REGISTRIERT',code:code,label:label,templateTab:tab};
}

/* V8.3: Wochen eines Plans auf einen anderen Plan umhaengen (kontrollierte Bereinigung von
   Dubletten, die entstehen, wenn ein Trainer-Wochenblock zunaechst als MAIN importiert und
   der Inhalt spaeter als eigener Plan registriert wurde, z. B. MAIN Wochen 11-16 -> FORTSETZUNG).
   Existiert im Ziel-Plan bereits die passende Planzeile, gilt der Quell-Eintrag als Dublikat
   und wird nur deaktiviert (Swaetzen und Sessions behalten ihre Ziel-IDs). Fehlt die Zielzeile,
   wird die Quellzeile remappt (Trainingsplan_ID + Woche, Satz-/Session-IDs neu aufgebaut).
   Sperren-/Baseline-Marker der betroffenen Wochen werden mit aufgeraeumt. */
function planMoveResolvePlan_(plansList,input){
  const raw=String(input==null?'':input).trim();
  if(!raw)return PLAN_RAUM_V729.MAIN;
  const norm=planNormalize_(raw);
  const hit=plansList.find(function(p){
    return planNormalize_(p.Trainingsplan_ID)===norm||
      String(p.Code||'').trim().toUpperCase()===raw.toUpperCase()||
      String(p.Bezeichnung||'').trim()===raw;
  });
  if(!hit)throw new Error('Plan nicht gefunden (Registry-ID, Code oder Bezeichnung): '+raw);
  return planNormalize_(hit.Trainingsplan_ID);
}

function planMoveFlag_(flags,flag){
  const s=String(flags==null?'':flags).trim();
  return (s?s+' | ':'')+flag;
}

function planMoveTargetPlanRow_(planRows,targetId,mappedWeek,unit,position){
  return planRows.find(function(p){
    return planNormalize_(p.Trainingsplan_ID)===targetId&&originalSyncActive_(p.Aktiv)&&
      Number(p.Woche)===mappedWeek&&String(p.Einheit)===String(unit)&&Number(p.Position)===Number(position);
  })||null;
}

function planMoveAnalyze_(ss,sourceId,fromWeek,toWeek,targetId,offset){
  const planRows=readObjects_(ss,'Trainingsplan_Coach',true);
  const setRows=readObjects_(ss,'Trainingssaetze',true);
  const sessionRows=readObjects_(ss,'Trainingssessions',true);
  const statusRows=(function(){try{return readObjects_(ss,'Trainingsstatus',true);}catch(e){return [];}})();
  const samePlan=function(row,id){return planNormalize_(row.Trainingsplan_ID)===planNormalize_(id);};
  const inRange=function(w){const n=Number(w);return Number.isInteger(n)&&n>=fromWeek&&n<=toWeek;};
  const targetCode=planCodeOf_(ss,targetId);
  const targetTemplateTab=(plans_(ss).find(function(p){return planNormalize_(p.Trainingsplan_ID)===targetId;})||{}).Template_Tab||'';
  const targetSessionsByWeekUnit=new Map();
  sessionRows.forEach(function(s){
    if(!samePlan(s,targetId))return;
    const key=Number(s.Woche)+'|'+String(s.Einheit);
    if(!targetSessionsByWeekUnit.has(key))targetSessionsByWeekUnit.set(key,s);
  });
  const targetSetsBySlot=new Set();
  setRows.forEach(function(s){
    if(!samePlan(s,targetId)||!originalSyncActive_(s.Aktiv))return;
    targetSetsBySlot.add(Number(s.Woche)+'|'+String(s.Einheit)+'|'+Number(s.Position)+'|'+Number(s.Satz_Nr));
  });
  const planMoves=[],planDupes=[],setMoves=[],setDupes=[],sessions=[];
  planRows.forEach(function(p){
    if(!samePlan(p,sourceId)||!originalSyncActive_(p.Aktiv)||!inRange(p.Woche))return;
    const mapped=Number(p.Woche)+offset;
    if(mapped<1)throw new Error('Zielwoche '+mapped+' ungueltig fuer Woche '+p.Woche+' (Offset '+offset+').');
    const target=planMoveTargetPlanRow_(planRows,targetId,mapped,String(p.Einheit),Number(p.Position));
    const entry={row:p.__row,week:Number(p.Woche),mapped:mapped,unit:String(p.Einheit),position:Number(p.Position),
      uebung:String(p.Uebung||''),targetPlanId:String(target?target.Plan_ID:''),nameMatches:!target||trainerBacksyncNameKey_(target.Uebung)===trainerBacksyncNameKey_(p.Uebung)};
    if(target)planDupes.push(entry);else planMoves.push(entry);
  });
  const movedUnits=new Set();
  setRows.forEach(function(s){
    if(!samePlan(s,sourceId)||!originalSyncActive_(s.Aktiv)||!inRange(s.Woche))return;
    const mapped=Number(s.Woche)+offset;
    const unit=String(s.Einheit),satz=Number(s.Satz_Nr);
    const slot=mapped+'|'+unit+'|'+Number(s.Position)+'|'+satz;
    const targetPlan=planMoveTargetPlanRow_(planRows,targetId,mapped,unit,Number(s.Position));
    const sourceSession=sessionRows.find(function(x){return samePlan(x,sourceId)&&Number(x.Woche)===Number(s.Woche)&&String(x.Einheit)===unit;})||null;
    const entry={row:s.__row,week:Number(s.Woche),mapped:mapped,unit:unit,position:Number(s.Position),satz:satz,
      recordId:String(s.Record_ID||''),source:s,targetPlan:targetPlan,sourceSession:sourceSession};
    if(targetSetsBySlot.has(slot)){
      setDupes.push(entry);
      return;
    }
    setMoves.push(entry);
    movedUnits.add(mapped+'|'+unit);
  });
  sessionRows.forEach(function(x){
    if(!samePlan(x,sourceId)||!inRange(x.Woche))return;
    const mapped=Number(x.Woche)+offset;
    const key=mapped+'|'+String(x.Einheit);
    const target=targetSessionsByWeekUnit.get(key)||null;
    sessions.push({row:x.__row,week:Number(x.Woche),mapped:mapped,unit:String(x.Einheit),status:String(x.Status||''),
      source:x,target:target,create:!target&&movedUnits.has(key)});
  });
  const statusHits=statusRows.filter(function(r){return samePlan(r,sourceId)&&inRange(r.Woche);}).map(function(r){return r.__row;});
  const inactiveCounts={plan:0,sets:0,sessions:0};
  planRows.forEach(function(p){if(samePlan(p,sourceId)&&!originalSyncActive_(p.Aktiv)&&inRange(p.Woche))inactiveCounts.plan++;});
  setRows.forEach(function(s){if(samePlan(s,sourceId)&&!originalSyncActive_(s.Aktiv)&&inRange(s.Woche))inactiveCounts.sets++;});
  sessionRows.forEach(function(x){if(samePlan(x,sourceId)&&inRange(x.Woche)&&String(x.Status||'')!=='UMGEHAENGT_V83')inactiveCounts.sessions++;});
  return {inactiveCounts:inactiveCounts,planRows:planRows,setRows:setRows,sessionRows:sessionRows,targetCode:targetCode,targetTemplateTab:targetTemplateTab,
    planMoves:planMoves,planDupes:planDupes,setMoves:setMoves,setDupes:setDupes,sessions:sessions,statusHits:statusHits,
    weeks:[...new Set([].concat(planMoves,planDupes).map(function(e){return e.week;}).concat(setMoves.map(function(e){return e.week;})).concat(setDupes.map(function(e){return e.week;})).concat(sessions.map(function(e){return e.week;})))].sort(function(a,b){return a-b;})};
}

function PLAN_MOVE_WEEKS_V83(){
  requireMenuContext_();
  const ui=SpreadsheetApp.getUi();
  ui.alert('Wochen auf anderen Plan umhaengen',
    'Verschiebt Wochen eines Quell-Plans auf einen Ziel-Plan oder deaktiviert Quell-Duplikate, '+
    'wenn der Ziel-Plan die Woche bereits enthaelt. Anwendung: MAIN-Wochen, die aus einem '+
    'Wochenblock-Tab (z. B. "Trainingsplan- Woche 11-20") importiert wurden, auf den dort '+
    'registrierten Folge-Plan umhaengen. Zuerst erscheint eine Vorschau.',ui.ButtonSet.OK);
  const ss=installedSpreadsheet_();
  const plansList=plans_(ss);
  const sourceId=planMoveResolvePlan_(plansList,uiPrompt_('Quell-Plan (Registry-ID oder Code; leer = MAIN)','MAIN'));
  const fromWeek=uiNum_('Erste Quell-Woche',1);
  const toWeek=uiNum_('Letzte Quell-Woche',fromWeek);
  const targetId=planMoveResolvePlan_(plansList,uiPrompt_('Ziel-Plan (Registry-ID oder Code)','FORTSETZUNG'));
  if(planNormalize_(targetId)===planNormalize_(sourceId))throw new Error('Quell- und Ziel-Plan sind identisch.');
  const targetFrom=uiNum_('Ziel-Startwoche: Die Quell-Woche '+fromWeek+' wird zu dieser Woche im Ziel-Plan',1);
  const offset=targetFrom-fromWeek;
  const a=planMoveAnalyze_(ss,sourceId,fromWeek,toWeek,targetId,offset);
  if(!a.planMoves.length&&!a.planDupes.length&&!a.setMoves.length&&!a.setDupes.length&&!a.sessions.length)
    throw new Error('Keine aktiven Zeilen des Plans '+sourceId+' in den Wochen '+fromWeek+'-'+toWeek+' gefunden. '+
      'Inaktive/verbleibende Reste in dem Bereich: '+a.inactiveCounts.plan+' Planzeilen, '+a.inactiveCounts.sets+' Saetze, '+
      a.inactiveCounts.sessions+' Sessions. Inaktive Planzeilen und Saetze blockieren den Abgleich nicht; offene Sessions ggf. manuell pruefen (Plan -> Sessions oeffnen).');
  const nameMismatches=[].concat(a.planMoves,a.planDupes).filter(function(e){return !e.nameMatches;}).length;
  const summary='Vorschau (nichts geschrieben):\n\n'+
    'Planzeilen: '+a.planDupes.length+' Dublikate deaktivieren, '+a.planMoves.length+' umhaengen'+
    (nameMismatches?' ('+nameMismatches+' mit abweichendem Uebungsnamen!)':'')+'\n'+
    'Saetze: '+a.setDupes.length+' Dublikate deaktivieren, '+a.setMoves.length+' umhaengen\n'+
    'Sessions: '+a.sessions.filter(function(s){return s.create;}).length+' im Ziel anlegen, '+a.sessions.length+' Quell-Sessions abschliessen\n'+
    'Statuszeilen markiert: '+a.statusHits.length+'\n'+
    'Betroffene Wochen: '+(a.weeks.join(', ')||'keine');
  if(ui.alert('Wochen umhaengen?',summary,ui.ButtonSet.YES_NO)!==ui.Button.YES)
    throw new Error('Abgebrochen: Es wurde nichts veraendert.');
  const result=planMoveApply_(ss,sourceId,targetId,offset,a);
  Logger.log(JSON.stringify(result));
  ui.alert('Umhaengen abgeschlossen',
    'Planzeilen: '+result.planDeactivated+' deaktiviert, '+result.planMoved+' umgehaengt\n'+
    'Saetze: '+result.setsDeactivated+' deaktiviert, '+result.setsMoved+' umgehaengt\n'+
    'Sessions: '+result.sessionsCreated+' angelegt, '+result.sessionsMarked+' markiert\n'+
    'Pruefblatt-Zeilen: '+result.reviewMarked+' | Marker aufgeraeumt: '+result.markersCleaned+"\n"+
    (result.notes.length?'Hinweise:\n'+result.notes.slice(0,10).join('\n'):''),ui.ButtonSet.OK);
  return result;
}

function planMoveApply_(ss,sourceId,targetId,offset,a){
  const notes=[];
  const planSheet=requireSheet_(ss,'Trainingsplan_Coach');
  const setSheet=requireSheet_(ss,'Trainingssaetze');
  const sessionSheet=requireSheet_(ss,'Trainingssessions');
  const planCol=headerMap_(headers_(planSheet)),setCol=headerMap_(headers_(setSheet)),sessionCol=headerMap_(headers_(sessionSheet));
  let planDeactivated=0,planMoved=0;
  a.planDupes.forEach(function(e){
    if(!e.nameMatches)notes.push('W'+e.week+' '+e.unit+' P'+e.position+': Ziel-Uebung weicht ab ("'+e.uebung+'") - Dublikat deaktiviert, Ziel pruefen.');
    planSheet.getRange(e.row,planCol.Aktiv+1).setValue(false);
    planSheet.getRange(e.row,planCol.Qualitaetsflags+1).setValue(planMoveFlag_(a.planRows.find(function(p){return p.__row===e.row;}).Qualitaetsflags,'V83_DUPLIKAT_DEAKTIVIERT'));
    planDeactivated++;
  });
  a.planMoves.forEach(function(e){
    planSheet.getRange(e.row,planCol.Trainingsplan_ID+1).setValue(targetId);
    planSheet.getRange(e.row,planCol.Woche+1).setValue(e.mapped);
    planSheet.getRange(e.row,planCol.Qualitaetsflags+1).setValue(planMoveFlag_(a.planRows.find(function(p){return p.__row===e.row;}).Qualitaetsflags,'V83_UMGEHAENGT'));
    planMoved++;
  });
  const sessionIds=new Map();
  a.sessions.forEach(function(s){
    if(s.target)sessionIds.set(s.week+'|'+s.unit,String(s.target.Session_ID||''));
  });
  a.sessions.filter(function(s){return s.create;}).forEach(function(s){
    const id=sessionId_(a.targetCode,s.mapped,s.unit);
    if(sessionSheet.getLastRow()>1&&sessionSheet.getRange(2,1,sessionSheet.getLastRow()-1,1).getValues().some(function(r){return String(r[0])===id;}))
      throw new Error('Session '+id+' existiert bereits im Ziel-Plan; Import abgebrochen. Bitte manuell pruefen.');
    const o=Object.assign({},s.source);
    o.Session_ID=id;o.Rev=1;o.Trainingsplan_ID=targetId;o.Woche=s.mapped;
    o.Trainer_Plantab=a.targetTemplateTab;o.Aktualisiert=new Date();
    if(!o.Beginn)o.Beginn=new Date();
    appendObjects_(ss,'Trainingssessions',[o]);
    sessionIds.set(s.week+'|'+s.unit,id);
  });
  const newSets=[];
  a.setMoves.forEach(function(e){
    let sessionId=sessionIds.get(e.week+'|'+e.unit)||'';
    if(!sessionId){sessionId=sessionId_(a.targetCode,e.mapped,e.unit);sessionIds.set(e.week+'|'+e.unit,sessionId);}
    const o=Object.assign({},e.source);
    o.Trainingsplan_ID=targetId;o.Woche=e.mapped;o.Session_ID=sessionId;
    if(e.targetPlan){o.Uebung_ID=String(e.targetPlan.Uebung_ID||e.source.Uebung_ID);o.Planposition_ID=String(e.targetPlan.Planposition_ID||e.targetPlan.Plan_ID||'');}
    o.Qualitaetsflags=planMoveFlag_(e.source.Qualitaetsflags,'V83_UMGEHAENGT');
    o.Aktiv=true;
    o.Record_ID=isCompositeId_(e.recordId)&&e.targetPlan?
      satzIdForPlanRow_(sessionId,e.targetPlan,e.satz):
      (isCompositeId_(e.recordId)?satzId_(exerciseId_(sessionId,satzExerciseSegment_(e.targetPlan||e.source)),e.satz):'MV83-'+Utilities.getUuid());
    newSets.push(o);
  });
  let setsDeactivated=0,setsMoved=0;
  a.setMoves.forEach(function(e){
    setSheet.getRange(e.row,setCol.Aktiv+1).setValue(false);
    setSheet.getRange(e.row,setCol.Qualitaetsflags+1).setValue(planMoveFlag_(e.source.Qualitaetsflags,'V83_UMGEHAENGT'));
    setsDeactivated++;
  });
  a.setDupes.forEach(function(e){
    setSheet.getRange(e.row,setCol.Aktiv+1).setValue(false);
    setSheet.getRange(e.row,setCol.Qualitaetsflags+1).setValue(planMoveFlag_(e.source.Qualitaetsflags,'V83_DUPLIKAT_DEAKTIVIERT'));
    setsDeactivated++;
  });
  if(newSets.length){appendObjects_(ss,'Trainingssaetze',newSets);setsMoved=newSets.length;}
  let sessionsMarked=0,sessionsCreated=0;
  a.sessions.forEach(function(s){
    if(String(s.source.Status||'')==='UMGEHAENGT_V83')return;
    sessionSheet.getRange(s.row,sessionCol.Status+1).setValue('UMGEHAENGT_V83');
    sessionSheet.getRange(s.row,sessionCol.Aktualisiert+1).setValue(new Date());
    sessionsMarked++;
  });
  sessionsCreated=a.sessions.filter(function(s){return s.create;}).length;
  const statusSheet=ss.getSheetByName('Trainingsstatus');
  if(statusSheet&&a.statusHits.length){
    const sc=headerMap_(headers_(statusSheet));
    a.statusHits.forEach(function(r){
      const old=statusSheet.getRange(r,sc.Qualitaetsflags+1).getValue();
      statusSheet.getRange(r,sc.Qualitaetsflags+1).setValue(planMoveFlag_(old,'V83_UMGEHAENGT'));
    });
  }
  const reviewMarked=planMoveMarkReview_(ss,sourceId,a.weeks);
  const markersCleaned=planMoveCleanMarkers_(sourceId,a.weeks,offset);
  try{markReportsDirty_(true);}catch(e){notes.push('Berichte nicht als veraendert markiert: '+String(e&&e.message||e));}
  return {source:sourceId,target:targetId,weeks:a.weeks,offset:offset,
    planDeactivated:planDeactivated,planMoved:planMoved,setsDeactivated:setsDeactivated,setsMoved:setsMoved,
    sessionsMarked:sessionsMarked,sessionsCreated:sessionsCreated,reviewMarked:reviewMarked,markersCleaned:markersCleaned,notes:notes};
}

function planMoveMarkReview_(ss,sourceId,weeks){
  let sh;
  try{sh=trainerActualReviewSheet_(ss);}catch(e){return 0;}
  if(sh.getLastRow()<2)return 0;
  const map=headerMap_(headers_(sh));
  const planCol=map.Trainingsplan_ID!==undefined?map.Trainingsplan_ID:(map.Plan_ID!==undefined?map.Plan_ID:map.Status+1);
  const width=sh.getLastColumn(),rows=sh.getRange(2,1,sh.getLastRow()-1,width).getValues();
  let marked=0;
  rows.forEach(function(r,i){
    if(String(r[map.Status])==='UMGEHAENGT')return;
    if(planNormalize_(r[planCol])!==planNormalize_(sourceId))return;
    if(!weeks.includes(Number(r[map.Woche])))return;
    r[map.Status]='UMGEHAENGT';r[map.Geprueft_am]=new Date();
    r[map.Grund]='Wochen auf anderen Plan umgehaengt (PLAN_MOVE_WEEKS_V83).';
    marked++;
  });
  if(marked)sh.getRange(2,1,rows.length,width).setValues(rows);
  return marked;
}

function planMoveCleanMarkers_(sourceId,weeks,offset){
  const p=PropertiesService.getScriptProperties();
  let cleaned=0;
  const conflicts=trainerActualConflictMap_();
  Object.keys(conflicts).forEach(function(k){
    const parts=String(k).split('|');
    const owner=parts.length>1?parts[0]:PLAN_RAUM_V729.MAIN;
    if(planNormalize_(owner)===planNormalize_(sourceId)&&weeks.includes(Number(parts[parts.length-1]))){delete conflicts[k];cleaned++;}
  });
  p.setProperty(TRAINER_ACTUAL_V719.conflicts,JSON.stringify(conflicts));
  weeks.forEach(function(w){
    [planScopedKey_(TRAINER_ACTUAL_V719.baseline+w,sourceId),
     originalSyncReadyKey_(w,sourceId),originalSyncSourceKey_(w,sourceId),
     originalSyncTrainerKey_(w,sourceId),originalSyncConflictKey_(w,sourceId)].forEach(function(key){
      if(p.getProperty(key)!==null){p.deleteProperty(key);cleaned++;}
    });
    [TRAINER_ACTUAL_V719.dirty,TRAINER_BACKSYNC_V714.dirtyWeeks].forEach(function(base){
      const key=planScopedKey_(base,sourceId),raw=p.getProperty(key);
      if(!raw)return;
      try{
        const parsed=JSON.parse(raw),values=Array.isArray(parsed)?parsed:(parsed&&parsed.weeks)||[];
        const kept=values.map(Number).filter(function(x){return Number.isInteger(x)&&!weeks.includes(x);});
        if(kept.length!==values.length){
          if(kept.length)p.setProperty(key,JSON.stringify({weeks:kept,nonce:parsed.nonce||Utilities.getUuid()}));
          else p.deleteProperty(key);
          cleaned++;
        }
      }catch(e){}
    });
    const first=1+Math.floor((Number(w)-1)/10)*10;
    const blockKey=planScopedKey_('SYNC_V79_BLOCK_'+first,sourceId),raw=p.getProperty(blockKey);
    if(raw){
      try{
        const parsed=JSON.parse(raw);
        if(Object.prototype.hasOwnProperty.call(parsed,String(w))||Object.prototype.hasOwnProperty.call(parsed,w)){
          delete parsed[w];delete parsed[String(w)];
          p.setProperty(blockKey,JSON.stringify(parsed));cleaned++;
        }
      }catch(e){}
    }
  });
  return cleaned;
}

function PLAN_LISTE_V729(){
  requireMenuContext_();
  const ss=installedSpreadsheet_(),targetId=trainerFileId_();
  return plans_(ss).map(function(p){
    let tabOk=null;
    if(targetId&&String(p.Template_Tab||'').trim()){
      try{const target=SpreadsheetApp.openById(targetId);tabOk=!!planBaseSheet_(target,p);}catch(e){tabOk=false;}
    }
    return {planId:planNormalize_(p.Trainingsplan_ID),code:String(p.Code||''),bezeichnung:String(p.Bezeichnung||''),templateTab:String(p.Template_Tab||''),aktiv:v5Bool_(p.Aktiv)!==false,templateTabGefunden:tabOk};
  });
}
