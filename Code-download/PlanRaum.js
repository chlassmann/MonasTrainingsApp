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
  return plans_(installedSpreadsheet_()).map(function(p){
    return {planId:planNormalize_(p.Trainingsplan_ID),code:String(p.Code||''),label:String(p.Bezeichnung||p.Code||p.Plan_ID),templateTab:String(p.Template_Tab||'')};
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
