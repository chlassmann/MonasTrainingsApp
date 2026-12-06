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

/** Löst einen beliebigen Plan-Bezeichner (Registry-ID, Kurzcode oder Template-Tab-Name)
 * tolerant auf die kanonische Registry-ID auf. MAIN bleibt MAIN; Unbekanntes wird normalisiert zurückgegeben. */
function planResolveId_(ss,raw){
  const wanted=planNormalize_(raw);
  if(planIsMain_(wanted))return PLAN_RAUM_V729.MAIN;
  const plans=plans_(ss);
  const byId=plans.find(function(p){return planNormalize_(p.Trainingsplan_ID)===wanted;});
  if(byId)return planNormalize_(byId.Trainingsplan_ID);
  const byCode=plans.find(function(p){return String(p.Code||'').trim().toUpperCase()===wanted.toUpperCase();});
  if(byCode)return planNormalize_(byCode.Trainingsplan_ID);
  const key=trainerPlanTabKey_(wanted);
  const byTab=plans.find(function(p){return String(p.Template_Tab||'').trim()&&trainerPlanTabKey_(p.Template_Tab)===key;});
  if(byTab)return planNormalize_(byTab.Trainingsplan_ID);
  return wanted;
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

/** V7.29.9: Waisen-Ruecknahme. Die Erstversion der Waisen-Reparatur stempelte auch
 * legitime MAIN-Zeilen um, wenn der Nicht-Main-Plan das MAIN-Raster spiegelt (gleiche
 * Woche/Einheit/Position/Uebung). Ruecknahme: Nicht-Main-Zeilen OHNE Merge-Signatur
 * (Wochentag leer und Einheitsname==Einheit) waren nie vom Ruecksynchronisierungs-Merge
 * erzeugt und werden auf MAIN zurueckgestempelt. Echte Merge-Zeilen behalten ihren Plan. */
function planRaumOrphanUndo_(ss,report){
  const planSheet=requireSheet_(ss,'Trainingsplan_Coach'),h=headers_(planSheet),n=planSheet.getLastRow(),map=headerMap_(h);
  if(!n||n<2||map.Trainingsplan_ID===undefined||map.Wochentag===undefined||map.Einheitsname===undefined){report.waisenRuecknahme=0;return;}
  const rows=planSheet.getRange(2,1,n-1,h.length).getValues();
  let moved=0;
  rows.forEach(function(r){
    const raw=String(r[map.Trainingsplan_ID]).trim();
    if(!raw||raw===PLAN_RAUM_V729.MAIN)return;
    const signature=String(r[map.Wochentag]||'').trim()===''&&String(r[map.Einheitsname]||'').trim()===String(r[map.Einheit]||'').trim();
    if(!signature){r[map.Trainingsplan_ID]=PLAN_RAUM_V729.MAIN;moved++;}
  });
  if(moved)planSheet.getRange(2,map.Trainingsplan_ID+1,rows.length,1).setValues(rows.map(function(r){return [r[map.Trainingsplan_ID]];}));
  report.waisenRuecknahme=moved;
}

/** V7.29.7/V7.29.9: Repariert Waisen-Zeilen: Ruecksynchronisierungen vor dem Stempel-Fix
 * haben neue Planzeilen mit LEERER Trainingsplan_ID angehaengt. Nur Zeilen mit leerem Stempel,
 * die laut Trainerdatei exakt (Woche, Einheit, Position, Uebung) zu einem registrierten
 * Nicht-Main-Plan gehoeren, werden umgestempelt. MAIN-gestempelte Zeilen werden NIE
 * angefasst (Abgrenzung zu gespiegelten Plaenen). */
function planRaumOrphanRepair_(ss,report){
  const targetId=trainerFileId_();
  if(!targetId){report.waisenReparatur='Trainerdatei nicht verbunden, uebersprungen';return;}
  const target=SpreadsheetApp.openById(targetId);
  const planSheet=requireSheet_(ss,'Trainingsplan_Coach'),h=headers_(planSheet),n=planSheet.getLastRow(),map=headerMap_(h);
  if(!n||n<2||map.Trainingsplan_ID===undefined){report.waisenRepariert=0;return;}
  const rows=planSheet.getRange(2,1,n-1,h.length).getValues();
  const cache={};
  let repaired=0;
  plans_(ss).forEach(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    if(planIsMain_(planId))return;
    rows.forEach(function(r){
      if(String(r[map.Trainingsplan_ID]).trim()!=='')return;
      const week=Number(r[map.Woche]);
      if(!(week>=1&&week<=10))return;
      if(!(week in cache)){
        let recs=null;
        try{recs=trainerBacksyncReadWeek_(target,[],week,planId);}catch(e){recs=null;}
        cache[week]=recs;
      }
      const recs=cache[week];
      if(!recs)return;
      const unit=String(r[map.Einheit]||'').trim(),name=trainerBacksyncNameKey_(r[map.Uebung]),pos=Number(r[map.Position]);
      if(!unit||!name||!pos)return;
      if(recs.some(function(rec){return String(rec.unit).trim()===unit&&Number(rec.position)===pos&&trainerBacksyncNameKey_(rec.exercise)===name;})){
        r[map.Trainingsplan_ID]=planId;repaired++;
      }
    });
  });
  if(repaired)planSheet.getRange(2,map.Trainingsplan_ID+1,rows.length,1).setValues(rows.map(function(r){return [r[map.Trainingsplan_ID]];}));
  report.waisenRepariert=repaired;
}

/** V7.29-Migration: Registry anlegen, Plan_ID-Spalten ergaenzen, Bestands-Main-Zeilen markieren.
 * Idempotent: laesst sich ohne Schaden mehrfach ausfuehren; nur wirklich leere Zellen werden gefuellt. */
function MIGRATE_PLAN_RAUM_V729(){
  requireMenuContext_();
  const ss=installedSpreadsheet_();
  planRegistrySheet_(ss);
  const tables=['Trainingssessions','Trainingsplan_Coach','Trainingssaetze'];
  const report={registry:true,tables:[]};
  planRaumOrphanUndo_(ss,report);
  planRaumOrphanRepair_(ss,report);
  const registry=plans_(ss);
  const registryIds=new Set(registry.map(function(p){return planNormalize_(p.Trainingsplan_ID);}));
  const sessionPlan={};
  tables.forEach(function(name){
    const sh=requireSheet_(ss,name);
    idColumns_(sh,['Trainingsplan_ID']);
    const headers=headers_(sh),map=headerMap_(headers),col=map.Trainingsplan_ID,n=sh.getLastRow();
    if(!n||n<2){report.tables.push({tabelle:name,zeilen:0});return;}
    if(col===undefined||col===null||col<0)throw new Error('Spalte Trainingsplan_ID fehlt in '+name);
    const rng=sh.getRange(2,col+1,n-1,1),values=rng.getValues();
    let filled=0,remapped=0,tabRemapped=0,dirty=false;
    let tabs=null,sess=null;
    if(name==='Trainingssessions'&&map.Trainer_Plantab!==undefined)tabs=sh.getRange(2,map.Trainer_Plantab+1,n-1,1).getValues();
    if(map.Session_ID!==undefined)sess=sh.getRange(2,map.Session_ID+1,n-1,1).getValues();
    for(let i=0;i<values.length;i++){
      const sessionId=sess?String(sess[i][0]).trim():'';
      let plan=String(values[i][0]).trim();
      if(plan!==''&&plan!==PLAN_RAUM_V729.MAIN&&!registryIds.has(plan)){
        const canonical=planResolveId_(ss,plan);
        if(canonical!==plan){values[i][0]=canonical;remapped++;dirty=true;plan=canonical;}
      }
      if(name==='Trainingssessions'&&(plan===''||plan===PLAN_RAUM_V729.MAIN)&&tabs){
        const tab=String(tabs[i][0]).trim();
        if(tab){
          const resolved=planResolveId_(ss,tab);
          if(resolved!==tab&&resolved!==PLAN_RAUM_V729.MAIN&&registryIds.has(resolved)){
            values[i][0]=resolved;tabRemapped++;dirty=true;plan=resolved;
          }
        }
      }
      if(plan===''){values[i][0]=PLAN_RAUM_V729.MAIN;filled++;dirty=true;plan=PLAN_RAUM_V729.MAIN;}
      if(name==='Trainingssessions'&&sessionId)sessionPlan[sessionId]=plan;
      if(name==='Trainingssaetze'&&(plan===''||plan===PLAN_RAUM_V729.MAIN)&&sessionId){
        const sp=sessionPlan[sessionId];
        if(sp&&sp!==PLAN_RAUM_V729.MAIN){
          values[i][0]=sp;tabRemapped++;dirty=true;plan=sp;
        }
      }
    }
    if(dirty)rng.setValues(values);
    report.tables.push({tabelle:name,zeilen:n-1,planMarkiert:filled,zuKanonischRemapped:remapped,plantabRemapped:tabRemapped});
  });
  const setSheet=requireSheet_(ss,'Trainingsstatus');
  idColumns_(setSheet,['Trainingsplan_ID']);
  Logger.log(JSON.stringify(report));return report;
}

/** V7.29.2: Pl\u00e4ne automatisch aus der Trainerdatei importieren.
 * Erkennt Tabs, die mit "Trainingsplan-" beginnen, aber weder die Vorlage (Template)
 * noch Wochenbloecke (Woche N-M) sind, und registriert sie als eigenstaendige Pl\u00e4ne. */
function PLAN_RAUM_AUTO_IMPORT_V729(){
  requireMenuContext_();
  const ss=installedSpreadsheet_(),props=PropertiesService.getScriptProperties();
  const targetId=trainerFileId_(props);
  if(!targetId)throw new Error('Trainerdatei ist nicht verbunden.');
  const target=SpreadsheetApp.openById(targetId);
  const base=originalSyncOriginalSheet_(target);
  const weekBlock=/^Trainingsplan\s*-?\s*Woche\s+\d+\s*[-\u2013]\s*\d+$/i;
  const candidates=target.getSheets().map(function(sh){return sh.getName();})
    .filter(function(name){return /^Trainingsplan\s*-/i.test(String(name).trim());})
    .filter(function(name){return name.trim()!==String(base.getName()).trim()&&!weekBlock.test(String(name).trim());});
  const existing=plans_(ss);
  const taken=new Set(existing.map(function(p){return String(p.Code||'').toUpperCase();}));
  const existingTabs=new Set(existing.map(function(p){return String(p.Template_Tab||'').trim().toLowerCase();}));
  const registered=[],skipped=[];
  candidates.forEach(function(name){
    const trimmed=String(name).trim();
    if(existingTabs.has(trimmed.toLowerCase())){skipped.push({tab:name,grund:'Bereits registriert'});return;}
    const label=trimmed.replace(/^Trainingsplan\s*-\s*/i,'').trim()||trimmed;
    // V8.0-ID: Auto-Codes ohne Unterstrich (ID-Trennzeichen, siehe IdSchema.gs).
    let code=label.toUpperCase().replace(/[^A-Z0-9-]+/g,'-').replace(/^-+|-+$/g,'').slice(0,20);
    if(!code)code='PLAN';
    let unique=code,suffix=2;
    while(taken.has(unique.toUpperCase())&&suffix<99){unique=code+'-'+suffix;suffix++;}
    taken.add(unique.toUpperCase());
    planRegistrySheet_(ss);
    appendObjects_(ss,PLAN_RAUM_V729.SHEET,[{Trainingsplan_ID:'PLAN-'+Utilities.getUuid(),Code:unique,Bezeichnung:label,Template_Tab:trimmed,Aktiv:true,Erstellt:new Date()}]);
    registered.push({code:unique,bezeichnung:label,templateTab:trimmed});
  });
  const result={status:registered.length?'IMPORTIERT':'NICHTS_ZU_TUN',gefundeneKandidaten:candidates,
    registriert:registered,uebersprungen:skipped,hinweis:'V8.3: Ein Plan umfasst maximal 10 Wochen. Wochenbloecke ab Woche 11 werden nicht mehr automatisch angelegt - Tab bitte manuell in der Trainerdatei erstellen und als neuen Plan registrieren.'};
  Logger.log(JSON.stringify(result));return result;
}

/** Read-only Diagnose: Match-Qualitaet und Ist-Zellen je Nicht-Main-Plan. */
function PLAN_DEBUG_SYNC_V729(){
  requireMenuContext_();
  const ss=installedSpreadsheet_();
  const targetId=trainerFileId_();
  const target=SpreadsheetApp.openById(targetId);
  const planRowsAll=originalSyncIndex_(requireSheet_(ss,'Trainingsplan_Coach'));
  const setsAll=originalSyncIndex_(requireSheet_(ss,'Trainingssaetze'));
  const out={at:new Date().toISOString(),plans:[]};
  plans_(ss).forEach(function(pr){
    const planId=planNormalize_(pr.Trainingsplan_ID);
    if(planIsMain_(planId))return;
    const planRows=planRowsAll.filter(p=>planNormalize_(p.Trainingsplan_ID)===planId);
    const sets=setsAll.filter(s=>planNormalize_(s.Trainingsplan_ID)===planId);
    const sheet=planBaseSheet_(target,pr);
    const slots=originalSyncUnitSlots_(planRows,1,10);
    const info={planId:planId,code:String(pr.Code||''),tab:sheet.getName(),setRows:sets.length,weeks:[]};
    [...new Set(planRows.map(p=>Number(p.Woche)))].filter(w=>w>=1&&w<=10).sort((a,b)=>a-b).forEach(function(week){
      const weekPlan=planRows.filter(p=>Number(p.Woche)===week&&originalSyncActive_(p.Aktiv));
      const off=(week-1)*ORIGINAL_SYNC_V77.WEEK_STRIDE;
      const w={week:week,aktiveZeilen:weekPlan.length,zeilen:[]};
      weekPlan.forEach(function(p){
        const row=originalSyncPlanRow_(p,slots);
        const actual=row?originalSyncSetsFor_(sets,p,week,String(p.Einheit)):[];
        const tabIst=row?{gewicht:String(sheet.getRange(row,40+off).getDisplayValue()||''),wdh:sheet.getRange(row,43+off,1,10).getDisplayValues()[0].map(String)}:null;
        w.zeilen.push({unit:String(p.Einheit),pos:Number(p.Position),uebung:String(p.Uebung),row:row,saetze:actual.length,tabIst:tabIst});
      });
      info.weeks.push(w);
    });
    out.plans.push(info);
  });
  const json=JSON.stringify(out);
  Logger.log(json);
  return json;
}

/** V7.29.18: Reparatur nach dem Blatt-Routing-Bug (planIsMain_ pruefte Plan_ID statt
 * Trainingsplan_ID): Nicht-Main-Plaene wurden auf MAIN-Vorlagenblaetter geroutet.
 * Entfernt die dadurch falsch erzeugten Daten je Nicht-Main-Plan:
 * - alle Planzeilen des Plans in Trainingsplan_Coach (MAIN-Spiegel),
 * - importierte TR719-Istsatz-Zeilen des Plans (Quelle Trainerimport),
 * - vom Import angelegte TR719-Sessions des Plans.
 * echte WEBAPP-Sessions und deren Saetze bleiben unberuehrt. */
function PLAN_RAUM_RESET_IMPORTS_V729(){
  const ss=installedSpreadsheet_(),ui=SpreadsheetApp.getUi();
  const code=ui.prompt('Plan-Reparatur','Kurzcode des Plans, dessen falsch importierte Daten entfernt werden (z. B. REGEN-RA)',ui.ButtonSet.OK_CANCEL);
  if(code.getSelectedButton()!==ui.Button.OK)return {status:'CANCELLED'};
  const wanted=String(code.getResponseText()||'').trim().toUpperCase();
  const hit=plans_(ss).find(function(p){return String(p.Code||'').toUpperCase()===wanted;});
  if(!hit)throw new Error('Kein Plan mit Kurzcode '+wanted);
  const planId=planNormalize_(hit.Trainingsplan_ID);
  if(planIsMain_(planId))throw new Error('Für MAIN ist diese Reparatur nicht vorgesehen.');
  const resp=ui.alert('Plan-Reparatur bestätigen','Für Plan '+wanted+' werden gelöscht:\n- alle Planzeilen in Trainingsplan_Coach\n- importierte TR719-Saetze\n- importierte TR719-Sessions\nEchte App-Sessions (WEBAPP) und deren Saetze bleiben erhalten. Fortfahren?',ui.ButtonSet.YES_NO);
  if(resp!==ui.Button.YES)return {status:'CANCELLED'};
  const report={planId:planId,code:wanted,tabelle:{}};
  function dropRows_(sheetName,match){
    const sh=requireSheet_(ss,sheetName),h=headers_(sh),n=sh.getLastRow();
    if(n<2){report.tabelle[sheetName]=0;return;}
    const rows=sh.getRange(2,1,n-1,h.length).getValues();
    const keep=[];
    for(let i=rows.length-1;i>=0;i--){if(!match(rows[i],headerMap_(h)))keep.push(i+2);}
    let deleted=0;
    for(let i=rows.length-1;i>=0;i--){
      if(match(rows[i],headerMap_(h))){sh.deleteRows(i+2,1);deleted++;}
    }
    report.tabelle[sheetName]=deleted;
  }
  dropRows_('Trainingsplan_Coach',function(r,m){return planNormalize_(r[m.Trainingsplan_ID])===planId;});
  // V8.0-ID: importierte Saetze tragen Quelle TRAINER_V719 (Record_ID ist komposit, nicht mehr TR719-...).
  dropRows_('Trainingssaetze',function(r,m){return planNormalize_(r[m.Trainingsplan_ID])===planId&&String(r[m.Quelle]||'')==='TRAINER_V719';});
  // V8.0-ID: importierte Sessions haben komposite ID und leeren Trainer_Plantab (WEBAPP setzt immer einen Tab).
  dropRows_('Trainingssessions',function(r,m){return planNormalize_(r[m.Trainingsplan_ID])===planId&&(String(r[m.Session_ID]||'').indexOf('TR719-')===0||(isCompositeId_(String(r[m.Session_ID]||''))&&!String(r[m.Trainer_Plantab]||'').trim()));});
  markReportsDirty_(true);
  syncFormUnitChoicesSafe_();
  Logger.log(JSON.stringify(report));
  return report;
}

/** V8.3: Haengt die Wochen 11-20 des Hauptplans (MAIN) auf die Wochen 1-10 eines
 * Ziel-Plans um (z. B. FORTSETZUNG). Ein Plan umfasst maximal 10 Wochen; das Folge-Tab
 * hat der Trainer manuell in der Trainerdatei angelegt und als neuen Plan registriert.
 * Betrifft nur das Trainingstagebuch: Trainingsplan_Coach, Trainingssessions,
 * Trainingssaetze, Trainingsstatus sowie Session_ID-Verweise in Trainingsfeedback /
 * Uebungsvideos. Plan_ID/Planposition_ID bleiben stabil (UUIDs); Session_ID und
 * Satz-Record_ID werden komposit neu vergeben. Stale Sync-Properties von MAIN fuer
 * die Wochen 11-20 werden entfernt. Abbruch bei Kollision, wenn der Ziel-Plan in den
 * Wochen 1-10 bereits eigene Planzeilen hat. Idempotent (erneuter Lauf findet keine
 * MAIN-Zeilen in W11-20 mehr). */
function PLAN_MIGRATE_W11_20_V83(){
  requireMenuContext_();
  const ui=SpreadsheetApp.getUi();
  const code=ui.prompt('Wochen 11-20 umhaengen','Ziel-Plan (Kurzcode), auf dessen Wochen 1-10 die MAIN-Wochen 11-20 umgehangen werden. Leer = FORTSETZUNG.',ui.ButtonSet.OK_CANCEL);
  if(code.getSelectedButton()!==ui.Button.OK)return {status:'CANCELLED'};
  const wanted=String(code.getResponseText()||'').trim().toUpperCase()||'FORTSETZUNG';
  const ss=installedSpreadsheet_();
  const hit=plans_(ss).find(function(p){return String(p.Code||'').trim().toUpperCase()===wanted;});
  if(!hit)throw new Error('Kein Plan mit Kurzcode '+wanted+' registriert. Bitte zuerst registrieren (Menue Plan -> "Trainingsplaene aus Trainerdatei importieren").');
  const planId=planNormalize_(hit.Trainingsplan_ID);
  if(planIsMain_(planId))throw new Error('Ziel-Plan darf nicht MAIN sein.');
  const resp=ui.alert('Umhaengen bestaetigen','Alle MAIN-Wochen 11-20 werden in Plan '+wanted+' auf die Wochen 1-10 umgehangen (Planzeilen, Sessions, Saetze, Status; Session-/Satz-IDs werden neu vergeben). Fortfahren?',ui.ButtonSet.YES_NO);
  if(resp!==ui.Button.YES)return {status:'CANCELLED'};
  return withLock_(function(){
    const props=PropertiesService.getScriptProperties();
    const srcId=PLAN_RAUM_V729.MAIN,tgtCode=planCodeOf_(ss,planId),tgtTab=String(hit.Template_Tab||'').trim();
    const inRange=function(w){w=Number(w);return Number.isInteger(w)&&w>=11&&w<=20;};
    const newWeek=function(w){return Number(w)-10;};
    const report={zielPlan:wanted,planId:planId,planZeilen:0,sessions:0,saetze:0,status:0,feedback:0,videos:0,propertiesGeloescht:0};

    const planSheet=requireSheet_(ss,'Trainingsplan_Coach');
    idColumns_(planSheet,['Trainingsplan_ID']);
    const ph=headers_(planSheet),pm=headerMap_(ph),pn=planSheet.getLastRow();
    const prows=pn>1?planSheet.getRange(2,1,pn-1,ph.length).getValues():[];
    ensureSessionStructure_(ss);
    const sessSheet=requireSheet_(ss,'Trainingssessions');
    idColumns_(sessSheet,['Trainingsplan_ID']);
    const sh=headers_(sessSheet),sm=headerMap_(sh),sn=sessSheet.getLastRow();
    const srows=sn>1?sessSheet.getRange(2,1,sn-1,sh.length).getValues():[];
    const setSheet=requireSheet_(ss,'Trainingssaetze');
    idColumns_(setSheet,['Trainingsplan_ID']);
    const zh=headers_(setSheet),zm=headerMap_(zh),zn=setSheet.getLastRow();
    const zrows=zn>1?setSheet.getRange(2,1,zn-1,zh.length).getValues():[];

    // Nichts zu tun, wenn MAIN keine Wochen 11-20 mehr hat (idempotent).
    if(!prows.some(function(r){return planIsMain_(r[pm.Trainingsplan_ID])&&inRange(r[pm.Woche]);})){
      report.hinweis='Keine MAIN-Wochen 11-20 vorhanden - nichts umgehangen.';
      logRuntime_('INFO','PLAN_MIGRATE_W11_20_V83',report);
      return report;
    }
    // Kollisionspruefung: Ziel-Plan darf in den Wochen 1-10 noch keine eigenen Planzeilen haben.
    const existingTarget=prows.filter(function(r){return planNormalize_(r[pm.Trainingsplan_ID])===planId&&Number(r[pm.Woche])>=1&&Number(r[pm.Woche])<=10;});
    if(existingTarget.length)throw new Error('Ziel-Plan '+wanted+' hat in den Wochen 1-10 bereits '+existingTarget.length+' Planzeilen. Bitte zuerst aufraeumen (Menue Plan -> "Plan-Reparatur: falsch importierte Daten entfernen") und erneut ausfuehren.');

    // 1) Planzeilen + Session-Map vorberechnen (schreibt noch nichts)
    const posToPlanId=new Map(),planDirty=[],sessionMap=new Map(),sessDirty=[];
    prows.forEach(function(r,i){
      if(!planIsMain_(r[pm.Trainingsplan_ID])||!inRange(r[pm.Woche]))return;
      r[pm.Woche]=newWeek(r[pm.Woche]);r[pm.Trainingsplan_ID]=planId;planDirty.push(i);report.planZeilen++;
      const pp=String(r[pm.Planposition_ID]||'').trim();
      if(pp)posToPlanId.set(pp,String(r[pm.Plan_ID]||'').trim());
    });
    srows.forEach(function(r,i){
      if(!planIsMain_(r[sm.Trainingsplan_ID])||!inRange(r[sm.Woche]))return;
      const oldId=String(r[sm.Session_ID]||'').trim();
      const nid=sessionId_(tgtCode,newWeek(r[sm.Woche]),String(r[sm.Einheit]));
      r[sm.Woche]=newWeek(r[sm.Woche]);r[sm.Trainingsplan_ID]=planId;r[sm.Session_ID]=nid;
      if(tgtTab)r[sm.Trainer_Plantab]=tgtTab;
      if(oldId)sessionMap.set(oldId,nid);
      sessDirty.push(i);report.sessions++;
    });
    // 2) Saetze vorberechnen
    const setDirty=[];
    zrows.forEach(function(r,i){
      if(!planIsMain_(r[zm.Trainingsplan_ID])||!inRange(r[zm.Woche]))return;
      const w=newWeek(r[zm.Woche]);
      let nid=sessionMap.get(String(r[zm.Session_ID]||'').trim());
      if(!nid){try{nid=sessionId_(tgtCode,w,String(r[zm.Einheit]));}catch(e){nid='';}}
      r[zm.Woche]=w;r[zm.Trainingsplan_ID]=planId;
      if(nid){
        r[zm.Session_ID]=nid;
        const pid=posToPlanId.get(String(r[zm.Planposition_ID]||'').trim())||'';
        r[zm.Record_ID]=pid?satzIdForPlanRow_(nid,{Plan_ID:pid},Number(r[zm.Satz_Nr])):satzIdForSession_(nid,String(r[zm.Uebung]),Number(r[zm.Satz_Nr]));
      }
      setDirty.push(i);report.saetze++;
    });
    // 3) Trainingsstatus vorberechnen
    const stSheet=ss.getSheetByName('Trainingsstatus');
    let stData=null;
    if(stSheet&&stSheet.getLastRow()>1){
      idColumns_(stSheet,['Trainingsplan_ID']);
      const th=headers_(stSheet),tm=headerMap_(th);
      if(tm.Woche!==undefined&&tm.Trainingsplan_ID!==undefined){
        const trows=stSheet.getRange(2,1,stSheet.getLastRow()-1,th.length).getValues(),tDirty=[];
        trows.forEach(function(r,i){if(planIsMain_(r[tm.Trainingsplan_ID])&&inRange(r[tm.Woche])){r[tm.Woche]=newWeek(r[tm.Woche]);r[tm.Trainingsplan_ID]=planId;tDirty.push(i);report.status++;}});
        stData={sheet:stSheet,rows:trows,dirty:tDirty};
      }
    }
    // 4) Session_ID-Verweise in Trainingsfeedback / Uebungsvideos vorberechnen
    const refData=[];
    [['Trainingsfeedback','feedback'],['Uebungsvideos','videos']].forEach(function(pair){
      const sheet=ss.getSheetByName(pair[0]);
      if(!sheet||sheet.getLastRow()<2)return;
      const hh=headers_(sheet),mm=headerMap_(hh);
      if(mm.Session_ID===undefined)return;
      const rows=sheet.getRange(2,1,sheet.getLastRow()-1,hh.length).getValues(),dirty=[];
      rows.forEach(function(r,i){
        const old=String(r[mm.Session_ID]||'').trim();
        if(old&&sessionMap.has(old)){r[mm.Session_ID]=sessionMap.get(old);dirty.push(i);report[pair[1]]++;}
      });
      if(dirty.length)refData.push({sheet:sheet,rows:rows,dirty:dirty});
    });

    // 5) Schreiben
    writeChangedBlocks_(planSheet,2,prows,planDirty);
    writeChangedBlocks_(sessSheet,2,srows,sessDirty);
    writeChangedBlocks_(setSheet,2,zrows,setDirty);
    if(stData)writeChangedBlocks_(stData.sheet,2,stData.rows,stData.dirty);
    refData.forEach(function(d){writeChangedBlocks_(d.sheet,2,d.rows,d.dirty);});

    // 6) Stale Sync-Properties von MAIN fuer die Wochen 11-20 entfernen
    withPropsLock_(function(){
      const keys=[planScopedKey_('SYNC_V79_BLOCK_11',srcId),planScopedKey_('SYNC_V715_FORMULA_CHECK_11',srcId)];
      for(let w=11;w<=20;w++)keys.push(originalSyncReadyKey_(w,srcId),originalSyncSourceKey_(w,srcId),originalSyncTrainerKey_(w,srcId),originalSyncConflictKey_(w,srcId),planScopedKey_(TRAINER_ACTUAL_V719.baseline+w,srcId));
      keys.forEach(function(k){if(props.getProperty(k)){props.deleteProperty(k);report.propertiesGeloescht++;}});
      const dirty=trainerBacksyncReadDirtyWeeks_(srcId).filter(function(w){return !inRange(w);});
      const dkey=planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks,srcId);
      if(dirty.length)props.setProperty(dkey,JSON.stringify({weeks:dirty,nonce:Utilities.getUuid()}));
      else props.deleteProperty(dkey);
    });

    markReportsDirty_(true);
    syncFormUnitChoicesSafe_();
    logRuntime_('INFO','PLAN_MIGRATE_W11_20_V83',report);
    Logger.log(JSON.stringify(report));
    return report;
  });
}
