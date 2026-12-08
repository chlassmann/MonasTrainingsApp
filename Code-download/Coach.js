// =================== Coach.gs ===================

/** H2 (V7.20.1): Alle mutierenden Hilfsfunktionen sind jetzt privat (Suffix _) und
 * damit nicht per google.script.run aufrufbar. Zugriff ueber Tabellenmenue (UI_*)
 * oder ueber token-geschuetzte COACH_*-Funktionen. */
function savePlanExercise_(planId,updates) {
  return withLock_(function(){
    if(!updates||typeof updates!=='object')throw new Error('Keine Änderungen.');
    const allowed=['Uebung','Muskelgruppe','Saetze_SOLL','Wdh_SOLL','Gewicht_SOLL_kg','RIR_SOLL','Technik','Plan_Notiz','Aktiv'];
    const sh=requireSheet_(installedSpreadsheet_(),'Trainingsplan_Coach');
    const headers=headers_(sh),h=headerMap_(headers),rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues():[];
    const index=rows.findIndex(function(row){return String(row[h.Plan_ID])===String(planId);});
    if(index<0)throw new Error('Plan-ID nicht gefunden.');
    const row=rows[index].slice();
    Object.keys(updates).forEach(function(key){
      if(allowed.indexOf(key)<0)throw new Error('Nicht bearbeitbares Feld: '+key);
      if(h[key]===undefined)throw new Error('Spalte fehlt: '+key);
      row[h[key]]=cell_(key,updates[key]);
    });
    if(v5Bool_(row[h.Aktiv])&&(!v5Number_(row[h.Saetze_SOLL])||!String(row[h.Wdh_SOLL]||'').trim()))throw new Error('Aktive Übung benötigt Satzanzahl und Wiederholungsziel.');
    sh.getRange(index+2,1,1,headers.length).setValues([row]);
    markReportsDirty_();syncFormUnitChoicesSafe_();
    return {planId:String(planId),status:'SAVED'};
  });
}

function addPlanExercise_(info) {
  return withLock_(function(){
    if(!info||!Number.isInteger(Number(info.Woche))||Number(info.Woche)<1||!validUnit_(info.Einheit))throw new Error('Woche oder Einheit ungültig.');
    if(!String(info.Uebung||'').trim()||!v5Number_(info.Saetze_SOLL)||!String(info.Wdh_SOLL||'').trim())throw new Error('Übung, Sätze und Wiederholungsziel erforderlich.');
    const ss=installedSpreadsheet_(),plan=readObjects_(ss,'Trainingsplan_Coach');
    const own=plan.filter(function(p){return Number(p.Woche)===Number(info.Woche)&&String(p.Einheit)===String(info.Einheit);});
    const position=info.Position!=null?Number(info.Position):1+Math.max(0,...own.map(function(p){return Number(p.Position)||0;}));
    if(own.some(function(p){return Number(p.Position)===position}))throw new Error('Übungsposition bereits vergeben.');
    const data=Object.assign({},info,{Plan_ID:'P-'+Utilities.getUuid(),Uebung_ID:'E-'+Utilities.getUuid(),Planposition_ID:'PP-'+Utilities.getUuid(),Position:position,Aktiv:true});
    appendObjects_(ss,'Trainingsplan_Coach',[data]);markReportsDirty_();syncFormUnitChoicesSafe_();
    return {planId:data.Plan_ID,status:'ADDED'};
  });
}

function copyPlanWeek_(fromWeek,toWeek,overwrite,planId) {
  return withLock_(function(){
    fromWeek=Number(fromWeek);toWeek=Number(toWeek);const tp=planNormalize_(planId);
    if(!Number.isInteger(fromWeek)||!Number.isInteger(toWeek)||fromWeek<1||toWeek<1||fromWeek===toWeek)throw new Error('Wochen ungültig.');
    const ss=installedSpreadsheet_(),rows=readObjects_(ss,'Trainingsplan_Coach');
    const source=rows.filter(function(p){return Number(p.Woche)===fromWeek&&planNormalize_(p.Trainingsplan_ID||'')===tp;});
    const destination=rows.filter(function(p){return Number(p.Woche)===toWeek&&planNormalize_(p.Trainingsplan_ID||'')===tp;});
    if(!source.length)throw new Error('Quellwoche ohne Übungsplan.');
    if(destination.length)throw new Error('Zielwoche enthält bereits Übungen. Bitte zuerst gezielt bearbeiten oder eine leere Woche auswählen. Kein automatisches Überschreiben.');
    const newRows=source.map(function(p){const o=Object.assign({},p);o.Woche=toWeek;o.Plan_ID='P-'+Utilities.getUuid();return o;});
    appendObjects_(ss,'Trainingsplan_Coach',newRows);markReportsDirty_();syncFormUnitChoicesSafe_();
    return {week:toWeek,copied:newRows.length};
  });
}



function uiPrompt_(label,example){
  const ui=SpreadsheetApp.getUi();
  const r=ui.prompt(label,example||'',ui.ButtonSet.OK_CANCEL);
  if(r.getSelectedButton()!==ui.Button.OK)throw new Error('Abgebrochen.');
  return String(r.getResponseText()||'').trim();
}

function uiNum_(label,minimum){
  const s=uiPrompt_(label,'Ganze Zahl ab '+minimum);
  const n=Number(s);
  if(!Number.isInteger(n)||n<minimum)throw new Error('Ungültige Zahl: '+label);
  return n;
}

function uiRun_(fn){
  const ui=SpreadsheetApp.getUi();
  try{const result=fn();ui.alert('Erledigt',typeof result==='string'?result:JSON.stringify(result),ui.ButtonSet.OK);return result;}
  catch(e){ui.alert('Nicht ausgeführt',String(e.message||e),ui.ButtonSet.OK);return null;}
}

function uiSelected_(name,idColumn){
  const sh=SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if(sh.getName()!==name)throw new Error('Bitte zuerst in den Tab '+name+' wechseln.');
  const r=sh.getActiveRange().getRow();
  if(r<2)throw new Error('Eine Datenzeile ab Zeile 2 auswählen.');
  const h=headerMap_(headers_(sh));
  if(h[idColumn]===undefined)throw new Error('Spalte fehlt: '+idColumn);
  const id=String(sh.getRange(r,h[idColumn]+1).getValue()||'');
  if(!id)throw new Error('Die ausgewählte Zeile hat noch keine '+idColumn+'.');
  return id;
}

function UI_PLAN_OPEN_V63(){return uiRun_(function(){const sh=requireSheet_(installedSpreadsheet_(),'Trainingsplan_Coach');sh.showSheet();SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sh);return 'Plan direkt in den Zeilen bearbeiten. Für neue Übungen: Menü → Neue Übung hinzufügen.';});}

function UI_SESSION_OPEN_V63(){return uiRun_(function(){const sh=requireSheet_(installedSpreadsheet_(),'Trainingssessions');sh.showSheet();SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sh);return 'Für Korrekturen eine Sessionzeile auswählen und die Menüaktionen verwenden.';});}

function UI_SESSION_DELETE_V51(){return uiRun_(function(){
 let prefill='';
 try{prefill=uiSelected_('Trainingssessions','Session_ID');}catch(e){/* nicht im Session-Tab oder keine Zeile gewählt */}
 const id=uiPrompt_('Session endgültig löschen — Session_ID eingeben',prefill||'UUID aus dem Tab Trainingssessions');
 if(!id)throw new Error('Keine Session_ID eingegeben.');
 const ui=SpreadsheetApp.getUi();
 const ok=ui.alert('Löschung bestätigen','Session '+id+' wird endgültig gelöscht — inklusive ALLER Sätze (Trainingssaetze) und Feedback-Einträge mit dieser Session_ID. Fortfahren?',ui.ButtonSet.YES_NO);
 if(ok!==ui.Button.YES)throw new Error('Abgebrochen.');
 const r=DELETE_SESSION_V51(id);
 return 'Gelöscht: Session '+id+' (Woche '+r.session.week+' · '+r.session.unit+' · '+r.session.status+')\\nSätze gelöscht: '+r.setsDeleted+'\\nFeedback gelöscht: '+r.feedbackDeleted+'\\nSession-Zeilen gelöscht: '+r.sessionsDeleted;
});}

function UI_PLAN_ADD_V63(){return uiRun_(function(){
  const week=uiNum_('Trainingswoche',1),unit=uiPrompt_('Einheit','Beliebiger Name, z. B. Oberkörper').trim();
  if(!validUnit_(unit))throw new Error('Einheitsname muss 1–80 Zeichen lang sein.');
  const name=uiPrompt_('Name der Übung','Beispiel: Bankdrücken');
  if(!name)throw new Error('Übungsname fehlt.');
  const sets=uiNum_('Anzahl geplanter Sätze',1),reps=uiPrompt_('Wiederholungen','Beispiel: 8-12');
  if(!reps)throw new Error('Wiederholungsziel fehlt.');
  const rows=readObjects_(installedSpreadsheet_(),'Trainingsplan_Coach');
  const own=rows.filter(p=>Number(p.Woche)===week&&String(p.Einheit)===unit);
  const info={Woche:week,Einheit:unit,Uebung:name,Saetze_SOLL:sets,Wdh_SOLL:reps,
    Einheitsname:own.length?own[0].Einheitsname:'Einheit '+unit};
  const result=addPlanExercise_(info);
  return 'Übung angelegt: '+name+' (Woche '+week+', '+unit+'). ID '+result.planId;
});}

function UI_UNIT_ADD_V63(){return uiRun_(function(){
  const week=uiNum_('Neue Einheit: Trainingswoche',1);
  const unit=uiPrompt_('Einheit','Beliebiger Name, z. B. Oberkörper').trim();
  if(!validUnit_(unit))throw new Error('Einheitsname muss 1–80 Zeichen lang sein.');
  const rows=readObjects_(installedSpreadsheet_(),'Trainingsplan_Coach');
  if(rows.some(p=>Number(p.Woche)===week&&String(p.Einheit)===unit))throw new Error('Die Einheit existiert bereits. Zum Erweitern „Neue Übung hinzufügen“ verwenden.');
  const title=uiPrompt_('Bezeichnung der Einheit','Beispiel: Oberkörper');
  const exercise=uiPrompt_('Erste Übung','Beispiel: Rudern');
  const sets=uiNum_('Anzahl Sätze für erste Übung',1);
  const reps=uiPrompt_('Wiederholungsziel für erste Übung','Beispiel: 8-12');
  if(!exercise||!reps)throw new Error('Übung und Wiederholungsziel erforderlich.');
  const result=addPlanExercise_({Woche:week,Einheit:unit,Einheitsname:title||'Einheit '+unit,Uebung:exercise,Saetze_SOLL:sets,Wdh_SOLL:reps});
  return 'Einheit '+unit+' für Woche '+week+' angelegt. Weitere Übungen über das Menü hinzufügen. '+result.planId;
});}

function UI_WEEK_COPY_V63(){return uiRun_(function(){
  const source=uiNum_('Bestehende Quellwoche',1),target=uiNum_('Neue Zielwoche',1);
  return copyPlanWeek_(source,target,false);
});}

function UI_PLAN_DISABLE_V63(){return uiRun_(function(){
  const id=uiSelected_('Trainingsplan_Coach','Plan_ID');
  return savePlanExercise_(id,{Aktiv:false});
});}

/** M9 (V7.20.1): ergaenzt jetzt auch Planposition_ID (wie onEdit). */
function UI_PLAN_CHECK_V63(){return uiRun_(function(){return withLock_(function(){
  const sh=requireSheet_(installedSpreadsheet_(),'Trainingsplan_Coach');
  const h=headerMap_(headers_(sh));let assigned=0;
  const count=Math.max(0,sh.getLastRow()-1),cols=sh.getLastColumn();
  const values=count?sh.getRange(2,1,count,cols).getValues():[];
  const dirty=[];
  values.forEach(function(data,i){
    if(!String(data[h.Uebung]||'').trim())return;
    let changed=false;
    [['Plan_ID','P-'],['Uebung_ID','E-'],['Planposition_ID','PP-']].forEach(function(pair){
      if(h[pair[0]]!==undefined&&!data[h[pair[0]]]){data[h[pair[0]]]=pair[1]+Utilities.getUuid();assigned++;changed=true;}
    });if(changed)dirty.push(i);
  });
  writeChangedBlocks_(sh,2,values,dirty);
  const check=AUDIT_RUNTIME_V6();
  return 'IDs ergänzt: '+assigned+'; Planprüfung: '+check.status+'; ungültige aktive Übungen: '+check.invalidActivePlans.length+'; doppelte IDs: '+check.duplicatePlanIds.length;
});});}

function UI_SESSION_REOPEN_V63(){return uiRun_(function(){
  return reopenSessionV51(uiSelected_('Trainingssessions','Session_ID'));
});}

function UI_SESSION_MOVE_V63(){return uiRun_(function(){
  const id=uiSelected_('Trainingssessions','Session_ID');
  const week=uiNum_('Neue Sessionwoche',1);
  const unit=uiPrompt_('Neue Einheit','Beliebiger Name').trim();
  const plan=uiPrompt_('Ziel-Plan (leer = gleicher Plan)','Code oder Registry-ID, z. B. FORTSETZUNG').trim();
  return moveSession_(id,week,unit,plan?planMoveResolvePlan_(plans_(installedSpreadsheet_()),plan):'');
});}

function coachDigest_(salt,pass){const b=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+pass);return Utilities.base64EncodeWebSafe(b);}

function COACH_SET_PASSPHRASE_V64(){
  const ui=SpreadsheetApp.getUi(),r=ui.prompt('Coach-Passphrase festlegen','Mindestens 12 Zeichen. Nicht mit dem Trainierenden teilen.',ui.ButtonSet.OK_CANCEL);
  if(r.getSelectedButton()!==ui.Button.OK)return;
  const pass=String(r.getResponseText()||'');if(pass.length<12)throw new Error('Mindestens 12 Zeichen erforderlich.');
  const salt=Utilities.getUuid(),p=PropertiesService.getScriptProperties();p.setProperty('COACH_SALT_V64',salt);p.setProperty('COACH_HASH_V64',coachDigest_(salt,pass));ui.alert('Coach-Passphrase hinterlegt. Link: Web-App-Adresse mit ?view=coach.');
}

/** H2 (V7.20.1): Fehlversuchsbremse. Nach 5 Fehlversuchen 15 Minuten gesperrt.
 * Der Zaehler ist global, da es genau eine Coach-Passphrase gibt. */
function COACH_LOGIN_V64(pass){
  const p=PropertiesService.getScriptProperties(),salt=p.getProperty('COACH_SALT_V64'),hash=p.getProperty('COACH_HASH_V64');
  if(!salt||!hash)throw new Error('Passphrase noch nicht im Sheets-Menü eingerichtet.');
  const cache=CacheService.getScriptCache(),failKey='coach64_fails',fails=Number(cache.get(failKey)||0);
  if(fails>=5)throw new Error('Zu viele Fehlversuche. Bitte in 15 Minuten erneut versuchen.');
  if(coachDigest_(salt,String(pass||''))!==hash){
    cache.put(failKey,String(fails+1),900);
    throw new Error('Anmeldung fehlgeschlagen.');
  }
  cache.remove(failKey);
  const token=Utilities.getUuid()+Utilities.getUuid();CacheService.getScriptCache().put('coach64_'+token,'1',3600);return {token:token};
}

function COACH_LOGOUT_V64(token){if(token)CacheService.getScriptCache().remove('coach64_'+String(token));return true;}

function coachRequire_(token){if(!token||!CacheService.getScriptCache().get('coach64_'+String(token)))throw new Error('Coach-Anmeldung abgelaufen. Bitte erneut anmelden.');}

function COACH_GET_PLANS_V64(token){
 coachRequire_(token);
 return plans_(installedSpreadsheet_()).map(function(p){return {planId:planNormalize_(p.Trainingsplan_ID),code:String(p.Code||''),label:String(p.Bezeichnung||p.Code||p.Trainingsplan_ID)};});
}

function COACH_GET_PLAN_V64(token,planId){
 coachRequire_(token);
 const ss=installedSpreadsheet_(),sh=ss.getSheetByName('Trainingsplan_Coach');
 if(!sh)throw new Error('Tabellenblatt Trainingsplan_Coach fehlt. Bitte bestehende Tabellenstruktur prüfen.');
 const heads=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(s=>String(s).trim());
 const needed=['Woche','Einheit','Plan_ID','Uebung','Position'];
 const missing=needed.filter(h=>!heads.includes(h));
 if(missing.length)throw new Error('Trainingsplan_Coach: Pflichtspalten fehlen: '+missing.join(', '));
 const num=sh.getLastRow()-1;
 if(num<1)return {rows:[],notice:'Kein Plan vorhanden. In Wochen / Einheiten eine neue Einheit anlegen.'};
 const planRange=sh.getRange(2,1,num,heads.length),vals=planRange.getDisplayValues(),rawVals=planRange.getValues();
 const planFilter=planNormalize_(planId);
  const rows=vals.map((r,index)=>{
   if(!r.some(v=>v!==''))return null;
   const pi=heads.indexOf('Trainingsplan_ID');
   if(planNormalize_(pi>=0?(r[pi]||''):'')!==planFilter)return null;
   const o={};heads.forEach((h,i)=>o[h]=r[i]);
   o.Woche=Number(o.Woche);o.Position=Number(o.Position);o.Saetze_SOLL=Number(o.Saetze_SOLL);
   o.Aktiv=String(o.Aktiv).toLowerCase()==='true'||String(o.Aktiv).toLowerCase()==='wahr';
   const raw={};heads.forEach((h,i)=>raw[h]=rawVals[index][i]);o.__revision=coachRevision_(raw);return o;
 }).filter(Boolean);
 return {rows:rows};
}

/** H1: erwartet die echte Sheet-Zeilennummer (ab 2), nicht den Array-Index. */
function coachWriteRow_(sh,rowNumber,changes){
  if(!Number.isInteger(rowNumber)||rowNumber<2)throw new Error('Ungültige Zeilennummer.');
  const h=headers_(sh),map=headerMap_(h),range=sh.getRange(rowNumber,1,1,h.length),row=range.getValues()[0];
  Object.keys(changes).forEach(k=>{if(map[k]===undefined)throw new Error('Spalte nicht gefunden: '+k);row[map[k]]=cell_(k,changes[k])});
  range.setValues([row]);
}

function coachValidate_(d){if(!d||!String(d.Uebung||'').trim()||!String(d.Wdh_SOLL||'').trim()||!Number.isInteger(Number(d.Saetze_SOLL))||Number(d.Saetze_SOLL)<1||Number(d.Saetze_SOLL)>20||!Number.isInteger(Number(d.Position))||Number(d.Position)<1)throw new Error('Ungültiger Übungsdatensatz.');}

/** H3 (V7.20.1): Nur diese Felder duerfen ueber die Coach-API geschrieben werden. */
const COACH_EDITABLE_V64=Object.freeze(['Uebung','Muskelgruppe','Saetze_SOLL','Wdh_SOLL','Gewicht_SOLL_kg','RIR_SOLL','Position','Technik','Plan_Notiz','Aktiv']);
function pickEditable_(d){
  const o={};
  if(!d||typeof d!=='object')return o;
  COACH_EDITABLE_V64.forEach(function(k){
    if(d[k]===undefined)return;
    o[k]=typeof d[k]==='string'?d[k].slice(0,1000):d[k];
  });
  return o;
}

function COACH_SAVE_EXERCISE_V64(token,arg){coachRequire_(token);return withLock_(function(){
  const ss=installedSpreadsheet_(),sh=requireSheet_(ss,'Trainingsplan_Coach'),all=readObjects_(ss,'Trainingsplan_Coach',true);const d=pickEditable_(arg&&arg.data);coachValidate_(d);
  const week=Number(arg.week),unit=String(arg.unit||'');if(!Number.isInteger(week)||week<1||!validUnit_(unit))throw new Error('Ungültige Woche/Einheit.');
  const tp=planNormalize_((arg&&arg.trainingsplan)||'');
  const other=all.filter(r=>Number(r.Woche)===week&&String(r.Einheit)===unit&&String(r.Plan_ID)!==String(arg.planId||'')&&planNormalize_(r.Trainingsplan_ID||'')===tp);
  if(other.some(r=>Number(r.Position)===Number(d.Position)))throw new Error('Position ist in dieser Einheit bereits belegt.');
  if(arg.planId){const cur=all.find(r=>String(r.Plan_ID)===String(arg.planId)&&planNormalize_(r.Trainingsplan_ID||'')===tp);if(!cur)throw new Error('Übung nicht gefunden.');if(arg.revision&&arg.revision!==coachRevision_(cur))throw new Error('PLAN_CONFLICT: Die Uebung wurde inzwischen geaendert. Bitte neu laden.');if(Number(cur.Woche)!==week||String(cur.Einheit)!==unit)throw new Error('Einheit darf nicht per Übungseditor gewechselt werden.');
    coachWriteRow_(sh,cur.__row,d);markReportsDirty_();syncFormUnitChoicesSafe_();return {status:'SAVED',planId:arg.planId};}
  const name=other.length?String(other[0].Einheitsname||''):unit;
  const obj=Object.assign({},d,{Plan_ID:'P-'+Utilities.getUuid(),Uebung_ID:'E-'+Utilities.getUuid(),Planposition_ID:'PP-'+Utilities.getUuid(),Woche:week,Einheit:unit,Einheitsname:name,Trainingsplan_ID:tp});
  appendObjects_(ss,'Trainingsplan_Coach',[obj]);markReportsDirty_();syncFormUnitChoicesSafe_();return {status:'CREATED',planId:obj.Plan_ID};
});}

function COACH_COPY_WEEK_V64(token,from,to,planId){coachRequire_(token);return copyPlanWeek_(from,to,false,planId);}

function COACH_NEW_UNIT_V64(token,arg){coachRequire_(token);return withLock_(function(){
  const week=Number(arg.week),unit=String(arg.unit||''),name=String(arg.name||'').trim().slice(0,200),exercise=String(arg.exercise||'').trim().slice(0,200),tp=planNormalize_(arg.trainingsplan||'');if(!Number.isInteger(week)||week<1||!validUnit_(unit)||!exercise)throw new Error('Angaben ungültig.');
  const ss=installedSpreadsheet_(),all=readObjects_(ss,'Trainingsplan_Coach');if(all.some(r=>Number(r.Woche)===week&&String(r.Einheit)===unit&&planNormalize_(r.Trainingsplan_ID||'')===tp))throw new Error('Einheit existiert bereits; bitte dort Übungen ergänzen.');
  appendObjects_(ss,'Trainingsplan_Coach',[{Plan_ID:'P-'+Utilities.getUuid(),Uebung_ID:'E-'+Utilities.getUuid(),Planposition_ID:'PP-'+Utilities.getUuid(),Woche:week,Einheit:unit,Einheitsname:name||unit,Position:1,Uebung:exercise,Saetze_SOLL:3,Wdh_SOLL:'8-12',Aktiv:true,Trainingsplan_ID:tp}]);markReportsDirty_();syncFormUnitChoicesSafe_();return {status:'CREATED'};
});}

function COACH_RENAME_UNIT_V64(token,week,unit,name,planId){coachRequire_(token);return withLock_(function(){
  if(!String(name||'').trim())throw new Error('Name fehlt.');const ss=installedSpreadsheet_(),sh=requireSheet_(ss,'Trainingsplan_Coach'),rows=readObjects_(ss,'Trainingsplan_Coach',true);let count=0;
  count=coachBatchChange_(sh,rows,week,unit,'Einheitsname',String(name).trim().slice(0,200),planId);if(!count)throw new Error('Einheit nicht gefunden.');markReportsDirty_();return {changed:count};
});}

function COACH_DISABLE_UNIT_V64(token,week,unit,planId){coachRequire_(token);return withLock_(function(){
  const ss=installedSpreadsheet_(),sh=requireSheet_(ss,'Trainingsplan_Coach'),rows=readObjects_(ss,'Trainingsplan_Coach',true);let count=0;
  count=coachBatchChange_(sh,rows,week,unit,'Aktiv',false,planId);if(!count)throw new Error('Einheit nicht gefunden.');markReportsDirty_();syncFormUnitChoicesSafe_();return {disabled:count};
});}

function validUnit_(value){const s=String(value==null?'':value).trim();return s.length>=1&&s.length<=80&&!/[\r\n\t]/.test(s);}

function unitCodes_(plan,week){const seen=new Set(),result=[];plan.forEach(function(p){const u=String(p.Einheit||'').trim();if(Number(p.Woche)===Number(week)&&validUnit_(u)&&!seen.has(u)){seen.add(u);result.push(u);}});return result;}

/** Existing forms only. Never create replacement forms or silently reset historical answers. */
function formSpecs_(){
  return [
    {prop:'V5_DAILY_FORM_ID',config:'Daily_Form_ID',title:'Trainingseinheit',label:'Tages-Check-in',handler:'handleDailySubmitV5',daily:true},
    {prop:'V5_FEEDBACK_FORM_ID',config:'Feedback_Form_ID',title:'Einheit',label:'Trainingsfeedback',handler:'handleFeedbackSubmitV5',daily:false}
  ];
}

function formIdFromInput_(value){
  const raw=String(value==null?'':value).trim();
  if(!raw)return '';
  if(/\/forms\/d\/e\//.test(raw))return '';
  const m=raw.match(/\/forms\/d\/([A-Za-z0-9_-]+)\/edit(?:[?#/]|$)/);
  if(m)return m[1];
  return /^[A-Za-z0-9_-]{6,}$/.test(raw)?raw:'';
}

function resolveExistingForm_(ss,spec){
  const props=PropertiesService.getScriptProperties();
  const entries=[{source:'Skripteinstellungen',raw:props.getProperty(spec.prop)},
    {source:'Konfiguration',raw:getConfig_(ss,spec.config)}];
  const tested=new Set(),errors=[];
  for(let i=0;i<entries.length;i++){
    const e=entries[i];
    const id=formIdFromInput_(e.raw);
    if(!id){if(String(e.raw||'').trim())errors.push(e.source+': keine gültige Bearbeitungs-ID');continue;}
    if(tested.has(id))continue;
    tested.add(id);
    try{
      const form=FormApp.openById(id);
      const items=form.getItems();
      const question=items.find(function(x){return x.getTitle()===spec.title;});
      if(!question||question.getType()!==FormApp.ItemType.LIST){
        errors.push(e.source+': Auswahlfrage „'+spec.title+'“ nicht gefunden');
        continue;
      }
      return {form:form,id:id,question:question,source:e.source,errors:errors};
    }catch(err){errors.push(e.source+': '+String(err&&err.message||err));}
  }
  return {form:null,id:'',question:null,source:'',errors:errors};
}

function SYNC_FORM_UNITS_V65(){
  const ss=installedSpreadsheet_(),rows=readObjects_(ss,'Trainingsplan_Coach');
  const choices=[...new Set(rows.filter(function(p){return v5Bool_(p.Aktiv);})
    .map(function(p){return String(p.Einheit||'').trim();}).filter(validUnit_))];
  const hasUnits=choices.length>0,props=PropertiesService.getScriptProperties(),results=[];
  formSpecs_().forEach(function(spec){
    const found=resolveExistingForm_(ss,spec);
    if(!found.form){
      results.push({formular:spec.label,status:'NICHT_VERBUNDEN',hinweis:'Bestehenden Formular-Bearbeitungslink über das Menü erneut verbinden.',details:found.errors.join(' | ')});
      return;
    }
    try{
      const values=spec.daily?['Kein Training'].concat(choices):
        (hasUnits?choices:['Bitte zuerst Trainingsplan anlegen']);
      found.question.asListItem().setChoiceValues(values).setRequired(!spec.daily&&hasUnits);
      if(props.getProperty(spec.prop)!==found.id)props.setProperty(spec.prop,found.id);
      results.push({formular:spec.label,status:'AKTUALISIERT',quelle:found.source});
    }catch(err){
      results.push({formular:spec.label,status:'FEHLER',details:String(err&&err.message||err)});
    }
  });
  const changed=results.filter(function(x){return x.status==='AKTUALISIERT';}).length;
  const result={status:changed===2?(hasUnits?'OK':'NO_ACTIVE_UNITS'):changed===0?'FORMULARE_PRUEFEN':'TEILWEISE',formsChanged:changed,units:choices.length,forms:results};
  Logger.log('Formularabgleich: '+JSON.stringify(result));
  return result;
}

function CHECK_FORM_CONNECTIONS_V7121(){
  const ss=installedSpreadsheet_();
  const result=formSpecs_().map(function(spec){
    const found=resolveExistingForm_(ss,spec);
    return {formular:spec.label,zugriff:!!found.form,quelle:found.source||'',
      status:found.form?'OK':'FEHLT_ODER_KEIN_ZUGRIFF',hinweis:found.errors.join(' | ')};
  });
  Logger.log(JSON.stringify(result));return result;
}

function connectExistingFormDialog_(daily){
  const spec=formSpecs_()[daily?0:1],ui=SpreadsheetApp.getUi();
  const reply=ui.prompt(spec.label+' verbinden',
    'Bitte den Bearbeitungslink aus Google Forms einfügen (endet auf /edit). Es wird KEIN neues Formular angelegt.',ui.ButtonSet.OK_CANCEL);
  if(reply.getSelectedButton()!==ui.Button.OK)return {status:'ABGEBROCHEN'};
  const raw=String(reply.getResponseText()||'').trim();
  if(!/^https:\/\/docs\.google\.com\/forms\/d\/[A-Za-z0-9_-]+\/edit(?:[?#/]|$)/.test(raw)){
    ui.alert('Ungültiger Link. Öffne das bestehende Formular im Bearbeitungsmodus und kopiere die Adresse mit /edit.');
    return {status:'LINK_UNGUELTIG'};
  }
  const id=formIdFromInput_(raw);
  let form,items;
  try{form=FormApp.openById(id);items=form.getItems();}
  catch(err){throw new Error('Das bestehende Formular ist mit diesem Google-Konto nicht bearbeitbar oder wurde gelöscht. Bitte Bearbeitungsrechte und Link prüfen. Details: '+String(err&&err.message||err));}
  const item=items.find(function(x){return x.getTitle()===spec.title;});
  if(!item||item.getType()!==FormApp.ItemType.LIST)throw new Error('Das Formular hat keine Listenfrage „'+spec.title+'“. Keine Einstellung geändert.');
  const existing=ScriptApp.getProjectTriggers().filter(function(t){return t.getHandlerFunction()===spec.handler;});
  const alreadyConnected=existing.some(function(t){return typeof t.getTriggerSourceId==='function'&&t.getTriggerSourceId()===id;});
  if(!alreadyConnected)ScriptApp.newTrigger(spec.handler).forForm(form).onFormSubmit().create();
  const ss=installedSpreadsheet_();
  PropertiesService.getScriptProperties().setProperty(spec.prop,id);
  setConfig_(ss,spec.config,id);
  existing.forEach(function(t){
    const other=typeof t.getTriggerSourceId==='function'&&t.getTriggerSourceId()===id;
    if(!other)ScriptApp.deleteTrigger(t);
  });
  const sync=SYNC_FORM_UNITS_V65();
  ui.alert(spec.label+' verbunden. Formularauswahl: '+sync.status+'. Bestehende Antworten wurden nicht verändert.');
  return {status:'VERBUNDEN',formular:spec.label,abgleich:sync.status};
}
function CONNECT_DAILY_FORM_V7121(){return connectExistingFormDialog_(true);}
function CONNECT_FEEDBACK_FORM_V7121(){return connectExistingFormDialog_(false);}

function COACH_GET_NUTRITION_GOALS_V68(token) {
  coachRequire_(token);
  return readObjects_(installedSpreadsheet_(),'Zielvorgaben').map(function(r){
    return {week:Number(r.Woche),calories:v5Number_(r.Kalorien_SOLL),protein:v5Number_(r.Protein_SOLL_g),carbs:v5Number_(r.Kohlenhydrate_SOLL_g),fat:v5Number_(r.Fett_SOLL_g)};
  }).filter(function(r){return Number.isInteger(r.week)&&r.week>0;}).sort(function(a,b){return a.week-b.week;});
}

function COACH_SAVE_NUTRITION_GOALS_V68(token,payload) {
  coachRequire_(token);
  return withLock_(function(){
    if(!payload)throw new Error('Zieldaten fehlen.');
    const week=Number(payload.week);
    if(!Number.isSafeInteger(week)||week<1||week>10000)throw new Error('Ungültige Woche.');
    const defs=[['calories','Kalorien_SOLL',1000,10000],['protein','Protein_SOLL_g',0,1000],['carbs','Kohlenhydrate_SOLL_g',0,1500],['fat','Fett_SOLL_g',0,500]];
    const vals={};
    defs.forEach(function(d){
      const raw=payload[d[0]];
      if(raw===null||raw===undefined||String(raw).trim()==='')throw new Error('Alle vier Ernährungsziele müssen angegeben werden: '+d[0]);
      const n=Number(String(raw).replace(',','.'));
      if(!Number.isFinite(n)||n<d[2]||n>d[3])throw new Error('Ungültiger Wert: '+d[0]);
      vals[d[1]]=n;
    });
    const sh=requireSheet_(installedSpreadsheet_(),'Zielvorgaben'),h=headers_(sh),map=headerMap_(h);
    ['Woche','Kalorien_SOLL','Protein_SOLL_g','Kohlenhydrate_SOLL_g','Fett_SOLL_g'].forEach(function(k){if(map[k]===undefined)throw new Error('Spalte fehlt: '+k);});
    const n=sh.getLastRow(),rows=n>1?sh.getRange(2,1,n-1,h.length).getValues():[];
    const matches=rows.map(function(r,i){return Number(r[map.Woche])===week?i:-1;}).filter(function(i){return i>=0;});
    if(matches.length>1)throw new Error('Woche '+week+' kommt in Zielvorgaben mehrfach vor. Bitte zuerst bereinigen.');
    const index=matches.length?matches[0]:null,row=index===null?Array(h.length).fill(''):rows[index].slice();
    row[map.Woche]=week;Object.keys(vals).forEach(function(k){row[map[k]]=vals[k];});
    if(index===null)sh.appendRow(row);else sh.getRange(index+2,1,1,h.length).setValues([row]);
    markReportsDirty_();
    return {week:week,calories:vals.Kalorien_SOLL,protein:vals.Protein_SOLL_g,carbs:vals.Kohlenhydrate_SOLL_g,fat:vals.Fett_SOLL_g};
  });
}

function syncFormUnitChoicesSafe_(){
  try{return SYNC_FORM_UNITS_V65();}
  catch(e){Logger.log('Formular-Einheiten konnten nicht synchronisiert werden: '+String(e&&e.message||e));return {status:'ERROR',message:String(e&&e.message||e)};}
}



/** Menueeintrag: aktiviert die ereignisgesteuerte Aktualisierung (nur Tabellenmenue). */
