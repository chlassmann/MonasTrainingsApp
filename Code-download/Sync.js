// =================== Sync.gs ===================

function SYNC_ORIGINAL_SETUP_V77(){
  const ui=SpreadsheetApp.getUi();
  const r=ui.prompt('Trainerdatei verbinden','Link zur KOPIE der ursprünglichen, als Google Sheets gespeicherten Trainerdatei einfügen (leer = hinterlegte Default-ID '+ORIGINAL_SYNC_V77.TARGET_ID+'). Originaldatei und Trainings-App müssen unterschiedliche Dateien sein.',ui.ButtonSet.OK_CANCEL);
  if(r.getSelectedButton()!==ui.Button.OK)return;
  const input=String(r.getResponseText()||'').trim()||ORIGINAL_SYNC_V77.TARGET_ID;
  try {const x=syncOriginalConnect_(input);ui.alert('Verbunden: '+x.name, x.message+'\nDer Abgleich läuft nach neuen oder geänderten Einträgen.', ui.ButtonSet.OK);}
  catch(e){ui.alert('Einrichtung fehlgeschlagen', String(e.message), ui.ButtonSet.OK);throw e;}
}

function originalSyncExtractId_(value){
  const s=String(value||'').trim();const m=s.match(/\/spreadsheets\/d\/([\w-]+)/);const id=m?m[1]:s;
  if(!/^[\w-]{20,}$/.test(id))throw new Error('Ungültiger Google-Sheets-Link.');return id;
}

/** Trainerdatei-ID: gesetzte Property, sonst hinterlegte Default-ID (Config.js). */
function trainerFileId_(props){ const p=props||PropertiesService.getScriptProperties(); return p.getProperty(ORIGINAL_SYNC_V77.PROP)||ORIGINAL_SYNC_V77.TARGET_ID||''; }

function originalSyncOriginalSheet_(target){
  const sheets=target.getSheets();
  // V7.21.2: Neue Plantab-Namenskonvention bevorzugen.
  // Wochenblätter sind keine Vorlage und werden ausdrücklich ausgeschlossen.
  let sh=sheets.find(function(sheet){
    const name=String(sheet.getName()||'').trim();
    return /^Trainingsplan\s*-\s*Template\b/i.test(name)&&
      !/\bWoche\s+\d+\s*-\s*\d+/i.test(name);
  });
  // Rückwärtskompatibilität zu Trainerdateien vor V7.21.
  if(!sh){
    sh=sheets.find(function(sheet){
      const name=String(sheet.getName()||'').trim();
      return /^Trainingsplan Template/i.test(name)&&
        !/\bWoche\s+\d+\s*-\s*\d+/i.test(name);
    });
  }
  if(!sh)throw new Error('Kein Trainingsplan-Template gefunden. Erwartet wird z. B. „Trainingsplan- Template - Mona“.');
  return sh;
}

/** M1 (V7.20.1): Zeilenpruefung aus der zentralen Layoutkonstante. */
function originalSyncValidateTarget_(target){
  const source=originalSyncOriginalSheet_(target);
  if(!target.getSheetByName('Datentracker')||!target.getSheetByName('Overview'))throw new Error('Trainerdatei nicht erkannt: Datentracker/Overview fehlen.');
  if(source.getMaxColumns()<11+9*67+50||source.getMaxRows()<ORIGINAL_SYNC_V77.LAST_ROW)throw new Error('Zehn-Wochen-Layout passt nicht zur Originaldatei.');
}

/** M6 (V7.20.1): Sync-Zustand gehoert zu genau einer Trainerdatei. Beim Trennen oder
 * Verbinden einer neuen Datei werden alle Baselines, Hashes und Konflikte entfernt. */
function syncPurgeState_(){
  const p=PropertiesService.getScriptProperties(),keys=p.getKeys();
  const prefixes=['SYNC_V715_','SYNC_V79_BLOCK_',TRAINER_ACTUAL_V719.baseline];
  const exact=['SYNC_V711_DAILY_HASH','SYNC_ORIGINAL_V79_LAST','SYNC_V79_ACTIVATED',
    TRAINER_BACKSYNC_V714.dirtyWeeks,TRAINER_BACKSYNC_V714.lastResult,
    TRAINER_ACTUAL_V719.dirty,TRAINER_ACTUAL_V719.conflicts,TRAINER_ACTUAL_V719.last];
  let removed=0;
  keys.forEach(function(k){
    if(exact.indexOf(k)>=0||prefixes.some(function(pre){return k.indexOf(pre)===0;})){p.deleteProperty(k);removed++;}
  });
  return removed;
}

function syncOriginalConnect_(input){
  const id=originalSyncExtractId_(input),source=installedSpreadsheet_();
  if(source.getId()===id)throw new Error('Die Trainerdatei muss von der Trainings-App getrennt sein.');
  const target=SpreadsheetApp.openById(id);originalSyncValidateTarget_(target);
  const props=PropertiesService.getScriptProperties();const old=props.getProperty(ORIGINAL_SYNC_V77.PROP);
  if(old&&old!==id)throw new Error('Bereits andere Trainerdatei verbunden. Erst bestehende Verbindung stoppen.');
  if(!old)syncPurgeState_();
  props.setProperty(ORIGINAL_SYNC_V77.PROP,id);
  try{
    const result=syncOriginalRun_(false);
    if(result.ok===false)throw new Error('Erstabgleich unvollständig: '+result.message+' Bitte manuell prüfen.');
    props.setProperty(TRAINER_BACKSYNC_V714.enabled,'true');
    const backsync=trainerBacksyncEnsureTrigger_();
    return {name:target.getName(),message:result.message,trainerBacksync:backsync};
  }
  catch(e){
    // M5: Bei bereits bestehender Verbindung bleiben Verbindung und Trigger erhalten.
    if(!old){props.deleteProperty(ORIGINAL_SYNC_V77.PROP);trainerBacksyncRemoveTriggers_();}
    throw e;
  }
}

function syncOriginalRun_(force){
  const p=PropertiesService.getScriptProperties(),marker=p.getProperty('V713_SYNC_DIRTY');
  const result=originalSyncExecute_(false,!!force);
  Logger.log(JSON.stringify(result));
  const ui=(typeof SpreadsheetApp!=='undefined'&&SpreadsheetApp.getActiveSpreadsheet())?SpreadsheetApp.getUi():null;
  if(ui){
    const perPlanMsg=(result.perPlan||[]).map(function(x){return x.code+': '+(x.ok?'OK':'FEHLER');}).join(', ');
    ui.alert('Originalvorlage abgeglichen','Planergebnisse: '+perPlanMsg+'. Details siehe Protokoll (Erweiterungen > Apps Script > Ausfuehrungen).',ui.ButtonSet.OK);
  }
  if(marker&&p.getProperty('V713_SYNC_DIRTY')===marker)p.deleteProperty('V713_SYNC_DIRTY');
  return result;
}

function SYNC_ORIGINAL_NOW_V77(){requireMenuContext_();return syncOriginalRun_(false);}

function SYNC_ORIGINAL_FORCE_V79(){requireMenuContext_();return syncOriginalRun_(true);}

/** Retired hook: old hourly triggers must not perform a second sync before cleanup. */
function syncOriginalStop_(){
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===ORIGINAL_SYNC_V77.HANDLER).forEach(t=>ScriptApp.deleteTrigger(t));
  trainerBacksyncRemoveTriggers_();
  const p=PropertiesService.getScriptProperties();
  p.deleteProperty(ORIGINAL_SYNC_V77.PROP);
  p.deleteProperty(TRAINER_BACKSYNC_V714.enabled);
  syncPurgeState_();
  return 'Sync gestoppt. Keine Zieldaten gelöscht.';
}

function SYNC_ORIGINAL_STOP_UI_V7201(){
  const ui=SpreadsheetApp.getUi();
  const a=ui.alert('Trainerdatei trennen','Verbindung, Trigger und alle Abgleich-Referenzen entfernen? Daten in beiden Dateien bleiben unverändert.',ui.ButtonSet.OK_CANCEL);
  if(a!==ui.Button.OK)return 'Abgebrochen.';
  const msg=syncOriginalStop_();ui.alert(msg);return msg;
}

function SYNC_ORIGINAL_STATUS_V77(){
  requireMenuContext_();
  const p=PropertiesService.getScriptProperties(),id=trainerFileId_(p),last=p.getProperty('SYNC_ORIGINAL_V79_LAST');
  const result={connected:!!id,targetId:id||'',eventMode:p.getProperty('V713_EVENT_ENABLED')==='true',hourlyTriggers:ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===ORIGINAL_SYNC_V77.HANDLER).length,lastResult:last?JSON.parse(last):null,
    perPlan:plans_(installedSpreadsheet_()).map(function(planRow){const planId=planNormalize_(planRow.Trainingsplan_ID);const key=planIsMain_(planId)?'SYNC_ORIGINAL_V79_LAST':planScopedKey_('SYNC_ORIGINAL_LAST',planId);const raw=p.getProperty(key);return {planId:planId,code:String(planRow.Code||planId||''),ok:raw?!!JSON.parse(raw).ok:false,lastResult:raw?JSON.parse(raw):null};}),
    trainerBacksync:{enabled:p.getProperty(TRAINER_BACKSYNC_V714.enabled)==='true',editTriggers:trainerBacksyncTriggers_().length,pendingWeeks:trainerBacksyncReadDirtyWeeks_(),lastResult:p.getProperty(TRAINER_BACKSYNC_V714.lastResult)||''}};
  Logger.log(JSON.stringify(result));return result;
}

function originalSyncIndex_(sh){
  const n=sh.getLastRow(),w=sh.getLastColumn();if(n<2||!w)return [];
  const rows=sh.getRange(1,1,n,w).getValues();const h=rows[0].map(String);
  return rows.slice(1).map(r=>Object.fromEntries(h.map((key,i)=>[key,r[i]]))).filter(x=>Object.values(x).some(v=>v!==''&&v!=null));
}

function originalSyncNum_(value){
  if(value==null||value==='')return null;
  const v=typeof value==='string'?value.trim().replace(',','.'):value;
  if(v instanceof Date||typeof v==='boolean')return null;
  const n=Number(v);return Number.isFinite(n)?n:null;
}

function originalSyncActive_(v){return v5Bool_(v);}

function originalSyncUnitSlots_(plan,first,last){
  const active=plan.filter(p=>Number(p.Woche)>=first&&Number(p.Woche)<=last&&originalSyncActive_(p.Aktiv));
  const units=[...new Set(active.map(p=>String(p.Einheit||'').trim()).filter(Boolean))];
  const slots=Array(7).fill('');
  for(let i=0;i<7;i++)if(units.includes('ABCDEFG'[i]))slots[i]='ABCDEFG'[i];
  units.filter(x=>!/[A-G]/.test(x)||x.length!==1).forEach(name=>{
    const free=slots.indexOf('');if(free<0)throw new Error('Maximal 7 verschiedene Einheiten pro 10-Wochen-Tab, inklusive Freitext.');
    slots[free]=name;
  });
  for(let i=0;i<7;i++)if(!slots[i])slots[i]='ABCDEFG'[i];
  return slots;
}

function originalSyncPlanRow_(entry,slots){
  const index=slots.indexOf(String(entry.Einheit||'')),position=originalSyncNum_(entry.Position);
  if(index<0||!Number.isInteger(position)||position<1||position>13)return null;
  return ORIGINAL_SYNC_V77.STARTS[index]+2*(position-1);
}

function originalSyncTenWeekName_(first){return 'Trainingsplan Woche '+first+'-'+(first+9);}
/** V7.28.2: Trainereigene Schreibweisen wie "Trainingsplan- Woche 11-20" werden erkannt. */
function originalSyncWeekSheetRegex_(first){return new RegExp('^Trainingsplan\\s*-?\\s*Woche\\s+'+first+'\\s*[-\\u2013]\\s*'+(first+9)+'$','i');}
function originalSyncFindWeekSheet_(target,first){
  const canonical=originalSyncTenWeekName_(first);
  const exact=target.getSheetByName(canonical);
  if(exact)return {sheet:exact,name:exact.getName()};
  const re=originalSyncWeekSheetRegex_(first);
  const match=target.getSheets().find(function(sh){return re.test(String(sh.getName()).trim());});
  return match?{sheet:match,name:match.getName()}:null;
}

function originalSyncTitleAnchors_(){return [27,90,158,225,293,359,426,493,560,627];}

function originalSyncEnsureTitles_(sheet,first){
  const anchors=originalSyncTitleAnchors_();
  anchors.forEach(function(col,i){
    const range=sheet.getRange(3,col),title='Dein Trainingsplan\nWOCHE '+(first+i);
    if(String(range.getDisplayValue()||'')!==title)range.setValue(title);
  });
}

function originalSyncInputCells_(fn){
  for(let k=0;k<10;k++){
    const off=k*ORIGINAL_SYNC_V77.WEEK_STRIDE;
    for(const start of ORIGINAL_SYNC_V77.STARTS){
      for(let pos=0;pos<13;pos++){
        const row=start+pos*2;
        for(const [col,width] of [[11,4],[15,8],[23,2],[26,4],[30,1],[32,5],[37,3]])
          for(let dc=0;dc<width;dc++)fn(row,col+dc+off,k);
        for(const rr of [row,row+1]){
          for(const col of [40,41])fn(rr,col+off,k);
          for(let col=43;col<=52;col++)fn(rr,col+off,k);
        }
      }
    }
  }
}

/** Only remove copied HARD-CODED observations; original formulas survive 1:1. */
function originalSyncCleanTemplateConstants_(sheet){
  const input=new Set();originalSyncInputCells_(function(row,col){input.add(row+':'+col);});
  const ranges=[];const rowMin=ORIGINAL_SYNC_V77.STARTS[0],rowCount=ORIGINAL_SYNC_V77.LAST_ROW-rowMin+1;
  for(let k=0;k<10;k++){
    const left=11+k*ORIGINAL_SYNC_V77.WEEK_STRIDE,width=42;
    const rg=sheet.getRange(rowMin,left,rowCount,width);
    const values=rg.getValues(),formulas=rg.getFormulas();
    for(let i=0;i<rowCount;i++)for(let j=0;j<width;j++){
      const row=rowMin+i,col=left+j;
      if(!input.has(row+':'+col)||formulas[i][j]||values[i][j]===''||values[i][j]==null)continue;
      ranges.push(sheet.getRange(row,col).getA1Notation());
    }
  }
  for(let i=0;i<ranges.length;i+=150)sheet.getRangeList(ranges.slice(i,i+150)).clearContent();
  return ranges.length;
}

/** Restore formulas accidentally erased by V7.14, never overwrite ANY user value.
 * M1: gleicher Zeilenbereich wie CleanTemplateConstants (bis LAST_ROW). */
function originalSyncRestoreMissingFormulas_(target,base,sheet){
  const input=new Set();originalSyncInputCells_(function(row,col){input.add(row+':'+col);});
  const ops=new Map(),rowMin=ORIGINAL_SYNC_V77.STARTS[0],rowCount=ORIGINAL_SYNC_V77.LAST_ROW-rowMin+1;
  for(let k=0;k<10;k++){
    const left=11+k*ORIGINAL_SYNC_V77.WEEK_STRIDE,width=42;
    const src=base.getRange(rowMin,left,rowCount,width).getFormulas();
    const dst=sheet.getRange(rowMin,left,rowCount,width),values=dst.getValues(),formulas=dst.getFormulas();
    for(let i=0;i<rowCount;i++)for(let j=0;j<width;j++){
      const row=rowMin+i,col=left+j;
      if(!input.has(row+':'+col)||!src[i][j]||formulas[i][j]||values[i][j]!==''&&values[i][j]!=null)continue;
      const range="'"+sheet.getName().replace(/'/g,"''")+"'!"+sheet.getRange(row,col).getA1Notation();
      ops.set(range,src[i][j]);
    }
  }
  if(ops.size)originalSyncBatchWrite_(target,ops,'USER_ENTERED');
  return ops.size;
}

function originalSyncEnsureCharts_(base,sheet,warnings){
  if(base.getSheetId()===sheet.getSheetId())return;
  const src=base.getCharts(),dst=sheet.getCharts();
  if(!src.length)return;
  for(let i=0;i<src.length;i++){
    try{
      const ranges=src[i].getRanges();
      if(!ranges.length){warnings.push('Diagramm '+(i+1)+': Vorlage liefert keine auswertbare Datenreihe. Manuelle Prüfung nötig.');continue;}
      if(dst[i]&&dst[i].getRanges().length&&dst[i].getRanges().every(function(r){return r.getSheet().getSheetId()!==base.getSheetId();}))continue;
      const builder=src[i].modify().clearRanges();
      ranges.forEach(function(r){
        builder.addRange(r.getSheet().getSheetId()===base.getSheetId()?sheet.getRange(r.getA1Notation()):r);
      });
      const ci=src[i].getContainerInfo();
      builder.setPosition(ci.getAnchorRow(),ci.getAnchorColumn(),ci.getOffsetX(),ci.getOffsetY());
      const chart=builder.build();
      if(dst[i])sheet.removeChart(dst[i]);
      sheet.insertChart(chart);
    }catch(error){warnings.push('Diagramm '+(i+1)+' konnte nicht wiederhergestellt werden: '+String(error.message||error));}
  }
}

function originalSyncPlanHash_(rows,week){
  const list=rows.filter(r=>Number(r.Woche)===Number(week)&&originalSyncActive_(r.Aktiv))
    .map(r=>[String(r.Einheit||''),Number(r.Position),trainerBacksyncNameKey_(r.Uebung),
      Number(r.Saetze_SOLL)||0,trainerBacksyncTrim_(repsTarget_(r.Wdh_SOLL)),trainerBacksyncTrim_(r.RIR_SOLL),
      trainerBacksyncTrim_(r.Muskelgruppe),trainerBacksyncTrim_(r.Technik),trainerBacksyncTrim_(r.Plan_Notiz)])
    .sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b)));
  return originalSyncHash_(list);
}
function originalSyncTrainerHash_(records){
  return originalSyncHash_(records.filter(r=>r.exercise).map(r=>[
    String(r.unit),Number(r.position),trainerBacksyncNameKey_(r.exercise),Number(r.sets)||0,
    trainerBacksyncTrim_(r.reps),trainerBacksyncTrim_(r.rir),trainerBacksyncTrim_(r.muscle),
    trainerBacksyncTrim_(r.technique),trainerBacksyncTrim_(r.note)
  ]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b))));
}
function originalSyncReadyKey_(week,planId){return planScopedKey_('SYNC_V715_READY_'+week,planId);}
function originalSyncSourceKey_(week,planId){return planScopedKey_('SYNC_V715_SRC_'+week,planId);}
function originalSyncTrainerKey_(week,planId){return planScopedKey_('SYNC_V715_TRAINER_'+week,planId);}
function originalSyncConflictKey_(week,planId){return planScopedKey_('SYNC_V715_CONFLICT_'+week,planId);}

/** V8.3 Self-Healing: Ready-/Baseline-Marker fuer Wochen > 10 neu setzen, wenn sich die
 * App-Seite seit dem letzten Vorwaertsabgleich nicht geaendert hat (Block-Hash SYNC_V79_BLOCK_*)
 * ODER der Trainerplan exakt dem App-Plan entspricht. Damit sind Unterschiede am Trainerblatt
 * eindeutig Trainer-Aenderungen und duerfen ruecksynchronisiert werden. Wochen <= 10 brauchen
 * keinen Marker. Liefert pro Woche {week, ready, healed, reason?}. */
function originalSyncEnsureReadyMarkers_(target, planRows, setRows, weeks, planId){
  planId=planNormalize_(planId);
  const props=PropertiesService.getScriptProperties();
  const out=[];
  (weeks||[]).forEach(function(week){
    week=Number(week);
    if(!Number.isInteger(week)||week<=0)return;
    if(week<=10){out.push({week:week,ready:true,healed:false,skipped:true});return;}
    if(props.getProperty(originalSyncReadyKey_(week,planId))==='true'){out.push({week:week,ready:true,healed:false});return;}
    const first=1+Math.floor((week-1)/10)*10;
    let records=null,reason='';
    try{records=trainerBacksyncReadWeek_(target,planRows,week,planId);}
    catch(error){reason=String(error&&error.message||error);}
    if(!records){out.push({week:week,ready:false,healed:false,reason:reason||'Trainerblatt fehlt.'});return;}
    let appUnchanged=false;
    try{
      const prev=JSON.parse(props.getProperty(planScopedKey_('SYNC_V79_BLOCK_'+first,planId))||'{}');
      const appHash=originalSyncHash_([planRows.filter(function(r){return Number(r.Woche)===week;}),(setRows||[]).filter(function(r){return Number(r.Woche)===week;})]);
      appUnchanged=prev[week]===appHash;
    }catch(error){appUnchanged=false;}
    // Layout-Nachweis: Die App hat diesen Wochenblock frueher schon synchronisiert, wenn
    // das Wochenblatt existiert und der WOCHE-Titel an der erwarteten Spalte steht.
    let layoutOk=false;
    try{
      const info=trainerBacksyncSheetForWeek_(target,week,planId);
      if(info.sheet){
        const off=(week-info.first)*ORIGINAL_SYNC_V77.WEEK_STRIDE;
        layoutOk=String(info.sheet.getRange(3,27+off).getDisplayValue()||'').indexOf('WOCHE '+week)>=0;
      }
    }catch(error){layoutOk=false;}
    const formulaOk=props.getProperty(planScopedKey_('SYNC_V715_FORMULA_CHECK_'+first,planId))==='true';
    if(appUnchanged||layoutOk||formulaOk||originalSyncMatchingPlan_(records,planRows,null,week)){
      props.setProperty(originalSyncReadyKey_(week,planId),'true');
      props.setProperty(originalSyncSourceKey_(week,planId),originalSyncPlanHash_(planRows,week));
      props.setProperty(originalSyncTrainerKey_(week,planId),originalSyncTrainerHash_(records));
      props.deleteProperty(originalSyncConflictKey_(week,planId));
      out.push({week:week,ready:true,healed:true,reason:appUnchanged?'App-Seite seit letztem Abgleich unveraendert':(layoutOk||formulaOk?'Wochenblock bereits frueher synchronisiert':'Trainerplan entspricht App-Plan')});
    }else{
      out.push({week:week,ready:false,healed:false,reason:reason||'Trainerblatt ohne App-Sync-Nachweis; zuerst Vorwaertsabgleich ausfuehren.'});
    }
  });
  return out;
}
function originalSyncMatchingPlan_(records,plan,slots,week){
  const active=plan.filter(p=>Number(p.Woche)===week&&originalSyncActive_(p.Aktiv));
  if(!active.length)return false;
  if(records.filter(r=>r.exercise).length!==active.length)return false;
  const equal=function(a,b){return trainerBacksyncTrim_(a)===trainerBacksyncTrim_(b);};
  return active.every(p=>{
    const rec=records.find(r=>String(r.unit)===String(p.Einheit)&&Number(r.position)===Number(p.Position));
    return rec
      &&trainerBacksyncNameKey_(rec.exercise)===trainerBacksyncNameKey_(p.Uebung)
      &&Number(rec.sets)===Number(p.Saetze_SOLL)
      &&equal(rec.reps,repsTarget_(p.Wdh_SOLL))
      &&equal(rec.muscle,p.Muskelgruppe)
      &&equal(rec.rir,p.RIR_SOLL)
      &&equal(rec.technique,p.Technik)
      &&equal(rec.note,p.Plan_Notiz);
  });
}

/** Never delete a coach sheet automatically. After a MANUAL deletion/recreation,
 * reset the per-week hashes so a brand-new blank template is not misidentified as a trainer edit. */
function originalSyncResetRecreatedBlock_(first,planId){
  if(!Number.isInteger(first)||first<=1||(first-1)%10!==0)throw new Error('Ungültiger Blattblock zum Zurücksetzen: '+first);
  planId=planNormalize_(planId);
  const p=PropertiesService.getScriptProperties();
  const keys=[planScopedKey_('SYNC_V79_BLOCK_'+first,planId),planScopedKey_('SYNC_V715_FORMULA_CHECK_'+first,planId)];
  for(let week=first;week<first+10;week++)keys.push(
    originalSyncReadyKey_(week,planId),originalSyncSourceKey_(week,planId),
    originalSyncTrainerKey_(week,planId),originalSyncConflictKey_(week,planId));
  keys.forEach(function(key){p.deleteProperty(key);});
  const pending=trainerBacksyncReadDirtyWeeks_().filter(function(week){return week<first||week>=first+10;});
  if(pending.length)p.setProperty(TRAINER_BACKSYNC_V714.dirtyWeeks,JSON.stringify({weeks:pending,nonce:Utilities.getUuid()}));
  else p.deleteProperty(TRAINER_BACKSYNC_V714.dirtyWeeks);
  return {block:first+'-'+(first+9),keysCleared:keys.length};
}

function originalSyncGetSheet_(target,base,first,plan){
  const planId=planNormalize_(plan&&plan.Trainingsplan_ID);
  if(first===1)return {sheet:base,created:false};
  const existing=planFindWeekSheet_(target,plan,first);
  if(existing)return {sheet:existing.sheet,created:false};
  /* V8.3: Ein Plan umfasst maximal 10 Wochen (Basis-Tab). Wochenbloecke ab Woche 11
     werden NICHT mehr automatisch in der Trainerdatei angelegt. Der Trainer legt das
     Tab manuell an und registriert es als neuen Plan in der App. */
  throw new Error('Plan '+planId+' hat Wochen ausserhalb 1-10 (Block ab Woche '+first+'). Trainer-Tabs werden nicht mehr automatisch angelegt: Bitte in der Trainerdatei manuell ein neues Tab erstellen, als neuen Plan registrieren (Menue Plan -> "Trainingsplaene aus Trainerdatei importieren") und die betroffenen Wochen dorthin umhaengen (Menue Plan -> "Wochen 11-20 von MAIN auf Ziel-Plan umhaengen").');
}

function originalSyncSet_(ops,sheet,row,col,value){
  const name="'"+sheet.getName().replace(/'/g,"''")+"'!"+sheet.getRange(row,col).getA1Notation();
  ops.set(name,value==null?'':value);
}

function originalSyncFillPlan_(ops,sheet,plans,slots,week,first,editable,warnings){
  const off=(week-first)*ORIGINAL_SYNC_V77.WEEK_STRIDE;
  const offset=ORIGINAL_SYNC_V77.INPUT_OFFSETS;
  const current=plans.filter(p=>Number(p.Woche)===week&&originalSyncActive_(p.Aktiv));
  const used=new Set();
  current.forEach(p=>{
    const row=originalSyncPlanRow_(p,slots);if(!row){warnings.push('Planwoche '+week+': Position/Einheit nicht darstellbar: '+p.Uebung);return;}
    const key=String(p.Einheit)+'/'+String(p.Position);
    if(used.has(key)){warnings.push('Doppelte Planposition '+week+': '+key);return;}
    used.add(key);
    if(editable){
      for(const [k,field] of [['muscle','Muskelgruppe'],['exercise','Uebung'],['sets','Saetze_SOLL'],['repsGoal','Wdh_SOLL'],['rir','RIR_SOLL'],['technique','Technik'],['note','Plan_Notiz']]){
        const v=p[field];
        if(v!==undefined&&v!==null)originalSyncSet_(ops,sheet,row,11+off+offset[k],
          field==='Wdh_SOLL'?repsTextCanonical_(v,V5.TZ):v);
      }
    }
  });
}

function originalSyncSetsFor_(sets,plan,w,unit){
  const all=sets.filter(s=>Number(s.Woche)===w&&String(s.Einheit)===unit&&originalSyncActive_(s.Aktiv));
  const stable=String(plan.Planposition_ID||'');
  let matches=stable?all.filter(s=>String(s.Planposition_ID||'')===stable):[];
  if(!matches.length)matches=all.filter(s=>Number(s.Position)===Number(plan.Position)&&String(s.Uebung_ID)===String(plan.Uebung_ID));
  if(!matches.length)matches=all.filter(s=>Number(s.Position)===Number(plan.Position)&&trainerBacksyncNameKey_(s.Uebung)===trainerBacksyncNameKey_(plan.Uebung));
  if(!matches.length)return [];
  const groups=new Map();
  matches.forEach(s=>{const k=String(s.Session_ID||'IMPORT|'+String(s.Datum||''));if(!groups.has(k))groups.set(k,[]);groups.get(k).push(s);});
  const entries=[...groups.values()];
  entries.sort((a,b)=>Math.max(...a.map(s=>new Date(s.Datum).getTime()||0))-Math.max(...b.map(s=>new Date(s.Datum).getTime()||0)));
  const latest=entries[entries.length-1]||[];
  const byNr=new Map();latest.forEach(s=>{const nr=originalSyncNum_(s.Satz_Nr);if(nr>0)byNr.set(nr,s);});
  return [...byNr.values()].sort((a,b)=>Number(a.Satz_Nr)-Number(b.Satz_Nr));
}

/** H5 (V7.20.1): Bei mehr als zwei Gewichten wird nur das hoechste Gewicht ins
 * Trainerlayout geschrieben. Die Trainer-Notizzelle wird NICHT mehr veraendert
 * (kein Rueckfluss ueber den Rueckabgleich, kein Wachstum pro Zyklus). Die
 * uebrigen Gewichte bleiben vollstaendig im Trainingstagebuch erhalten. */
function originalSyncFillSets_(ops,sheet,plans,sets,slots,week,first,editable,warnings,allowedRows,diag){
  const offset=(week-first)*ORIGINAL_SYNC_V77.WEEK_STRIDE;
  const active=plans.filter(p=>Number(p.Woche)===week&&originalSyncActive_(p.Aktiv));
  active.forEach(p=>{
    const diagRow={week:week,unit:String(p.Einheit),position:Number(p.Position),uebung:String(p.Uebung),row:null,saetze:0,gewichte:[],wdh:[],hinweis:''};
    const row=originalSyncPlanRow_(p,slots);if(!row){diagRow.hinweis='Position nicht im Trainerlayout darstellbar';if(diag)diag.push(diagRow);return;}
    if(allowedRows&&!allowedRows.has(row)){warnings.push('W'+week+': Original-Übungsname passt nicht zu Planposition: '+p.Uebung);diagRow.hinweis='Name passt nicht, Zeile '+row;diagRow.row=row;if(diag)diag.push(diagRow);return;}
    const actual=originalSyncSetsFor_(sets,p,week,String(p.Einheit));
    if(!actual.length){diagRow.hinweis='Keine passenden App-Saetze gefunden';diagRow.row=row;if(diag)diag.push(diagRow);return;}
    diagRow.row=row;diagRow.saetze=actual.length;
    const weightGroups=new Map();
    for(const s of actual){
      const w=originalSyncNum_(s.Gewicht_kg),reps=originalSyncNum_(s.Wiederholungen);
      if(reps===null){warnings.push('W'+week+' '+p.Uebung+': nichtnumerische Wiederholungen ausgelassen.');continue;}
      const k=w===null?'':String(w);if(!weightGroups.has(k))weightGroups.set(k,[]);weightGroups.get(k).push(reps);
    }

    let groupsToRender = [...weightGroups];
    const weightSequence=actual.filter(x=>originalSyncNum_(x.Wiederholungen)!==null).map(x=>{const w=originalSyncNum_(x.Gewicht_kg);return w===null?'':String(w);});
    const uniqueSequence=weightSequence.filter((v,i)=>i===0||v!==weightSequence[i-1]);

    if(groupsToRender.length>2||uniqueSequence.length>2){
      const maxWeight=Math.max(...groupsToRender.map(g=>Number(g[0])));
      groupsToRender=[[String(maxWeight),weightGroups.get(String(maxWeight))]];
      warnings.push('W'+week+' '+p.Einheit+' '+p.Uebung+': mehr als zwei Gewichte, nur das höchste ('+maxWeight+' kg) im Trainerlayout; alle Sätze im Trainingstagebuch.');
    }

    if(groupsToRender.some(v=>v[1].length>10)){
      warnings.push('W'+week+' '+p.Einheit+' '+p.Uebung+': mehr als zehn Wiederholungsfelder; bitte manuell prüfen.');return;
    }

    for(let i=0;i<2;i++){originalSyncSet_(ops,sheet,row+i,40+offset,'');for(let j=0;j<10;j++)originalSyncSet_(ops,sheet,row+i,43+offset+j,'');}

    groupsToRender.forEach(([weight,reps],i)=>{
      const r=row+i;
      if(weight!=='')originalSyncSet_(ops,sheet,r,40+offset,Number(weight));
      reps.forEach((rep,index)=>originalSyncSet_(ops,sheet,r,43+offset+index,rep));
    });
    diagRow.gewichte=groupsToRender.map(g=>g[0]);diagRow.wdh=groupsToRender.map(g=>g[1]);
    if(diag)diag.push(diagRow);
  });
}

/** M12 (V7.20.1): Wiederholung bei 429 und 5xx mit Backoff (1 s, 2 s, 4 s). */
function originalSyncBatchWrite_(target,operations,mode){
  if(!operations.size)return 0;
  const entries=[...operations].map(([range,value])=>({range,majorDimension:'ROWS',values:[[value]]}));
  const url='https://sheets.googleapis.com/v4/spreadsheets/'+encodeURIComponent(target.getId())+'/values:batchUpdate';
  for(let offset=0;offset<entries.length;offset+=400){
    const block=entries.slice(offset,offset+400);
    let attempt=0;
    for(;;){
      const response=UrlFetchApp.fetch(url,{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},payload:JSON.stringify({valueInputOption:mode||'RAW',data:block}),muteHttpExceptions:true});
      const code=response.getResponseCode();
      if(code===200)break;
      if((code===429||code>=500)&&attempt<3){Utilities.sleep(1000*Math.pow(2,attempt));attempt++;continue;}
      throw new Error('Schreibfehler Google Sheets API HTTP '+code+': '+response.getContentText().slice(0,350));
    }
  }
  return entries.length;
}

function originalSyncDedupeDaily_(daily,warnings){
  const byDate=new Map();
  (daily||[]).forEach(function(row){
    const date=v5Iso_(row.Datum);
    if(!date){warnings.push('Check-in ohne gültiges Datum übersprungen.');return;}
    let merged=byDate.get(date)||{Datum:v5Date_(row.Datum)};
    CHECKIN_ARCHIVE_HEADERS_V711.forEach(function(key){
      if(key==='Datum'||key==='Quelle_Datei_ID')return;
      const value=row[key];
      if(value!==null&&value!==undefined&&value!==''&&!(typeof value==='number'&&!isFinite(value)))merged[key]=value;
    });
    byDate.set(date,merged);
  });
  return [...byDate.values()].sort(function(a,b){return v5Iso_(a.Datum).localeCompare(v5Iso_(b.Datum));});
}

function originalSyncArchiveDaily_(target,sourceId,daily){
  if(!daily.length)return {rowsChanged:0,sheetCreated:false};
  const name='Checkin_Zusatzdaten';
  let sh=target.getSheetByName(name),created=false;
  if(!sh){
    sh=target.insertSheet(name);created=true;
    sh.getRange(1,1,1,CHECKIN_ARCHIVE_HEADERS_V711.length).setValues([CHECKIN_ARCHIVE_HEADERS_V711]);
    sh.getRange(1,1,1,CHECKIN_ARCHIVE_HEADERS_V711.length).setBackground('#17365d').setFontColor('#ffffff').setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
  const positions=new Map();headers.forEach(function(k,i){positions.set(k,i);});
  CHECKIN_ARCHIVE_HEADERS_V711.forEach(function(k){
    if(positions.has(k))return;
    const col=sh.getLastColumn()+1;sh.getRange(1,col).setValue(k);positions.set(k,col-1);
  });
  const total=sh.getLastColumn(),count=Math.max(0,sh.getLastRow()-1);
  const existing=count?sh.getRange(2,1,count,total).getValues():[];
  const index=new Map();
  existing.forEach(function(r,i){
    const src=String(r[positions.get('Quelle_Datei_ID')]||'');
    const date=v5Iso_(r[positions.get('Datum')]);
    if(!src||!date)return;
    const key=src+'|'+date;
    if(index.has(key))throw new Error('Doppelte Check-in-Archivzeile '+key+'; bitte vor weiterer Synchronisierung prüfen.');
    index.set(key,i+2);
  });
  const toAppend=[];let updated=0;
  daily.forEach(function(entry){
    const day=v5Iso_(entry.Datum),key=sourceId+'|'+day,rowNo=index.get(key);
    const values=rowNo?existing[rowNo-2].slice():Array(total).fill('');
    const current={Quelle_Datei_ID:sourceId,Datum:v5Date_(entry.Datum)};
    CHECKIN_ARCHIVE_HEADERS_V711.forEach(function(h){
      if(h==='Quelle_Datei_ID'||h==='Datum')return;
      const v=entry[h];if(v!==''&&v!==null&&v!==undefined)current[h]=v;
    });
    let changed=!rowNo;
    Object.keys(current).forEach(function(h){
      const idx=positions.get(h),value=current[h];if(idx===undefined)return;
      const old=values[idx];
      const same=(value instanceof Date)?v5Iso_(old)===v5Iso_(value):old===value;
      if(!same){values[idx]=value;changed=true;}
    });
    if(!changed)return;
    if(rowNo){sh.getRange(rowNo,1,1,total).setValues([values]);updated++;}
    else {toAppend.push(values);index.set(key,sh.getLastRow()+toAppend.length);}
  });
  if(toAppend.length){
    const start=sh.getLastRow()+1;
    sh.getRange(start,1,toAppend.length,total).setValues(toAppend);
  }
  if(created||toAppend.length)sh.getRange(2,positions.get('Datum')+1,Math.max(1,sh.getLastRow()-1),1).setNumberFormat('dd.MM.yyyy');
  return {rowsChanged:updated+toAppend.length,rowsAdded:toAppend.length,sheetCreated:created};
}


/** V7.26.2: independent daily sync. It is intentionally decoupled from plan/IST conflict
 * processing so check-ins can reach the coach file even when a training week is blocked. */
function syncDailyCheckins_(fromIso,toIso,force){
  const props=PropertiesService.getScriptProperties(),targetId=trainerFileId_(props);
  if(!targetId)throw new Error('Trainerdatei nicht verbunden.');
  const source=installedSpreadsheet_(),target=SpreadsheetApp.openById(targetId),warnings=[];
  let daily=originalSyncDedupeDaily_(originalSyncIndex_(requireSheet_(source,'Tagesdaten')),warnings);
  if(fromIso)daily=daily.filter(function(x){return v5Iso_(x.Datum)>=String(fromIso);});
  if(toIso)daily=daily.filter(function(x){return v5Iso_(x.Datum)<=String(toIso);});
  const hash=originalSyncHash_(daily),rangeKey=String(fromIso||'ALL')+'|'+String(toIso||'ALL');
  const key='SYNC_V7262_DAILY_RANGE_'+rangeKey;
  if(!force&&props.getProperty(key)===hash)return {status:'UNCHANGED',range:rangeKey,rows:daily.length,warnings:warnings};
  const archive=originalSyncArchiveDaily_(target,source.getId(),daily);
  const ops=originalSyncDaily_(target,daily,warnings);
  const cells=originalSyncBatchWrite_(target,ops);
  props.setProperty(key,hash);
  if(!fromIso&&!toIso)props.setProperty('SYNC_V711_DAILY_HASH',hash);
  const result={status:'SYNCED',range:rangeKey,rows:daily.length,archiveRows:archive.rowsChanged,datatrackerCells:cells,warnings:warnings};
  props.setProperty('SYNC_V7262_DAILY_LAST',JSON.stringify(Object.assign({at:new Date().toISOString()},result)));
  return result;
}

/** Manual recovery for the affected period. 22.11.2026 is included only if a source row exists. */


function originalSyncDaily_(target,daily,warnings){
  const table=target.getSheetByName('Datentracker');if(!table)throw new Error('Datentracker fehlt.');
  const dateRange=table.getRange(19,4,Math.max(1,table.getLastRow()-18),1);
  const values=dateRange.getValues(),displays=dateRange.getDisplayValues();
  const iso=v=>{const d=v5Date_(v);return d?v5Iso_(d):'';};
  const dates=new Map();values.forEach((r,i)=>{const d=iso(r[0])||iso(displays[i][0]);if(d)dates.set(d,i+19);});
  const fields=[['Gewicht_kg',5],['Uhrzeit',8],['Protein_g',14],['Kohlenhydrate_g',17],['Fett_g',21],['Ballaststoffe_g',24],['Protein_Feedings',28],['Saettigung',31],['Schritte',34],['Schlaf_h',37],['Energie',40],['Einheit',44],['Ziel',47],['Ernaehrungsaenderung',50],['Notizen',53]];
  const ops=new Map();
  daily.forEach(item=>{
    const date=iso(item.Datum);const row=dates.get(date);
    if(!date){warnings.push('Tagesdatum ungültig: '+String(item.Datum));return;}
    if(!row){warnings.push('Datentracker enthält noch keine Tageszeile für '+date+'; Daten bleiben im Haupt-Trainingstagebuch erhalten.');return;}
    fields.forEach(([key,col])=>{const val=item[key];if(val!==''&&val!==null&&val!==undefined)originalSyncSet_(ops,table,row,col,val);});
  });
  return ops;
}

/** Hinweis (V7.20.1): bewusst unveraendert 32 Bit (FNV-1a). Fuer Aenderungserkennung
 * ausreichend; die Hash-Kollision wuerde nur ein Weglassen eines Abgleichs bewirken. */
function originalSyncHash_(value){const data=JSON.stringify(value,(k,v)=>v instanceof Date?v.toISOString():v);let h=2166136261;for(let i=0;i<data.length;i++){h^=data.charCodeAt(i);h=Math.imul(h,16777619);}return (h>>>0).toString(16);}

function originalSyncExecute_(automatic,force){
  const ss=installedSpreadsheet_();
  const planList=plans_(ss);
  const results=[];let mainResult=null;
  planList.forEach(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    let r=null;
    try{r=originalSyncExecutePlan_(automatic,force,planId);}
    catch(error){r={ok:false,message:String(error&&error.message||error),details:{error:String(error&&error.message||error)}};}
    results.push({planId:planId,code:String(planRow.Code||planId),ok:!!(r&&r.ok),result:r});
    if(planId===PLAN_RAUM_V729.MAIN)mainResult=r;
  });
  const anyBad=results.some(function(x){return x.ok===false;});
  const fallback=mainResult||results[0]&&results[0].result||{ok:false,message:'Keine Plaene vorhanden.'};
  const out=Object.assign({},fallback,{ok:!anyBad&&fallback.ok!==false});
  out.perPlan=results.map(function(x){return {planId:x.planId,code:x.code,ok:x.ok,message:x.result&&x.result.message?x.result.message:'',worksheets:(x.result&&x.result.details&&x.result.details.workheets)||[],warnings:(x.result&&x.result.details&&x.result.details.warnings)||[]};});
  return out;
}

function originalSyncExecutePlan_(automatic,force,planId,overrideWeeks){
  planId=planNormalize_(planId);
  const properties=PropertiesService.getScriptProperties(),id=trainerFileId_(properties);
  if(automatic&&properties.getProperty('SYNC_V79_ACTIVATED')!=='true')return {skipped:true,reason:'Trainerformat noch nicht manuell aktiviert.'};
  if(!id)throw new Error('Originaldatei noch nicht verbunden.');
  const lease=acquireMaintenanceLease_(planIsMain_(planId)?'FORWARD_SYNC':'FORWARD_SYNC__'+planId);
  if(!lease){if(automatic)return {skipped:true,reason:'MAINTENANCE_BUSY'};throw new Error('Synchronisierung läuft bereits — '+maintenanceLeaseInfoText_()+'.');}
  try{
    const source=installedSpreadsheet_(),target=SpreadsheetApp.openById(id);
    if(source.getId()===target.getId())throw new Error('Quelle und Ziel identisch.');
    originalSyncValidateTarget_(target);
    const planRow=planById_(source,planId);
    if(!planRow)throw new Error('Trainingsplan nicht gefunden: '+planId);
    const base=planBaseSheet_(target,planRow);
    repsTextEnsureSourceOnce_(source);
    const planAll=originalSyncIndex_(requireSheet_(source,'Trainingsplan_Coach'));
    const setsAll=originalSyncIndex_(requireSheet_(source,'Trainingssaetze'));
    const sessionsSheet=source.getSheetByName('Trainingssessions');
    const sessionsAll=sessionsSheet?originalSyncIndex_(sessionsSheet):[];
    const plan=planAll.filter(function(p){return planNormalize_(p.Trainingsplan_ID)===planId;});
    const sets=setsAll.filter(function(p){return planNormalize_(p.Trainingsplan_ID)===planId;});
    const weekly=new Set(plan.map(p=>Number(p.Woche)).concat(sets.map(s=>Number(s.Woche))).filter(w=>Number.isInteger(w)&&w>0));
    if(!weekly.size)return {ok:true,planId:planId,message:'Plan ohne Trainingswochen unveraendert.',details:{planId:planId,worksheets:[],warnings:[]}};
    const warn=[],changed=[],setDiag=[];
    repsTextEnsureTrainerOnce_(target,base);
    const max=Math.max(...weekly);
    if(max>10000)throw new Error('Ungueltige Wochenzahl: '+max);
    for(let first=1;first<=max;first+=10){
      const needed=[...weekly].some(w=>w>=first&&w<first+10);if(!needed)continue;
      const slots=originalSyncUnitSlots_(plan,first,first+9);
      const oldSheetInfo=planFindWeekSheet_(target,planRow,first);
      const oldSheet=oldSheetInfo?oldSheetInfo.sheet:null;
      const sheetName=first===1?base.getName():(oldSheetInfo?oldSheetInfo.name:planWeekSheetName_(planRow,first));
      const blockProperty=planScopedKey_('SYNC_V79_BLOCK_'+first,planId);
      let previous=JSON.parse(properties.getProperty(blockProperty)||'{}');
      const hashes={};let weeks=[];
      for(let week=first;week<first+10;week++){
        if(!weekly.has(week))continue;
        hashes[week]=originalSyncHash_([plan.filter(p=>Number(p.Woche)===week),sets.filter(s=>Number(s.Woche)===week)]);
        if(force||!oldSheet||hashes[week]!==previous[week])weeks.push(week);
      }
      const formulaKey=planScopedKey_('SYNC_V715_FORMULA_CHECK_'+first,planId);
      if(first>1&&oldSheet&&properties.getProperty(formulaKey)!=='true')
        weeks=[...weekly].filter(w=>w>=first&&w<first+10);
      if(!weeks.length){
        if(oldSheet&&first>1){
          originalSyncEnsureTitles_(oldSheet,first);
          repsTextEnsureTrainerOnce_(target,oldSheet);
          // V8.3 Self-Healing: Ready-Marker auch bei unveraendertem Blatt aktuell halten,
          // damit die Ruecksynchronisierung (W>10) nicht an fehlenden Markern scheitert.
          originalSyncEnsureReadyMarkers_(target,plan,sets,[...weekly].filter(function(w){return w>=first&&w<first+10;}),planId);
        }
        changed.push({sheet:sheetName,cells:0,unchanged:true});continue;
      }
      const result=originalSyncGetSheet_(target,base,first,planRow);
      const ops=new Map(), safeWeeks=[], conflicted=[];
      if(result.created){
        previous={};
        slots.forEach((name,i)=>result.sheet.getRange(ORIGINAL_SYNC_V77.STARTS[i]-2,1).setValue(name));
      }
      if(first>1){
        originalSyncEnsureTitles_(result.sheet,first);
        if(properties.getProperty(formulaKey)!=='true'){
          const restored=result.created?0:originalSyncRestoreMissingFormulas_(target,base,result.sheet);
          if(restored)warn.push(result.sheet.getName()+': '+restored+' fehlende Formeln restauriert.');
          originalSyncEnsureCharts_(base,result.sheet,warn);
          properties.setProperty(formulaKey,'true');
        }
        repsTextEnsureTrainerOnce_(target,result.sheet);
      }
      for(const week of weeks){
        /* V8.2-Policy: Enthaelt die Woche eine ABGESCHLOSSENE App-Session des Plans, ist
           diese in jedem Fall fuehrend — Sperrgruende werden nur protokolliert. */
        const hasCompleted=sessionsAll.some(function(s){return planNormalize_(s.Trainingsplan_ID)===planId&&
          Number(s.Woche)===week&&String(s.Status)==='ABGESCHLOSSEN';});
        const weekOverride=Array.isArray(overrideWeeks)&&overrideWeeks.indexOf(week)>=0;
        let planEditSuppressed=false;
        if(first>1){
          const records=trainerBacksyncReadWeek_(target,plan,week,planId);
          const existing=records.filter(r=>r.exercise);
          const previousSource=properties.getProperty(originalSyncSourceKey_(week,planId));
          const previousTrainer=properties.getProperty(originalSyncTrainerKey_(week,planId));
          const sourceHash=originalSyncPlanHash_(plan,week);
          const trainerHash=originalSyncTrainerHash_(records);
          const ready=properties.getProperty(originalSyncReadyKey_(week,planId))==='true';
          if(properties.getProperty(originalSyncConflictKey_(week,planId))) {
            if(originalSyncMatchingPlan_(records,plan,slots,week)){
              properties.deleteProperty(originalSyncConflictKey_(week,planId));
              properties.setProperty(originalSyncTrainerKey_(week,planId),trainerHash);
              properties.setProperty(originalSyncSourceKey_(week,planId),sourceHash);
            }else if(hasCompleted){
              warn.push('W'+week+': offener Aenderungskonflikt — Woche enthaelt abgeschlossene App-Sessions (fuehrend), Sperre ignoriert.');
              planEditSuppressed=true;
            }else{
              warn.push('W'+week+': offener Aenderungskonflikt. Trainerwerte pruefen und widerspruechliche Aenderungen zuruecknehmen.');
              conflicted.push(week);continue;
            }
          }
          if(ready){
            if(previousTrainer&&trainerHash!==previousTrainer){
              trainerBacksyncStoreDirtyWeeks_([week],planId);
              if(hasCompleted){
                warn.push('W'+week+': Traineraenderung erkannt — Woche enthaelt abgeschlossene App-Sessions (fuehrend), Sperre ignoriert; Ruecksynchronisierung vorgemerkt.');
                planEditSuppressed=true;
              }else{
                warn.push('W'+week+': Traineränderung erkannt, Vorwärtsabgleich ausgesetzt. Zuerst rücksynchronisieren.');
                conflicted.push(week);continue;
              }
            }
          }else if(!result.created&&existing.length&&!originalSyncMatchingPlan_(records,plan,slots,week)){
            if(hasCompleted){
              warn.push('W'+week+': vorhandene Trainer-Planwerte weichen ab — Woche enthaelt abgeschlossene App-Sessions (fuehrend), Sperre ignoriert.');
              planEditSuppressed=true;
            }else{
              warn.push('W'+week+': vorhandene Trainer-Planwerte weichen ab. Keine automatische Ueberschreibung; manuelle Prüfung erforderlich.');
              conflicted.push(week);continue;
            }
          }
        }
        if(!result.created){
          if(weekOverride)
            warn.push('W'+week+': Konflikt-Override (V8.2): Vorwaertsabgleich trotz offener Trainer-Istwert-Konflikte ausgefuehrt.');
          const actualSafety=trainerActualForwardSafe_(target,result.sheet,plan,sets,week,planId,weekOverride);
          if(actualSafety.note)warn.push('W'+week+': '+actualSafety.note);
          if(!actualSafety.safe){
            if(hasCompleted){
              /* Vor dem Ueberschreiben einmalig die Istwerte der Woche einlesen —
                 schuetzt laufende Sessions und dokumentiert im Pruefblatt. */
              try{trainerActualApply_([week],false,true,planId);}
              catch(error){warn.push('W'+week+': Vorab-Import vor Sperre-Umgehung fehlgeschlagen: '+String(error&&error.message||error));}
              warn.push('W'+week+': '+actualSafety.reason+' Woche enthaelt abgeschlossene App-Sessions (fuehrend) — Sperre ignoriert.');
            }else{
              warn.push('W'+week+': '+actualSafety.reason+' Vorwaertsabgleich gesperrt.');
              conflicted.push(week);continue;
            }
          }
        }
        safeWeeks.push(week);
        let allowed=null;
        if(first===1){
          allowed=new Set();
          const off=(week-first)*ORIGINAL_SYNC_V77.WEEK_STRIDE;
          const col=15+off;
          const names=result.sheet.getRange(50,col,ORIGINAL_SYNC_V77.LAST_ROW-49,1).getDisplayValues();
          plan.filter(p=>Number(p.Woche)===week&&originalSyncActive_(p.Aktiv)).forEach(p=>{
            const row=originalSyncPlanRow_(p,slots);
            if(row===null)return;
            const previousName=String(names[row-50]&&names[row-50][0]||'').trim().toLocaleLowerCase();
            const wanted=String(p.Uebung||'').trim().toLocaleLowerCase();
            if(!previousName||previousName===wanted)allowed.add(row);
          });
        }
        /* Bei ignorierter Planwert-Sperre die Planwerte des Trainers nicht ueberschreiben —
           nur die Istwerte (Session-Daten) der abgeschlossenen App-Session fliessen. */
        originalSyncFillPlan_(ops,result.sheet,plan,slots,week,first,first>1&&!planEditSuppressed,warn,planId);
        originalSyncFillSets_(ops,result.sheet,plan,sets,slots,week,first,first>1,warn,allowed,setDiag);
      }
      const count=originalSyncBatchWrite_(target,ops);
      safeWeeks.forEach(function(week){
        if(first>1){
          const records=trainerBacksyncReadWeek_(target,plan,week,planId);
          if(!originalSyncMatchingPlan_(records,plan,slots,week)){
            warn.push('W'+week+': Planverifikation fehlgeschlagen. Ruecksynchronisierung bleibt gesperrt.');
            return;
          }
          properties.setProperty(originalSyncReadyKey_(week,planId),'true');
          properties.setProperty(originalSyncSourceKey_(week,planId),originalSyncPlanHash_(plan,week));
          properties.setProperty(originalSyncTrainerKey_(week,planId),originalSyncTrainerHash_(records));
          properties.deleteProperty(originalSyncConflictKey_(week,planId));
        }
        previous[week]=hashes[week];
        try{
          const latest=trainerActualReadWeek_(source,target,plan,week,planId);
          if(latest.some(e=>e.error))warn.push('W'+week+': Istwert-Referenz nicht aktualisiert (Uebungszuordnung bitte pruefen).');
          else properties.setProperty(planScopedKey_(TRAINER_ACTUAL_V719.baseline+week,planId),trainerActualReadHash_(latest));
        }catch(error){warn.push('W'+week+': Istwert-Referenz konnte nicht erstellt werden: '+String(error));}
      });
      properties.setProperty(blockProperty,JSON.stringify(previous));
      changed.push({sheet:result.sheet.getName(),cells:count,created:result.created,skippedWeeks:conflicted});
    }
    if(planIsMain_(planId)){
      const dailyRaw=originalSyncIndex_(requireSheet_(source,'Tagesdaten'));
      const daily=originalSyncDedupeDaily_(dailyRaw,warn);
      const dailyHash=originalSyncHash_(daily);
      if(force||dailyHash!==properties.getProperty('SYNC_V711_DAILY_HASH')){
        const archive=originalSyncArchiveDaily_(target,source.getId(),daily);
        changed.push({sheet:'Checkin_Zusatzdaten',rows:archive.rowsChanged,created:archive.sheetCreated});
        const dailyOps=originalSyncDaily_(target,daily,warn);
        const dailyCells=originalSyncBatchWrite_(target,dailyOps);
        changed.push({sheet:'Datentracker',cells:dailyCells});
        properties.setProperty('SYNC_V711_DAILY_HASH',dailyHash);
      }
    }
    const reviewWeeks=[...new Set(changed.flatMap(x=>x.skippedWeeks||[]))];
    const status={date:new Date().toISOString(),mode:automatic?'event':'manual',planId:planId,ok:reviewWeeks.length===0,reviewRequired:reviewWeeks.length>0,blockedWeeks:reviewWeeks,worksheets:changed,warnings:warn.slice(0,40),warningCount:warn.length,saetze:setDiag.slice(0,60)};
    if(planIsMain_(planId))properties.setProperty('SYNC_ORIGINAL_V79_LAST',JSON.stringify(status));
    else properties.setProperty(planScopedKey_('SYNC_ORIGINAL_LAST',planId),JSON.stringify(status));
    if(!automatic&&status.ok)properties.setProperty('SYNC_V79_ACTIVATED','true');
    return {ok:status.ok,planId:planId,message:(status.ok?'Trainingsplan synchronisiert: ':'Teilweise synchronisiert, gesperrte Wochen pruefen: ')+changed.reduce((sum,x)=>sum+(x.cells||0),0)+' Zellen in '+changed.length+' Trainingsplan-Blaettern. Hinweise: '+warn.length,details:status};
  }catch(e){
    if(planIsMain_(planId))properties.setProperty('SYNC_ORIGINAL_V79_LAST',JSON.stringify({ok:false,date:new Date().toISOString(),error:String(e.message||e)}));
    throw e;
  }
  finally{releaseMaintenanceLease_(lease);}
}


/** Read-only verification; never edits the coach file. */
function VERIFY_TRAINER_LAYOUT_V715(){
  const props=PropertiesService.getScriptProperties(),id=trainerFileId_(props);
  if(!id)throw new Error('Trainerdatei ist nicht verbunden.');
  const src=installedSpreadsheet_(),target=SpreadsheetApp.openById(id),base=originalSyncOriginalSheet_(target);
  const plan=originalSyncIndex_(requireSheet_(src,'Trainingsplan_Coach'));
  const max=Math.max(1,...plan.map(x=>Number(x.Woche)||0));
  const report=[];
  for(let first=11;first<=max;first+=10){
    const sheetInfo=originalSyncFindWeekSheet_(target,first),sheet=sheetInfo?sheetInfo.sheet:null;
    if(!sheet){report.push({week:first+'-'+(first+9),status:'FEHLT'});continue;}
    const titles=originalSyncTitleAnchors_().map((col,k)=>({expected:first+k,actual:String(sheet.getRange(3,col).getDisplayValue()||'')}));
    const incorrectTitles=titles.filter((x)=>!x.actual.includes('WOCHE '+x.expected));
    const charts=sheet.getCharts(),referenceCharts=base.getCharts();
    const brokenCharts=referenceCharts.filter((ch,i)=>ch.getRanges().length>0&&(!charts[i]||charts[i].getRanges().length===0)).length;
    const complete=[];
    for(let week=first;week<first+10;week++){
      const active=plan.filter(r=>Number(r.Woche)===week&&originalSyncActive_(r.Aktiv));
      if(!active.length)continue;
      const records=trainerBacksyncReadWeek_(target,plan,week);
      complete.push({week:week,planRows:active.length,valid:originalSyncMatchingPlan_(records,plan,null,week),backSyncReady:props.getProperty(originalSyncReadyKey_(week))==='true',conflict:props.getProperty('SYNC_V715_CONFLICT_'+week)||''});
    }
    report.push({sheet:sheet.getName(),week:first+'-'+(first+9),incorrectTitles:incorrectTitles,
      charts:charts.length,referenceCharts:referenceCharts.length,missingChartSeries:brokenCharts,
      weeks:complete,status:incorrectTitles.length||brokenCharts||complete.some(x=>!x.valid)?'PRUEFEN':'OK'});
  }
  Logger.log(JSON.stringify(report));return report;
}
