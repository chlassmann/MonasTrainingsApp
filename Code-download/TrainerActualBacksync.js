// =================== TrainerActualBacksync V7.19 ===================
/**
 * Trainerdatei -> Trainingssaetze (IST-Werte), ohne Layoutaenderung beim Trainer.
 * Die einzige Triggerquelle ist der bestehende HANDLE_TRAINER_PLAN_EDIT_V714.
 * Die Zuordnung ist Woche + Einheit + Position + Planposition_ID + Satznummer.
 * V8.2-Policy: Eine in der WebApp ABGESCHLOSSENE Session ist fuehrend und wird
 * synchronisiert — egal, was vorher dafuer im Trainersheet stand. Trainer-
 * Abweichungen dazu werden nicht importiert und sperren den Abgleich nicht
 * (Status APP_FUEHREND im Pruefblatt); der Vorwaertsabgleich ueberschreibt die
 * Trainerzelle. KONFLIKT (sperrend) bleibt nur fuer echte Datenfehler.
 */
const TRAINER_ACTUAL_V719=Object.freeze({
  dirty:'V719_TRAINER_ACTUAL_DIRTY', conflicts:'V719_TRAINER_ACTUAL_CONFLICTS',
  baseline:'V719_TRAINER_ACTUAL_HASH_', last:'V719_TRAINER_ACTUAL_LAST',
  reviewSheet:'Trainer_Istwerte_Abgleich', source:'TRAINER_V719',
  reviewHeaders:['Quellschluessel','Geprueft_am','Woche','Einheit','Position','Uebung','Satz_Nr',
    'Gewicht_Trainer_kg','Wdh_Trainer','Status','Grund','Trainerblatt','Trainer_Zeile','Trainingsplan_ID']
});

function trainerActualReadDirty_(planId){
  planId=planNormalize_(planId);
  const v=PropertiesService.getScriptProperties().getProperty(planScopedKey_(TRAINER_ACTUAL_V719.dirty,planId));
  if(!v)return [];
  try{
    const parsed=JSON.parse(v),a=Array.isArray(parsed)?parsed:parsed.weeks;
    return Array.isArray(a)?a.map(Number).filter(w=>Number.isInteger(w)&&w>0):[];
  }catch(e){return [];}
}
function trainerActualStoreDirty_(weeks,planId){
  planId=planNormalize_(planId);
  return withPropsLock_(function(){
    const p=PropertiesService.getScriptProperties();
    const combined=[...new Set(trainerActualReadDirty_(planId).concat((weeks||[]).map(Number)))].filter(w=>Number.isInteger(w)&&w>0).sort((a,b)=>a-b);
    if(combined.length)p.setProperty(planScopedKey_(TRAINER_ACTUAL_V719.dirty,planId),JSON.stringify({weeks:combined,nonce:Utilities.getUuid()}));
    return combined;
  });
}
function trainerActualConflictMap_(){
  const p=PropertiesService.getScriptProperties();
  let map;
  try{map=JSON.parse(p.getProperty(TRAINER_ACTUAL_V719.conflicts)||'{}');}
  catch(e){return {};}
  /* V8.3: Legacy-Keys ohne '|' werden direkt beim Lesen entfernt und persistiert
     (statt erst beim naechsten Reconcile von MAIN). */
  const cleaned={};let dropped=0;
  Object.keys(map).forEach(function(k){
    if(String(k).indexOf('|')>=0)cleaned[k]=map[k];else dropped++;
  });
  if(dropped)p.setProperty(TRAINER_ACTUAL_V719.conflicts,JSON.stringify(cleaned));
  return cleaned;
}
function trainerActualBlockedWeeks_(planId){
  planId=planNormalize_(planId);
  const conflictWeeks=Object.keys(trainerActualConflictMap_())
    .filter(function(k){
      const parts=String(k).split('|');
      if(parts.length>1)return planNormalize_(parts[0])===planId;
      return planIsMain_(planId);
    })
    .map(function(k){return Number(String(k).split('|').pop());});
  return [...new Set(trainerActualReadDirty_(planId).concat(conflictWeeks))].filter(w=>Number.isInteger(w)&&w>0);
}
/** Uses the actual layout of ORIGINAL_SYNC_V77, not a header-based guess. */
function trainerActualWeeksFromEdit_(target,sheet,range,first){
  if(first===null||first===undefined)return [];
  const minRow=range.getRow(),maxRow=range.getLastRow();
  const inExercise=ORIGINAL_SYNC_V77.STARTS.some(start=>{
    for(let pos=0;pos<13;pos++){
      const r=start+pos*2;if(maxRow>=r&&minRow<=r+1)return true;
    }
    return false;
  });
  if(!inExercise)return [];
  const a=range.getColumn(),b=range.getLastColumn(),weeks=[];
  for(let i=0;i<10;i++){
    const offset=i*ORIGINAL_SYNC_V77.WEEK_STRIDE;
    if((a<=40+offset&&b>=40+offset)||(a<=52+offset&&b>=43+offset))weeks.push(first+i);
  }
  return weeks;
}

function trainerActualValueKey_(weight,reps){
  return JSON.stringify([weight===null?'':Number(weight),Number(reps)]);
}
function trainerActualSame_(a,b){
  return trainerActualValueKey_(v5Number_(a.Gewicht_kg),a.Wiederholungen)===
    trainerActualValueKey_(b.weight,b.reps);
}
function trainerActualHex_(value){
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(value));
  return bytes.map(b=>('0'+(b&255).toString(16)).slice(-2)).join('').slice(0,24);
}
function trainerActualSourcePrefix_(trainerId,week,unit,position,setNr,planpositionId){
  return 'V719-'+trainerActualHex_([trainerId,week,unit,position,setNr,planpositionId||''].join('|'))+'-';
}
/** Pure: parse the coach's 2-row weight groups with at most 10 reps per group. */
function trainerActualParsePosition_(weightAndReps,expected){
  const sets=[],errors=[];
  if(!Array.isArray(weightAndReps)||weightAndReps.length!==2)return {sets:[],errors:['Unvollstaendige Gewichtsgruppen.']};
  weightAndReps.forEach(function(g,groupIndex){
    const wText=g.weight==null?'':String(g.weight).trim();
    const hasWeight=!!wText&&!/^kg\.?$/i.test(wText)&&!/^x\.?$/i.test(wText);
    const weight=hasWeight?originalSyncNum_(g.weight):null;
    const values=g.reps||[];let gap=false,started=false;
    if(hasWeight&&(weight===null||weight<0||weight>1000))errors.push('Gewicht in Gruppe '+(groupIndex+1)+' ungueltig (Zellinhalt: "'+wText.slice(0,40)+'").');
    for(let i=0;i<Math.min(10,values.length);i++){
      const x=values[i],filled=x!==''&&x!==null&&x!==undefined;
      if(!filled){gap=true;continue;}
      started=true;
      if(gap){errors.push('Luecke vor WDH S.'+(i+1)+' in Gewichtsgruppe '+(groupIndex+1)+'.');gap=false;}
      const reps=originalSyncNum_(x);
      if(reps===null||!Number.isInteger(reps)||reps<1||reps>100){errors.push('Wiederholungen in Gruppe '+(groupIndex+1)+' Satz '+(i+1)+' ungueltig.');continue;}
      sets.push({weight:weight,reps:reps,trainerRow:g.row,group:groupIndex+1,localSet:i+1});
    }
    if(groupIndex===1&&sets.some(s=>s.group===2)&&!sets.some(s=>s.group===1))errors.push('Zweite Gewichtsgruppe ohne erste Gruppe.');
  });
  if(sets.length>20)errors.push('Mehr als 20 Saetze.');
  return {sets:sets.map((s,i)=>Object.assign({},s,{setNr:i+1})),errors:[...new Set(errors)]};
}

/** Read just the slots of the selected week. Names and weights are read-only. */
function trainerActualReadWeek_(target,trainer,plansIn,week,planId){
  planId=planNormalize_(planId);
  const plans=(plansIn||[]).filter(function(pp){return planNormalize_(pp.Trainingsplan_ID)===planId;});
  const info=trainerBacksyncSheetForWeek_(trainer,week,planId);
  if(!info.sheet)throw new Error('Trainerblatt fehlt fuer Woche '+week);
  const off=(week-info.first)*ORIGINAL_SYNC_V77.WEEK_STRIDE;
  const slots=originalSyncUnitSlots_(plans,info.first,info.first+9);
  const entries=plans.filter(p=>Number(p.Woche)===Number(week)&&originalSyncActive_(p.Aktiv));
  const results=[],seen=new Set();
  const firstRow=ORIGINAL_SYNC_V77.STARTS[0],lastRow=ORIGINAL_SYNC_V77.LAST_ROW;
  if(info.sheet.getMaxRows()<lastRow)throw new Error('Trainerblatt hat zu wenige Zeilen fuer Satzwerte: '+info.sheet.getName());
  const range=info.sheet.getRange(firstRow,15+off,lastRow-firstRow+1,38);
  const raw=range.getValues(),shown=range.getDisplayValues();
  entries.forEach(function(p){
    const row=originalSyncPlanRow_(p,slots);
    if(row===null){results.push({plan:p,error:'Einheit oder Position nicht im Trainerlayout darstellbar.',sets:[]});return;}
    const key=String(p.Einheit)+'|'+String(p.Position);
    if(seen.has(key)){results.push({plan:p,row:row,error:'Doppelte Planposition.',sets:[]});return;}
    seen.add(key);
    const trainerName=String(shown[row-firstRow][0]||'').trim();
    const matched=trainerBacksyncNameKey_(trainerName)===trainerBacksyncNameKey_(p.Uebung);
    const groups=[row,row+1].map(r=>({row:r,weight:raw[r-firstRow][25],reps:raw[r-firstRow].slice(28,38)}));
    const parsed=trainerActualParsePosition_(groups,Number(p.Saetze_SOLL));
    const warnings=parsed.errors.slice();
    if(!matched)warnings.push('Trainer-Uebung "'+trainerName+'" passt nicht zu "'+String(p.Uebung)+'". Plan zuerst abgleichen.');
    results.push({plan:p,row:row,sheet:info.sheet.getName(),trainerName:trainerName,sets:parsed.sets,error:warnings.join(' ')});
  });
  return results;
}
function trainerActualReadHash_(entries){
  return trainerActualHex_(JSON.stringify(entries.map(e=>[
    String(e.plan.Einheit),Number(e.plan.Position),e.trainerName||'',e.error||'',
    e.sets.map(s=>[s.setNr,s.weight,s.reps])
  ])));
}

function trainerActualReviewSheet_(ss){
  let sh=ss.getSheetByName(TRAINER_ACTUAL_V719.reviewSheet);
  if(!sh){
    sh=ss.insertSheet(TRAINER_ACTUAL_V719.reviewSheet);
    sh.getRange(1,1,1,TRAINER_ACTUAL_V719.reviewHeaders.length).setValues([TRAINER_ACTUAL_V719.reviewHeaders]);
    sh.getRange(1,1,1,TRAINER_ACTUAL_V719.reviewHeaders.length).setBackground('#17365d').setFontColor('#ffffff').setFontWeight('bold');
    sh.setFrozenRows(1);sh.setFrozenColumns(5);
  }
  let h=headers_(sh),mi=h.indexOf('Plan_ID');
  if(mi>=0&&h.indexOf('Trainingsplan_ID')<0)sh.getRange(1,mi+1).setValue('Trainingsplan_ID');
  idColumns_(sh,TRAINER_ACTUAL_V719.reviewHeaders);
  /* V8.3: Legacy-Quellschluessel 'TR719-…' auf 'V719-…' umschreiben, damit bestehende
     Pruefblatt-Zeilen weiter matchen (kein Neuaufbau mit doppelten Zeilen). */
  if(sh.getLastRow()>1){
    const refs=sh.getRange(2,1,sh.getLastRow()-1,1).getValues(),dirty=[];
    refs.forEach(function(r,i){const v=String(r[0]||'');if(v.indexOf('TR719-')===0){refs[i][0]='V719-'+v.slice(6);dirty.push(i);}});
    if(dirty.length)dirty.forEach(function(i){sh.getRange(i+2,1,1,1).setValue(refs[i][0]);});
  }
  return sh;
}
function trainerActualWriteReview_(ss,items){
  if(!items.length)return;
  const sh=trainerActualReviewSheet_(ss),width=TRAINER_ACTUAL_V719.reviewHeaders.length;
  const existing=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,width).getValues():[];
  const index=new Map();existing.forEach((r,i)=>index.set(String(r[0]),i+2));
  const updates=[],add=[];
  items.forEach(function(x){
    const row=[x.ref,new Date(),x.week,x.unit,x.position,safeText_(x.exercise),x.setNr,
      x.weight===null?'':x.weight,x.reps==null?'':x.reps,x.status,safeText_(x.reason||''),safeText_(x.sheet||''),x.row||'',planNormalize_(x.planId)];
    const at=index.get(x.ref);
    if(at){updates.push({at:at,row:row});}
    else {index.set(x.ref,sh.getLastRow()+add.length+1);add.push(row);}
  });
  updates.forEach(x=>sh.getRange(x.at,1,1,width).setValues([x.row]));
  if(add.length)sh.getRange(sh.getLastRow()+1,1,add.length,width).setValues(add);
  if(sh.getLastRow()>1)sh.getRange(2,2,sh.getLastRow()-1,1).setNumberFormat('dd.MM.yyyy HH:mm:ss');
}


/** V7.26.2: resolves stale review rows for weeks that were fully rechecked and rebuilds
 * the blocking property exclusively from rows whose current status is KONFLIKT. */
function trainerActualReconcileReview_(ss,processedWeeks,currentConflictRefs,planId){
  planId=planNormalize_(planId);
  const weeks=new Set((processedWeeks||[]).map(Number));
  const openRefs=new Set(currentConflictRefs||[]);
  const sh=trainerActualReviewSheet_(ss),width=TRAINER_ACTUAL_V719.reviewHeaders.length;
  const props=PropertiesService.getScriptProperties();
  if(sh.getLastRow()<2){
    const kept=trainerActualConflictMap_();
    // V8.2d: Legacy-Keys ohne '|' gehoeren zu MAIN (siehe trainerActualBlockedWeeks_) und
    // werden beim Reconcile von MAIN mit entfernt.
    Object.keys(kept).forEach(function(k){
      const owner=String(k).indexOf('|')<0?PLAN_RAUM_V729.MAIN:String(k).split('|')[0];
      if(planNormalize_(owner)===planId)delete kept[k];
    });
    props.setProperty(TRAINER_ACTUAL_V719.conflicts,JSON.stringify(kept));
    return kept;
  }
  const rows=sh.getRange(2,1,sh.getLastRow()-1,width).getValues();
  const map=headerMap_(TRAINER_ACTUAL_V719.reviewHeaders);
  const planCol=map.Trainingsplan_ID!==undefined?map.Trainingsplan_ID:(map.Plan_ID!==undefined?map.Plan_ID:map.Status+1);
  let changed=false;
  rows.forEach(function(row){
    const week=Number(row[map.Woche]),ref=String(row[map.Quellschluessel]||''),rowPlan=planNormalize_(row[planCol]);
    if(!weeks.has(week)||rowPlan!==planId||String(row[map.Status])!=='KONFLIKT'||openRefs.has(ref))return;
    row[map.Status]='GELOEST';
    row[map.Geprueft_am]=new Date();
    row[map.Grund]='Automatisch nach erneutem Wochenabgleich geloest: Konflikt im aktuellen Lauf nicht mehr vorhanden.';
    changed=true;
  });
  if(changed)sh.getRange(2,1,rows.length,width).setValues(rows);
  const conflicts={};
  rows.forEach(function(row){
    if(String(row[map.Status])!=='KONFLIKT')return;
    const week=Number(row[map.Woche]);if(!Number.isInteger(week)||week<=0)return;
    const key=planNormalize_(row[planCol])+'|'+week;
    conflicts[key]=(conflicts[key]||0)+1;
  });
  const kept=trainerActualConflictMap_();
  const out={};
  // V8.2d: Legacy-Keys ohne '|' gehoeren zu MAIN; beim Reconcile von MAIN werden sie entfernt
  // (bisher blieben sie ewig stehen, weil '1' !== 'MAIN') und nur bei aktuell offener
  // KONFLIKT-Zeile als 'MAIN|<woche>' neu aufgebaut.
  Object.keys(kept).forEach(function(k){
    const owner=String(k).indexOf('|')<0?PLAN_RAUM_V729.MAIN:String(k).split('|')[0];
    if(planNormalize_(owner)!==planId)out[k]=kept[k];
  });
  Object.keys(conflicts).forEach(function(k){
    if(k.split('|')[0]!==planId)return;
    out[k]='Offene Satzkonflikte: '+conflicts[k]+' (Tab '+TRAINER_ACTUAL_V719.reviewSheet+').';
  });
  props.setProperty(TRAINER_ACTUAL_V719.conflicts,JSON.stringify(out));
  return out;
}

/** Read-only status repair plus controlled reconciliation of stale markers. */
function RECONCILE_TRAINER_IST_KONFLIKTE_V7262(){
  requireMenuContext_();
  const before=trainerActualConflictMap_();
  const byPlan={};
  Object.keys(before).forEach(function(key){
    const parts=String(key).split('|');
    const planId=parts.length>1?planNormalize_(parts[0]):PLAN_RAUM_V729.MAIN;
    const week=Number(parts[parts.length-1]);
    if(!Number.isInteger(week)||week<=0)return;
    (byPlan[planId]=byPlan[planId]||[]).push(week);
  });
  const planKeys=Object.keys(byPlan);
  if(!planKeys.length)return {status:'NO_CONFLICT_MARKERS',before:before,after:{}};
  const checks=[];
  planKeys.forEach(function(planId){
    const weeks=[...new Set(byPlan[planId])].sort(function(a,b){return a-b;});
    let r=null;
    try{r=trainerActualApply_(weeks,false,true,planId);}
    catch(error){r={error:String(error&&error.message||error),skippedWeeks:weeks};}
    const skipped=r.skippedWeeks||[];
    checks.push({planId:planId,weeks:weeks,skippedWeeks:skipped,check:r,
      status:skipped.length?'RECHECKED_WITH_SKIP':'RECHECKED'});
  });
  const after=trainerActualConflictMap_();
  const allSkipped=checks.reduce(function(n,c){return n.concat(c.skippedWeeks||[]);},[]);
  const result={status:allSkipped.length?'RECHECKED_WITH_SKIP':'RECHECKED',
    weeks:[...new Set([].concat.apply([],checks.map(function(c){return c.weeks;})))],
    perPlan:checks,skippedWeeks:allSkipped,
    skippedNote:allSkipped.length?'Woche(n) ohne Trainerblatt nicht geprueft; Konflikte dort bleiben unveraendert.':'',
    before:before,after:after,reviewSheet:TRAINER_ACTUAL_V719.reviewSheet};
  Logger.log(JSON.stringify(result));return result;
}

function trainerActualSourceRows_(all,plan,setNr){
  return all.filter(s=>originalSyncActive_(s.Aktiv)&&Number(s.Woche)===Number(plan.Woche)&&
    String(s.Einheit)===String(plan.Einheit)&&Number(s.Satz_Nr)===setNr&&
    String(s.Uebung_ID)===String(plan.Uebung_ID)&&samePlanPosition_(s,plan));
}
/** Pure decision, used by regression tests.
 *  V8.2-Policy: Ist eine Session ABGESCHLOSSEN, ist die App-Session fuehrend und wird
 *  synchronisiert — egal, was vorher dafuer im Trainersheet stand. Trainer-Abweichungen
 *  werden also NICHT in die App importiert und blockieren den Abgleich NICHT; der
 *  Vorwaertsabgleich ueberschreibt die Trainerzelle. Solche Faelle erscheinen nur als
 *  Information (Status APP_FUEHREND) im Pruefblatt. Nur echte Datenfehler bleiben KONFLIKT. */
function trainerActualDecision_(current,newSet,prefix,completed){
  if(current.length>1)return {status:'KONFLIKT',reason:'Mehrere aktive Saetze fuer dieselbe Planposition und Satznummer.'};
  if(!current.length)return completed?{status:'APP_FUEHREND',reason:'Session abgeschlossen: Trainer-Eintrag wird nicht uebernommen (abgeschlossene App-Session ist fuehrend).'}:{status:'INSERT'};
  const old=current[0];
  if(trainerActualSame_(old,newSet))return {status:'IDENTISCH'};
  if(completed)return {status:'APP_FUEHREND',reason:'Session abgeschlossen: App-Session ist fuehrend; die Trainerzelle wird beim Vorwaertsabgleich ueberschrieben.'};
  // Laufende Session: Trainerdatei ist fuehrend — abweichende Saetze werden ueberschrieben.
  return {status:'UPDATE',old:old};
}

function trainerActualApply_(weeks,automatic,tolerateMissingSheets,planId){
  planId=planNormalize_(planId);
  const p=PropertiesService.getScriptProperties(),targetId=trainerFileId_(p);
  if(!targetId)throw new Error('Trainerdatei nicht verbunden.');
  const valid=[...new Set((weeks||[]).map(Number))].filter(w=>Number.isInteger(w)&&w>0).sort((a,b)=>a-b);
  if(!valid.length)return {status:'SKIPPED',reason:'NO_WEEKS'};
  if(valid.length>TRAINER_BACKSYNC_V714.maxWeeksPerRun)throw new Error('Maximal 30 Wochen in einem Durchlauf.');
  const lease=acquireMaintenanceLease_(planIsMain_(planId)?'TRAINER_ACTUAL_BACKSYNC':'TRAINER_ACTUAL_BACKSYNC__'+planId);
  if(!lease)throw new Error('Synchronisierung ist belegt — '+maintenanceLeaseInfoText_()+'.');
  let didChange=false;
  try{
    const source=installedSpreadsheet_(),trainer=SpreadsheetApp.openById(targetId);
    originalSyncValidateTarget_(trainer);
    const plansAll=originalSyncIndex_(requireSheet_(source,'Trainingsplan_Coach'));
    const plans=plansAll.filter(function(pp){return planNormalize_(pp.Trainingsplan_ID)===planId;});
    const entriesByWeek={},skippedWeeks=[];
    valid.forEach(function(w){
      const info=trainerBacksyncSheetForWeek_(trainer,w,planId);
      if(!info.sheet){
        if(!tolerateMissingSheets)throw new Error('Trainerblatt fehlt fuer Woche '+w);
        skippedWeeks.push(w);return;
      }
      entriesByWeek[w]=trainerActualReadWeek_(source,trainer,plansAll,w,planId);
    });
    const checkWeeks=valid.filter(w=>!skippedWeeks.includes(w));
    const result=withLock_(function(){
      ensureSessionStructure_(source);
      const all=originalSyncIndex_(requireSheet_(source,'Trainingssaetze'));
      const sessions=sessions_(source),newRows=[],toDeactivate=[],toRemove=[],updates=[],checks=[],errors=[];
      const summary={weeks:checkWeeks,skippedWeeks:skippedWeeks,inserted:0,updated:0,identical:0,conflicts:0,invalid:0};
      const plannedNow=originalSyncIndex_(requireSheet_(source,'Trainingsplan_Coach'));
      const sessionCache=new Map();
      const stableSession=function(week,unit){
        const key=week+'|'+unit;if(sessionCache.has(key))return sessionCache.get(key);
        const eligible=sessions.filter(s=>Number(s.Woche)===week&&String(s.Einheit)===unit&&planNormalize_(s.Trainingsplan_ID)===planId);
        const active=eligible.filter(s=>String(s.Status)==='IN_BEARBEITUNG');
        const complete=eligible.some(s=>String(s.Status)==='ABGESCHLOSSEN');
        const selected={id:active.length?String(active[active.length-1].Session_ID):'',complete:complete};
        // V8.2-Fix: Der Slot selbst ist das Importziel. Existiert eine Session mit der
        // kompositen Slot-ID, wird sie als Ziel verwendet (keine zweite Zeile mit derselben
        // ID) — aber "complete" bleibt am Status der Zeilen orientiert. Vor V8.2 wurde
        // jeder belegte Slot pauschal als abgeschlossen behandelt, wodurch der Rueckabgleich
        // selbst bei IN_BEARBEITUNG-Sessions keine Trainerwerte mehr uebernehmen konnte
        // (Trainerdatei-fuehrend war faktisch tot) und jede Uebernahme nur Konflikte erzeugte.
        let compositeId='';
        try{compositeId=sessionId_(planCodeOf_(source,planId),week,unit);}catch(e){compositeId='';}
        if(compositeId){
          const hit=eligible.find(function(s){return String(s.Session_ID)===compositeId;});
          if(hit)selected.id=compositeId;
        }
        sessionCache.set(key,selected);return selected;
      };
      checkWeeks.forEach(function(week){
        let weekConflicts=0;
        (entriesByWeek[week]||[]).forEach(function(entry){
          const plan=entry.plan,unit=String(plan.Einheit),pos=Number(plan.Position);
          const currentPlan=plannedNow.filter(x=>Number(x.Woche)===week&&String(x.Einheit)===unit&&Number(x.Position)===pos&&originalSyncActive_(x.Aktiv)&&planNormalize_(x.Trainingsplan_ID)===planId);
          const planUnchanged=currentPlan.length===1&&String(currentPlan[0].Plan_ID)===String(plan.Plan_ID)&&
            String(currentPlan[0].Planposition_ID||'')===String(plan.Planposition_ID||'')&&
            trainerBacksyncNameKey_(currentPlan[0].Uebung)===trainerBacksyncNameKey_(plan.Uebung);
          if(!planUnchanged){
            const ref=trainerActualSourcePrefix_(targetId,week,unit,pos,0,plan.Planposition_ID);
            checks.push({ref:ref,planId:planId,week:week,unit:unit,position:pos,exercise:String(plan.Uebung),setNr:0,weight:null,reps:null,status:'KONFLIKT',reason:'Trainingsplan wurde waehrend des Imports geaendert.',sheet:entry.sheet||'',row:entry.row||''});
            summary.invalid++;weekConflicts++;return;
          }
          /* V8.2-Policy: Zuordnungsprobleme (umbenannte Uebung, ungueltige Zellinhalte)
             sperren den Abgleich NICHT — sie werden im Pruefblatt vermerkt; betroffene
             Trainerzeilen ueberspringt der Vorwaertsabgleich einzeln. */
          if(entry.error){
            const ref=trainerActualSourcePrefix_(targetId,week,unit,pos,0,plan.Planposition_ID);
            checks.push({ref:ref,planId:planId,week:week,unit:unit,position:pos,exercise:String(plan.Uebung),setNr:0,weight:null,reps:null,status:'ZUORDNUNG_UNKLAR',reason:entry.error,sheet:entry.sheet||'',row:entry.row||''});
            summary.unklar=(summary.unklar||0)+1;return;
          }
          const session=stableSession(week,unit);
          entry.sets.forEach(function(item){
            const ref=trainerActualSourcePrefix_(targetId,week,unit,pos,item.setNr,plan.Planposition_ID);
            const row={ref:ref,planId:planId,week:week,unit:unit,position:pos,exercise:String(plan.Uebung),setNr:item.setNr,weight:item.weight,
              reps:item.reps,sheet:entry.sheet,row:item.trainerRow};
            const current=trainerActualSourceRows_(all,plan,item.setNr);
            /* V8.2: Mehrere aktive App-Saetze fuer dieselbe Planposition + Satznummer sind ein
               Datenfehler und duerfen den Abgleich nicht sperren. Bevorzugt bleibt der Satz
               der Slot-Session (V8.2-Policy: abgeschlossene App-Session ist in jedem Fall
               fuehrend), dann der App-Satz, dann der neueste — Rest wird deaktiviert. */
            let activeSets=current;
            if(activeSets.length>1){
              const slotId=String(session.id||'');
              const rank=function(s){
                const d=new Date(s.Datum).getTime();
                return (slotId&&String(s.Session_ID||'')===slotId?2e13:0)+
                  (String(s.Quelle)!==TRAINER_ACTUAL_V719.source?1e12:0)+(isFinite(d)?d:0);
              };
              const sorted=activeSets.slice().sort(function(a,b){return rank(b)-rank(a);});
              const keep=sorted[0];
              sorted.slice(1).forEach(function(dup){
                try{trainerConflictDeactivate_(source,String(dup.Record_ID),'DUPLIKAT_BEREINIGT');}
                catch(error){Logger.log('V8.2 Duplikatbereinigung fehlgeschlagen: '+String(error));}
                dup.Aktiv=false;
                checks.push({ref:ref+'#DUP',planId:planId,week:week,unit:unit,position:pos,exercise:String(plan.Uebung),setNr:item.setNr,
                  weight:null,reps:null,status:'DUPLIKAT_BEREINIGT',reason:'Mehrere aktive Saetze: Satz der Session behalten, aeltere deaktiviert (V8.2).',
                  sheet:entry.sheet,row:item.trainerRow});
              });
              summary.dupes=(summary.dupes||0)+sorted.length-1;
              activeSets=[keep];
            }
            const decision=trainerActualDecision_(activeSets,item,ref,session.complete);
            if(decision.status==='KONFLIKT'){
              row.status='KONFLIKT';row.reason=decision.reason;summary.conflicts++;weekConflicts++;checks.push(row);return;
            }
            /* V8.2-Policy: abgeschlossene App-Session ist fuehrend — Trainer-Abweichung
               wird nicht importiert und sperrt die Woche nicht (nur Information). */
            if(decision.status==='APP_FUEHREND'){
              row.status='APP_FUEHREND';row.reason=decision.reason;
              summary.appLeading=(summary.appLeading||0)+1;checks.push(row);return;
            }
            if(decision.status==='IDENTISCH'){
              row.status='IDENTISCH';checks.push(row);summary.identical++;return;
            }
            let sessionId=session.id;
            if(!sessionId){
              // V8.0-ID: komposite Session-ID <PLAN>_<woche>_<PLAN>_<einheit>; Slot-Duplikat wurde in stableSession ausgeschlossen.
              sessionId=sessionId_(planCodeOf_(source,planId),week,unit);
              if(sessions.some(function(x){return String(x.Session_ID)===sessionId;}))
                throw new Error('Session '+sessionId+' existiert bereits; Import abgebrochen. Bitte manuell pruefen.');
              appendObjects_(source,'Trainingssessions',[{Session_ID:sessionId,Rev:1,Trainingsplan_ID:planId,Woche:week,Einheit:unit,Beginn:new Date(),Status:'IN_BEARBEITUNG',Aktualisiert:new Date()}]);
              sessions.push({Session_ID:sessionId,Trainingsplan_ID:planId,Woche:week,Einheit:unit,Status:'IN_BEARBEITUNG'});
              session.id=sessionId;
            }
            // V8.1: stabile Satz-ID <Session>_<Plan_ID-Slug>_<SatzNr> — Plan_ID statt Uebungsname,
            // damit dieselbe Uebung mehrfach im Plan vorkommen darf (ref bleibt interne Prüf-Referenz).
            const id=satzIdForPlanRow_(sessionId,plan,item.setNr);
            const newRow={Record_ID:id,Rev:1,Datum:new Date(),Trainingsplan_ID:planId,Woche:week,Einheit:unit,Uebung_ID:String(plan.Uebung_ID),
              Uebung:String(plan.Uebung),Muskelgruppe:String(plan.Muskelgruppe||''),Satz_Nr:item.setNr,
              Gewicht_kg:item.weight,Wiederholungen:item.reps,RIR:'',Notiz:'',Quelle:TRAINER_ACTUAL_V719.source,
              Datumstyp:'TATSAECHLICH_ERFASST',Qualitaetsflags:item.weight===null?'GEWICHT_LEER_ODER_KOERPERGEWICHT':'',
              Aktiv:true,Volumen_kg:item.weight===null?'':v5Round_(item.weight*item.reps,2),Position:pos,
              Session_ID:sessionId,Planposition_ID:String(plan.Planposition_ID||'')};
            if(decision.status==='UPDATE'){
              const old=decision.old;
              if(isCompositeId_(String(old.Record_ID))){
                // V8.0-ID: Satz-ID bleibt gleich -> Eintrag wird ueberschrieben, Rev+1 (in-place statt deactivate+append).
                updates.push({id:String(old.Record_ID),row:newRow,flags:(String(old.Qualitaetsflags||'')?String(old.Qualitaetsflags)+' | ':'')+'ERSETZT_TRAINER_V719'});
                old.Aktiv=false;all.push(newRow);
              }else{
                toDeactivate.push(String(old.Record_ID));old.Aktiv=false;newRows.push(newRow);all.push(newRow);
              }
              row.status='AKTUALISIERT';summary.updated++;
            }else {newRows.push(newRow);all.push(newRow);row.status='UEBERNOMMEN';summary.inserted++;}
            checks.push(row);
          });
          /* V8.2-Policy: Bei ABGESCHLOSSENEN App-Sessions bleiben geleerte Trainerzellen
             ohne Wirkung — die App-Saetze bleiben aktiv und werden beim Vorwaertsabgleich
             zurueckgeschrieben. Nur bei laufenden Sessions ist die Trainerdatei fuehrend. */
          if(!session.complete){
            const seenNumbers=new Set(entry.sets.map(s=>s.setNr));
            const removed=all.filter(s=>originalSyncActive_(s.Aktiv)&&Number(s.Woche)===week&&
              String(s.Einheit)===unit&&String(s.Uebung_ID)===String(plan.Uebung_ID)&&
              samePlanPosition_(s,plan)&&String(s.Quelle)===TRAINER_ACTUAL_V719.source&&
              !seenNumbers.has(Number(s.Satz_Nr)));
            removed.forEach(function(s){
              const n=Number(s.Satz_Nr),ref=trainerActualSourcePrefix_(targetId,week,unit,pos,n,plan.Planposition_ID);
              // Trainerdatei ist bei laufenden Sessions fuehrend: geleerte Saetze werden deaktiviert.
              toRemove.push(String(s.Record_ID));s.Aktiv=false;
              checks.push({ref:ref,planId:planId,week:week,unit:unit,position:pos,exercise:String(plan.Uebung),
                setNr:n,weight:null,reps:null,status:'GELOESCHT',reason:'Trainer-WDH geleert: Satz automatisch deaktiviert (Trainerdatei fuehrend).',
                sheet:entry.sheet,row:entry.row});
              summary.removed=(summary.removed||0)+1;
            });
          }
        });
        if(weekConflicts){errors.push({week:week,count:weekConflicts});}
      });
      const setSheet=requireSheet_(source,'Trainingssaetze'),heads=headers_(setSheet),col=headerMap_(heads);
      if(['Record_ID','Aktiv','Qualitaetsflags','Session_ID','Planposition_ID'].some(h=>col[h]===undefined))
        throw new Error('Trainingssaetze: Pflichtspalten fehlen.');
      const prior=setSheet.getLastRow()>1?setSheet.getRange(2,1,setSheet.getLastRow()-1,heads.length).getValues():[];
      const positions=new Map();prior.forEach((r,i)=>positions.set(String(r[col.Record_ID]),i+2));
      if(newRows.length){appendObjects_(source,'Trainingssaetze',newRows);didChange=true;markReportsDirty_(true);}
      // V8.0-ID: UPDATE mit kompositer Satz-ID -> gleicher Eintrag wird ueberschrieben, Rev+1.
      updates.forEach(function(u){
        const fields=Object.assign({},u.row);delete fields.Record_ID;delete fields.Rev;
        fields.Qualitaetsflags=u.flags;fields.Aktiv=true;
        upsertByIdRev_(source,'Trainingssaetze','Record_ID',u.id,fields);
      });
      if(updates.length){didChange=true;markReportsDirty_(true);}
      toDeactivate.forEach(function(id){
        const at=positions.get(id);if(!at)throw new Error('Satzrevision nicht eindeutig vorhanden: '+id);
        setSheet.getRange(at,col.Aktiv+1).setValue(false);
        const oldFlags=String(prior[at-2][col.Qualitaetsflags]||'');
        setSheet.getRange(at,col.Qualitaetsflags+1).setValue((oldFlags?oldFlags+' | ':'')+'ERSETZT_TRAINER_V719');
      });
      toRemove.forEach(function(id){
        const at=positions.get(id);if(!at)throw new Error('Satzrevision nicht eindeutig vorhanden: '+id);
        setSheet.getRange(at,col.Aktiv+1).setValue(false);
        const oldFlags=String(prior[at-2][col.Qualitaetsflags]||'');
        setSheet.getRange(at,col.Qualitaetsflags+1).setValue((oldFlags?oldFlags+' | ':'')+'GELOESCHT_TRAINER_V719');
      });
      if(toRemove.length){didChange=true;markReportsDirty_(true);}
        trainerActualWriteReview_(source,checks);
      const currentConflictRefs=checks.filter(function(x){return x.status==='KONFLIKT';}).map(function(x){return x.ref;});
      const conflicts=trainerActualReconcileReview_(source,checkWeeks,currentConflictRefs,planId);
      checkWeeks.forEach(function(week){
        if(!conflicts[planId+'|'+week]&&entriesByWeek[week])p.setProperty(planScopedKey_(TRAINER_ACTUAL_V719.baseline+week,planId),trainerActualReadHash_(entriesByWeek[week]));
      });
      summary.planId=planId;
      p.setProperty(planScopedKey_(TRAINER_ACTUAL_V719.last,planId),JSON.stringify({at:new Date().toISOString(),mode:automatic?'event':'manual',...summary}));
      return summary;
    });
    return result;
  }finally{
    releaseMaintenanceLease_(lease);
    if(didChange){try{scheduleOneShotUpdate_();}catch(e){Logger.log('V719 Synchronisationsplanung: '+String(e));}}
  }
}

function TRAINER_ISTWERTE_JETZT_EINLESEN_V719(){
  const ui=SpreadsheetApp.getUi(),ss=installedSpreadsheet_(),planList=plans_(ss);
  let planId=PLAN_RAUM_V729.MAIN;
  if(planList.length>1){
    const pc=ui.prompt('Trainer-Istwerte einlesen: Trainingsplan','Kurzcode des Plans eingeben (z. B. MAIN oder REGEN-RA). Standard: MAIN',ui.ButtonSet.OK_CANCEL);
    if(pc.getSelectedButton()!==ui.Button.OK)return {status:'CANCELLED'};
    const code=String(pc.getResponseText()||'').trim()||'MAIN';
    const hit=planList.find(function(p){return String(p.Code||'').toUpperCase()===code.toUpperCase();});
    if(!hit)throw new Error('Kein Trainingsplan mit Kurzcode '+code);
    planId=planNormalize_(hit.Trainingsplan_ID);
  }
  const r=ui.prompt('Trainer-Istwerte einlesen','Woche oder Wochenbereich eingeben, z. B. 11 oder 11-12. Vorhandene App-Eintraege werden nicht ueberschrieben.',ui.ButtonSet.OK_CANCEL);
  if(r.getSelectedButton()!==ui.Button.OK)return {status:'CANCELLED'};
  const weeks=trainerBacksyncParseWeeks_(r.getResponseText());
  if(!weeks.length)throw new Error('Bitte eine Woche angeben.');
  const dirtyKey=planScopedKey_(TRAINER_ACTUAL_V719.dirty,planId);
  const marker=PropertiesService.getScriptProperties().getProperty(dirtyKey);
  const result=trainerActualApply_(weeks,false,false,planId);
  if(marker&&PropertiesService.getScriptProperties().getProperty(dirtyKey)===marker){
    const remaining=trainerActualReadDirty_(planId).filter(w=>!weeks.includes(w));
    PropertiesService.getScriptProperties().deleteProperty(dirtyKey);
    if(remaining.length)trainerActualStoreDirty_(remaining,planId);
  }
  // V7.20: Der manuelle Import aktualisiert auch die materialisierte Historie.
  // Der Import ist an dieser Stelle bereits committed; ein Berichtsfehler darf nicht
  // als fehlgeschlagener Import gemeldet werden.
  const props=PropertiesService.getScriptProperties();
  try{
    const refreshed=REFRESH_REPORTS_NOW_V54();
    if(!refreshed||refreshed.status!=='REFRESHED')throw new Error('Berichte nicht aktualisiert: '+(refreshed&&refreshed.reason||'unbekannter Status'));
    result.historyRefresh='REFRESHED';
    const historySheet=installedSpreadsheet_().getSheetByName('Trainingshistorie');
    result.historyRows=historySheet?Math.max(0,historySheet.getLastRow()-1):0;
    props.setProperty('V720_HISTORY_REFRESH_LAST',JSON.stringify({ok:true,at:new Date().toISOString(),week:weeks,rows:result.historyRows}));
    ui.alert('Trainer-Istwerte eingelesen',
      'Neu: '+result.inserted+' | aktualisiert: '+result.updated+' | Konflikte: '+result.conflicts+
      '. Trainingshistorie aktualisiert ('+result.historyRows+' aktive Saetze).',ui.ButtonSet.OK);
  }catch(error){
    const reason=String(error&&error.message||error);
    result.historyRefresh='ERROR';result.historyRefreshError=reason;
    props.setProperty('V720_HISTORY_REFRESH_LAST',JSON.stringify({ok:false,at:new Date().toISOString(),week:weeks,error:reason}));
    Logger.log('V7.20: Istwerte importiert, Historie/Berichte NICHT aktualisiert: '+reason);
    ui.alert('Import verarbeitet, Historie noch nicht aktualisiert',
      'Der Datenimport wurde verarbeitet. Die Historienaktualisierung schlug fehl: '+reason+
      '. Bitte im Trainingstagebuch-Menue "Berichte jetzt aktualisieren" ausfuehren und Konflikte pruefen.',ui.ButtonSet.OK);
  }
  Logger.log(JSON.stringify(result));return result;
}
function CHECK_TRAINER_ISTWERTE_V719(){
  const props=PropertiesService.getScriptProperties(),ss=installedSpreadsheet_();
  const conflictMap=trainerActualConflictMap_();
  const legacyWeeks=Object.keys(conflictMap).filter(function(k){return String(k).indexOf('|')<0;}).map(Number).filter(function(w){return Number.isInteger(w)&&w>0;});
  const perPlan=plans_(ss).map(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const conflicts={};
    Object.keys(conflictMap).forEach(function(k){if(String(k).indexOf(planId+'|')===0)conflicts[k]=conflictMap[k];});
    if(planIsMain_(planId)&&legacyWeeks.length)legacyWeeks.forEach(function(w){conflicts[w]=conflictMap[String(w)];});
    return {planId:planId,code:String(planRow.Code||planId),pendingWeeks:trainerActualReadDirty_(planId),
      conflictWeeks:conflicts,lastResult:props.getProperty(planScopedKey_(TRAINER_ACTUAL_V719.last,planId))||''};
  });
  const main=perPlan.filter(function(p){return p.planId===PLAN_RAUM_V729.MAIN;})[0]||{};
  const report={trainerFileConnected:!!trainerFileId_(props),
    trainerTrigger:trainerBacksyncTriggers_().length,pendingWeeks:main.pendingWeeks||[],
    conflictWeeks:main.conflictWeeks||{},lastResult:main.lastResult||'',
    reviewSheet:TRAINER_ACTUAL_V719.reviewSheet,historyRefreshLast:props.getProperty('V720_HISTORY_REFRESH_LAST')||'',
    perPlan:perPlan};
  Logger.log(JSON.stringify(report));return report;
}

/** Before writing back into the coach's file, protect manually entered sets.
 * A prior baseline distinguishes a legitimate app update from a changed coach file.
 * On first run, an unverified difference is imported/reviewed first. */
function trainerActualForwardSafe_(trainer,sh,plans,sets,week,planId,override){
  planId=planNormalize_(planId);
  const props=PropertiesService.getScriptProperties();
  if(trainerActualBlockedWeeks_(planId).includes(week)&&override!==true)return {safe:false,reason:'Offene oder ausstehende Trainer-Istwerte.'};
  const entries=trainerActualReadWeek_(null,trainer,plans,week,planId);
  if(entries.some(e=>!!e.error)){
    /* V8.2-Policy: Zuordnungsprobleme sperren den Vorwaertsabgleich nicht — betroffene
       Trainerzeilen werden beim Schreiben einzeln uebersprungen bzw. durch die App-Planwerte
       korrigiert. Der Rueckabgleich wird zur Pruefung vorgemerkt (ZUORDNUNG_UNKLAR). */
    trainerActualStoreDirty_([week],planId);
    const detail=[...new Set(entries.filter(e=>!!e.error).map(function(e){return String(e.plan.Einheit)+' P'+Number(e.plan.Position)+': '+String(e.error);}))].slice(0,5).join(' | ');
    return {safe:true,note:'Uebungszuordnung unklar, Rueckabgleich vorgemerkt; betroffene Zeilen werden uebersprungen. ['+detail+']'};
  }
  const old=props.getProperty(planScopedKey_(TRAINER_ACTUAL_V719.baseline+week,planId)),now=trainerActualReadHash_(entries);
  if(old){
    if(old!==now){
      /* V8.2: Konflikt-Override uebersteuert auch eine veraenderte Baseline — der
         Aufrufer (syncConflictOverridePlan_) liest die Istwerte VOR dem Sync erneut
         ein, sodass unimportierte Traineraenderungen vorher in die App gelangen. */
      if(override===true)return {safe:true,override:'BASELINE_CHANGED'};
      trainerActualStoreDirty_([week],planId);return {safe:false,reason:'Trainer-Istwerte wurden seit dem letzten Abgleich geaendert.'};
    }
    return {safe:true};
  }
  if(override===true)return {safe:true,override:'NO_BASELINE'};
  for(const entry of entries){
    for(const item of entry.sets){
      const active=trainerActualSourceRows_(sets,entry.plan,item.setNr);
      if(active.length!==1||!trainerActualSame_(active[0],item)){
        trainerActualStoreDirty_([week],planId);
        return {safe:false,reason:'Trainer- und App-Istwerte weichen ohne bestaetigte Referenz ab.'};
      }
    }
  }
  return {safe:true};
}

// =================== V8.2: Konflikt-Verwaltung (Pop-up + Trotzdem-Sync) ===================

/** Offene Konfliktzeilen (Status KONFLIKT) eines Plans aus dem Pruefblatt.
 *  Liefert die Konflikt-Daten fuer Anzeige und Takeover. */
function trainerActualOpenConflicts_(ss,planId){
  planId=planNormalize_(planId);
  const rows=[];
  /* trainerActualReviewSheet_ healt fehlende Spalten (idColumns_) und benennt ein
     Legacy-Plan_ID in Trainingsplan_ID um, statt auf einem Legacy-Blatt ohne
     Trainingsplan_ID still MAIN-Konflikte zu verlieren. */
  const sh=trainerActualReviewSheet_(ss);
  if(sh.getLastRow()<2)return {rows:rows};
  const map=headerMap_(headers_(sh));
  const planCol=map.Trainingsplan_ID!==undefined?map.Trainingsplan_ID:(map.Plan_ID!==undefined?map.Plan_ID:map.Status+1);
  sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues().forEach(function(r){
    if(String(r[map.Status])!=='KONFLIKT')return;
    if(planNormalize_(r[planCol])!==planId)return;
    const weight=r[map.Gewicht_Trainer_kg];
    rows.push({week:Number(r[map.Woche]),unit:String(r[map.Einheit]),position:Number(r[map.Position]),
      exercise:String(r[map.Uebung]||''),setNr:Number(r[map.Satz_Nr]),
      weight:weight===''||weight==null?null:v5Number_(weight),reps:v5Number_(r[map.Wdh_Trainer]),
      reason:String(r[map.Grund]||''),checkedAt:r[map.Geprueft_am]||null,
      sheet:String(r[map.Trainerblatt]||''),trainerRow:r[map.Trainer_Zeile]||''});
  });
  return {rows:rows};
}

/** V8.2: Offene Konflikte + Sync-Status fuer die Web-App (Konflikt-Pop-up).
 *  Schneller Pfad: ohne Konflikt-Map-Eintraege wird das Pruefblatt nicht gelesen. */
function GET_SYNC_CONFLICTS_V81(){
  const ss=installedSpreadsheet_(),props=PropertiesService.getScriptProperties();
  const conflictMap=trainerActualConflictMap_();
  const perPlan=plans_(ss).map(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const hasConflicts=Object.keys(conflictMap).some(function(k){
      const parts=String(k).split('|');
      return parts.length>1?planNormalize_(parts[0])===planId:planIsMain_(planId);
    });
    const blocked=trainerActualBlockedWeeks_(planId);
    if(!hasConflicts&&!blocked.length)return null;
    const open=hasConflicts?trainerActualOpenConflicts_(ss,planId):{rows:[]};
    return {planId:planId,code:String(planRow.Code||planId),conflictCount:open.rows.length,
      blockedWeeks:blocked,conflicts:open.rows.slice(0,50)};
  }).filter(Boolean);
  return {syncPending:!!props.getProperty('V713_SYNC_DIRTY'),lastError:props.getProperty('V713_LAST_ERROR')||'',perPlan:perPlan};
}

function trainerConflictSetRow_(setSheet,recordId,col){
  const heads=headers_(setSheet),n=setSheet.getLastRow();
  const rows=n>1?setSheet.getRange(2,1,n-1,heads.length).getValues():[];
  for(let i=0;i<rows.length;i++)if(String(rows[i][col.Record_ID])===String(recordId))return i+2;
  return 0;
}

function trainerConflictDeactivate_(ss,recordId,flag){
  const setSheet=requireSheet_(ss,'Trainingssaetze'),col=headerMap_(headers_(setSheet));
  const at=trainerConflictSetRow_(setSheet,recordId,col);
  /* Tolerant: ist der Satz bereits deaktiviert/entfernt (z. B. durch einen parallelen
     Worker-Lauf), ist das Ziel dieses Aufrufs ohnehin erreicht. */
  if(!at)return 0;
  const oldFlags=String(setSheet.getRange(at,col.Qualitaetsflags+1).getValue()||'');
  setSheet.getRange(at,col.Aktiv+1).setValue(false);
  setSheet.getRange(at,col.Qualitaetsflags+1).setValue((oldFlags?oldFlags+' | ':'')+flag);
  return at;
}

/** V8.2-Policy: Abgeschlossene WebApp-Sessions sind fuehrend und werden synchronisiert —
 *  egal, was vorher dafuer im Trainersheet stand. Deshalb werden Trainer-Werte hier NICHT
 *  mehr in die App uebernommen. Der Resolve bereinigt nur echte Datenfehler: stehen fuer
 *  dieselbe Planposition + Satznummer mehrere aktive App-Saetze (Duplikat aus Alt-Importen),
 *  bleibt der neueste aktiv, die uebrigen werden deaktiviert. Abweichungen zwischen Trainer-
 *  datei und abgeschlossener App-Session stellt der anschliessende Istwert-Abgleich als
 *  nicht sperrende APP_FUEHREND-Information ins Pruefblatt; der Vorwaertsabgleich
 *  ueberschreibt die Trainerzellen mit den App-Werten. */
function trainerConflictTakeover_(ss,planId,conflicts){
  const setSheet=requireSheet_(ss,'Trainingssaetze');
  const all=originalSyncIndex_(setSheet);
  const plannedNow=originalSyncIndex_(requireSheet_(ss,'Trainingsplan_Coach'));
  const out={deduped:0,appWins:0,unresolved:[]};
  conflicts.forEach(function(c){
    const plan=plannedNow.filter(function(p){return planNormalize_(p.Trainingsplan_ID)===planId&&
      Number(p.Woche)===Number(c.week)&&String(p.Einheit)===String(c.unit)&&
      Number(p.Position)===Number(c.position)&&originalSyncActive_(p.Aktiv);})[0];
    if(!plan){out.unresolved.push('Planzeile fehlt: W'+c.week+' '+c.unit+' P'+c.position);return;}
    let current=all.filter(function(s){return originalSyncActive_(s.Aktiv)&&Number(s.Woche)===Number(plan.Woche)&&
      String(s.Einheit)===String(plan.Einheit)&&Number(s.Satz_Nr)===Number(c.setNr)&&
      String(s.Uebung_ID)===String(plan.Uebung_ID)&&samePlanPosition_(s,plan);});
    if(current.length>1){
      /* V8.2-Policy: Bevorzugt bleibt der Satz der App-Session (nicht Trainer-Import),
         danach der neueste — auch wenn ein Alt-Import ein juengeres Datum traegt. */
      const rank=function(s){
        const d=new Date(s.Datum).getTime();
        return (String(s.Quelle)!==TRAINER_ACTUAL_V719.source?1e12:0)+(isFinite(d)?d:0);
      };
      current.sort(function(a,b){return rank(b)-rank(a);});
      current.slice(1).forEach(function(old){
        trainerConflictDeactivate_(ss,String(old.Record_ID),'DUPLIKAT_BEREINIGT');
        old.Aktiv=false;out.deduped++;
      });
    }
    /* Keine Datenuebernahme: bei abgeschlossener Session gewinnt die App (V8.2-Policy),
       bei laufender Session uebernimmt der anschliessende Istwert-Abgleich (trainerActualApply_). */
  });
  return out;
}

/** V8.2: Vorwaertsabgleich eines Plans trotz offener Istwert-Konflikte
 *  (Nutzerentscheid "Trotzdem synchronisieren"). Reihenfolge:
 *  1) Istwert-Import der blockierten Wochen (sichert unimportierte Traineraenderungen
 *     VOR dem Ueberschreiben in die App). Schlaegt er fehl (Lock/Lease belegt), wird der
 *     Override ABGEBROCHEN — nichts wird ueberschrieben, der Import-Hinweis bleibt stehen.
 *  2) Vorwaertsabgleich mit Override — aber NUR fuer die blockierten Wochen (overrideWeeks);
 *     unberuehrte Wochen behalten ihre Baseline-Sperre.
 *  3) erneuter Istwert-Abgleich (Refresh von Pruefblatt, Baselines und Konflikt-Map);
 *  der Dirty-Marker wird nur fuer Wochen aufgeraeumt, die der Refresh verarbeitet hat. */
function syncConflictOverridePlan_(planId){
  planId=planNormalize_(planId);
  const props=PropertiesService.getScriptProperties();
  const weeks=trainerActualBlockedWeeks_(planId);
  let preImport=null;
  if(weeks.length){
    try{preImport=trainerActualApply_(weeks,false,true,planId);}
    catch(error){preImport={error:String(error&&error.message||error)};}
  }
  if(preImport&&preImport.error){
    return {planId:planId,weeks:weeks,preImport:preImport,
      error:'Vorab-Import fehlgeschlagen: '+preImport.error+' — Override abgebrochen, bitte spaeter erneut versuchen.',
      remainingBlocked:trainerActualBlockedWeeks_(planId)};
  }
  let sync=null;
  try{sync=originalSyncExecutePlan_(false,false,planId,weeks);}
  catch(error){sync={ok:false,message:String(error&&error.message||error)};}
  const out={planId:planId,weeks:weeks,preImport:preImport,
    sync:sync&&sync.message?{ok:!!sync.ok,message:sync.message,blockedWeeks:(sync.details&&sync.details.blockedWeeks)||[]}:sync};
  if(weeks.length){
    try{out.refresh=trainerActualApply_(weeks,false,true,planId);}
    catch(error){out.refresh={error:String(error&&error.message||error)};}
    const processed=out.refresh&&!out.refresh.error?(out.refresh.weeks||[]):[];
    if(processed.length){
      const keepDirty=trainerActualReadDirty_(planId).filter(function(w){return processed.indexOf(w)<0;});
      if(keepDirty.length)trainerActualStoreDirty_(keepDirty,planId);
      else props.deleteProperty(planScopedKey_(TRAINER_ACTUAL_V719.dirty,planId));
    }
  }
  out.remainingBlocked=trainerActualBlockedWeeks_(planId);
  return out;
}

/** V8.2 (Web-App/Button + Menue): Trotzdem synchronisieren. */
function SYNC_CONFLICT_OVERRIDE_V81(){
  return {results:plans_(installedSpreadsheet_()).map(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    return trainerActualBlockedWeeks_(planId).length?syncConflictOverridePlan_(planId):null;
  }).filter(Boolean)};
}

/** V8.2: Konflikte loesen und Sync entlassen. Pro Plan mit offenen Konflikten:
 *  Takeover -> Trotzdem-Sync -> Istwert-Refresh; danach Berichte + Ereignis-Verarbeitung.
 *  Fehler einzelner Plaene isolieren die anderen nicht. */
function RESOLVE_SYNC_CONFLICTS_V81(){
  const ss=installedSpreadsheet_();
  const results=[];
  plans_(ss).forEach(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const entry={planId:planId,code:String(planRow.Code||planId)};
    try{
      const open=trainerActualOpenConflicts_(ss,planId);
      const blocked=trainerActualBlockedWeeks_(planId);
      if(!open.rows.length&&!blocked.length)return;
      entry.conflicts=open.rows.length;entry.blockedWeeks=blocked;
      if(open.rows.length){
        entry.takeover=withLock_(function(){return trainerConflictTakeover_(ss,planId,open.rows);});
        if((entry.takeover.deduped||0)>0)markReportsDirty_(true);
      }
      entry.override=syncConflictOverridePlan_(planId);
    }catch(error){
      entry.error=String(error&&error.message||error);
      try{entry.override={remainingBlocked:trainerActualBlockedWeeks_(planId)};}catch(_e2){}
    }
    results.push(entry);
  });
  let reports=null;
  try{reports=PROCESS_PENDING_REPORTS_V54();}catch(error){reports={status:'ERROR',error:String(error&&error.message||error)};}
  try{scheduleOneShotUpdate_();}catch(e){Logger.log('V8.2 Resolve: Planung fehlgeschlagen: '+String(e));}
  const ok=!results.some(function(x){return (x.override&&x.override.remainingBlocked||[]).length;});
  Logger.log(JSON.stringify({event:'RESOLVE_SYNC_CONFLICTS_V81',ok:ok,results:results,reports:reports}));
  return {ok:ok,results:results,reports:reports};
}

function RESOLVE_SYNC_CONFLICTS_UI_V81(){
  requireMenuContext_();
  const r=RESOLVE_SYNC_CONFLICTS_V81();
  const lines=(r.results||[]).map(function(x){
    const t=x.takeover||{};
    return (x.code||x.planId)+': Konflikte '+x.conflicts+' | Duplikate bereinigt '+(t.deduped||0)+
      (t.unresolved&&t.unresolved.length?(' | unklar: '+t.unresolved.join('; ')):'')+
      ' | noch blockiert: '+((x.override&&x.override.remainingBlocked||[]).join(', ')||'keine');
  });
  SpreadsheetApp.getUi().alert('Konflikte loesen',
    (lines.length?lines.join('\n'):'Keine offenen Konflikte.')+
    (r.ok?'\n\nAbgeschlossene App-Sessions sind fuehrend und werden synchronisiert; Abweichungen aus der Trainerdatei stehen als APP_FUEHREND-Information im Pruefblatt und sperren nicht mehr.':'\n\nEs bleiben blockierte Wochen. Bitte Pruefblatt und Meldungen ansehen.'),
    SpreadsheetApp.getUi().ButtonSet.OK);
  return r;
}

function SYNC_CONFLICT_OVERRIDE_UI_V81(){
  requireMenuContext_();
  const r=SYNC_CONFLICT_OVERRIDE_V81();
  SpreadsheetApp.getUi().alert('Trotzdem synchronisieren',
    (r.results||[]).map(function(x){return (x.code||x.planId)+': '+(x.sync&&x.sync.message||'')+((x.remainingBlocked||[]).length?' - noch blockiert: '+x.remainingBlocked.join(', '):' - keine Blockade mehr.');}).join('\n')||'Keine blockierten Plaene.',
    SpreadsheetApp.getUi().ButtonSet.OK);
  return r;
}
