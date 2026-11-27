// =================== EventSync.gs ===================
/** Event-driven data propagation. No recurring polling triggers.
 * The one-shot trigger exists ONLY after a successful write or manual Sheet edit.
 * All source changes remain durable even when coach-file sync fails.
 */
const EVENT_SYNC_V713 = Object.freeze({
  worker:'PROCESS_CHANGE_EVENTS_V713',edit:'HANDLE_DATA_CHANGE_V713',
  enabled:'V713_EVENT_ENABLED',syncDirty:'V713_SYNC_DIRTY',
  error:'V713_LAST_ERROR',retry:'V713_RETRY_COUNT'
});

function eventUpdateTriggers_(name){
  return ScriptApp.getProjectTriggers().filter(function(t){return t.getHandlerFunction()===name;});
}

/** Enqueue exactly one near-term run (not an hourly or 15-minute repeating task). */
function scheduleOneShotUpdate_(delayMs){
  if(PropertiesService.getScriptProperties().getProperty(EVENT_SYNC_V713.enabled)!=='true')return {scheduled:false,reason:'DISABLED'};
  const existing=eventUpdateTriggers_(EVENT_SYNC_V713.worker);
  if(existing.length){
    existing.slice(1).forEach(function(t){ScriptApp.deleteTrigger(t);});
    return {scheduled:false,reason:'ALREADY_QUEUED'};
  }
  ScriptApp.newTrigger(EVENT_SYNC_V713.worker).timeBased().after(Math.max(1000,Math.min(10*60*1000,Number(delayMs)||1000))).create();
  return {scheduled:true};
}

/** Installable onEdit: manual edits in Sheets; programmatic edits use markReportsDirty_ directly. */
function HANDLE_DATA_CHANGE_V713(e){
  if(!e||!e.range)return;
  const sh=e.range.getSheet(),name=sh.getName();
  const watched=['Trainingsplan_Coach','Zielvorgaben','Trainingssaetze','Trainingssessions','Tagesdaten','Trainingsfeedback'];
  if(watched.indexOf(name)<0||e.range.getLastRow()===1)return;
  if(name!=='Trainingsplan_Coach'){markReportsDirty_();return;}
  const cols=headerMap_(headers_(sh));
  const first=e.range.getColumn(),last=e.range.getLastColumn();
  if(cols.Wdh_SOLL!==undefined&&cols.Wdh_SOLL+1>=first&&cols.Wdh_SOLL+1<=last){
    repsTextRepairSource_(e.source,e.range.getRow(),e.range.getLastRow());
  }
  const affected=[cols.Einheit,cols.Aktiv].some(function(index){return index!==undefined&&index+1>=first&&index+1<=last;});
  markReportsDirty_();
  if(affected)syncFormUnitChoicesSafe_();
}

/** Interne Aktivierung (auch vom Setup genutzt). Stops outdated recurring triggers and
 * subscribes to manual edits. Does not touch data. */
function enableEventUpdates_(){
  const ss=installedSpreadsheet_(),p=PropertiesService.getScriptProperties();
  const obsolete=['PROCESS_PENDING_REPORTS_V54','SYNC_ORIGINAL_SCHEDULED_V77','HANDLE_PLAN_FORM_EDIT_V712','V719_ON_TRAINER_EDIT'];
  let removed=0;
  const edits=eventUpdateTriggers_(EVENT_SYNC_V713.edit);
  if(!edits.length)ScriptApp.newTrigger(EVENT_SYNC_V713.edit).forSpreadsheet(ss).onEdit().create();
  edits.slice(1).forEach(function(t){ScriptApp.deleteTrigger(t);removed++;});
  ScriptApp.getProjectTriggers().forEach(function(t){
    if(obsolete.indexOf(t.getHandlerFunction())>=0){ScriptApp.deleteTrigger(t);removed++;}
  });
  p.setProperty(EVENT_SYNC_V713.enabled,'true');
  p.setProperty(TRAINER_BACKSYNC_V714.enabled,'true');
  p.setProperty('V5_VERSION',V5.VERSION);
  setConfig_(ss,'Version',V5.VERSION);
  let trainerTrigger={installed:false,reason:'NOT_CONNECTED'};
  if(trainerFileId_(p))trainerTrigger=trainerBacksyncEnsureTrigger_();
  if(p.getProperty('V54_DIRTY_AT')||p.getProperty(EVENT_SYNC_V713.syncDirty)||p.getProperty(TRAINER_BACKSYNC_V714.dirtyWeeks)||p.getProperty(TRAINER_ACTUAL_V719.dirty))scheduleOneShotUpdate_();
  const result={status:'ACTIVATED',removedOldTriggers:removed,editTrigger:1,trainerFileEditTrigger:trainerTrigger,
    automaticUpdate:'on every save or eligible manual edit in source or trainer file',
    forms:'existing daily/feedback submit triggers remain unchanged',
    info:'One-shot background run; not a repeating timer'};
  Logger.log(JSON.stringify(result));return result;
}

/** Menueeintrag (nur aus dem Tabellenmenue ausfuehrbar). */
function ENABLE_EVENT_UPDATES_V713(){requireMenuContext_();return enableEventUpdates_();}

function PROCESS_CHANGE_EVENTS_V713(){
  eventUpdateTriggers_(EVENT_SYNC_V713.worker).forEach(function(t){ScriptApp.deleteTrigger(t);});
  const p=PropertiesService.getScriptProperties();
  const out={mode:'event',trainerPlan:'SKIPPED',trainerActual:'SKIPPED',dailySync:'SKIPPED',sync:'SKIPPED',reports:'SKIPPED',errors:[]};
  if(p.getProperty(EVENT_SYNC_V713.syncDirty)){
    try{out.dailySync=syncDailyCheckins_('', '', false).status;}
    catch(error){out.dailySync='ERROR';out.errors.push('Tages-/Koerperdaten: '+String(error&&error.message||error));}
  }

  out.trainerPlanPlans=[];
  plans_(installedSpreadsheet_()).forEach(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const dirtyKey=planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks,planId);
    const trainerMark=p.getProperty(dirtyKey);
    if(!trainerMark)return;
    const entry={planId:planId,status:'SKIPPED'};
    try{
      const weeks=trainerBacksyncReadDirtyWeeks_(planId);
      const result=trainerBacksyncExecute_(weeks,true,planId);
      if(result.status==='SKIPPED'&&result.reason!=='NO_WEEKS')throw new Error('Traineränderungen noch nicht verarbeitet: '+result.reason);
      entry.status=result.status==='SKIPPED'?result.reason:'OK';
      if(p.getProperty(dirtyKey)===trainerMark)p.deleteProperty(dirtyKey);
    }catch(error){entry.status='ERROR';out.errors.push('Trainerplan '+planId+': '+String(error&&error.message||error));}
    out.trainerPlanPlans.push(entry);
    if(planId===PLAN_RAUM_V729.MAIN)out.trainerPlan=entry.status;
  });
  if(!out.trainerPlanPlans.length)out.trainerPlan='SKIPPED';
  const anyPlanError=out.trainerPlanPlans.some(function(x){return x.status==='ERROR';});
  if(anyPlanError&&out.trainerPlan!=='ERROR')out.trainerPlan='PARTIAL_ERROR';

  out.trainerActualPlans=[];
  plans_(installedSpreadsheet_()).forEach(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const dirtyKey=planScopedKey_(TRAINER_ACTUAL_V719.dirty,planId);
    const actualMark=p.getProperty(dirtyKey);
    if(!actualMark)return;
    const entry={planId:planId,status:'SKIPPED'};
    if((out.trainerPlanPlans.filter(function(x){return x.planId===planId;})[0]||{}).status==='ERROR'){
      entry.status='DEFERRED_TRAINER_PLAN_ERROR';
    }else{
      try{
        const actualWeeks=trainerActualReadDirty_(planId);
        const imported=trainerActualApply_(actualWeeks,true,false,planId);
        entry.status=imported.status==='SKIPPED'?imported.reason:'OK';
        entry.result=imported;
        if(p.getProperty(dirtyKey)===actualMark)p.deleteProperty(dirtyKey);
      }catch(error){entry.status='ERROR';out.errors.push('Trainer-Istwerte '+planId+': '+String(error&&error.message||error));}
    }
    out.trainerActualPlans.push(entry);
    if(planId===PLAN_RAUM_V729.MAIN)out.trainerActual=entry.status;
  });
  if(!out.trainerActualPlans.length)out.trainerActual='SKIPPED';
  const anyActualError=out.trainerActualPlans.some(function(x){return x.status==='ERROR'||x.status==='DEFERRED_TRAINER_PLAN_ERROR';});
  if(anyActualError&&out.trainerActual!=='ERROR')out.trainerActual='PARTIAL_ERROR';
  const syncMark=p.getProperty(EVENT_SYNC_V713.syncDirty);
  const trainerFailed=out.trainerPlan==='ERROR'||out.trainerPlan==='PARTIAL_ERROR'||
    out.trainerActual==='ERROR'||out.trainerActual==='PARTIAL_ERROR'||out.trainerActual==='DEFERRED_TRAINER_PLAN_ERROR';
  if(syncMark&&trainerFailed){
    out.sync='DEFERRED_TRAINER_BACKSYNC_ERROR';
  }else if(syncMark){
    const connected=!!trainerFileId_(p);
    const activated=p.getProperty('SYNC_V79_ACTIVATED')==='true';
    if(connected&&activated){
      try{
        const result=originalSyncExecute_(true,false);
        if(result&&result.skipped)throw new Error('Trainerdatei ist belegt: '+String(result.reason||'LOCKED'));
        if(result&&result.ok===false){
          const bw=(result.details&&result.details.blockedWeeks||[]).join(', ');
          const wc=result.details&&result.details.warningCount||0;
          throw new Error('Trainerdatei benötigt manuelle Prüfung'+(bw?': Wochen '+bw:'')+(wc?' ('+wc+' Warnungen, siehe SYNC_ORIGINAL_V79_LAST)':''));
        }
        out.sync='OK';
        if(p.getProperty(EVENT_SYNC_V713.syncDirty)===syncMark)p.deleteProperty(EVENT_SYNC_V713.syncDirty);
      }catch(error){out.sync='ERROR';out.errors.push('Trainerdatei: '+String(error&&error.message||error));}
    }else{
      out.sync=connected?'MANUAL_ACTIVATION_REQUIRED':'NOT_CONNECTED';
    }
  }
  if(p.getProperty('V54_DIRTY_AT')){
    try{
      const r=PROCESS_PENDING_REPORTS_V54();
      if(r&&r.status==='SKIPPED'&&r.reason!=='NO_NEW_DATA')throw new Error(r.reason||'LOCKED');
      out.reports=r.status;
      if(r.status==='REFRESHED')p.setProperty('V720_HISTORY_REFRESH_LAST',JSON.stringify({ok:true,at:new Date().toISOString(),mode:'event'}));
    }catch(error){
      p.setProperty('V720_HISTORY_REFRESH_LAST',JSON.stringify({ok:false,at:new Date().toISOString(),mode:'event',error:String(error&&error.message||error)}));
      out.reports='ERROR';out.errors.push('Berichte: '+String(error&&error.message||error));
    }
  }
  if(out.errors.length){
    p.setProperty(EVENT_SYNC_V713.error,JSON.stringify({at:new Date().toISOString(),errors:out.errors}));
    const retries=Number(p.getProperty(EVENT_SYNC_V713.retry)||0)+1;
    p.setProperty(EVENT_SYNC_V713.retry,String(retries));
    if(retries<=12)scheduleOneShotUpdate_(Math.min(10*60*1000,60*1000*Math.pow(2,retries-1)));
  }else{
    p.deleteProperty(EVENT_SYNC_V713.error);p.deleteProperty(EVENT_SYNC_V713.retry);
    const hasPlanDirty=plans_(installedSpreadsheet_()).some(function(planRow){const planId=planNormalize_(planRow.Trainingsplan_ID);return p.getProperty(planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks,planId))||p.getProperty(planScopedKey_(TRAINER_ACTUAL_V719.dirty,planId));});
    const awaiting=p.getProperty('V54_DIRTY_AT')||hasPlanDirty||(
      p.getProperty(EVENT_SYNC_V713.syncDirty)&&trainerFileId_(p)&&p.getProperty('SYNC_V79_ACTIVATED')==='true');
    if(awaiting)scheduleOneShotUpdate_();
  }
  Logger.log(JSON.stringify(out));return out;
}

function CHECK_EVENT_UPDATES_V713(){
  const p=PropertiesService.getScriptProperties();
  const result={
    enabled:p.getProperty(EVENT_SYNC_V713.enabled)==='true',
    editTriggers:eventUpdateTriggers_(EVENT_SYNC_V713.edit).length,
    trainerFileEditTriggers:trainerBacksyncTriggers_().length,
    queuedRuns:eventUpdateTriggers_(EVENT_SYNC_V713.worker).length,
    hourlySyncTriggers:eventUpdateTriggers_('SYNC_ORIGINAL_SCHEDULED_V77').length,
    periodicReportTriggers:eventUpdateTriggers_('PROCESS_PENDING_REPORTS_V54').length,
    pendingReport:!!p.getProperty('V54_DIRTY_AT'),pendingOriginal:!!p.getProperty(EVENT_SYNC_V713.syncDirty),
    pendingTrainerWeeks:trainerBacksyncReadDirtyWeeks_(PLAN_RAUM_V729.MAIN),
    pendingTrainerActualWeeks:trainerActualReadDirty_(PLAN_RAUM_V729.MAIN),trainerActualConflicts:trainerActualConflictMap_(),
    plans:plans_(installedSpreadsheet_()).map(function(planRow){const planId=planNormalize_(planRow.Trainingsplan_ID);return {planId:planId,code:String(planRow.Code||planId),pendingTrainerWeeks:trainerBacksyncReadDirtyWeeks_(planId),pendingTrainerActualWeeks:trainerActualReadDirty_(planId)};}),
    lastTrainerActual: p.getProperty(TRAINER_ACTUAL_V719.last)||'',
    lastError:p.getProperty(EVENT_SYNC_V713.error)||'',
    lastTrainerBacksync:p.getProperty(TRAINER_BACKSYNC_V714.lastResult)||'',
    lastOriginalSync:p.getProperty('SYNC_ORIGINAL_V79_LAST')||'',
    lastReportRefresh:p.getProperty('V54_LAST_REFRESH')||''
  };
  Logger.log(JSON.stringify(result));return result;
}
