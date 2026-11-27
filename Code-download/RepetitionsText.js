// =================== RepetitionsText.gs ===================
/** v7.17: Keep REPETITION TARGETS as plain text everywhere.
 * A value such as 6-10 must NEVER become a Google Sheets date.
 * Recorded sets remain numeric.
 */
const REP_TEXT_V717 = Object.freeze({
  fmt:'@', markerSource:'REPS_V717_SOURCE_',markerTrainer:'REPS_V717_TRAINER_'
});

function repsTextCanonical_(value, timezone, display) {
  if(value===null||value===undefined||value==='')return '';
  const fromDM=function(day,month){
    day=Number(day);month=Number(month);
    return day>0&&day<=31&&month>0&&month<=12?
      String(Math.min(day,month))+'-'+String(Math.max(day,month)):null;
  };
  if(value instanceof Date){
    if(isNaN(value.getTime()))throw new Error('Ungültiges Datum in Wiederholungsziel.');
    const shown=String(display||'').trim().match(/^(\d{1,2})\s*[-./]\s*(\d{1,2})$/);
    if(shown){const v=fromDM(shown[1],shown[2]);if(v)return v;}
    const day=Utilities.formatDate(value,timezone||V5.TZ,'d');
    const month=Utilities.formatDate(value,timezone||V5.TZ,'M');
    return fromDM(day,month);
  }
  if(typeof value==='number')return Number.isFinite(value)?String(value):'';
  const text=String(value).trim();
  if(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:?\d\d)$/i.test(text)){
    const instant=new Date(text);
    if(!isNaN(instant.getTime()))return repsTextCanonical_(instant,timezone,'');
  }
  const dateOnly=text.match(/^(\d{4})-(\d\d)-(\d\d)$/);
  if(dateOnly){const converted=fromDM(dateOnly[3],dateOnly[2]);if(converted)return converted;}
  return text;
}

function repsTextNeedsRewrite_(raw) {
  if(raw instanceof Date)return true;
  if(typeof raw==='number')return true;
  if(typeof raw!=='string')return false;
  return /^\d{4}-\d\d-\d\d(?:T\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:?\d\d)?)?$/.test(raw.trim());
}

function repsTextRepairSource_(source, rowFirst, rowLast, dryRun) {
  const sh=requireSheet_(source,'Trainingsplan_Coach'), map=headerMap_(headers_(sh));
  if(map.Wdh_SOLL===undefined)throw new Error('Spalte Wdh_SOLL fehlt im Trainingsplan_Coach.');
  const last=sh.getLastRow(),col=map.Wdh_SOLL+1;
  if(last<2){
    if(!dryRun&&sh.getMaxRows()>1)sh.getRange(2,col,sh.getMaxRows()-1,1).setNumberFormat(REP_TEXT_V717.fmt);
    return {sheet:sh.getName(),checked:0,converted:0,formatted:0};
  }
  const start=Math.max(2,Number(rowFirst)||2),end=Math.min(last,Number(rowLast)||last);
  if(start>end)return {sheet:sh.getName(),checked:0,converted:0,formatted:0};
  const range=sh.getRange(start,col,end-start+1,1);
  const values=range.getValues(),formulas=range.getFormulas(),ops=new Map();
  let checked=0;
  for(let i=0;i<values.length;i++){
    if(formulas[i][0])continue;
    checked++;
    const val=values[i][0];
    if(!repsTextNeedsRewrite_(val))continue;
    const text=repsTextCanonical_(val,source.getSpreadsheetTimeZone());
    if(text==='')continue;
    originalSyncSet_(ops,sh,start+i,col,text);
  }
  if(!dryRun){
    if(rowFirst===undefined&&rowLast===undefined&&sh.getMaxRows()>last){
      sh.getRange(2,col,sh.getMaxRows()-1,1).setNumberFormat(REP_TEXT_V717.fmt);
    }else range.setNumberFormat(REP_TEXT_V717.fmt);
    originalSyncBatchWrite_(source,ops,'RAW');
  }
  return {sheet:sh.getName(),checked:checked,converted:ops.size,formatted:dryRun?0:values.length};
}

function repsTextRepairTrainerSheet_(target, sheet, firstWeek, lastWeek, dryRun) {
  const tz=target.getSpreadsheetTimeZone(),ops=new Map(),ranges=[];
  const firstBlock=sheet.getName().match(/^Trainingsplan\s*-?\s*Woche\s+(\d+)\s*-?/);
  const first=firstBlock?Number(firstBlock[1]):1;
  const desiredFirst=firstWeek===undefined?first:Number(firstWeek);
  const desiredLast=lastWeek===undefined?first+9:Number(lastWeek);
  let checked=0;
  for(let index=0;index<10;index++){
    const week=first+index;
    if(week<desiredFirst||week>desiredLast)continue;
    const col=26+index*ORIGINAL_SYNC_V77.WEEK_STRIDE;
    for(const start of ORIGINAL_SYNC_V77.STARTS){
      const firstCell=sheet.getRange(start,col,26,1);
      const values=firstCell.getValues(),displays=firstCell.getDisplayValues(),formulas=firstCell.getFormulas();
      for(let pos=0;pos<13;pos++){
        const i=pos*2,row=start+i;
        if(formulas[i][0])continue;
        checked++;
        const val=values[i][0];
        if(!repsTextNeedsRewrite_(val))continue;
        const text=repsTextCanonical_(val,tz,displays[i][0]);
        if(text==='')continue;
        originalSyncSet_(ops,sheet,row,col,text);
      }
      ranges.push(sheet.getRange(start,col,26,4).getA1Notation());
    }
  }
  if(!dryRun){
    if(ranges.length)sheet.getRangeList(ranges).setNumberFormat(REP_TEXT_V717.fmt);
    originalSyncBatchWrite_(target,ops,'RAW');
  }
  return {sheet:sheet.getName(),weeks:desiredFirst+'-'+desiredLast,
    anchorsChecked:checked,converted:ops.size,formattedRanges:dryRun?0:ranges.length};
}

function repsTextEnsureSourceOnce_(source){
  const p=PropertiesService.getScriptProperties();
  const key=REP_TEXT_V717.markerSource+source.getId();
  if(p.getProperty(key)==='true')return null;
  const result=repsTextRepairSource_(source);
  p.setProperty(key,'true');return result;
}
function repsTextEnsureTrainerOnce_(target,sheet){
  const p=PropertiesService.getScriptProperties();
  const key=REP_TEXT_V717.markerTrainer+target.getId()+'_'+sheet.getSheetId();
  if(p.getProperty(key)==='true')return null;
  const result=repsTextRepairTrainerSheet_(target,sheet);
  p.setProperty(key,'true');return result;
}

/** Manual audit AND repair: both currently connected Google Sheets documents.
 * Nur aus dem Tabellenmenue ausfuehrbar (V7.20.1). */
function REPARIERE_WIEDERHOLUNGEN_TEXT_V717(){
  requireMenuContext_();
  const p=PropertiesService.getScriptProperties();
  const source=installedSpreadsheet_();
  const report={source:repsTextRepairSource_(source),trainer:[],warnings:[]};
  p.setProperty(REP_TEXT_V717.markerSource+source.getId(),'true');
  const targetId=trainerFileId_(p);
  if(!targetId){
    report.warnings.push('Trainerdatei nicht verbunden; nur Trainingsplan_Coach korrigiert.');
  }else{
    const target=SpreadsheetApp.openById(targetId);
    const sheets=target.getSheets().filter(function(sh){
      return (/^Trainingsplan\s*-?\s*Template\b/i.test(sh.getName())&&!/\bWoche\s+\d+\s*-\s*\d+/i.test(sh.getName()))||
        /^Trainingsplan\s*-?\s*Woche\s+\d+\s*[-\u2013]\s*\d+$/.test(sh.getName());
    });
    sheets.forEach(function(sh){
      report.trainer.push(repsTextRepairTrainerSheet_(target,sh));
      p.setProperty(REP_TEXT_V717.markerTrainer+target.getId()+'_'+sh.getSheetId(),'true');
    });
  }
  Logger.log(JSON.stringify(report));return report;
}
