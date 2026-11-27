// =================== Runtime_V722.gs ===================
const RUNTIME__={config:new Map(),lockDepth:0,runId:null};
function logRuntime_(level,event,details){
  if(!RUNTIME__.runId)RUNTIME__.runId=Utilities.getUuid();
  console.log(JSON.stringify(Object.assign({timestamp:new Date().toISOString(),level:level,event:event,version:V5.VERSION,runId:RUNTIME__.runId},details||{})));
}
function loadConfig_(ss){
  const id=ss.getId();if(RUNTIME__.config.has(id))return RUNTIME__.config.get(id);
  const sh=requireSheet_(ss,'Konfiguration'),values=new Map(),rows=new Map();
  const data=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,2).getValues():[];
  data.forEach((r,i)=>{const k=String(r[0]);if(!values.has(k)){values.set(k,r[1]);rows.set(k,i+2);}});
  const result={sheet:sh,values:values,rows:rows};RUNTIME__.config.set(id,result);return result;
}
function groupRows_(rows,keyFn){const m=new Map();(rows||[]).forEach(r=>{const k=keyFn(r);if(!m.has(k))m.set(k,[]);m.get(k).push(r);});return m;}
function digest_(value){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(value)));}
function coachRevision_(row){return digest_(['Plan_ID','Woche','Einheit'].concat(COACH_EDITABLE_V64).map(k=>[k,String(row[k]==null?'':row[k])]));}
function writeChangedBlocks_(sh,startRow,values,dirty){
  if(!dirty.length)return 0;
  const indices=[...new Set(dirty)].sort((a,b)=>a-b);let blocks=0;
  for(let i=0;i<indices.length;){let first=indices[i],last=first;i++;while(i<indices.length&&indices[i]===last+1){last=indices[i++];}
    sh.getRange(startRow+first,1,last-first+1,values[first].length).setValues(values.slice(first,last+1));blocks++;
  }return blocks;
}
function coachBatchChange_(sh,objects,week,unit,field,value,planId){
  const headers=headers_(sh),map=headerMap_(headers),count=Math.max(0,sh.getLastRow()-1);
  if(map[field]===undefined)throw new Error('Spalte fehlt: '+field);
  const tp=planNormalize_(planId||'');
  const values=count?sh.getRange(2,1,count,headers.length).getValues():[],dirty=[];
  objects.forEach(r=>{if(Number(r.Woche)===Number(week)&&String(r.Einheit)===String(unit)&&planNormalize_(r.Trainingsplan_ID||'')===tp){const i=r.__row-2;if(i<0||i>=values.length)throw new Error('Ungueltige Planzeile.');values[i][map[field]]=cell_(field,value);dirty.push(i);}});
  writeChangedBlocks_(sh,2,values,dirty);return dirty.length;
}
function writeReportDiff_(ss,name,headers,objects,dateFields){
  const sh=requireSheet_(ss,name),last=sh.getLastRow(),cols=sh.getLastColumn();
  if(last<1||cols!==headers.length||JSON.stringify(headers_(sh))!==JSON.stringify(headers))return writeObjects_(ss,name,headers,objects,dateFields);
  const rows=objects.map(o=>headers.map(h=>{let v=o[h];if(dateFields.indexOf(h)>=0&&v)v=v5Date_(v);return blank_(v);}));
  if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
  const old=last>1?sh.getRange(2,1,last-1,headers.length).getValues():[],dirty=[];
  if(old.length!==rows.length&&sh.getFilter&&sh.getFilter())sh.getFilter().remove();
  rows.forEach((r,i)=>{if(JSON.stringify(r)!==JSON.stringify(old[i]))dirty.push(i);});
  const blocks=writeChangedBlocks_(sh,2,rows,dirty);
  if(old.length>rows.length)sh.getRange(rows.length+2,1,old.length-rows.length,headers.length).clearContent();
  logRuntime_('INFO','REPORT_DIFF',{report:name,changedRows:dirty.length,writeBlocks:blocks});
}
