// =================== Videos.gs ===================

function idColumns_(sheet,names){
  const h=headers_(sheet);
  names.forEach(function(name){if(h.indexOf(name)<0)sheet.getRange(1,sheet.getLastColumn()+1).setValue(name);});
}

function videoHeaders_(){return ['Video_ID','Datum','Session_ID','Woche','Einheit','Plan_ID','Planposition_ID','Uebung_ID','Uebung','Drive_File_ID','Dateiname','Groesse_Bytes'];}

function ensureVideoSheet_(ss){
  let sh=ss.getSheetByName('Uebungsvideos');
  if(!sh){sh=ss.insertSheet('Uebungsvideos');const h=videoHeaders_();sh.getRange(1,1,1,h.length).setValues([h]);sh.setFrozenRows(1);styleHeader_(sh.getRange(1,1,1,h.length));}
  idColumns_(sh,videoHeaders_());return sh;
}

var VIDEO_FOLDER_PROPERTY_V710 = 'TRAINING_VIDEO_FOLDER_V76';

var VIDEO_FOLDER_SELECTED_V710 = 'TRAINING_VIDEO_FOLDER_SELECTED_BY_ATHLETE_V710';

var VIDEO_FOLDER_RESOURCEKEY_V710 = 'TRAINING_VIDEO_FOLDER_RESOURCEKEY_V710';

function parseVideoFolderInput_(input) {
  var value = String(input || '').trim(), id = '', key = '';
  if (/^[A-Za-z0-9_-]{15,}$/.test(value)) id = value;
  else if (/^https:\/\/drive\.google\.com\//i.test(value)) {
    var match = /\/folders\/([A-Za-z0-9_-]{15,})(?:[?\/#]|$)/i.exec(value);
    if (!match) match = /[?&]id=([A-Za-z0-9_-]{15,})(?:[&#]|$)/i.exec(value);
    if (match) id = match[1];
    var resourceKey = /[?&]resourcekey=([A-Za-z0-9_-]+)/i.exec(value);
    if (resourceKey) key = resourceKey[1];
  }
  if (!id) throw new Error('Bitte einen gültigen Google-Drive-Ordnerlink oder eine Ordner-ID eingeben.');
  return {id:id, resourceKey:key};
}

function getVideoFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(VIDEO_FOLDER_PROPERTY_V710);
  if (props.getProperty(VIDEO_FOLDER_SELECTED_V710) !== '1' || !id)
    return {configured:false,name:'Noch kein Ordner gewählt',url:''};
  var key=props.getProperty(VIDEO_FOLDER_RESOURCEKEY_V710);
  var info={configured:true,name:'Ordner',url:'https://drive.google.com/drive/folders/'+encodeURIComponent(id)};
  try {
    var folder=key ? DriveApp.getFolderByIdAndResourceKey(id,key) : DriveApp.getFolderById(id);
    info.name=folder.getName();info.url=folder.getUrl();
  } catch(e) {
    info.warning='Der gewählte Ordner ist nicht mehr erreichbar. Bitte erneut auswählen oder die Freigabe prüfen.';
  }
  return info;
}

function GET_VIDEO_FOLDER_V710() {
  return getVideoFolder_();
}

function setVideoFolder_(input) {
  var parsed=parseVideoFolderInput_(input),folder;
  try {
    folder=parsed.resourceKey
      ? DriveApp.getFolderByIdAndResourceKey(parsed.id,parsed.resourceKey)
      : DriveApp.getFolderById(parsed.id);
    folder.getName();
  } catch(e) {
    throw new Error('Ordner nicht erreichbar. Bitte den Link prüfen. Der Trainer muss den Ordner für das Konto mit Schreibzugriff freigeben, unter dem die Web-App läuft.');
  }
  var probe;
  try {
    probe=folder.createFile('.__trainingstagebuch_test_'+Utilities.getUuid()+'.txt','Temporary permission test');
  } catch(e) {
    throw new Error('Keine Schreibberechtigung für diesen Ordner. Der Trainer muss für das ausführende Web-App-Konto die Rolle Bearbeiter vergeben.');
  }
  try { probe.setTrashed(true); }
  catch(e) { throw new Error('Testdatei konnte nicht entfernt werden. Speicherort unverändert.'); }
  var props=PropertiesService.getScriptProperties();
  var settings={};settings[VIDEO_FOLDER_PROPERTY_V710]=parsed.id;
  settings[VIDEO_FOLDER_SELECTED_V710]='1';
  settings[VIDEO_FOLDER_RESOURCEKEY_V710]=parsed.resourceKey||'';
  props.setProperties(settings,false);
  return {configured:true,name:folder.getName(),url:folder.getUrl(),message:'Gespeichert. Alle künftigen Aufnahmen werden in diesem Ordner abgelegt. Bisherige Videos bleiben unverändert.'};
}

function SET_VIDEO_FOLDER_V710(folderLink) {
  return withLock_(function(){return setVideoFolder_(folderLink);});
}

var VIDEO_MAX_BYTES_V78 = 40 * 1024 * 1024;

var VIDEO_CHUNK_BYTES_V78 = 2 * 1024 * 1024;

var VIDEO_UPLOAD_KEY_V78 = 'VIDEO_UPLOAD_';

function videoMime_(mime, name) {
  var types = {'video/mp4':'.mp4','video/quicktime':'.mov','video/webm':'.webm',
    'video/3gpp':'.3gp','video/x-m4v':'.m4v'};
  var endings = {mp4:'video/mp4',mov:'video/quicktime',webm:'video/webm',
    m4v:'video/x-m4v','3gp':'video/3gpp'};
  var supplied = String(mime || '').toLowerCase().split(';')[0].trim();
  var extension = String(name || '').toLowerCase().split('.').pop();
  var accepted = types[supplied] ? supplied : endings[extension];
  if (!accepted || !types[accepted]) throw new Error('Nur MP4, MOV, WebM, M4V und 3GP werden unterstützt.');
  return {mime:accepted,ext:types[accepted]};
}

function uploadHeader_(response, key) {
  var headers = response.getAllHeaders();
  var wanted = key.toLowerCase();
  var names = Object.keys(headers);
  for (var i=0;i<names.length;i++) if (names[i].toLowerCase()===wanted) return String(headers[names[i]]);
  return '';
}

function uploadInfo_(uploadId) {
  if (!/^[a-f0-9-]{36}$/i.test(String(uploadId || ''))) throw new Error('Ungültige Uploadkennung.');
  var props=PropertiesService.getScriptProperties();
  var raw=props.getProperty(VIDEO_UPLOAD_KEY_V78+uploadId);
  if (!raw) throw new Error('Upload nicht gefunden. Bitte Video erneut auswählen.');
  var info=JSON.parse(raw);
  if (!/^https:\/\/www\.googleapis\.com\//.test(info.url)) throw new Error('Ungültige Drive-Upload-Adresse.');
  return {info:info,props:props,key:VIDEO_UPLOAD_KEY_V78+uploadId};
}

/** M11 (V7.20.1): Abgebrochene Uploads (aelter als 24 Stunden) aus den Script Properties entfernen. */
function cleanupStaleUploads_(props) {
  var all=props.getProperties(),limit=Date.now()-24*3600*1000;
  Object.keys(all).forEach(function(k){
    if(k.indexOf(VIDEO_UPLOAD_KEY_V78)!==0)return;
    try{var i=JSON.parse(all[k]);if(!(Number(i.created)>=limit))props.deleteProperty(k);}
    catch(e){props.deleteProperty(k);}
  });
}

function BEGIN_VIDEO_UPLOAD_V78(meta) {
  if (!meta || !meta.sessionId || !meta.planId) throw new Error('Session und Übung sind erforderlich.');
  var size=Number(meta.size);
  if (!Number.isSafeInteger(size) || size<100 || size>VIDEO_MAX_BYTES_V78)
    throw new Error('Das Video muss zwischen 100 Byte und 40 MB groß sein.');
  var format=videoMime_(meta.mime,meta.filename);
  var ss=installedSpreadsheet_();
  var session=getSession_(ss,meta.sessionId);
  var plan=readObjects_(ss,'Trainingsplan_Coach').find(function(p){
    return String(p.Plan_ID)===String(meta.planId) && Number(p.Woche)===Number(session.Woche)
      && String(p.Einheit)===String(session.Einheit);
  });
  if (!plan || !String(plan.Planposition_ID || ''))
    throw new Error('Übung nicht eindeutig zugeordnet. V7.6-ID-Upgrade zuerst ausführen.');
  var props=PropertiesService.getScriptProperties();
  cleanupStaleUploads_(props);
  if (props.getProperty(VIDEO_FOLDER_SELECTED_V710)!=='1')
    throw new Error('Video-Speicherort noch nicht gewählt. Bitte in der Trainings-App unter Video-Speicherort den freigegebenen Ordner festlegen.');
  var folderId=props.getProperty(VIDEO_FOLDER_PROPERTY_V710);
  if (!folderId) throw new Error('Kein Videoordner hinterlegt. Bitte den Speicherort in der Trainings-App festlegen.');
  var folderKey=props.getProperty(VIDEO_FOLDER_RESOURCEKEY_V710);
  (folderKey ? DriveApp.getFolderByIdAndResourceKey(folderId,folderKey) : DriveApp.getFolderById(folderId)).getId();
  var uploadId=Utilities.getUuid();
  var filename='W'+session.Woche+'_'+String(session.Einheit).replace(/[^a-zA-Z0-9_-]/g,'_').slice(0,24)
    +'_'+String(plan.Uebung).replace(/[^a-zA-Z0-9_-]/g,'_').slice(0,32)
    +'_'+uploadId.slice(0,8)+format.ext;
  var url='https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id%2Cname%2Csize';
  var response=UrlFetchApp.fetch(url,{
    method:'post',contentType:'application/json; charset=UTF-8',
    headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken(),
      'X-Upload-Content-Type':format.mime,'X-Upload-Content-Length':String(size)},
    payload:JSON.stringify({name:filename,mimeType:format.mime,parents:[folderId]}),
    muteHttpExceptions:true,followRedirects:false
  });
  if (response.getResponseCode()!==200) throw new Error('Drive hat den Upload nicht gestartet (HTTP '+response.getResponseCode()+').');
  var location=uploadHeader_(response,'Location');
  if (!/^https:\/\/www\.googleapis\.com\//.test(location))
    throw new Error('Drive hat keine gültige Upload-Sitzung zurückgegeben.');
  var info={url:location,total:size,offset:0,mime:format.mime,filename:filename,
    sessionId:String(session.Session_ID),planId:String(plan.Plan_ID),
    positionId:String(plan.Planposition_ID),week:Number(session.Woche),unit:String(session.Einheit),
    exerciseId:String(plan.Uebung_ID),exercise:String(plan.Uebung),created:Date.now()};
  props.setProperty(VIDEO_UPLOAD_KEY_V78+uploadId,JSON.stringify(info));
  return {uploadId:uploadId,offset:0,chunkSize:VIDEO_CHUNK_BYTES_V78,total:size};
}

function videoRecord_(uploadId, bundle) {
  var info=bundle.info,props=bundle.props;
  if (!info.fileId) throw new Error('Drive-Datei noch nicht abgeschlossen.');
  var ss=installedSpreadsheet_();
  ensureVideoSheet_(ss);
  var existing=readObjects_(ss,'Uebungsvideos').some(function(x){
    return String(x.Drive_File_ID)===String(info.fileId);
  });
  if (!existing) appendObjects_(ss,'Uebungsvideos',[{
    Video_ID:uploadId,Datum:new Date(),Session_ID:info.sessionId,Woche:info.week,Einheit:info.unit,
    Plan_ID:info.planId,Planposition_ID:info.positionId,Uebung_ID:info.exerciseId,
    Uebung:info.exercise,Drive_File_ID:info.fileId,Dateiname:info.filename,Groesse_Bytes:info.total
  }]);
  props.deleteProperty(bundle.key);
  return {ok:true,complete:true,offset:info.total,total:info.total,
    url:'https://drive.google.com/file/d/'+encodeURIComponent(info.fileId)+'/view'};
}

function videoResponse_(uploadId,bundle,response) {
  var info=bundle.info,code=response.getResponseCode();
  if (code===200 || code===201) {
    var file;
    try {file=JSON.parse(response.getContentText());}catch(e){throw new Error('Drive lieferte keine lesbare Datei-ID.');}
    if (!file.id) throw new Error('Drive lieferte keine Datei-ID.');
    info.fileId=String(file.id);info.offset=info.total;
    bundle.props.setProperty(bundle.key,JSON.stringify(info));
    return videoRecord_(uploadId,bundle);
  }
  if (code===308) {
    var range=uploadHeader_(response,'Range');
    var match=/bytes=0-(\d+)/.exec(range);
    var next=match?Number(match[1])+1:0;
    if (!Number.isSafeInteger(next) || next<0 || next>info.total)
      throw new Error('Drive meldet eine ungültige Uploadposition.');
    info.offset=next;
    bundle.props.setProperty(bundle.key,JSON.stringify(info));
    return {ok:true,complete:false,offset:next,total:info.total};
  }
  if (code===404 || code===410) {
    bundle.props.deleteProperty(bundle.key);
    throw new Error('Die Drive-Upload-Sitzung ist abgelaufen. Bitte Upload erneut starten.');
  }
  Logger.log('Drive-Upload unterbrochen HTTP '+code+': '+response.getContentText().slice(0,200));
  throw new Error('Drive-Upload unterbrochen (HTTP '+code+').');
}

function SEND_VIDEO_CHUNK_V78(uploadId,offset,base64) {
  var bundle=uploadInfo_(uploadId),info=bundle.info;
  if (info.fileId) return videoRecord_(uploadId,bundle);
  offset=Number(offset);
  if (!Number.isSafeInteger(offset) || offset!==info.offset)
    throw new Error('Uploadposition stimmt nicht überein. Uploadstatus neu abfragen.');
  var encoded=String(base64||'');
  if (encoded.length<4 || encoded.length>Math.ceil(VIDEO_CHUNK_BYTES_V78/3)*4+4 ||
      !/^[A-Za-z0-9+/]+={0,2}$/.test(encoded))
    throw new Error('Videoblock beschädigt oder zu groß.');
  var bytes=Utilities.base64Decode(encoded);
  if (!bytes.length || bytes.length>VIDEO_CHUNK_BYTES_V78 || offset+bytes.length>info.total)
    throw new Error('Ungültige Videoblockgröße.');
  if (offset+bytes.length<info.total && bytes.length%(256*1024)!==0)
    throw new Error('Zwischenblöcke müssen ein Vielfaches von 256 KB enthalten.');
  var response=UrlFetchApp.fetch(info.url,{
    method:'put',contentType:info.mime,
    headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken(),
      'Content-Range':'bytes '+offset+'-'+(offset+bytes.length-1)+'/'+info.total},
    payload:Utilities.newBlob(bytes,info.mime),muteHttpExceptions:true,followRedirects:false
  });
  return videoResponse_(uploadId,bundle,response);
}

function VIDEO_UPLOAD_STATUS_V78(uploadId) {
  var bundle=uploadInfo_(uploadId),info=bundle.info;
  if (info.fileId) return videoRecord_(uploadId,bundle);
  var response=UrlFetchApp.fetch(info.url,{
    method:'put',contentType:info.mime,
    headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken(),
      'Content-Range':'bytes */'+info.total},
    payload:'',muteHttpExceptions:true,followRedirects:false
  });
  return videoResponse_(uploadId,bundle,response);
}

function listVideos_(ss,plan,sessionId,all){
  const sh=ss.getSheetByName('Uebungsvideos');if(!sh)return [];
  const key=String(plan.Planposition_ID||'');
  return readObjects_(ss,'Uebungsvideos').filter(v=>key&&String(v.Planposition_ID)===key&&(!sessionId||all||String(v.Session_ID)===String(sessionId)))
    .sort((a,b)=>new Date(b.Datum)-new Date(a.Datum)).slice(0,50).map(v=>({week:Number(v.Woche),unit:String(v.Einheit),exercise:String(v.Uebung),date:v.Datum instanceof Date?Utilities.formatDate(v.Datum,V5.TZ,'dd.MM.yyyy HH:mm'):String(v.Datum),name:String(v.Dateiname),url:'https://drive.google.com/file/d/'+encodeURIComponent(String(v.Drive_File_ID))+'/view',preview:'https://drive.google.com/file/d/'+encodeURIComponent(String(v.Drive_File_ID))+'/preview'}));
}

function GET_EXERCISE_VIDEOS_V76(sessionId,planId){
 const ss=installedSpreadsheet_(),session=getSession_(ss,sessionId);
 const plan=readObjects_(ss,'Trainingsplan_Coach').find(p=>String(p.Plan_ID)===String(planId)&&Number(p.Woche)===Number(session.Woche)&&String(p.Einheit)===String(session.Einheit));
 if(!plan)throw new Error('Übung gehört nicht zur Session.');
 return listVideos_(ss,plan,sessionId,false);
}

function COACH_LIST_VIDEOS_V76(token,planId){
 coachRequire_(token);const ss=installedSpreadsheet_(),plan=readObjects_(ss,'Trainingsplan_Coach').find(p=>String(p.Plan_ID)===String(planId));
 if(!plan)throw new Error('Übung nicht gefunden.');return listVideos_(ss,plan,null,true);
}

function COACH_LIST_SESSION_VIDEOS_V76(token,week,unit){
 coachRequire_(token);
 const ss=installedSpreadsheet_();if(!ss.getSheetByName('Uebungsvideos'))return [];
 return readObjects_(ss,'Uebungsvideos').filter(v=>Number(v.Woche)===Number(week)&&String(v.Einheit)===String(unit))
  .sort((a,b)=>new Date(b.Datum)-new Date(a.Datum)).slice(0,70)
  .map(v=>({week:Number(v.Woche),unit:String(v.Einheit),exercise:String(v.Uebung),date:v.Datum instanceof Date?Utilities.formatDate(v.Datum,V5.TZ,'dd.MM.yyyy HH:mm'):String(v.Datum),url:'https://drive.google.com/file/d/'+encodeURIComponent(String(v.Drive_File_ID))+'/view',preview:'https://drive.google.com/file/d/'+encodeURIComponent(String(v.Drive_File_ID))+'/preview'}));
}


