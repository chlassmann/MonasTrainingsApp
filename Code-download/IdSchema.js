// =================== IdSchema.gs ===================
// V8.0-ID: Kanonisches hierarchisches ID-Schema fuer alle Ebenen des Trainingsraums.
//
//   Ebene    Aufbau                                  Beispiel
//   Plan     <PLAN>                                 REGEN-RA            (Hauptplan kanonisch: MAIN)
//   Woche    <PLAN>_<woche>                         REGEN-RA_1
//   Einheit  <PLAN>_<einheit>                       REGEN-RA_A
//   Session  <PLAN>_<woche>_<PLAN>_<einheit>        REGEN-RA_1_REGEN-RA_A
//   Uebung   <session>_<uebungs-slug>               REGEN-RA_1_REGEN-RA_A_Beinheben
//   Satz     <uebung>_<satz-nr>                     REGEN-RA_1_REGEN-RA_A_Beinheben_1
//
//   V8.1: Das Uebungs-Segment ist die Plan_ID (z. B. W1-A-2 bzw. P-<uuid>), nicht der
//   Uebungsname — sonst kollidieren die Satz-IDs, wenn dieselbe Uebung mehrfach in einer
//   Einheit geplant ist (satzIdForPlanRow_). Aeltere zeilen mit uebungsnamen-basierten IDs
//   werden beim erneuten Speichern automatisch als ERSETZT deaktiviert.
//
// Overwrite-Semantik: Wird ein Eintrag (Satz, Session, ...) ueberschrieben, bleibt die ID
// stabil, der Datensatz wird ersetzt und Rev wird um 1 erhoeht. (ID, Rev) ist damit eindeutig;
// die ID allein adressiert den logischen Slot. Umsetzung: upsertByIdRev_().
//
// Konsistenzregeln (werden hart validiert, siehe parseCompositeId_):
//   R1  Trennzeichen ist "_". Kein ID-Segment enthaelt "_": Plan-Codes nur [A-Z0-9-],
//       Uebungsnamen werden ueber idSlug_() sanitized (Unterstrich -> "-").
//   R2  Woche = ganze Zahl >= 1, Einheit = einzelnes A-Z. Segment 2 ist damit eindeutig
//       Woche (numerisch) ODER Einheit (Buchstabe).
//   R3  In Session/Uebung/Satz steht der Plan-Code doppelt (Segmente 1 und 3); beide
//       Vorkommen muessen identisch sein, sonst ist die ID ungueltig.
//   R4  Der Hauptplan hat kanonisch den Code "MAIN" (nie leer) in IDs.
//   R5  Fixe Tiefe 1..6 Segmente; die Satznummer ist das letzte Segment und numerisch.
//   R6  Legacy-IDs (z. B. UUID-Sessions), die nicht dem Schema entsprechen, parsen als
//       {valid:false, level:0} ("opaque") und bleiben als Schluessel zulaessig, werden aber
//       nicht neu vergeben.

const ID_SCHEMA_V8 = Object.freeze({
  SEP: '_',
  PLAN_CODE: /^[A-Z0-9-]{2,20}$/,        // R1: absichtlich KEIN Unterstrich
  WEEK: /^[1-9][0-9]{0,3}$/,             // R2
  UNIT: /^[A-Z]$/,                       // R2
  SLUG: /^[A-Za-z0-9-]{1,40}$/,          // R1: kein Unterstrich
  SET: /^[1-9][0-9]{0,2}$/,              // R5
  SLUG_MAX: 40
});

/** Sanitizer fuer Freitext-Segmente (Uebungsnamen): Umlaute -> ae/oe/ue/ss, Rest nur
 * [A-Za-z0-9-], maximal SLUG_MAX Zeichen. Ergebnis enthaelt garantiert kein "_" (R1). */
function idSlug_(text){
  let s=String(text==null?'':text).trim();
  s=s.replace(/ä/g,'ae').replace(/ö/g,'oe').replace(/ü/g,'ue').replace(/Ä/g,'Ae').replace(/Ö/g,'Oe').replace(/Ü/g,'Ue').replace(/ß/g,'ss');
  s=s.normalize('NFD').replace(/[\p{M}]/gu,'');
  s=s.replace(/[^A-Za-z0-9]+/g,'-').replace(/^-+|-+$/g,'').slice(0,ID_SCHEMA_V8.SLUG_MAX).replace(/-+$/g,'');
  return s||'X';
}

/** Kanonischer Plan-Code eines Plans (Registry); MAIN -> "MAIN". Wirft, wenn der Code
 * nicht schema-konform ist (R1), damit keine mehrdeutige ID entstehen kann. */
function planCodeOf_(ss,planId){
  const id=planNormalize_(planId);
  if(planIsMain_(id))return PLAN_RAUM_V729.MAIN;
  const p=plans_(ss).find(function(x){return planNormalize_(x.Trainingsplan_ID)===id;});
  const code=String(p&&p.Code||'').trim().toUpperCase()||id.toUpperCase();
  if(!ID_SCHEMA_V8.PLAN_CODE.test(code))
    throw new Error('Plan-Code "'+code+'" ist nicht ID-konform (nur A-Z, 0-9, "-", kein "_"). Bitte Kurzcode in der Plan-Registry anpassen.');
  return code;
}

function weekId_(planCode,week){
  const c=String(planCode||'').trim().toUpperCase();
  if(!ID_SCHEMA_V8.PLAN_CODE.test(c))throw new Error('Ungueltiger Plan-Code fuer ID: '+planCode);
  const w=Number(week);
  if(!Number.isInteger(w)||w<1||!ID_SCHEMA_V8.WEEK.test(String(w)))throw new Error('Ungueltige Woche fuer ID: '+week);
  return c+ID_SCHEMA_V8.SEP+w;
}

function unitId_(planCode,unit){
  const c=String(planCode||'').trim().toUpperCase();
  if(!ID_SCHEMA_V8.PLAN_CODE.test(c))throw new Error('Ungueltiger Plan-Code fuer ID: '+planCode);
  const u=String(unit==null?'':unit).trim().toUpperCase();
  if(!ID_SCHEMA_V8.UNIT.test(u))throw new Error('Ungueltige Einheit fuer ID (nur einzelnes A-Z erlaubt): '+unit);
  return c+ID_SCHEMA_V8.SEP+u;
}

/** Session-ID als Kombination aus Woche- und Einheit-ID (R3: Plan doppelt). */
function sessionId_(planCode,week,unit){
  return weekId_(planCode,week)+ID_SCHEMA_V8.SEP+unitId_(planCode,unit);
}

/** Uebungs-ID innerhalb einer Session. Funktioniert auch mit Legacy-Session-IDs (opaque). */
function exerciseId_(sessionId,uebung){
  const s=String(sessionId||'').trim();
  if(!s)throw new Error('Session-ID fehlt fuer Uebungs-ID.');
  return s+ID_SCHEMA_V8.SEP+idSlug_(uebung);
}

/** Satz-ID innerhalb einer Uebung (R5: letzte Ebene numerisch). */
function satzId_(exerciseId,satzNr){
  const e=String(exerciseId||'').trim();
  if(!e)throw new Error('Uebungs-ID fehlt fuer Satz-ID.');
  const n=Number(satzNr);
  if(!Number.isInteger(n)||n<1||!ID_SCHEMA_V8.SET.test(String(n)))throw new Error('Ungueltige Satz-Nr fuer ID: '+satzNr);
  return e+ID_SCHEMA_V8.SEP+n;
}

/** Satz-ID direkt aus Session-ID + Uebungsname + Satz-Nr. */
function satzIdForSession_(sessionId,uebung,satzNr){
  return satzId_(exerciseId_(sessionId,uebung),satzNr);
}

/** V8.1: Uebungs-Segment der Satz-ID auf Basis der Plan_ID (eindeutig pro Planzeile).
 *  Kommt dieselbe Uebung mehrfach in einer Einheit vor (z. B. zwei schwere Saetze + Finisher),
 *  kollidieren Satz-IDs auf Uebungsnamen-Basis — die Plan_ID trennt die Vorkommen sauber.
 *  Fallback auf den Uebungsnamen, wenn keine Plan_ID vorhanden ist. */
function satzExerciseSegment_(planRow){
  const pid=String((planRow&&planRow.Plan_ID)||'').trim();
  if(pid)return pid;
  // Fallback ohne Plan_ID: Position anhaengen, damit doppelte Uebungen auf verschiedenen
  // Planzeilen trotzdem getrennte Satz-IDs bekommen (kein silent Overwrite in saveExerciseV51).
  const pos=Number(planRow&&planRow.Position);
  const name=String((planRow&&planRow.Uebung)||'')||'X';
  return name+(Number.isFinite(pos)&&pos>0?'-P'+pos:'');
}

/** V8.1: Satz-ID direkt aus Session-ID + Planzeile + Satz-Nr. */
function satzIdForPlanRow_(sessionId,planRow,satzNr){
  return satzId_(exerciseId_(sessionId,satzExerciseSegment_(planRow)),satzNr);
}

/** Strenger Parser. Liefert {valid, level, raw, plan, week?, unit?, exercise?, satz?}.
 * level: 0=opaque/legacy, 1=Plan, 2=Woche|Einheit, 4=Session, 5=Uebung, 6=Satz. */
function parseCompositeId_(id){
  const raw=String(id==null?'':id);
  const bad={valid:false,level:0,raw:raw};
  if(!raw)return bad;
  const parts=raw.split(ID_SCHEMA_V8.SEP);
  const plan=parts[0];
  if(!ID_SCHEMA_V8.PLAN_CODE.test(plan))return bad;           // R6: opaque/legacy
  const out={valid:true,level:1,raw:raw,plan:plan};
  if(parts.length===1)return out;
  if(ID_SCHEMA_V8.WEEK.test(parts[1])){out.week=Number(parts[1]);out.level=2;}
  else if(ID_SCHEMA_V8.UNIT.test(parts[1])){out.unit=parts[1];out.level=2;}
  else return bad;
  if(parts.length===2)return out;
  // Ab hier Session-Schema: <PLAN>_<woche>_<PLAN>_<einheit> [_<slug> [_<satz>]]
  if(parts.length<4||parts.length>6)return bad;
  if(parts[2]!==plan)return bad;                              // R3: Doppel-Plan-Check
  if(!ID_SCHEMA_V8.WEEK.test(parts[1])||!ID_SCHEMA_V8.UNIT.test(parts[3]))return bad; // R2
  out.unit=parts[3];out.level=4;
  if(parts.length===4)return out;
  if(!ID_SCHEMA_V8.SLUG.test(parts[4]))return bad;            // R1
  out.exercise=parts[4];out.level=5;
  if(parts.length===5)return out;
  if(!ID_SCHEMA_V8.SET.test(parts[5]))return bad;             // R5
  out.satz=Number(parts[5]);out.level=6;
  return out;
}

function isCompositeId_(id){return parseCompositeId_(id).valid;}

/** Overwrite-Primitive (V8.0): Sucht die Zeile mit idCol===id.
 *  - gefunden: Felder werden ueberschrieben, Rev = bisheriges Rev + 1, ID bleibt gleich.
 *  - nicht gefunden: Zeile wird neu mit Rev = 1 angehaengt.
 * Liefert {id, rev, created}. Idempotenz (identische Werte => kein Rev) prueft der Aufrufer. */
function upsertByIdRev_(ss,sheetName,idCol,id,fields){
  const sh=requireSheet_(ss,sheetName);
  idColumns_(sh,['Rev']);
  const h=headers_(sh),map=headerMap_(h);
  if(map[idCol]===undefined)throw new Error('Spalte '+idCol+' fehlt in '+sheetName);
  const n=sh.getLastRow();
  const rows=n>1?sh.getRange(2,1,n-1,h.length).getValues():[];
  const idx=rows.findIndex(function(r){return String(r[map[idCol]])===String(id);});
  if(idx<0){
    const obj={};obj[idCol]=String(id);obj.Rev=1;
    Object.keys(fields||{}).forEach(function(k){obj[k]=fields[k];});
    appendObjects_(ss,sheetName,[obj]);
    return {id:String(id),rev:1,created:true};
  }
  const row=rows[idx].slice();
  h.forEach(function(k,i){
    if(k===idCol)return;                                        // ID bleibt stabil
    if(k==='Rev'){row[i]=(Number(row[i])||0)+1;return;}         // Rev erhoeht sich
    if(fields&&Object.prototype.hasOwnProperty.call(fields,k)&&fields[k]!=null)row[i]=cell_(k,fields[k]);
  });
  sh.getRange(idx+2,1,1,h.length).setValues([row]);
  return {id:String(id),rev:(Number(rows[idx][map.Rev])||0)+1,created:false};
}

/** V8.0-ID Migration (Menü): stellt den Datenbestand auf das komposite ID-Schema um.
 *  - Sessions: Legacy-ID -> <PLAN>_<woche>_<PLAN>_<einheit>. Duplikate pro Slot (gleiche
 *    Woche+Einheit+Plan) werden fusioniert: Keeper = IN_BEARBEITUNG bzw. zuletzt aktualisiert,
 *    Rev = Anzahl fusionierter Zeilen, uebrige Zeilen werden geloescht.
 *  - Saetze: Record_ID -> <Session>_<UebungsSlug>_<SatzNr>, Session_ID wird mit umgehaengt.
 *    Kollidieren mehrere alte Saetze auf dieselbe Satz-ID, bleibt der neueste aktiv
 *    (Rev = Gruppenstaerke, Flag ERSETZT_V8_MIGRATION), die uebrigen werden geloescht.
 *  - Trainingsfeedback + Uebungsvideos: Session_ID wird mit umgehaengt.
 *  - Saetze ohne Session_ID (Legacy/Import) bleiben unveraendert (opaque).
 * Idempotent: Bereits migrierte IDs (Session level 4, Satz level 6) werden nicht erneut angefasst. */
function MIGRATE_IDS_V8(){
  requireMenuContext_();
  const ss=installedSpreadsheet_();
  return withLock_(function(){
    ensureSessionStructure_(ss);
    const report={sessions:{gelesen:0,umgestellt:0,fusioniert:0,uebersprungen:[]},saetze:{gelesen:0,umgestellt:0,fusioniert:0,orphan:0,uebersprungen:[]},feedback:0,videos:0};
    // --- 1) Sessions umstellen + Duplikate fusionieren ---
    const sh=requireSheet_(ss,'Trainingssessions');
    idColumns_(sh,['Rev']);
    let h=headers_(sh),map=headerMap_(h);
    let srows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,h.length).getValues():[];
    const sessionIdMap={},groups=new Map();
    srows.forEach(function(r,i){
      report.sessions.gelesen++;
      const old=String(r[map.Session_ID]||'');
      if(parseCompositeId_(old).level===4){sessionIdMap[old]=old;return;} // bereits migriert
      let nid;
      try{nid=sessionId_(planCodeOf_(ss,planNormalize_(r[map.Trainingsplan_ID])),Number(r[map.Woche]),String(r[map.Einheit]));}
      catch(e){report.sessions.uebersprungen.push({id:old,woche:r[map.Woche],einheit:r[map.Einheit],grund:String(e.message)});return;}
      sessionIdMap[old]=nid;
      if(!groups.has(nid))groups.set(nid,[]);
      groups.get(nid).push(i);
    });
    const sessionDirty=[],deleteSessionRows=[];
    groups.forEach(function(idxs,nid){
      if(idxs.length===1){
        const i=idxs[0];srows[i][map.Session_ID]=nid;srows[i][map.Rev]=1;sessionDirty.push(i);report.sessions.umgestellt++;
        return;
      }
      let keeper=idxs[0];
      idxs.forEach(function(i){if(String(srows[i][map.Status])==='IN_BEARBEITUNG'&&String(srows[keeper][map.Status])!=='IN_BEARBEITUNG')keeper=i;});
      idxs.forEach(function(i){if(i!==keeper)deleteSessionRows.push(i);});
      srows[keeper][map.Session_ID]=nid;srows[keeper][map.Rev]=idxs.length;
      sessionDirty.push(keeper);
      report.sessions.umgestellt++;report.sessions.fusioniert+=idxs.length-1;
    });
    writeChangedBlocks_(sh,2,srows,sessionDirty);
    for(let k=deleteSessionRows.length-1;k>=0;k--)sh.deleteRows(deleteSessionRows[k]+2,1);
    // --- 2) Saetze umstellen ---
    const zs=requireSheet_(ss,'Trainingssaetze');
    idColumns_(zs,['Rev','Request_ID']);
    h=headers_(zs);map=headerMap_(h);
    const zrows=zs.getLastRow()>1?zs.getRange(2,1,zs.getLastRow()-1,h.length).getValues():[];
    const setGroups=new Map();
    const setDirty=[];
    const knownSlots=new Set(Object.keys(sessionIdMap).map(function(k){return sessionIdMap[k];}));
    zrows.forEach(function(r,i){
      report.saetze.gelesen++;
      const oldRec=String(r[map.Record_ID]||''),oldSess=String(r[map.Session_ID]||'');
      if(!oldSess){report.saetze.orphan++;return;} // Legacy ohne Session bleibt opaque
      let nid=sessionIdMap[oldSess];
      if(!nid){
        // Fallback: Slot ueber eigene Woche/Einheit/Plan, falls dafuer eine Session existiert
        // (z. B. Saetze, deren TR719-Import-Session als Zeile nicht mehr existiert).
        try{
          const fb=sessionId_(planCodeOf_(ss,planNormalize_(r[map.Trainingsplan_ID])),Number(r[map.Woche]),String(r[map.Einheit]));
          if(knownSlots.has(fb))nid=fb;
        }catch(e){}
      }
      if(!nid){report.saetze.orphan++;return;}      // keine Session gefunden
      let newRec;
      try{newRec=satzIdForSession_(nid,String(r[map.Uebung]),Number(r[map.Satz_Nr]));}
      catch(e){report.saetze.uebersprungen.push({id:oldRec,grund:String(e.message)});return;}
      if(oldRec===newRec&&String(r[map.Session_ID])===nid){if(!(Number(r[map.Rev])>0)){r[map.Rev]=1;setDirty.push(i);}return;} // bereits migriert
      r[map.Session_ID]=nid;r[map.Record_ID]=newRec;r[map.Rev]=1;
      setDirty.push(i);report.saetze.umgestellt++;
      if(!setGroups.has(newRec))setGroups.set(newRec,[]);
      setGroups.get(newRec).push(i);
    });
    // Satz-Kollisionen (gleiche Satz-ID aus fusionierten Sessions/Duplikaten): neueste Zeile bleibt aktiv.
    const deleteSetRows=[];
    setGroups.forEach(function(idxs,newRec){
      if(idxs.length<2)return;
      let keeper=idxs[0];
      idxs.forEach(function(i){
        const a=v5Bool_(zrows[i][map.Aktiv]),b=v5Bool_(zrows[keeper][map.Aktiv]);
        if(a&&!b){keeper=i;return;}
        if(a===b){const da=new Date(zrows[i][map.Datum]).getTime(),db=new Date(zrows[keeper][map.Datum]).getTime();if(da>db)keeper=i;}
      });
      idxs.forEach(function(i){if(i!==keeper)deleteSetRows.push(i);});
      zrows[keeper][map.Rev]=idxs.length;
      zrows[keeper][map.Qualitaetsflags]=(String(zrows[keeper][map.Qualitaetsflags]||'')?String(zrows[keeper][map.Qualitaetsflags])+' | ':'')+'ERSETZT_V8_MIGRATION';
      if(setDirty.indexOf(keeper)<0)setDirty.push(keeper);
      report.saetze.fusioniert+=idxs.length-1;
    });
    writeChangedBlocks_(zs,2,zrows,setDirty);
    for(let k=deleteSetRows.length-1;k>=0;k--)zs.deleteRows(deleteSetRows[k]+2,1);
    // --- 3) Feedback + Videos: Session_ID umhaengen ---
    [['Trainingsfeedback','feedback'],['Uebungsvideos','videos']].forEach(function(pair){
      const name=pair[0],key=pair[1];
      const sheet=ss.getSheetByName(name);
      if(!sheet)return;
      const hh=headers_(sheet),mm=headerMap_(hh);
      if(mm.Session_ID===undefined)return;
      const rows=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,hh.length).getValues():[];
      const dirty=[];
      rows.forEach(function(r,i){
        const old=String(r[mm.Session_ID]||'');
        if(old&&sessionIdMap[old]&&sessionIdMap[old]!==old){r[mm.Session_ID]=sessionIdMap[old];dirty.push(i);report[key]++;}
      });
      writeChangedBlocks_(sheet,2,rows,dirty);
    });
    markReportsDirty_(true);
    syncFormUnitChoicesSafe_();
    logRuntime_('INFO','ID_MIGRATION_V8',report);
    Logger.log(JSON.stringify(report));
    return report;
  });
}

/** V8.3: Bereinigt den Legacy-Altbestand nach MIGRATE_IDS_V8. Deaktiviert alle aktiven
 *  Trainingssaetze, die noch keine komposite Session-/Satz-ID tragen (Orphan-Sets ohne
 *  Session_ID, TR719-/UUID-Record_IDs). Idempotent; Zeilen bleiben als Datensatz erhalten
 *  (Aktiv=false, Flag BEREINIGT_V83_LEGACY) und zaehlen nicht mehr in Historie/Volumen. */
function BEREINIGE_LEGACY_IDS_V83(){
  requireMenuContext_();
  const ss=installedSpreadsheet_();
  return withLock_(function(){
    const sh=requireSheet_(ss,'Trainingssaetze'),h=headers_(sh),map=headerMap_(h);
    const report={gelesen:0,bereinigt:0,bereitsInaktiv:0};
    if(sh.getLastRow()<2){logRuntime_('INFO','LEGACY_CLEANUP_V83',report);return report;}
    const rows=sh.getRange(2,1,sh.getLastRow()-1,h.length).getValues();
    const dirty=[];
    rows.forEach(function(r,i){
      report.gelesen++;
      if(!v5Bool_(r[map.Aktiv])){report.bereitsInaktiv++;return;}
      const sess=String(r[map.Session_ID]||'').trim(),rec=String(r[map.Record_ID]||'');
      if(isCompositeId_(sess)&&parseCompositeId_(sess).level===4&&parseCompositeId_(rec).level===6)return;
      r[map.Aktiv]=false;
      r[map.Qualitaetsflags]=(String(r[map.Qualitaetsflags]||'')?String(r[map.Qualitaetsflags])+' | ':'')+'BEREINIGT_V83_LEGACY';
      dirty.push(i);
      report.bereinigt++;
    });
    if(dirty.length){
      dirty.forEach(function(i){sh.getRange(i+2,1,1,h.length).setValues([rows[i]]);});
      markReportsDirty_(true);
    }
    logRuntime_('INFO','LEGACY_CLEANUP_V83',report);
    Logger.log(JSON.stringify(report));
    return report;
  });
}
