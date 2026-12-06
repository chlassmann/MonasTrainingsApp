// =================== TrainerBacksync.gs ===================

const TRAINER_BACKSYNC_V714 = Object.freeze({
  enabled: 'V714_TRAINER_BACKSYNC_ENABLED',
  dirtyWeeks: 'V714_TRAINER_DIRTY_WEEKS',
  lastResult: 'V714_TRAINER_BACKSYNC_LAST',
  handler: 'HANDLE_TRAINER_PLAN_EDIT_V714',
  auditSheet: 'Trainer_Plan_Aenderungen',
  maxWeeksPerRun: 30,
  auditHeaders: Object.freeze([
    'Zeitpunkt','Trainerdatei_ID','Trainerblatt','Woche','Einheit','Position',
    'Aktion','Plan_ID','Geänderte_Felder','Vorher','Nachher','Status','Hinweis','Trainingsplan_ID'
  ])
});

function trainerBacksyncTriggerSourceId_(trigger) {
  try { return typeof trigger.getTriggerSourceId === 'function' ? String(trigger.getTriggerSourceId() || '') : ''; }
  catch (error) { return ''; }
}

function trainerBacksyncTriggers_() {
  return ScriptApp.getProjectTriggers().filter(function(trigger) {
    return trigger.getHandlerFunction() === TRAINER_BACKSYNC_V714.handler;
  });
}

function trainerBacksyncRemoveTriggers_() {
  const triggers = trainerBacksyncTriggers_();
  triggers.forEach(function(trigger) { ScriptApp.deleteTrigger(trigger); });
  return triggers.length;
}

function trainerBacksyncEnsureTrigger_() {
  const props = PropertiesService.getScriptProperties();
  const targetId = trainerFileId_(props);
  if (!targetId) return { installed: false, reason: 'NOT_CONNECTED', count: 0 };

  const target = SpreadsheetApp.openById(targetId);
  const triggers = trainerBacksyncTriggers_();
  const matching = [];
  triggers.forEach(function(trigger) {
    const sourceId = trainerBacksyncTriggerSourceId_(trigger);
    if (!sourceId || sourceId === targetId) matching.push(trigger);
    else ScriptApp.deleteTrigger(trigger);
  });
  matching.slice(1).forEach(function(trigger) { ScriptApp.deleteTrigger(trigger); });
  if (!matching.length) {
    ScriptApp.newTrigger(TRAINER_BACKSYNC_V714.handler).forSpreadsheet(target).onEdit().create();
  }
  return { installed: true, targetId: targetId, count: 1 };
}

function trainerBacksyncClassifySheet_(target, sheet, ss) {
  return planClassifySheet_(target, ss || installedSpreadsheet_(), sheet);
}
function trainerBacksyncRangeTouchesPlanRow_(range) {
  const firstRow = range.getRow(), lastRow = range.getLastRow();
  return ORIGINAL_SYNC_V77.STARTS.some(function(start) {
    for (let position = 0; position < 13; position++) {
      const row = start + position * 2;
      if (row >= firstRow && row <= lastRow) return true;
    }
    return false;
  });
}

function trainerBacksyncWeeksFromEdit_(target, sheet, range, first) {
  if (first === null || first === undefined || !trainerBacksyncRangeTouchesPlanRow_(range)) return [];
  const firstCol = range.getColumn(), lastCol = range.getLastColumn();
  const weeks = [];
  const spans = [
    [0, 3],   // Muskelgruppe K:N
    [4, 11],  // Übung O:V
    [12, 13], // Sätze W:X
    [15, 18], // Wiederholungen Z:AC
    [19, 19], // RIR AD
    [21, 25], // Technik AF:AJ
    [26, 28]  // Notiz AK:AM
  ];
  for (let index = 0; index < 10; index++) {
    const baseCol = 11 + index * ORIGINAL_SYNC_V77.WEEK_STRIDE;
    const touches = spans.some(function(span) {
      const start = baseCol + span[0], end = baseCol + span[1];
      return start <= lastCol && end >= firstCol;
    });
    if (touches) weeks.push(first + index);
  }
  return weeks;
}

/** H7 (V7.20.1): Dirty-Wochen als {weeks, nonce}. Die Nonce aendert sich bei jedem
 * Schreibvorgang, sodass ein Vergleich vor dem Loeschen ein waehrend der Verarbeitung
 * erneut gemeldetes Signal erkennt. Das alte Array-Format wird weiter gelesen. */
function trainerBacksyncReadDirtyWeeks_(planId) {
  planId = planNormalize_(planId);
  const raw = PropertiesService.getScriptProperties().getProperty(planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks, planId));
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw), values = Array.isArray(parsed) ? parsed : (parsed && parsed.weeks);
    return Array.isArray(values) ? values.map(Number).filter(function(w) { return Number.isInteger(w) && w > 0; }) : [];
  } catch (error) { return []; }
}

function trainerBacksyncStoreDirtyWeeks_(weeks, planId) {
  planId = planNormalize_(planId);
  return withPropsLock_(function() {
    const merged = new Set(trainerBacksyncReadDirtyWeeks_(planId));
    (weeks || []).forEach(function(week) {
      week = Number(week);
      if (Number.isInteger(week) && week > 0) merged.add(week);
    });
    const sorted = [...merged].sort(function(a, b) { return a - b; });
    if (sorted.length) PropertiesService.getScriptProperties().setProperty(planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks, planId), JSON.stringify({ weeks: sorted, nonce: Utilities.getUuid() }));
    return sorted;
  });
}

function HANDLE_TRAINER_PLAN_EDIT_V714(e) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(TRAINER_BACKSYNC_V714.enabled) !== 'true') return;
  if (!e || !e.range || !e.source) return;
  const targetId = trainerFileId_(props);
  if (!targetId || String(e.source.getId()) !== String(targetId)) return;

  const target = e.source, sheet = e.range.getSheet();
  const cls = trainerBacksyncClassifySheet_(target, sheet);
  if (!cls) return;
  const planId = cls.planId;
  const weeks = trainerBacksyncWeeksFromEdit_(target, sheet, e.range, cls.first);
  const actualWeeks = trainerActualWeeksFromEdit_(target, sheet, e.range, cls.first);
  if (!weeks.length && !actualWeeks.length) return;
  if(weeks.length){
    const firstCol=e.range.getColumn(),lastCol=e.range.getLastColumn();
    const repWeeks=weeks.filter(function(week){
      const col=26+(week-cls.first)*ORIGINAL_SYNC_V77.WEEK_STRIDE;
      return firstCol<=col+3&&lastCol>=col;
    });
    repWeeks.forEach(function(week){repsTextRepairTrainerSheet_(target,sheet,week,week);});
    trainerBacksyncStoreDirtyWeeks_(weeks, planId);
  }
  if(actualWeeks.length)trainerActualStoreDirty_(actualWeeks, planId);
  props.deleteProperty(EVENT_SYNC_V713.retry);
  scheduleOneShotUpdate_();
}

function trainerBacksyncSheetForWeek_(target, week, planId) {
  planId = planNormalize_(planId);
  const first = 1 + Math.floor((Number(week) - 1) / 10) * 10;
  const planRow = planById_(installedSpreadsheet_(), planId);
  if (first === 1) return { sheet: planBaseSheet_(target, planRow), first: first };
  const found = planFindWeekSheet_(target, planRow, first);
  return { sheet: found ? found.sheet : null, first: first };
}

function trainerBacksyncTrim_(value) {
  return String(value == null ? '' : value).replace(/\u00a0/g, ' ').trim();
}

function trainerBacksyncNameKey_(value) {
  return trainerBacksyncTrim_(value).toLocaleLowerCase('de-DE').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ');
}

function trainerBacksyncReadWeek_(target, sourcePlanIn, week, planId) {
  planId = planNormalize_(planId);
  const sourcePlan = (sourcePlanIn || []).filter(function(p) { return planNormalize_(p.Trainingsplan_ID) === planId; });
  const info = trainerBacksyncSheetForWeek_(target, week, planId);
  if (!info.sheet) throw new Error('Trainerblatt für Woche ' + week + ' fehlt. Zuerst den Vorwärtsabgleich ausführen.');
  const off = (Number(week) - info.first) * ORIGINAL_SYNC_V77.WEEK_STRIDE;
  if (off < 0 || off > 9 * ORIGINAL_SYNC_V77.WEEK_STRIDE) throw new Error('Ungültiger Wochenoffset: ' + week);

  const slots = originalSyncUnitSlots_(sourcePlan, info.first, info.first + 9);
  const rowMin = ORIGINAL_SYNC_V77.STARTS[0];
  const rowMax = ORIGINAL_SYNC_V77.STARTS[ORIGINAL_SYNC_V77.STARTS.length - 1] + 24;
  const rowCount = rowMax - rowMin + 1;
  const startCol = 11 + off, width = 29;
  const range = info.sheet.getRange(rowMin, startCol, rowCount, width);
  const raw = range.getValues(), display = range.getDisplayValues();
  const records = [];

  function cell(row, absoluteCol, formatted) {
    const r = row - rowMin, c = absoluteCol - startCol;
    return formatted ? display[r][c] : raw[r][c];
  }

  ORIGINAL_SYNC_V77.STARTS.forEach(function(start, slotIndex) {
    const unit = String(slots[slotIndex] || 'ABCDEFG'[slotIndex]);
    for (let position = 1; position <= 13; position++) {
      const row = start + (position - 1) * 2;
      const exercise = trainerBacksyncTrim_(cell(row, 15 + off, true));
      const muscle = trainerBacksyncTrim_(cell(row, 11 + off, true));
      const setsRaw = cell(row, 23 + off, false);
      const repsRaw = cell(row, 26 + off, false);
      const repsDisplay = trainerBacksyncTrim_(cell(row, 26 + off, true));
      const rirRaw = cell(row, 30 + off, false);
      const technique = trainerBacksyncTrim_(cell(row, 32 + off, true));
      const note = trainerBacksyncTrim_(cell(row, 37 + off, true));
      const setsNumber = originalSyncNum_(setsRaw);
      let rir = originalSyncNum_(rirRaw);
      if (rir === null) rir = trainerBacksyncTrim_(cell(row, 30 + off, true));
      const reps = repsTextCanonical_(repsRaw || repsDisplay, target.getSpreadsheetTimeZone(), repsDisplay);
      records.push({
        sheetName: info.sheet.getName(), row: row, week: Number(week), unit: unit,
        position: position, muscle: muscle, exercise: exercise,
        sets: setsNumber, reps: trainerBacksyncTrim_(reps), rir: rir,
        technique: technique, note: note
      });
    }
  });
  return records;
}

function trainerBacksyncHasRecordedSets_(sets, planRow) {
  const stable = String(planRow.Planposition_ID || '');
  return sets.some(function(set) {
    if (Number(set.Woche) !== Number(planRow.Woche) || !originalSyncActive_(set.Aktiv)) return false;
    if (stable && String(set.Planposition_ID || '') === stable) return true;
    return Number(set.Position) === Number(planRow.Position) && String(set.Uebung_ID || '') === String(planRow.Uebung_ID || '');
  });
}

function trainerBacksyncComparable_(row) {
  return {
    Woche: Number(row.Woche), Einheit: String(row.Einheit || ''), Position: Number(row.Position),
    Muskelgruppe: trainerBacksyncTrim_(row.Muskelgruppe), Uebung: trainerBacksyncTrim_(row.Uebung),
    Saetze_SOLL: originalSyncNum_(row.Saetze_SOLL), Wdh_SOLL: trainerBacksyncTrim_(repsTarget_(row.Wdh_SOLL)),
    RIR_SOLL: row.RIR_SOLL == null ? '' : row.RIR_SOLL,
    Technik: trainerBacksyncTrim_(row.Technik), Plan_Notiz: trainerBacksyncTrim_(row.Plan_Notiz),
    Aktiv: originalSyncActive_(row.Aktiv)
  };
}

function trainerBacksyncDiffFields_(before, after) {
  return Object.keys(after).filter(function(key) {
    return JSON.stringify(before[key]) !== JSON.stringify(after[key]);
  });
}

/** Pure merge routine, also used by the local regression tests. */
function trainerBacksyncMergeWeek_(planRows, setRows, records, week, uuidFactory, planId) {
  planId = planNormalize_(planId || PLAN_RAUM_V729.MAIN);
  uuidFactory = uuidFactory || function(prefix) { return prefix + Utilities.getUuid(); };
  const output = planRows.map(function(row) { return Object.assign({}, row); });
  const changes = [], warnings = [], additions = [];
  const weekRows = output.filter(function(row) { return Number(row.Woche) === Number(week); });
  const units = [...new Set(records.map(function(record) { return String(record.unit); }))];

  units.forEach(function(unit) {
    const source = weekRows.filter(function(row) { return String(row.Einheit) === unit; });
    const targets = records.filter(function(record) { return String(record.unit) === unit; });
    const nonblank = targets.filter(function(record) { return !!record.exercise; }).sort(function(a, b) { return a.position - b.position; });
    const matched = new Set();

    nonblank.forEach(function(record) {
      const validSets = Number.isInteger(Number(record.sets)) && Number(record.sets) >= 1 && Number(record.sets) <= 20;
      if (!validSets || !record.reps) {
        warnings.push('W' + week + ' ' + unit + ' Position ' + record.position + ': Übung nicht übernommen; Sätze oder Wiederholungsziel fehlen.');
        return;
      }
      const exact = source.find(function(row) { return Number(row.Position) === Number(record.position) && !matched.has(String(row.Plan_ID)); });
      let match = null, action = 'UPDATED';
      if (exact && trainerBacksyncNameKey_(exact.Uebung) === trainerBacksyncNameKey_(record.exercise)) {
        match = exact;
      } else {
        const sameName = source.filter(function(row) {
          return !matched.has(String(row.Plan_ID)) && trainerBacksyncNameKey_(row.Uebung) === trainerBacksyncNameKey_(record.exercise);
        });
        if (sameName.length === 1) { match = sameName[0]; action = 'MOVED'; }
        else if (exact) { match = exact; action = 'REPLACED'; }
      }

      if (!match) {
        const added = {
          Plan_ID: uuidFactory('P-'), Woche: Number(week), Einheit: unit,
          Wochentag: '', Einheitsname: unit, Uebung_ID: uuidFactory('E-'), Position: Number(record.position),
          Muskelgruppe: record.muscle, Uebung: record.exercise, Saetze_SOLL: Number(record.sets),
          Wdh_SOLL: record.reps, Gewicht_SOLL_kg: '', RIR_SOLL: record.rir,
          Technik: record.technique, Plan_Notiz: record.note, Aktiv: true,
          Qualitaetsflags: '', Planposition_ID: uuidFactory('PP-'), Trainingsplan_ID: planId
        };
        output.push(added);weekRows.push(added);source.push(added);additions.push(added);matched.add(String(added.Plan_ID));
        changes.push({ action: 'ADDED', planId: added.Plan_ID, before: null, after: trainerBacksyncComparable_(added), fields: Object.keys(trainerBacksyncComparable_(added)), record: record });
        return;
      }

      matched.add(String(match.Plan_ID));
      const before = trainerBacksyncComparable_(match);
      const exerciseChanged = trainerBacksyncNameKey_(match.Uebung) !== trainerBacksyncNameKey_(record.exercise);
      const after = Object.assign({}, match, {
        Position: Number(record.position), Muskelgruppe: record.muscle||match.Muskelgruppe, Uebung: record.exercise,
        Saetze_SOLL: Number(record.sets), Wdh_SOLL: record.reps,
        RIR_SOLL: record.rir!==''&&record.rir!==null&&record.rir!==undefined?record.rir:match.RIR_SOLL,
        Technik: record.technique||match.Technik, Plan_Notiz: record.note||match.Plan_Notiz, Aktiv: true
      });
      if (exerciseChanged) {
        after.Uebung_ID = uuidFactory('E-');
        after.Planposition_ID = uuidFactory('PP-');
      }
      const comparableAfter = trainerBacksyncComparable_(after);
      const fields = trainerBacksyncDiffFields_(before, comparableAfter);
      if (!fields.length) return;
      if (trainerBacksyncHasRecordedSets_(setRows, match)) {
        warnings.push('W' + week + ' ' + unit + ' Position ' + match.Position + ': Änderung blockiert, da bereits Trainingssätze vorhanden sind. Bitte eine spätere Woche ändern.');
        changes.push({ action: 'BLOCKED', planId: match.Plan_ID, before: before, after: comparableAfter, fields: fields, record: record, status: 'BLOCKED_RECORDED_SETS' });
        return;
      }
      Object.keys(after).forEach(function(key) { match[key] = after[key]; });
      changes.push({ action: action, planId: match.Plan_ID, before: before, after: comparableAfter, fields: fields, record: record });
    });
    // Blank cells are NEVER interpreted as an instruction to deactivate a plan.
  });
  return { rows: output, additions: additions, changes: changes, warnings: warnings };
}

function trainerBacksyncAuditSheet_(ss) {
  let sheet = ss.getSheetByName(TRAINER_BACKSYNC_V714.auditSheet);
  if (!sheet) {
    sheet = ss.insertSheet(TRAINER_BACKSYNC_V714.auditSheet);
    sheet.getRange(1, 1, 1, TRAINER_BACKSYNC_V714.auditHeaders.length).setValues([TRAINER_BACKSYNC_V714.auditHeaders]);
    sheet.getRange(1, 1, 1, TRAINER_BACKSYNC_V714.auditHeaders.length).setBackground('#17365d').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.hideSheet();
  }
  idColumns_(sheet,TRAINER_BACKSYNC_V714.auditHeaders);
  return sheet;
}

function trainerBacksyncWriteAudit_(ss, targetId, changes, planId) {
  if (!changes.length) return;
  const sheet = trainerBacksyncAuditSheet_(ss);
  const rows = changes.map(function(change) {
    const record = change.record || {};
    return [new Date(), targetId, record.sheetName || '', Number(record.week || 0), String(record.unit || ''), Number(record.position || 0),
      change.action, String(change.planId || ''), (change.fields || []).join(', '),
      change.before ? JSON.stringify(change.before) : '', change.after ? JSON.stringify(change.after) : '',
      change.status || 'APPLIED', change.status === 'BLOCKED_RECORDED_SETS' ? 'Historische bzw. bereits erfasste Sätze schützen die Planposition.' : '',
      planNormalize_(planId)];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, TRAINER_BACKSYNC_V714.auditHeaders.length).setValues(rows);
  sheet.getRange(2, 1, Math.max(1, sheet.getLastRow() - 1), 1).setNumberFormat('dd.MM.yyyy HH:mm:ss');
}

/** Pure two-way conflict predicate. */
function trainerBacksyncConcurrentEdit_(oldSource,oldTrainer,nowSource,nowTrainer){
  return !!oldSource&&!!oldTrainer&&oldSource!==nowSource&&oldTrainer!==nowTrainer;
}

function trainerBacksyncExecute_(weeks, automatic, planId) {
  planId = planNormalize_(planId);
  const props = PropertiesService.getScriptProperties();
  const targetId = trainerFileId_(props);
  if (!targetId) throw new Error('Trainerdatei noch nicht verbunden.');
  const uniqueWeeks = [...new Set((weeks || []).map(Number).filter(function(week) { return Number.isInteger(week) && week > 0; }))].sort(function(a, b) { return a - b; });
  if (!uniqueWeeks.length) return { status: 'SKIPPED', reason: 'NO_WEEKS' };
  if (uniqueWeeks.length > TRAINER_BACKSYNC_V714.maxWeeksPerRun) throw new Error('Zu viele Wochen in einem Rücksynchronisierungslauf: ' + uniqueWeeks.length);

  const lease=acquireMaintenanceLease_(planIsMain_(planId)?'REVERSE_SYNC':'REVERSE_SYNC__'+planId);
  if(!lease)throw new Error('Rücksynchronisierung wird verschoben — '+maintenanceLeaseInfoText_()+'.');
  try {
    const source = installedSpreadsheet_(), target = SpreadsheetApp.openById(targetId);
    originalSyncValidateTarget_(target);
    const planSheet = requireSheet_(source, 'Trainingsplan_Coach');
    const planRowsAll = originalSyncIndex_(planSheet);
    const setRowsAll = originalSyncIndex_(requireSheet_(source, 'Trainingssaetze'));
    const planRows = planRowsAll.filter(function(row){return planNormalize_(row.Trainingsplan_ID)===planId;});
    const setRows = setRowsAll.filter(function(row){return planNormalize_(row.Trainingsplan_ID)===planId;});
    let current = planRows.map(function(row) { return Object.assign({}, row); });
    const allChanges = [], allWarnings = [], healedWeeks = [];

    uniqueWeeks.forEach(function(week) {
      if(week>10&&props.getProperty(originalSyncReadyKey_(week,planId))!=='true'){
        // V8.3 Self-Healing: fehlenden Ready-Marker automatisch nachholen, wenn der
        // Trainerplan zur App passt; nur bei echter Abweichung weiter sperren.
        const healed=originalSyncEnsureReadyMarkers_(target,current,setRows,[week],planId)[0];
        if(healed&&healed.healed){
          healedWeeks.push(week);
          allWarnings.push('W'+week+': Sicherheitsreferenz automatisch wiederhergestellt (Vorwärtsabgleich/Planprüfung nachgeholt).');
        }
        if(!healed||!healed.ready){
          throw new Error('W'+week+': Vorwärtsabgleich und Planprüfung fehlen. Rücksynchronisierung aus Sicherheitsgründen gesperrt.');
        }
      }
      const records = trainerBacksyncReadWeek_(target, current, week, planId);
      if(week>10){
        const oldSource=props.getProperty(originalSyncSourceKey_(week,planId));
        const oldTrainer=props.getProperty(originalSyncTrainerKey_(week,planId));
        const nowSource=originalSyncPlanHash_(current,week);
        const nowTrainer=originalSyncTrainerHash_(records);
        if(!oldSource||!oldTrainer){
          throw new Error('W'+week+': Sicherheitsreferenz fehlt. Zuerst Vorwärtsabgleich/Planprüfung ausführen.');
        }
        if(trainerBacksyncConcurrentEdit_(oldSource,oldTrainer,nowSource,nowTrainer)){
          const message='W'+week+': Trainer und App haben denselben Wochenplan unabhängig geändert. Keine Seite wurde überschrieben; Änderungen manuell abgleichen.';
          props.setProperty(originalSyncConflictKey_(week,planId),message);
          throw new Error(message);
        }
      }
      const result = trainerBacksyncMergeWeek_(current, setRows, records, week, null, planId);
      current = result.rows;
      allChanges.push.apply(allChanges, result.changes);
      allWarnings.push.apply(allWarnings, result.warnings);
    });

    withLock_(function(){
      const live=originalSyncIndex_(planSheet).filter(function(row){return planNormalize_(row.Trainingsplan_ID)===planId;});
      uniqueWeeks.forEach(function(week){
        if(originalSyncPlanHash_(live,week)!==originalSyncPlanHash_(planRows,week)){
          const message='W'+week+': Trainingsplan wurde während der Rücksynchronisierung geändert. Keine automatische Überschreibung.';
          props.setProperty(originalSyncConflictKey_(week,planId),message);
          throw new Error(message);
        }
      });
      repsTextEnsureSourceOnce_(source);
      const headers = headers_(planSheet), map = headerMap_(headers);
      const existingCount = planSheet.getLastRow() > 1 ? planSheet.getLastRow() - 1 : 0;
      const existingById = new Map();
      current.forEach(function(row) { if (row.Plan_ID) existingById.set(String(row.Plan_ID), row); });
      const originalRows = existingCount ? planSheet.getRange(2, 1, existingCount, headers.length).getValues() : [];
      const changedIds = new Set(allChanges.filter(function(change) { return change.action !== 'ADDED' && change.action !== 'BLOCKED'; }).map(function(change) { return String(change.planId); }));
      originalRows.forEach(function(row, index) {
        const id = String(row[map.Plan_ID] || '');
        if (!changedIds.has(id)) return;
        const object = existingById.get(id); if (!object) return;
        // H4: Trainerzellen koennen Formelzeichen enthalten, vor dem Schreiben bereinigen.
        const values = headers.map(function(header) { return cell_(header, object[header] == null ? '' : object[header]); });
        planSheet.getRange(index + 2, 1, 1, headers.length).setValues([values]);
      });
      const addedRows = allChanges.filter(function(change) { return change.action === 'ADDED'; }).map(function(change) { return existingById.get(String(change.planId)); }).filter(Boolean);
      if (addedRows.length) appendObjects_(source, 'Trainingsplan_Coach', addedRows);
    });

    trainerBacksyncWriteAudit_(source, targetId, allChanges, planId);
    uniqueWeeks.forEach(function(week){
      const blocked=allChanges.some(function(change){return change.action==='BLOCKED'&&Number(change.record&&change.record.week)===week;});
      if(blocked){
        props.setProperty(originalSyncConflictKey_(week,planId),'Traineränderung betrifft bereits trainierte Planposition; bitte im Audit prüfen.');
        return;
      }
      if(week<=10||props.getProperty(originalSyncReadyKey_(week,planId))==='true'){
        const records=trainerBacksyncReadWeek_(target,current,week,planId);
        props.setProperty(originalSyncSourceKey_(week,planId),originalSyncPlanHash_(current,week));
        props.setProperty(originalSyncTrainerKey_(week,planId),originalSyncTrainerHash_(records));
        props.deleteProperty(originalSyncConflictKey_(week,planId));
      }
    });
    const applied = allChanges.filter(function(change) { return change.action !== 'BLOCKED'; }).length;
    if (applied) markReportsDirty_(true);
    const result = { date: new Date().toISOString(), mode: automatic ? 'event' : 'manual', planId: planId, weeks: uniqueWeeks, applied: applied,
      blocked: allChanges.filter(function(change) { return change.action === 'BLOCKED'; }).length,
      added: allChanges.filter(function(change) { return change.action === 'ADDED'; }).length,
      deactivated: allChanges.filter(function(change) { return change.action === 'DEACTIVATED'; }).length,
      healedWeeks: healedWeeks,
      warnings: allWarnings.slice(0, 50), warningCount: allWarnings.length };
    props.setProperty(planScopedKey_(TRAINER_BACKSYNC_V714.lastResult, planId), JSON.stringify(result));
    return result;
  } finally { releaseMaintenanceLease_(lease); }
}

function trainerBacksyncParseWeeks_(text) {
  const raw = String(text || '').trim();
  if (!raw) return [];
  const match = raw.match(/^(\d+)\s*(?:-|bis)\s*(\d+)$/i);
  if (match) {
    const first = Number(match[1]), last = Number(match[2]);
    if (!Number.isInteger(first) || !Number.isInteger(last) || first < 1 || last < first || last - first + 1 > TRAINER_BACKSYNC_V714.maxWeeksPerRun) throw new Error('Ungültiger Wochenbereich.');
    const values = []; for (let week = first; week <= last; week++) values.push(week); return values;
  }
  const values = raw.split(/[;,\s]+/).map(Number).filter(function(week) { return Number.isInteger(week) && week > 0; });
  return [...new Set(values)].sort(function(a, b) { return a - b; });
}

function TRAINER_PLAN_BACKSYNC_NOW_V714() {
  const ss=installedSpreadsheet_(),ui=SpreadsheetApp.getUi();
  const planList=plans_(ss);
  let planId=PLAN_RAUM_V729.MAIN,planCode=null;
  if(planList.length>1){
    // V7.29.21: Planauswahl als Dropdown-Dialog statt Freitext (BacksyncDialog.html)
    const html=HtmlService.createHtmlOutputFromFile('BacksyncDialog').setWidth(460).setHeight(300);
    ui.showModalDialog(html,'Trainer-Änderungen übernehmen');
    return {status:'DIALOG_OPEN'};
  }
  const dirtyKey=planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks,planId);
  const dirty = trainerBacksyncReadDirtyWeeks_(planId);
  let weeks = dirty;
  if (!weeks.length) {
    const answer = ui.prompt('Trainer-Änderungen übernehmen', 'Woche oder Bereich eingeben, z. B. 11 oder 11-12. Dieser Menüpunkt liest nur Planfelder. Für Trainingssätze den Menüpunkt „Trainings-Istwerte einlesen" verwenden.', ui.ButtonSet.OK_CANCEL);
    if (answer.getSelectedButton() !== ui.Button.OK) return { status: 'CANCELLED' };
    weeks = trainerBacksyncParseWeeks_(answer.getResponseText());
  }
  if (!weeks.length) throw new Error('Keine gültige Woche angegeben.');
  const marker = PropertiesService.getScriptProperties().getProperty(dirtyKey);
  const result = trainerBacksyncExecute_(weeks, false, planId);
  if (marker && PropertiesService.getScriptProperties().getProperty(dirtyKey) === marker) PropertiesService.getScriptProperties().deleteProperty(dirtyKey);
  if (result.applied) scheduleOneShotUpdate_();
  Logger.log(JSON.stringify(result));
  return result;
}

/** V7.29.21: Wird vom BacksyncDialog.html (Dropdown) aufgerufen. Liefert eine Klartext-Meldung fürs Dialogfenster. */
function TRAINER_BACKSYNC_DIALOG_RUN(planCode, weeksText) {
  const ss=installedSpreadsheet_(), planList=plans_(ss);
  let planId=PLAN_RAUM_V729.MAIN;
  if(planList.length>1){
    const hit=planList.find(function(p){return String(p.Code||'').toUpperCase()===String(planCode||'').toUpperCase();});
    if(!hit)throw new Error('Kein Trainingsplan mit Kurzcode '+planCode);
    planId=planNormalize_(hit.Trainingsplan_ID);
  }
  let weeks=trainerBacksyncParseWeeks_(weeksText);
  if(!weeks.length)weeks=trainerBacksyncReadDirtyWeeks_(planId);
  if(!weeks.length)throw new Error('Keine gültige Woche angegeben (z. B. 3 oder 3-10). Leer lassen nur mit ausstehenden Wochen.');
  const dirtyKey=planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks,planId);
  const marker=PropertiesService.getScriptProperties().getProperty(dirtyKey);
  const result=trainerBacksyncExecute_(weeks,false,planId);
  if(marker&&PropertiesService.getScriptProperties().getProperty(dirtyKey)===marker)PropertiesService.getScriptProperties().deleteProperty(dirtyKey);
  if(result.applied)scheduleOneShotUpdate_();
  Logger.log(JSON.stringify(result));
  const msg='Plan '+(planCode||'MAIN')+' · Wochen '+weeks.join(', ')+' eingelesen — applied='+!!result.applied+(result.message?' · '+result.message:'');
  return msg;
}

function ENABLE_TRAINER_BACKSYNC_V714() {
  requireMenuContext_();
  const props = PropertiesService.getScriptProperties();
  props.setProperty(TRAINER_BACKSYNC_V714.enabled, 'true');
  if (props.getProperty(EVENT_SYNC_V713.enabled) !== 'true') props.setProperty(EVENT_SYNC_V713.enabled, 'true');
  const trigger = trainerBacksyncEnsureTrigger_();
  const result = { status: 'ACTIVATED', trigger: trigger, rule: 'Änderungen gelten für die im Trainerblatt bearbeitete Woche. Bereits trainierte Planpositionen werden nicht überschrieben.' };
  Logger.log(JSON.stringify(result)); return result;
}

function CHECK_TRAINER_BACKSYNC_V714() {
  const props = PropertiesService.getScriptProperties(),ss=installedSpreadsheet_();
  const perPlan=plans_(ss).map(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    return {planId:planId,code:String(planRow.Code||planId),pendingWeeks:trainerBacksyncReadDirtyWeeks_(planId),
      lastResult:props.getProperty(planScopedKey_(TRAINER_BACKSYNC_V714.lastResult,planId))||''};
  });
  const main=perPlan.filter(function(p){return p.planId===PLAN_RAUM_V729.MAIN;})[0]||{};
  const result = {
    enabled: props.getProperty(TRAINER_BACKSYNC_V714.enabled) === 'true',
    targetId: trainerFileId_(props) || '',
    editTriggers: trainerBacksyncTriggers_().length,
    pendingWeeks: main.pendingWeeks||[],
    lastResult: main.lastResult||'',
    perPlan: perPlan
  };
  Logger.log(JSON.stringify(result)); return result;
}

/** V8.3: Konsolidierter Sync-Lauf in abhängigkeitskorrekter Reihenfolge:
 *  1) Ready-Marker Self-Healing, 2) Trainer-Planänderungen einlesen,
 *  3) Trainer-Istwerte einlesen, 4) Vorwärtsabgleich (App -> Trainerdatei),
 *  5) Berichte aktualisieren. Löst die bisherigen manuellen Einzelschritte
 *  (z. B. W15-Sperre durch fehlende Ready-Marker) automatisch auf. */
function SYNC_ALL_NOW_V82(){
  requireMenuContext_();
  const ss=installedSpreadsheet_(),p=PropertiesService.getScriptProperties(),ui=SpreadsheetApp.getUi();
  if(!trainerFileId_(p))throw new Error('Zuerst Trainerdatei verbinden (Trainer-Sync > Trainerdatei verbinden).');
  const target=SpreadsheetApp.openById(trainerFileId_(p));
  const out={at:new Date().toISOString(),heal:{},trainerPlan:{},trainerActual:{},forward:null,reports:null,errors:[]};
  plans_(ss).forEach(function(planRow){
    const planId=planNormalize_(planRow.Trainingsplan_ID);
    const planRows=originalSyncIndex_(requireSheet_(ss,'Trainingsplan_Coach')).filter(function(r){return planNormalize_(r.Trainingsplan_ID)===planId;});
    const setRows=originalSyncIndex_(requireSheet_(ss,'Trainingssaetze')).filter(function(r){return planNormalize_(r.Trainingsplan_ID)===planId;});
    const weeks=[...new Set(planRows.map(function(r){return Number(r.Woche);}).filter(function(w){return Number.isInteger(w)&&w>10;}))];
    if(weeks.length)out.heal[planId]=originalSyncEnsureReadyMarkers_(target,planRows,setRows,weeks,planId);
    const dirty=trainerBacksyncReadDirtyWeeks_(planId);
    if(dirty.length){
      const dirtyKey=planScopedKey_(TRAINER_BACKSYNC_V714.dirtyWeeks,planId),mark=p.getProperty(dirtyKey);
      try{
        const r=trainerBacksyncExecute_(dirty,false,planId);
        if(mark&&p.getProperty(dirtyKey)===mark)p.deleteProperty(dirtyKey);
        if(r&&r.applied)scheduleOneShotUpdate_();
        out.trainerPlan[planId]=r;
      }catch(error){out.trainerPlan[planId]={error:String(error&&error.message||error)};out.errors.push('Trainer-Änderungen '+planId+': '+out.trainerPlan[planId].error);}
    }
    const actualDirty=trainerActualReadDirty_(planId);
    if(actualDirty.length){
      const actualKey=planScopedKey_(TRAINER_ACTUAL_V719.dirty,planId),mark=p.getProperty(actualKey);
      try{
        const r=trainerActualApply_(actualDirty,false,false,planId);
        if(mark&&p.getProperty(actualKey)===mark)p.deleteProperty(actualKey);
        out.trainerActual[planId]=r;
      }catch(error){out.trainerActual[planId]={error:String(error&&error.message||error)};out.errors.push('Trainer-Istwerte '+planId+': '+out.trainerActual[planId].error);}
    }
  });
  try{
    const r=originalSyncExecute_(false,false);
    out.forward=(r&&typeof r.ok==='boolean')?{ok:r.ok,message:r.message,blockedWeeks:(r.details&&r.details.blockedWeeks)||[],warningCount:(r.details&&r.details.warningCount)||0}:r;
    if(r&&r.ok===false)out.errors.push('Vorwärtsabgleich: '+String(r.message||'teilweise gesperrt'));
  }catch(error){out.forward={error:String(error&&error.message||error)};out.errors.push('Vorwärtsabgleich: '+out.forward.error);}
  try{out.reports=PROCESS_PENDING_REPORTS_V54();}catch(error){out.reports={error:String(error&&error.message||error)};out.errors.push('Berichte: '+out.reports.error);}
  Logger.log(JSON.stringify(out));
  const healedCount=Object.keys(out.heal).reduce(function(n,k){return n+out.heal[k].filter(function(x){return x.healed;}).length;},0);
  const appliedCount=Object.keys(out.trainerPlan).reduce(function(n,k){const r=out.trainerPlan[k];return n+((r&&r.applied)||0);},0);
  const msg=['Self-Healing: '+healedCount+' Woche(n) automatisch geprüft/wiederhergestellt.',
    'Trainer-Änderungen übernommen: '+appliedCount+' Änderung(en).',
    'Vorwärtsabgleich (Plan an Trainerdatei): '+(out.forward&&out.forward.ok===false?'TEILWEISE GESPERRT':(out.forward&&out.forward.error?'FEHLER':'OK')),
    'Berichte: '+(out.reports&&out.reports.status||'-')].concat(out.errors.length?['Fehler: '+out.errors.join(' | ')]:[]).join('\n');
  ui.alert('Synchronisation abgeschlossen',msg,ui.ButtonSet.OK);
  return out;
}
