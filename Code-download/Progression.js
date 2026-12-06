/**
 * Trainingsapp V7.26.0 - reines Progression-Repair, KEIN Session-Cleanup.
 *
 * Ziel:
 * - Ermittelt die freigegebene Woche ausschließlich progressionsbasiert.
 * - Liest Plan, Sätze und Sessions einmal über readSnapshot_().
 * - Löscht/ändert KEINE Trainingssessions, Trainingssätze oder Videos.
 * - Dry Run ist rein lesend, abgesehen vom Audit-Sheet.
 * - Optionaler Execute-Schritt ändert ausschließlich Aktive_Woche_Override.
 *
 * Voraussetzung: bestehende Trainingsapp-Funktionen
 * installedSpreadsheet_, readSnapshot_, v5Bool_, samePlanPosition_,
 * getConfig_, setConfig_ (nur Execute), markReportsDirty_ (optional).
 */

/**
 * V7.29.21: Eine Woche ist vollständig, wenn:
 * 1. aktive Planzeilen vorhanden sind,
 * 2. keine "lebende" Session der Woche IN_BEARBEITUNG ist,
 * 3. jede Einheit der Woche mindestens eine ABGESCHLOSSEN-Session hat.
 * Die Satzvollstaendigkeit (1..Saetze_SOLL) wird bewusst NICHT mehr geprueft:
 * Massgeblich ist der Session-Status, nicht die Satzanzahl.
 *
 * V8.2d: "Lebendig" ist eine IN_BEARBEITUNG-Session nur, wenn sie in der App geoeffnet wurde
 * (noch keine aktiven Saetze) oder mindestens einen aktiven App-Satz hat (Quelle != TRAINER_V719).
 * Rein per Trainer-Istwert-Import erzeugte Sessions (alle aktiven Saetze Quelle = TRAINER_V719)
 * sind historische Datensaetze und duerfen die Progression nicht dauerhaft sperren. Eine Einheit
 * mit solchen importierten Istwerten gilt als erledigt — sonst bliebe eine Woche, in der nur der
 * Trainer Istwerte erfasst hat, fuer immer gesperrt.
 *
 * V8.3: Die Wochen 1-6 des Hauptplans (MAIN) werden in der Progression vollstaendig ignoriert.
 * Diese Wochen wurden nur im Trainersheet erfasst und haben in der App keine Sessions -
 * sie duerfen die Freigabe nicht dauerhaft auf Woche 1 sperren. Gilt ausschliesslich fuer
 * MAIN; alle anderen Plaene werden unveraendert behandelt.
 */
const PROGRESSION_V83 = Object.freeze({ mainIgnoredWeeks: 6 });

function progressionWeekComplete_(week, snap, planId) {
  week = Number(week);
  planId = planNormalize_(planId);
  if (!Number.isInteger(week) || week < 1) return false;
  if (planIsMain_(planId) && week <= PROGRESSION_V83.mainIgnoredWeeks) return true;

  const plans = (snap.plan || []).filter(function(p) {
    return Number(p.Woche) === week && v5Bool_(p.Aktiv) && planNormalize_(p.Trainingsplan_ID) === planId;
  });
  if (!plans.length) return false;

  const sessions = snap.sessions || [];
  const sets = snap.sets || [];
  const allSetsOf_ = function(sessionId) {
    return sets.filter(function(x) { return String(x.Session_ID || '') === String(sessionId || ''); });
  };
  const activeSetsOf_ = function(sessionId) {
    return allSetsOf_(sessionId).filter(function(x) { return v5Bool_(x.Aktiv); });
  };
  // Import-only: Session hat mindestens einen Satz und ausschliesslich TRAINER_V719-Saetze
  // (aktiv oder deaktiviert) — also nie in der App geoeffnet/bearbeitet worden.
  const isImportOnlySession_ = function(s) {
    const all = allSetsOf_(s.Session_ID);
    return all.length > 0 && all.every(function(x) { return String(x.Quelle || '') === TRAINER_ACTUAL_V719.source; });
  };
  const hasOpenSession = sessions.some(function(s) {
    if (planNormalize_(s.Trainingsplan_ID) !== planId || Number(s.Woche) !== week ||
      String(s.Status || '') !== 'IN_BEARBEITUNG') return false;
    return !isImportOnlySession_(s);
  });
  if (hasOpenSession) return false;

  // V7.29.21: Session-Status ist massgeblich — jede Einheit der Woche braucht eine ABGESCHLOSSEN-Session.
  // V8.2d: Einheit mit rein importierten Trainer-Istwerten (IN_BEARBEITUNG + aktive TRAINER_V719-Saetze)
  // gilt ebenfalls als erledigt.
  const units = [...new Set(plans.map(function(p) { return String(p.Einheit); }))];
  return units.every(function(u) {
    return sessions.some(function(s) {
      if (planNormalize_(s.Trainingsplan_ID) !== planId || Number(s.Woche) !== week || String(s.Einheit) !== u) return false;
      const status = String(s.Status || '');
      if (status === 'ABGESCHLOSSEN') return true;
      if (status === 'IN_BEARBEITUNG') {
        const own = activeSetsOf_(s.Session_ID);
        return isImportOnlySession_(s) && own.length > 0;
      }
      return false;
    });
  });
}

/** Ermittelt lückenlos die erste noch nicht abgeschlossene Woche. */
function progressionAccess_(ss, snap, planId) {
  snap = snap || readSnapshot_(ss);
  planId = planNormalize_(planId);

  const weeks = [...new Set(
    (snap.plan || [])
      .filter(function(p) { return v5Bool_(p.Aktiv) && planNormalize_(p.Trainingsplan_ID) === planId; })
      .map(function(p) { return Number(p.Woche); })
      .filter(function(w) { return Number.isInteger(w) && w > 0; })
  )].sort(function(a, b) { return a - b; });

  if (!weeks.length) {
    return { unlockedWeek: 1, maxDefinedWeek: 0, completedWeeks: [], stoppedAt: 1 };
  }

  // Fachlicher Start ist Woche 1. Eine fehlende Woche 1 darf nicht übersprungen werden.
  let unlocked = 1;
  const completed = [];

  while (weeks.indexOf(unlocked) >= 0 && progressionWeekComplete_(unlocked, snap, planId)) {
    completed.push(unlocked);
    unlocked++;
  }

  return {
    unlockedWeek: unlocked,
    maxDefinedWeek: weeks[weeks.length - 1],
    completedWeeks: completed,
    stoppedAt: unlocked
  };
}



/** Rein lesende Analyse der korrekten Progression. */


/**
 * Optionaler Repair: setzt NUR Aktive_Woche_Override auf die berechnete Woche.
 * Keine Session-, Satz-, Plan- oder Videozeile wird geändert oder gelöscht.
 */
