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
 * 2. keine Session der Woche IN_BEARBEITUNG ist,
 * 3. jede Einheit der Woche mindestens eine ABGESCHLOSSEN-Session hat.
 * Die Satzvollstaendigkeit (1..Saetze_SOLL) wird bewusst NICHT mehr geprueft:
 * Massgeblich ist der Session-Status, nicht die Satzanzahl.
 */
function progressionWeekComplete_(week, snap, planId) {
  week = Number(week);
  planId = planNormalize_(planId);
  if (!Number.isInteger(week) || week < 1) return false;

  const plans = (snap.plan || []).filter(function(p) {
    return Number(p.Woche) === week && v5Bool_(p.Aktiv) && planNormalize_(p.Trainingsplan_ID) === planId;
  });
  if (!plans.length) return false;

  const sessions = snap.sessions || [];
  const hasOpenSession = sessions.some(function(s) {
    return planNormalize_(s.Trainingsplan_ID) === planId &&
      Number(s.Woche) === week && String(s.Status || '') === 'IN_BEARBEITUNG';
  });
  if (hasOpenSession) return false;

  // V7.29.21: Session-Status ist massgeblich — jede Einheit der Woche braucht eine ABGESCHLOSSEN-Session.
  const units = [...new Set(plans.map(function(p) { return String(p.Einheit); }))];
  return units.every(function(u) {
    return sessions.some(function(s) {
      return planNormalize_(s.Trainingsplan_ID) === planId &&
        Number(s.Woche) === week &&
        String(s.Einheit) === u &&
        String(s.Status || '') === 'ABGESCHLOSSEN';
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
