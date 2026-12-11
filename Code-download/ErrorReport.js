// =================== ErrorReport.gs ===================
// V8.4: Fehler aus der Web-App per E-Mail an den Admin melden.
// reportAppErrorV9() ist der oeffentliche RPC-Einstieg (google.script.run),
// notifyErrorV9_() der interne Wrapper fuer Server-seitige Catch-Blöcke.

const ERROR_REPORT_V84 = Object.freeze({
  RECIPIENT: 'classmann.mail@gmail.com',
  MAX_PER_HOUR: 10,
  DEDUPE_MIN: 30,
  CACHE_COUNTER: 'ERRMAIL_COUNT_' + Math.floor(Date.now() / 3600000),
  FINGERPRINT_PREFIX: 'ERRMAIL_FP_'
});

function reportAppErrorV9(context, message, stack, extra) {
  try {
    const payload = {
      context: String(context || 'unbekannt').slice(0, 200),
      message: String(message == null ? '(ohne Meldung)' : message).slice(0, 2000),
      stack: String(stack == null ? '' : stack).slice(0, 4000),
      extra: String(extra == null ? '' : extra).slice(0, 1000)
    };
    sendErrorMailV9_(payload);
  } catch (e) {
    /* Melden darf niemals selbst fehlschlagen */
    try { logRuntime_('WARN', 'ERROR_REPORT_FAILED', { error: String(e && e.message || e) }); } catch (e2) {}
  }
}

function notifyErrorV9_(context, error, extra) {
  try {
    reportAppErrorV9(context, error && error.message || String(error), error && error.stack || '', extra);
  } catch (e) {}
}

function sendErrorMailV9_(payload) {
  const cache = CacheService.getScriptCache();
  const fingerprint = payload.context + '|' + payload.message.split('\n')[0];
  const fpKey = ERROR_REPORT_V84.FINGERPRINT_PREFIX + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, fingerprint)
  ).slice(0, 32);
  if (cache.get(fpKey)) {
    logRuntime_('INFO', 'ERROR_REPORT_SUPPRESSED', { context: payload.context });
    return false;
  }
  const count = Number(cache.get(ERROR_REPORT_V84.CACHE_COUNTER) || 0);
  if (count >= ERROR_REPORT_V84.MAX_PER_HOUR) {
    logRuntime_('WARN', 'ERROR_REPORT_RATELIMIT', { context: payload.context, count: count });
    return false;
  }
  const subject = 'Fehler in Trainings-App: ' + payload.context +
    ' — ' + payload.message.split('\n')[0].slice(0, 120);
  const body = [
    'Zeit: ' + new Date().toISOString(),
    'Version: ' + V5.VERSION,
    'Kontext: ' + payload.context,
    '',
    'Meldung:',
    payload.message,
    '',
    'Stack:',
    payload.stack || '(kein Stack übergeben)',
    payload.extra ? '\nZusatz:\n' + payload.extra : '',
    '',
    '— automatisch gemeldet von reportAppErrorV9()'
  ].join('\n');
  MailApp.sendEmail(ERROR_REPORT_V84.RECIPIENT, subject, body);
  cache.put(fpKey, '1', ERROR_REPORT_V84.DEDUPE_MIN * 60);
  cache.put(ERROR_REPORT_V84.CACHE_COUNTER, String(count + 1), 3600);
  logRuntime_('ERROR', 'ERROR_REPORT_SENT', { context: payload.context, mailCount: count + 1 });
  return true;
}
