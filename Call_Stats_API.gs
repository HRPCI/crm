/**
 * Call stats for the CRM app Report tab.
 * 1) Paste this function at the bottom of your Apps Script.
 * 2) In route_(), add this line right after:  if (r.action === 'save') return save_(u, r);
 *        if (r.action === 'callstats') return callStats_(u, r);
 * 3) Deploy > Manage deployments > Edit (pencil) > New version > Deploy.
 * Admin sees all executives; an executive sees only their own numbers.
 */
function callStats_(u, r) {
  const ss = SS_(), tz = ss.getSpreadsheetTimeZone();
  const day = /^\d{4}-\d{2}-\d{2}$/.test(String(r.date || '')) ? r.date : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const wk0 = Utilities.formatDate(new Date(Utilities.parseDate(day, tz, 'yyyy-MM-dd').getTime() - 6 * 864e5), tz, 'yyyy-MM-dd');
  const sh = ss.getSheetByName(CALL_SHEET), n = sh ? sh.getLastRow() - 1 : 0;
  const v = n > 0 ? sh.getRange(2, 1, n, 7).getValues() : [];
  const execs = getUsers_().filter(function (x) { return x.active && x.role === 'exec' && (u.role === 'admin' || x.id === u.id); });
  const map = {};
  execs.forEach(function (x) {
    map[x.name.toLowerCase()] = {id: x.id, name: x.name, calls: 0, answered: 0, notAnswered: 0, missed: 0, talk: 0, wkCalls: 0, wkTalk: 0};
  });
  v.forEach(function (row) {
    if (!(row[0] instanceof Date)) return;
    const o = map[String(row[2]).trim().toLowerCase()];
    if (!o) return;
    const d = Utilities.formatDate(row[0], tz, 'yyyy-MM-dd'), dur = Number(row[4]) || 0, res = String(row[6]);
    if (d >= wk0 && d <= day) { o.wkCalls++; o.wkTalk += dur; }
    if (d === day) {
      o.calls++; o.talk += dur;
      if (res === 'Answered') o.answered++;
      else if (res === 'Not answered') o.notAnswered++;
      else o.missed++;
    }
  });
  return {ok: true, date: day, stats: execs.map(function (x) { return map[x.name.toLowerCase()]; })};
}
