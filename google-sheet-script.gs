// Hamana Homes raffle: receives every spin from the raffle wheel
const LOG = 'Raffle log';
const NOW = 'Winners now';
const LOG_HEAD = ['Time', 'Raffle #', 'Part', 'Prize', 'Minor/Major', 'Block', 'Lot', 'Names', 'What happened', 'ID'];
const NOW_HEAD = ['Raffle #', 'Prize', 'Minor/Major', 'Block', 'Lot', 'Names', 'Time won'];

function tab(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(head);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#1F4D2C').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const log = tab(ss, LOG, LOG_HEAD);

    // add new spins, skipping any that were already sent
    const n = log.getLastRow() - 1;
    const seen = new Set(n > 0 ? log.getRange(2, 10, n, 1).getValues().map((r) => String(r[0])) : []);
    const rows = (d.events || []).filter((ev) => !seen.has(ev.id)).map((ev) =>
      [new Date(ev.at), ev.no, ev.part, ev.prize, ev.tier, ev.b, ev.l, ev.names, ev.what, ev.id]);
    if (rows.length) log.getRange(log.getLastRow() + 1, 1, rows.length, LOG_HEAD.length).setValues(rows);

    // current winners list, rewritten each time
    if (d.winners) {
      const now = tab(ss, NOW, NOW_HEAD);
      if (now.getLastRow() > 1) now.getRange(2, 1, now.getLastRow() - 1, NOW_HEAD.length).clearContent();
      const w = d.winners.map((x) => [x.no, x.prize, x.tier, x.b, x.l, x.names, x.time]);
      if (w.length) now.getRange(2, 1, w.length, NOW_HEAD.length).setValues(w);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
