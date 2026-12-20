// TYPE QUEST - Google Apps Script 後端（資料存在 Google 試算表）
const KEY = 'SSID';
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('TYPE QUEST：失落文字王國')
    .addMetaTag('viewport', 'width=device-width,initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function ss_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty(KEY);
  if (id) return SpreadsheetApp.openById(id);
  const s = SpreadsheetApp.create('TypeQuest Data');
  s.getActiveSheet().setName('Players').appendRow(['email', 'name', 'state', 'bestWpm', 'level', 'updated']);
  s.insertSheet('Runs').appendRow(['time', 'email', 'levelId', 'wpm', 'acc', 'win', 'err', 'combo']);
  p.setProperty(KEY, s.getId());
  return s;
}
function email_() {
  const e = Session.getActiveUser().getEmail();
  if (!e) throw new Error('取不到使用者 Google 帳號：請確認部署時「存取權」為同網域，或改為「以存取網頁應用程式的使用者身分執行」');
  return e;
}
function findRow_(sh, email) {
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === email) return i + 1;
  return 0;
}
function getMe() {
  const e = email_(), sh = ss_().getSheetByName('Players'), r = findRow_(sh, e);
  const row = r ? sh.getRange(r, 1, 1, 6).getValues()[0] : null;
  return { email: e, name: row ? row[1] : e.split('@')[0], state: row ? row[2] : '' };
}
function saveState(state, wpm, lvl, name) {
  const e = email_(), lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ss_().getSheetByName('Players'), r = findRow_(sh, e) || sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, 6).setValues([[e, String(name || e.split('@')[0]).slice(0, 20), state, wpm || 0, lvl || 1, new Date()]]);
  } finally { lock.releaseLock(); }
}
function logRun(r) {
  const e = email_();
  ss_().getSheetByName('Runs').appendRow([new Date(), e, r.id, r.wpm, r.acc, r.win, r.err, r.mc]);
}
function runs_() { return ss_().getSheetByName('Runs').getDataRange().getValues().slice(1); }
function names_() {
  const m = {};
  ss_().getSheetByName('Players').getDataRange().getValues().slice(1).forEach(r => m[r[0]] = r[1]);
  return m;
}
// 排行榜：scope = d(今日) / w(近7日) / g(全部)，取每人最高 WPM
function board(scope) {
  const e = email_(), nm = names_(), now = new Date(), t0 = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  const since = scope === 'd' ? t0 : scope === 'w' ? now.getTime() - 6048e5 : 0, best = {};
  runs_().forEach(r => { if (r[5] && new Date(r[0]).getTime() >= since) best[r[1]] = Math.max(best[r[1]] || 0, r[3]); });
  return Object.keys(best).map(k => ({ n: (nm[k] || k.split('@')[0]) + (k === e ? '（你）' : ''), w: best[k], me: k === e ? 1 : 0 }))
    .sort((a, b) => b.w - a.w).slice(0, 20);
}
// 成長軌跡 + 同儕比較
function history() {
  const e = email_(), all = runs_().filter(r => r[5]), per = {};
  all.forEach(r => (per[r[1]] = per[r[1]] || []).push(r[3]));
  const avg = a => a.length ? Math.round(a.reduce((x, y) => x + y, 0) / a.length) : 0, avgs = Object.keys(per).map(k => [k, avg(per[k])]);
  const mine = per[e] || [], my = avg(mine), players = avgs.length || 1;
  const rank = avgs.filter(x => x[1] > my).length + 1;
  return {
    runs: all.filter(r => r[1] === e).slice(-30).map(r => ({ t: r[0], wpm: r[3], acc: r[4] })),
    avg: my, peerAvg: avg(avgs.map(x => x[1])), rank: mine.length ? rank : '-', players,
    pct: mine.length ? Math.round((players - rank) / Math.max(1, players - 1) * 100) : 0
  };
}
