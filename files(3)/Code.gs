// Vlož do Apps Script projektu navázaného na Google Sheet.
const USERS = {
  RobinVLCR: 'Robinn123',
  DenysVLCR_PridejSeKNamJesteDnes: 'DenysVLCR_Zdarma123',
  LukasHorakVLCR: 'LukasHorakVLCR123456789'
};
const ADMIN = 'RobinVLCR';
const TZ = 'Europe/Prague';

function sh(n) {
  const H = { Items: ['typ', 'text', 'uzivatel'], Subs: ['uzivatel', 'fileId', 'nazev', 'mime'],
              Votes: ['volic', 'fileId'], Winners: ['datum', 'uzivatel', 'zanr', 'tema', 'hlasy'] };
  const ss = SpreadsheetApp.getActive();
  let t = ss.getSheetByName(n);
  if (!t) { t = ss.insertSheet(n); t.appendRow(H[n]); }
  return t;
}
function rows(n) { const v = sh(n).getDataRange().getValues(); v.shift(); return v; }
function clear(n) { const t = sh(n); if (t.getLastRow() > 1) t.deleteRows(2, t.getLastRow() - 1); }
function getS() { return JSON.parse(PropertiesService.getScriptProperties().getProperty('S') || '{"status":"idle"}'); }
function setS(s) { PropertiesService.getScriptProperties().setProperty('S', JSON.stringify(s)); }
function folder() {
  const it = DriveApp.getFoldersByName('Soutez skladby');
  return it.hasNext() ? it.next() : DriveApp.createFolder('Soutez skladby');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const r = JSON.parse(e.postData.contents);
    return out(handle(r));
  } catch (err) {
    return out({ err: String(err.message || err) });
  } finally { lock.releaseLock(); }
}
function doGet() { return out({ ok: true }); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function who(r, S) {
  if (r.u && USERS[r.u] && USERS[r.u] === r.p) return r.u;
  if (r.pub && S.token && r.pub === S.token && S.mode === 'public' && r.vid) return 'pub:' + r.vid;
  throw new Error('Neplatné přihlášení.');
}

function tick(S) {
  if (S.status === 'running' && Date.now() > S.end) {
    const subs = rows('Subs');
    if (subs.length < 2) { subs.forEach(s => trash(s[1])); clear('Subs'); clear('Votes'); S = { status: 'idle', note: 'Soutěž zrušena: málo účastníků.' }; }
    else { S.status = 'voting'; S.mode = subs.length > 3 ? 'internal' : 'public'; S.token = Utilities.getUuid(); }
    setS(S);
  }
  return S;
}
function trash(id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }

function finish(S) {
  const subs = rows('Subs'), votes = rows('Votes');
  const cnt = {};
  votes.forEach(v => cnt[v[1]] = (cnt[v[1]] || 0) + 1);
  let best = null;
  subs.forEach(s => { if ((cnt[s[1]] || 0) > ((best && cnt[best[1]]) || 0)) best = s; });
  if (best) sh('Winners').appendRow([Utilities.formatDate(new Date(), TZ, 'd.M.yyyy'), best[0], S.genre, S.theme, cnt[best[1]]]);
  subs.forEach(s => trash(s[1]));
  clear('Subs'); clear('Votes');
  setS({ status: 'idle', note: best ? 'Vítěz: ' + best[0] : 'Nikdo nehlasoval, žádný vítěz.' });
}

function handle(r) {
  let S = tick(getS());
  const me = who(r, S);
  const isAdmin = me === ADMIN;
  const a = r.a;

  if (a === 'add') {
    if (S.status !== 'idle') throw new Error('Během soutěže nelze přidávat.');
    if (me.indexOf('pub:') === 0) throw new Error('Nepovoleno.');
    const text = String(r.text || '').trim().slice(0, 100);
    if (!text) throw new Error('Prázdný text.');
    sh('Items').appendRow([r.type === 't' ? 't' : 'g', text, me]);
  }
  else if (a === 'start') {
    if (!isAdmin) throw new Error('Jen administrátor.');
    if (S.status !== 'idle') throw new Error('Soutěž už běží.');
    const it = rows('Items');
    const g = it.filter(x => x[0] === 'g'), t = it.filter(x => x[0] === 't');
    if (!g.length || !t.length) throw new Error('Chybí žánry nebo témata.');
    const min = Math.max(1, Math.min(1440, Number(r.minutes) || 60));
    S = { status: 'running', end: Date.now() + min * 60000,
          genre: g[Math.floor(Math.random() * g.length)][1], theme: t[Math.floor(Math.random() * t.length)][1] };
    clear('Subs'); clear('Votes'); setS(S);
  }
  else if (a === 'upload') {
    if (S.status !== 'running' || Date.now() > S.end) throw new Error('Soutěž neběží.');
    if (me.indexOf('pub:') === 0) throw new Error('Nepovoleno.');
    const t = sh('Subs'), all = rows('Subs');
    all.forEach((s, i) => { if (s[0] === me) { trash(s[1]); t.deleteRow(i + 2); } });
    const blob = Utilities.newBlob(Utilities.base64Decode(r.data), r.mime || 'audio/mpeg', 'x');
    const f = folder().createFile(blob);
    t.appendRow([me, f.getId(), String(r.name).slice(0, 100), r.mime || '']);
  }
  else if (a === 'list') {
    if (S.status !== 'voting') throw new Error('Hlasování neběží.');
    return { tracks: rows('Subs').map((s, i) => ({ id: s[1], n: i + 1, mine: s[0] === me })) };
  }
  else if (a === 'file') {
    if (S.status !== 'voting') throw new Error('Hlasování neběží.');
    const s = rows('Subs').filter(x => x[1] === r.id)[0];
    if (!s) throw new Error('Soubor nenalezen.');
    return { data: Utilities.base64Encode(DriveApp.getFileById(r.id).getBlob().getBytes()), mime: s[3] || 'audio/mpeg' };
  }
  else if (a === 'vote') {
    if (S.status !== 'voting') throw new Error('Hlasování neběží.');
    const subs = rows('Subs');
    const tgt = subs.filter(x => x[1] === r.id)[0];
    if (!tgt) throw new Error('Skladba neexistuje.');
    if (S.mode === 'internal') {
      if (!subs.some(x => x[0] === me)) throw new Error('Hlasovat mohou jen účastníci.');
      if (tgt[0] === me) throw new Error('Nelze hlasovat pro sebe.');
    }
    const t = sh('Votes');
    rows('Votes').forEach((v, i) => { if (v[0] === me) t.deleteRow(i + 2); });
    t.appendRow([me, r.id]);
    if (S.mode === 'internal' && rows('Votes').length >= subs.length) { finish(S); S = getS(); }
  }
  else if (a === 'finish') {
    if (!isAdmin) throw new Error('Jen administrátor.');
    if (S.status !== 'voting') throw new Error('Nic k ukončení.');
    finish(S); S = getS();
  }

  // stav
  const items = rows('Items').filter(x => x[2] === me);
  const subs = S.status === 'running' || S.status === 'voting' ? rows('Subs') : [];
  const mySub = subs.filter(x => x[0] === me)[0];
  return {
    now: Date.now(), status: S.status, end: S.end, mode: S.mode, note: S.note || '',
    genre: S.status === 'idle' ? null : S.genre, theme: S.status === 'idle' ? null : S.theme,
    myG: items.filter(x => x[0] === 'g').length, myT: items.filter(x => x[0] === 't').length,
    mySub: mySub ? mySub[2] : null, subCount: subs.length,
    voted: rows('Votes').some(v => v[0] === me),
    token: isAdmin && S.status === 'voting' && S.mode === 'public' ? S.token : null,
    admin: isAdmin, me: me,
    winners: rows('Winners').map(w => [Utilities.formatDate(new Date(w[0]), TZ, 'd.M.yyyy'), w[1], w[2], w[3], w[4]])
  };
}
