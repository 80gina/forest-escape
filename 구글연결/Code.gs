// 숲 야외 방탈출: 게임을 코드로 배포하고, 참가 현황과 탐방일지를 내 구글 드라이브에 모으기
// 폴더: 활동 / 숲 야외 방탈출 / 게임, 일지
// 시트: 숲 야외 방탈출 기록 (반 코드, 게임, 참가 기록)
// 쓰는 법은 연결방법.md 를 보세요. 처음 한 번만 setup 을 실행합니다.

const TOP = '활동', APP = '숲 야외 방탈출', BOOK = '숲 야외 방탈출 기록';
const ROOMS = '반 코드', GAMES = '게임', PLAYS = '참가 기록';
const MB = 1024 * 1024, MAX_GAME = 8 * MB, MAX_JOURNAL = 12 * MB, MAX_GAMES = 500, MAX_PLAYS = 20000;
const ABC = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';

// 처음 한 번 실행: 폴더와 시트를 만든다. 다시 실행해도 있던 것은 그대로 둔다
function setup() {
  const props = PropertiesService.getScriptProperties(), home = appFolder();
  let book = null;
  try { const id = props.getProperty('BOOK'); if (id && !DriveApp.getFileById(id).isTrashed()) book = SpreadsheetApp.openById(id); } catch (e) { book = null; }
  if (!book) {
    book = SpreadsheetApp.create(BOOK);
    DriveApp.getFileById(book.getId()).moveTo(home);
    const s = book.getSheets()[0].setName(ROOMS);
    head(s, ['반 코드', '반 이름', '사용 (예/아니요)'], '#f0e4c6');
    s.getRange(2, 1, 3, 3).setValues([['숲' + digits(5), '1반', '예'], ['숲' + digits(5), '2반', '예'], ['숲' + digits(5), '선생님', '예']]);
    head(book.insertSheet(GAMES), ['게임 코드', '제목', '만든 별명', '반 코드', '장소 수', '올린 때', '공개 (예/아니요)', '파일 번호', '고치는 열쇠'], '#dfe7d3');
    head(book.insertSheet(PLAYS), ['참가 번호', '게임 코드', '게임 제목', '별명', '시작', '마지막', '간 곳', '전체', '완주', '걸린 분', '힌트', '오늘의 질문에 답', '숲이 건넨 한마디', '만든 사람에게', '일지 번호'], '#dbe6f0');
    props.setProperty('BOOK', book.getId());
  }
  if (!props.getProperty('KEY')) props.setProperty('KEY', pick(10));
  console.log('준비가 끝났습니다.\n선생님 열쇠: ' + props.getProperty('KEY') + ' (학생에게 알려 주지 마세요)\n기록 시트: ' + book.getUrl() + '\n저장 폴더: ' + home.getUrl());
}
// 선생님 열쇠가 알려졌을 때 실행하면 새 열쇠로 바뀐다
function newKey() { const k = pick(10); PropertiesService.getScriptProperties().setProperty('KEY', k); console.log('새 선생님 열쇠: ' + k); }

function doGet() { return reply({ ok: true, app: 'forest' }); }
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents), f = { get: getGame, put: putGame, list: listGames, play: putPlay, journal: putJournal, board: board, read: readJournal, hide: hideGame }[d.do];
    return reply(f ? f(d) : { ok: false, why: 'bad' });
  } catch (err) {
    console.error(err);
    return reply({ ok: false, why: 'busy' });
  }
}

/* ---------- 게임 ---------- */
function getGame(d) {
  const g = game(d.g);
  if (g.stop) return no(g.stop);
  if (g.open === '아니요') return no('off');
  return { ok: true, code: g.code, game: JSON.parse(DriveApp.getFileById(g.file).getBlob().getDataAsString('UTF-8')) };
}
function putGame(d) {
  const r = room(d.room);
  if (r.stop) return no(r.stop);
  const text = JSON.stringify(d.game || null), info = d.game;
  if (!info || !Array.isArray(info.order) || !info.order.length || !info.places) return no('bad');
  if (text.length > MAX_GAME) return no('big');
  if (over('p' + r.code, 60)) return no('many');
  return locked(function () {
    const s = sheet(GAMES), v = s.getDataRange().getDisplayValues(), title = tidy(info.title, 60) || '제목 없음', by = tidy(info.by, 20);
    // 전에 올린 게임이면 같은 코드로 새 내용을 덮어쓴다 (고치는 열쇠가 맞을 때만)
    if (d.code && d.key) for (let i = 1; i < v.length; i++) if (v[i][0] === String(d.code) && v[i][8] === String(d.key)) {
      DriveApp.getFileById(v[i][7]).setContent(text);
      s.getRange(i + 1, 2, 1, 5).setValues([[title, by, r.code, info.order.length, now()]]);
      return { ok: true, code: v[i][0], key: v[i][8] };
    }
    if (v.length > MAX_GAMES) return no('full');
    let code; do code = pick(6); while (v.some(function (x) { return x[0] === code; }));
    const key = pick(12), file = child(appFolder(), '게임').createFile(Utilities.newBlob(text, 'application/json', code + ' ' + title + '.json'));
    s.appendRow([code, title, by, r.code, info.order.length, now(), '예', file.getId(), key]);
    return { ok: true, code: code, key: key };
  });
}
function listGames(d) {
  const r = room(d.room);
  if (r.stop) return no(r.stop);
  const v = sheet(GAMES).getDataRange().getDisplayValues().slice(1);
  return { ok: true, name: r.name, games: v.filter(function (x) { return x[3] === r.code && x[6] !== '아니요'; }).map(function (x) { return { code: x[0], title: x[1], by: x[2], n: Number(x[4]) || 0 }; }).reverse().slice(0, 100) };
}
function hideGame(d) {
  if (!teacher(d.key)) return no('key');
  const g = game(d.g);
  if (g.stop) return no(g.stop);
  sheet(GAMES).getRange(g.row, 7).setValue(d.off ? '아니요' : '예');
  return { ok: true };
}

/* ---------- 참가 기록과 일지 ---------- */
function putPlay(d) {
  const g = game(d.g), pid = id(d.pid);
  if (g.stop) return no(g.stop);
  if (g.open === '아니요') return no('off');
  if (!pid) return no('bad');
  if (over('t' + pid, 400)) return no('many');
  return locked(function () { const r = playRow(g, pid, d); return r ? { ok: true } : no('full'); });
}
function playRow(g, pid, d) {
  const s = sheet(PLAYS), last = s.getLastRow(), ids = last > 1 ? s.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
  let at = -1;
  for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === pid) { at = i + 2; break; }
  const n = function (x, max) { x = Math.round(Number(x)); return x >= 0 ? Math.min(x, max) : 0; };
  const row = [now(), n(d.seen, 99), n(d.total, 99), d.done ? '예' : '아니요', n(d.mins, 9999), n(d.hints, 999)];
  if (at > 0) {
    if (s.getRange(at, 2).getDisplayValue() !== g.code) return 0; // 다른 게임의 기록은 덮어쓰지 못한다
    s.getRange(at, 4).setValue(tidy(d.nick, 20) || '이름 없음');
    s.getRange(at, 6, 1, 6).setValues([row]);
    return at;
  }
  if (last > MAX_PLAYS) return 0;
  s.appendRow([pid, g.code, g.title, tidy(d.nick, 20) || '이름 없음', now()].concat(row, ['', '', '', '']));
  return s.getLastRow();
}
function putJournal(d) {
  const g = game(d.g), pid = id(d.pid), text = JSON.stringify(d.journal || null);
  if (g.stop) return no(g.stop);
  if (g.open === '아니요') return no('off');
  if (!pid || !d.journal || d.journal.kind !== 'journal') return no('bad');
  if (text.length > MAX_JOURNAL) return no('big');
  if (over('j' + pid, 20)) return no('many');
  return locked(function () {
    const at = playRow(g, pid, d);
    if (!at) return no('full');
    // 학생이 쓴 글은 '선생님께 보내기'를 눌렀을 때만 여기에 적힌다
    sheet(PLAYS).getRange(at, 12, 1, 3).setValues([[tidy(d.journal.answer, 500), tidy(d.journal.insight, 500), tidy(d.journal.toMaker, 500)]]);
    const cell = sheet(PLAYS).getRange(at, 15), old = cell.getDisplayValue();
    try { if (old) { DriveApp.getFileById(old).setContent(text); return { ok: true }; } } catch (e) { console.warn(e); }
    const f = child(child(appFolder(), '일지'), g.code + ' ' + g.title).createFile(Utilities.newBlob(text, 'application/json', (tidy(d.nick, 20) || '이름 없음') + ' ' + pid.slice(0, 5) + '.json'));
    cell.setValue(f.getId());
    return { ok: true };
  });
}

/* ---------- 선생님 화면 ---------- */
function board(d) {
  if (!teacher(d.key)) return no('key');
  const rooms = {}; sheet(ROOMS).getDataRange().getDisplayValues().slice(1).forEach(function (x) { if (x[0]) rooms[x[0]] = x[1]; });
  const games = sheet(GAMES).getDataRange().getDisplayValues().slice(1).map(function (x) { return { code: x[0], title: x[1], by: x[2], room: rooms[x[3]] || x[3], n: Number(x[4]) || 0, at: x[5], open: x[6] !== '아니요' }; }).reverse();
  const plays = sheet(PLAYS).getDataRange().getDisplayValues().slice(1).slice(-1000).map(function (x) {
    return { pid: x[0], g: x[1], title: x[2], nick: x[3], start: x[4], last: x[5], seen: Number(x[6]) || 0, total: Number(x[7]) || 0, done: x[8] === '예', mins: Number(x[9]) || 0, hints: Number(x[10]) || 0, answer: x[11], insight: x[12], toMaker: x[13], journal: !!x[14] };
  }).reverse();
  return { ok: true, games: games, plays: plays, rooms: Object.keys(rooms).map(function (k) { return { code: k, name: rooms[k] }; }) };
}
function readJournal(d) {
  if (!teacher(d.key)) return no('key');
  const pid = id(d.pid), v = sheet(PLAYS).getDataRange().getDisplayValues();
  for (let i = v.length - 1; i > 0; i--) if (pid && v[i][0] === pid && v[i][14]) return { ok: true, journal: JSON.parse(DriveApp.getFileById(v[i][14]).getBlob().getDataAsString('UTF-8')) };
  return no('none');
}

/* ---------- 확인하기 ---------- */
// 코드나 열쇠를 마구 넣어 맞히지 못하게, 자꾸 틀리면 잠시 쉰다
function missed(k) { const c = CacheService.getScriptCache(); c.put('m' + k, String(Number(c.get('m' + k) || 0) + 1), 600); }
function resting(k, max) { return Number(CacheService.getScriptCache().get('m' + k) || 0) > max; }
function teacher(key) {
  if (resting('key', 20)) return false;
  const k = PropertiesService.getScriptProperties().getProperty('KEY');
  if (k && String(key || '').trim().toUpperCase() === k) return true;
  missed('key'); return false;
}
function room(code) {
  if (resting('room', 100)) return { stop: 'wait' };
  const c = String(code || '').replace(/\s/g, '').slice(0, 30), v = sheet(ROOMS).getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (c && v[i][0].replace(/\s/g, '') === c) return v[i][2] === '아니요' ? { stop: 'roomoff' } : { code: v[i][0], name: v[i][1] };
  missed('room'); return { stop: 'room' };
}
function game(code) {
  if (resting('game', 300)) return { stop: 'wait' };
  const c = String(code || '').toUpperCase(), v = /^[A-Z0-9]{6}$/.test(c) ? sheet(GAMES).getDataRange().getDisplayValues() : [];
  for (let i = 1; i < v.length; i++) if (v[i][0] === c) return { code: c, title: v[i][1], open: v[i][6], file: v[i][7], row: i + 1 };
  missed('game'); return { stop: 'code' };
}
function over(k, max) { const c = CacheService.getScriptCache(), n = Number(c.get('n' + k) || 0); if (n >= max) return true; c.put('n' + k, String(n + 1), 21600); return false; }
function id(s) { return /^[a-z0-9]{10,40}$/.test(s || '') ? s : ''; }
function no(why) { return { ok: false, why: why }; }
function locked(f) { const l = LockService.getScriptLock(); l.waitLock(25000); try { const r = f(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }

/* ---------- 도구 ---------- */
let book_ = null;
function sheet(name) { if (!book_) book_ = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BOOK')); return book_.getSheetByName(name); }
function head(s, names, color) {
  s.getRange(1, 1, 1000, names.length).setNumberFormat('@'); // 글자로만 담아, 학생이 쓴 글이 수식으로 움직이지 않게 한다
  s.getRange(1, 1, 1, names.length).setValues([names]).setFontWeight('bold').setBackground(color); s.setFrozenRows(1);
}
function child(p, n) { n = tidy(n, 80); const f = p.getFoldersByName(n); return f.hasNext() ? f.next() : p.createFolder(n); }
function appFolder() {
  const props = PropertiesService.getScriptProperties(), old = props.getProperty('HOME');
  if (old) try { const f = DriveApp.getFolderById(old); if (!f.isTrashed()) return f; } catch (e) {}
  const f = child(child(DriveApp.getRootFolder(), TOP), APP);
  props.setProperty('HOME', f.getId());
  return f;
}
// 시트에서 수식으로 읽히는 첫 글자(= + - @)와 파일 이름에 못 쓰는 글자를 없앤다
function tidy(s, n) { return String(s || '').replace(/[\u0000-\u001f]+/g, ' ').replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').replace(/^[\s=+\-@]+/, '').trim().slice(0, n); }
function pick(n) { let s = ''; while (s.length < n) s += ABC[Math.floor(Math.random() * ABC.length)]; return s; }
function digits(n) { let s = ''; while (s.length < n) s += Math.floor(Math.random() * 10); return s; }
function now() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'); }
function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
