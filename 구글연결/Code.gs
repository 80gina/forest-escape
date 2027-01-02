// 숲 야외 방탈출: 게임을 코드로 배포하고, 참가 현황과 탐방일지를 내 구글 드라이브에 모으기
// 폴더: 활동 / 숲 야외 방탈출 / 게임, 일지, 작품
// 시트: 숲 야외 방탈출 기록 (반 코드, 게임, 참가 기록, 그리고 처음 작품이 올라올 때 생기는 작품, 친구의 답)
// 쓰는 법은 연결방법.md 를 보세요. 처음 한 번만 setup 을 실행합니다.

const TOP = '활동', APP = '숲 야외 방탈출', BOOK = '숲 야외 방탈출 기록';
const ROOMS = '반 코드', GAMES = '게임', PLAYS = '참가 기록', WORKS = '작품', ANSWERS = '친구의 답', STUDENTS = '학생';
const MB = 1024 * 1024, MAX_GAME = 8 * MB, MAX_JOURNAL = 12 * MB, MAX_GAMES = 500, MAX_PLAYS = 20000, MAX_WORK = 10 * MB, MAX_WORKS = 1000, MAX_ANSWERS = 10000;
const HEADS = {
  '작품': [['작품 번호', '제목', '별명', '반 코드', '장면 수', '올린 때', '보이기 (예/아니요)', '파일 번호', '고치는 열쇠', '마음에 남아요', '나도 그랬어요', '더 듣고 싶어요', '작품이 던지는 질문', '작은 그림', '학생 코드'], '#ecdce8'],
  '학생': [['학생 코드', '반 코드', '번호', '별명', '만든 때', '사용 (예/아니요)', '등록'], '#e3e9f3'],
  '친구의 답': [['답 번호', '작품 번호', '작품 제목', '별명', '답', '적은 때', '보이기 (예/아니요)'], '#f3ebc6']
};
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
    const d = JSON.parse(e.postData.contents), f = { get: getGame, put: putGame, list: listGames, play: putPlay, journal: putJournal, board: board, read: readJournal, hide: hideGame, hang: hangWork, work: getWork, down: downWork, stamp: stamp, answer: putAnswer, showwork: showWork, showanswer: showAnswer, portfolio: portfolio, addstu: addStudents, setstu: setStudent, enter: enter, mkroom: mkRoom, setroom: setRoom, check: check }[d.do];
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
  const m = member(d, g);
  if (m) return no(m);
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
    const s = sheet(GAMES), v = s.getDataRange().getDisplayValues(), title = line(info.title, 60) || '제목 없음', by = tidy(info.by, 20);
    // 전에 올린 게임이면 같은 코드로 새 내용을 덮어쓴다 (고치는 열쇠가 맞을 때만)
    if (d.code && d.key) for (let i = 1; i < v.length; i++) if (v[i][0] === String(d.code) && v[i][8] === String(d.key)) {
      DriveApp.getFileById(v[i][7]).setContent(text);
      s.getRange(i + 1, 2, 1, 5).setValues([[title, by, r.code, info.order.length, now()]]);
      return { ok: true, code: v[i][0], key: v[i][8] };
    }
    if (v.length > MAX_GAMES) return no('full');
    let code; do code = pick(6); while (v.some(function (x) { return x[0] === code; }));
    const key = pick(12), file = child(appFolder(), '게임').createFile(Utilities.newBlob(text, 'application/json', code + ' ' + tidy(title, 60) + '.json'));
    s.appendRow([code, title, by, r.code, info.order.length, now(), '예', file.getId(), key]);
    return { ok: true, code: code, key: key };
  });
}
function listGames(d) {
  const r = room(d.room);
  if (r.stop) return no(r.stop);
  const v = sheet(GAMES).getDataRange().getDisplayValues().slice(1);
  return { ok: true, name: r.name, games: v.filter(function (x) { return x[3] === r.code && x[6] !== '아니요'; }).map(function (x) { return { code: x[0], title: x[1], by: x[2], n: Number(x[4]) || 0 }; }).reverse().slice(0, 100),
    works: works(function (x) { return x[3] === r.code && x[6] === '예'; }, 60, 60).map(brief) };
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
  const m = member(d, g);
  if (m) return no(m);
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
    if (d.__sid) { hdr(s, 16, '학생 코드'); s.getRange(at, 16).setValue(d.__sid); }
    return at;
  }
  if (last > MAX_PLAYS) return 0;
  s.appendRow([pid, g.code, g.title, tidy(d.nick, 20) || '이름 없음', now()].concat(row, ['', '', '', '', d.__sid || '']));
  if (d.__sid) hdr(s, 16, '학생 코드');
  return s.getLastRow();
}
function putJournal(d) {
  const g = game(d.g), pid = id(d.pid), text = JSON.stringify(d.journal || null);
  if (g.stop) return no(g.stop);
  if (g.open === '아니요') return no('off');
  const m = member(d, g);
  if (m) return no(m);
  if (!pid || !d.journal || d.journal.kind !== 'journal') return no('bad');
  if (text.length > MAX_JOURNAL) return no('big');
  if (over('j' + pid, 20)) return no('many');
  return locked(function () {
    const at = playRow(g, pid, d);
    if (!at) return no('full');
    // 학생이 쓴 글은 '선생님께 보내기'를 눌렀을 때만 여기에 적힌다
    sheet(PLAYS).getRange(at, 12, 1, 3).setValues([[line(d.journal.answer, 500), line(d.journal.insight, 500), line(d.journal.toMaker, 500)]]);
    const cell = sheet(PLAYS).getRange(at, 15), old = cell.getDisplayValue();
    try { if (old) { DriveApp.getFileById(old).setContent(text); return { ok: true }; } } catch (e) { console.warn(e); }
    const f = child(child(appFolder(), '일지'), g.code + ' ' + g.title).createFile(Utilities.newBlob(text, 'application/json', (tidy(d.nick, 20) || '이름 없음') + ' ' + pid.slice(0, 5) + '.json'));
    cell.setValue(f.getId());
    return { ok: true };
  });
}

/* ---------- 우리 반 전시: 학생이 만든 작품 ---------- */
// 선생님이 '보이기'를 예로 바꾼 작품과 답만 친구들에게 보인다. 반 코드 탭의 '작품 바로 걸기'가 예인 반은 바로 보인다
function brief(x) { return { id: x[0], title: x[1], by: x[2], n: Number(x[4]) || 0, stamps: [Number(x[9]) || 0, Number(x[10]) || 0, Number(x[11]) || 0], q: x[12], thumb: x[13] }; }
function hangWork(d) {
  const r = room(d.room), w = d.work, text = JSON.stringify(w || null);
  if (r.stop) return no(r.stop);
  const stu = d.sid ? stuOf(d, r) : null, sid = stu ? stu.code : '';
  if (!w || !Array.isArray(w.scenes) || !w.scenes.length) return no('bad');
  if (text.length > MAX_WORK) return no('big');
  if (over('w' + r.code, 150)) return no('many');
  const thumb = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]{1,24000}$/.test(d.thumb || '') ? d.thumb : '';
  return locked(function () {
    const s = tab(WORKS), v = rows(WORKS, 13), title = line(w.title, 60) || '제목 없음';
    const info = function (state) { return [title, tidy(w.by, 20), r.code, w.scenes.length, now(), state]; };
    // 전에 건 작품이면 새 내용으로 바꾼다. 선생님이 내린 작품은 다시 확인을 받는다
    if (d.id && d.key) for (let i = 0; i < v.length; i++) if (v[i][0] === String(d.id) && v[i][8] === String(d.key)) {
      const state = r.quick && v[i][6] !== '아니요' ? '예' : '확인 전';
      DriveApp.getFileById(v[i][7]).setContent(text);
      s.getRange(i + 2, 2, 1, 6).setValues([info(state)]);
      s.getRange(i + 2, 13, 1, 2).setValues([[line(w.question, 120), thumb]]);
      if (sid) s.getRange(i + 2, 15).setValue(sid);
      return { ok: true, id: v[i][0], key: v[i][8], open: state === '예' };
    }
    if (v.length >= MAX_WORKS) return no('full');
    let id; do id = pick(8); while (v.some(function (x) { return x[0] === id; }));
    const key = pick(12), state = r.quick ? '예' : '확인 전';
    const file = child(appFolder(), '작품').createFile(Utilities.newBlob(text, 'application/json', id + ' ' + tidy(title, 60) + '.json'));
    s.appendRow([id].concat(info(state), [file.getId(), key, 0, 0, 0, line(w.question, 120), thumb, sid]));
    return { ok: true, id: id, key: key, open: state === '예' };
  });
}
function findWork(id) {
  if (resting('work', 300)) return { stop: 'wait' };
  const c = String(id || ''), v = /^[A-Z0-9]{8}$/.test(c) ? rows(WORKS, 13) : [];
  for (let i = 0; i < v.length; i++) if (v[i][0] === c) return { row: i + 2, x: v[i] };
  missed('work'); return { stop: 'work' };
}
// 친구가 볼 수 있는 작품인지: 반 코드가 맞고, 선생님이 보이기로 한 것만
function openWork(d) {
  const r = room(d.room); if (r.stop) return r;
  const w = findWork(d.w); if (w.stop) return w;
  return w.x[3] === r.code && w.x[6] === '예' ? { row: w.row, x: w.x, quick: r.quick } : { stop: 'work' };
}
function getWork(d) {
  const boss = d.key ? teacher(d.key) : false;
  if (d.key && !boss) return no('key');
  const w = boss ? findWork(d.w) : openWork(d);
  if (w.stop) return no(w.stop);
  const b = brief(w.x), id = w.x[0];
  return { ok: true, id: id, state: w.x[6], stamps: b.stamps, work: JSON.parse(DriveApp.getFileById(w.x[7]).getBlob().getDataAsString('UTF-8')),
    answers: rows(ANSWERS).filter(function (x) { return x[1] === id && x[6] === '예'; }).map(function (x) { return { nick: x[3], text: x[4] }; }).slice(-60) };
}
// 만든 사람이 스스로 내리기
function downWork(d) {
  const w = findWork(d.id);
  if (w.stop) return no(w.stop);
  if (!d.key || w.x[8] !== String(d.key)) return no('work');
  return locked(function () { sheet(WORKS).getRange(w.row, 7).setValue('아니요'); return { ok: true }; });
}
function stamp(d) {
  const k = Number(d.k), pid = id(d.pid), w = openWork(d);
  if (w.stop) return no(w.stop);
  if (!(k === 0 || k === 1 || k === 2) || !pid) return no('bad');
  if (over('s' + pid + w.x[0] + k, 1) || over('s' + pid, 200)) return no('many');
  return locked(function () { const c = sheet(WORKS).getRange(w.row, 10 + k), n = (Number(c.getDisplayValue()) || 0) + 1; c.setValue(n); return { ok: true, n: n }; });
}
function putAnswer(d) {
  const pid = id(d.pid), text = line(d.text, 300), w = openWork(d);
  if (w.stop) return no(w.stop);
  if (!pid || !text) return no('bad');
  if (over('a' + pid, 40)) return no('many');
  return locked(function () {
    const s = tab(ANSWERS); if (s.getLastRow() > MAX_ANSWERS) return no('full');
    s.appendRow([pick(10), w.x[0], w.x[1], tidy(d.nick, 20) || '친구', text, now(), w.quick ? '예' : '확인 전']);
    return { ok: true, open: !!w.quick };
  });
}
function showWork(d) {
  if (!teacher(d.key)) return no('key');
  const w = findWork(d.w); if (w.stop) return no(w.stop);
  return locked(function () { sheet(WORKS).getRange(w.row, 7).setValue(d.on ? '예' : '아니요'); return { ok: true }; });
}
function showAnswer(d) {
  if (!teacher(d.key)) return no('key');
  return locked(function () {
    const v = rows(ANSWERS), ids = [].concat(d.a || []).map(String).slice(0, 300); let n = 0;
    for (let i = 0; i < v.length; i++) if (ids.indexOf(v[i][0]) >= 0) { sheet(ANSWERS).getRange(i + 2, 7).setValue(d.on ? '예' : '아니요'); n++; }
    return n ? { ok: true } : no('work');
  });
}

/* ---------- 선생님 화면 ---------- */
function board(d) {
  if (!teacher(d.key)) return no('key');
  const rooms = {}, roomList = []; sheet(ROOMS).getDataRange().getDisplayValues().slice(1).forEach(function (x) { if (x[0]) { rooms[x[0]] = x[1]; roomList.push({ code: x[0], name: x[1], on: x[2] !== '아니요', lessons: lessonList(x[4]) }); } });
  const gameRoom = {}, games = sheet(GAMES).getDataRange().getDisplayValues().slice(1).map(function (x) { gameRoom[x[0]] = x[3]; return { code: x[0], title: x[1], by: x[2], room: rooms[x[3]] || x[3], n: Number(x[4]) || 0, at: x[5], open: x[6] !== '아니요' }; }).reverse();
  const plays = sheet(PLAYS).getDataRange().getDisplayValues().slice(1).slice(-3000).map(function (x) {
    return { room: gameRoom[x[1]] || '', sid: x[15] || '', pid: x[0], g: x[1], title: x[2], nick: x[3], start: x[4], last: x[5], seen: Number(x[6]) || 0, total: Number(x[7]) || 0, done: x[8] === '예', mins: Number(x[9]) || 0, hints: Number(x[10]) || 0, answer: x[11], insight: x[12], toMaker: x[13], journal: !!x[14] };
  }).reverse();
  const shown = works(function () { return true; }, 300, 60).map(function (x) { const b = brief(x); b.room = rooms[x[3]] || x[3]; b.at = x[5]; b.state = x[6]; return b; });
  const answers = rows(ANSWERS).slice(-400).map(function (x) { return { id: x[0], w: x[1], title: x[2], nick: x[3], text: x[4], at: x[5], state: x[6] }; }).reverse();
  return { ok: true, games: games, plays: plays, works: shown, answers: answers, rooms: roomList, students: rows(STUDENTS).map(function (x) { return { code: x[0], room: x[1], no: x[2], nick: x[3], on: x[5] !== '아니요', how: x[6] }; }) };
}
function readJournal(d) {
  let who = d.key && teacher(d.key) ? 'T' : '';
  if (!who) { const r = room(d.room); if (r.stop) return no(r.stop); const s = stuOf(d, r); if (!s) return no('key'); who = s.code; }
  const pid = id(d.pid), v = sheet(PLAYS).getDataRange().getDisplayValues();
  for (let i = v.length - 1; i > 0; i--) if (pid && v[i][0] === pid && v[i][14] && (who === 'T' || v[i][15] === who)) return { ok: true, journal: JSON.parse(DriveApp.getFileById(v[i][14]).getBlob().getDataAsString('UTF-8')) };
  return no('none');
}

/* ---------- 확인하기 ---------- */
// 코드나 열쇠를 마구 넣어 맞히지 못하게, 자꾸 틀리면 잠시 쉰다
function missed(k) { const c = CacheService.getScriptCache(); c.put('m' + k, String(Number(c.get('m' + k) || 0) + 1), 600); }
function resting(k, max) { return Number(CacheService.getScriptCache().get('m' + k) || 0) > max; }
function teacher(key) {
  if (resting('key', 20)) return false;
  const k = PropertiesService.getScriptProperties().getProperty('KEY');
  if (k && String(key || '').trim().toUpperCase() === String(k).toUpperCase()) return true;
  missed('key'); return false;
}
function room(code) {
  if (resting('room', 100)) return { stop: 'wait' };
  const c = String(code || '').replace(/\s/g, '').slice(0, 30), v = sheet(ROOMS).getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (c && v[i][0].replace(/\s/g, '').toUpperCase() === c.toUpperCase()) return v[i][2] === '아니요' ? { stop: 'roomoff' } : { code: v[i][0], name: v[i][1], quick: v[i][3] === '예', lessons: lessonList(v[i][4]), row: i + 1 };
  missed('room'); return { stop: 'room' };
}
function game(code) {
  if (resting('game', 300)) return { stop: 'wait' };
  const c = String(code || '').toUpperCase(), v = /^[A-Z0-9]{6}$/.test(c) ? sheet(GAMES).getDataRange().getDisplayValues() : [];
  for (let i = 1; i < v.length; i++) if (v[i][0] === c) return { code: c, title: v[i][1], open: v[i][6], file: v[i][7], row: i + 1, room: v[i][3], by: v[i][2], n: Number(v[i][4]) || 0 };
  missed('game'); return { stop: 'code' };
}
/* ---------- 반과 수업: 학생은 자기 반에 지정된 수업만 열 수 있다 ---------- */
// 수업 칸에는 게임 코드(글자 6개)와 기본 이야기(s:이름)를 쉼표로 적는다
function lessonList(s) { return String(s || '').split(/[,\s]+/).filter(function (x) { return /^([A-Z0-9]{6}|s:[a-z0-9]{1,20})$/.test(x); }).slice(0, 80); }
// 선생님 열쇠를 함께 보내면 미리 볼 수 있다. 아니면 반 코드가 있어야 하고, 그 반의 수업이어야 한다. 막히면 이유를 돌려준다
function member(d, g) {
  if (d.key && teacher(d.key)) return '';
  const r = room(d.room);
  if (r.stop) return r.stop;
  if (g.room === r.code || r.lessons.indexOf(g.code) >= 0) {
    const s = d.sid ? stuOf(d, r) : null;
    d.__sid = s ? s.code : ''; if (s) d.nick = s.nick;
    return '';
  }
  return 'lesson';
}
function stuRow(code) {
  const c = String(code || '').toUpperCase().replace(/\s/g, ''); if (!c || c.length > 16) return null;
  const v = rows(STUDENTS);
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).toUpperCase() === c) return { code: v[i][0], room: v[i][1], no: v[i][2], nick: v[i][3], on: v[i][5] !== '아니요', how: v[i][6], row: i + 2 };
  return null;
}
// 학생 코드: 반 코드 + 두 자리 번호 (예: 함께01). 겹치면 여섯 글자 무작위
function stuCode(room, no, all) {
  let c = room + (Number(no) < 10 ? '0' : '') + no;
  const used = function (x) { return all.some(function (y) { return String(y[0]).toUpperCase() === x.toUpperCase(); }); };
  while (used(c)) c = pick(6);
  return c;
}
function stuOf(d, r) { const s = stuRow(d.sid); return s && s.on && s.room === r.code ? s : null; }
function hdr(s, col, text) { const c = s.getRange(1, col); if (!c.getDisplayValue()) c.setValue(text); }
function enter(d) {
  let s = null, r;
  if (d.any) { const a = String(d.any).replace(/\s/g, ''); if (stuRow(a)) d.scode = a; else d.room = a; }
  if (d.scode) {
    if (resting('scode', 100)) return no('wait');
    s = stuRow(d.scode);
    if (!s || !s.on) { missed('scode'); return no('scode'); }
    r = room(s.room);
  } else r = room(d.room);
  if (r.stop) return no(r.stop);
  if (over('e' + r.code, 3000)) return no('many');
  if (!s && (d.no || d.nick)) {
    const no_ = String(parseInt(d.no, 10)), nick = tidy(d.nick, 12);
    if (!/^[1-9]\d?$/.test(no_) || !nick) return no('id');
    const res = locked(function () {
      const all = tab(STUDENTS) && rows(STUDENTS);
      for (let i = 0; i < all.length; i++) if (all[i][1] === r.code && all[i][2] === no_) {
        if (all[i][5] === '아니요') return no('taken');
        if (all[i][6] === '선생님') return no('needcode');
        return all[i][3] === nick ? { s: { code: all[i][0], room: r.code, no: no_, nick: nick } } : no('taken');
      }
      if (all.length > 4000) return no('full');
      const code = stuCode(r.code, no_, all);
      sheet(STUDENTS).appendRow([code, r.code, no_, nick, now(), '예', '스스로']);
      return { s: { code: code, room: r.code, no: no_, nick: nick } };
    });
    if (!res.s) return res;
    s = res.s;
  }
  const v = sheet(GAMES).getDataRange().getDisplayValues().slice(1), seen = {}, out = [];
  const add = function (x) { if (!seen[x[0]] && x[6] !== '아니요') { seen[x[0]] = 1; out.push({ t: 'g', code: x[0], title: x[1], by: x[2], n: Number(x[4]) || 0 }); } };
  r.lessons.forEach(function (c) { if (/^s:/.test(c)) out.push({ t: 's', key: c.slice(2) }); else v.forEach(function (x) { if (x[0] === c) add(x); }); });
  v.forEach(function (x) { if (x[3] === r.code) add(x); });
  return { ok: true, room: r.code, name: r.name, lessons: out, student: s ? { code: s.code, no: s.no, nick: s.nick } : null };
}
// 선생님이 반 명단을 올린다: [{no, nick}, ...]. 학생마다 코드가 생긴다
function addStudents(d) {
  if (!teacher(d.key)) return no('key');
  const r = room(d.room); if (r.stop) return no(r.stop);
  const L = (Array.isArray(d.list) ? d.list : []).slice(0, 80);
  return locked(function () {
    tab(STUDENTS); const s = sheet(STUDENTS), all = rows(STUDENTS), out = [];
    L.forEach(function (x) {
      const n = String(parseInt(x && x.no, 10)), nick = tidy(x && x.nick, 12);
      if (!/^[1-9]\d?$/.test(n) || !nick || all.length > 4000) return;
      if (all.some(function (y) { return y[1] === r.code && y[2] === n; })) return;
      const code = stuCode(r.code, n, all);
      const row = [code, r.code, n, nick, now(), '예', '선생님']; s.appendRow(row); all.push(row); out.push({ code: code, no: n, nick: nick });
    });
    return { ok: true, added: out };
  });
}
function setStudent(d) {
  if (!teacher(d.key)) return no('key');
  const s = stuRow(d.code); if (!s) return no('scode');
  return locked(function () {
    const sh = sheet(STUDENTS), nick = tidy(d.nick, 12);
    if (nick) sh.getRange(s.row, 4).setValue(nick);
    if (d.on !== undefined) sh.getRange(s.row, 6).setValue(d.on ? '예' : '아니요');
    return { ok: true };
  });
}
// 학생 한 명의 포트폴리오: 참가한 수업, 일지, 작품. 선생님 열쇠나 그 학생의 코드가 있어야 한다
function portfolio(d) {
  let s = null, r = null;
  if (d.key && teacher(d.key)) { s = stuRow(d.sid); if (!s) return no('scode'); r = room(s.room); }
  else { r = room(d.room); if (r.stop) return no(r.stop); s = stuOf(d, r); if (!s) return no('scode'); }
  if (r.stop) return no(r.stop);
  const plays = sheet(PLAYS).getDataRange().getDisplayValues().slice(1).filter(function (x) { return x[15] === s.code; }).map(function (x) {
    return { pid: x[0], g: x[1], title: x[2], start: x[4], last: x[5], seen: Number(x[6]) || 0, total: Number(x[7]) || 0, done: x[8] === '예', mins: Number(x[9]) || 0, hints: Number(x[10]) || 0, answer: x[11], insight: x[12], toMaker: x[13], journal: !!x[14] };
  }).reverse();
  const sw = sheet(WORKS), n = sw ? sw.getLastRow() - 1 : 0, mine = [];
  if (n > 0) { const a = sw.getRange(2, 1, n, 13).getDisplayValues(), b = sw.getRange(2, 15, n, 1).getDisplayValues(); for (let i = n - 1; i >= 0; i--) if (b[i][0] === s.code) { const w = brief(a[i].concat(['', ''])); w.at = a[i][5]; w.state = a[i][6]; mine.push(w); } }
  return { ok: true, student: { code: s.code, no: s.no, nick: s.nick }, room: r.code, name: r.name, plays: plays, works: mine };
}
function check(d) { return teacher(d.key) ? { ok: true } : no('key'); }
function mkRoom(d) {
  if (!teacher(d.key)) return no('key');
  const name = line(d.name, 30);
  if (!name) return no('bad');
  return locked(function () {
    const s = sheet(ROOMS), v = s.getDataRange().getDisplayValues();
    if (v.length > 200) return no('full');
    let code = String(d.code || '').replace(/\s/g, '');
    if (code) {
      if (!/^[가-힣A-Za-z0-9]{1,10}$/.test(code)) return no('codebad');
      if (v.some(function (x) { return String(x[0]).replace(/\s/g, '').toUpperCase() === code.toUpperCase(); })) return no('codetaken');
    } else do code = '숲' + digits(5); while (v.some(function (x) { return x[0] === code; }));
    s.appendRow([code, name, '예', '', '']);
    if (!s.getRange(1, 5).getDisplayValue()) s.getRange(1, 5).setValue('수업 (게임 코드, s:이야기 이름)');
    return { ok: true, code: code };
  });
}
function setRoom(d) {
  if (!teacher(d.key)) return no('key');
  const c = String(d.room || '').replace(/\s/g, '');
  return locked(function () {
    const s = sheet(ROOMS), v = s.getDataRange().getDisplayValues();
    for (let i = 1; i < v.length; i++) if (c && v[i][0].replace(/\s/g, '') === c) {
      const name = line(d.name, 30) || v[i][1], L = lessonList(Array.isArray(d.lessons) ? d.lessons.join(',') : '');
      s.getRange(i + 1, 2, 1, 2).setValues([[name, d.on === false ? '아니요' : '예']]);
      s.getRange(i + 1, 5).setValue(L.join(','));
      if (!s.getRange(1, 5).getDisplayValue()) s.getRange(1, 5).setValue('수업 (게임 코드, s:이야기 이름)');
      return { ok: true };
    }
    return no('room');
  });
}
function over(k, max) { const c = CacheService.getScriptCache(), n = Number(c.get('n' + k) || 0); if (n >= max) return true; c.put('n' + k, String(n + 1), 21600); return false; }
function id(s) { return /^[a-z0-9]{10,40}$/.test(s || '') ? s : ''; }
function no(why) { return { ok: false, why: why }; }
function locked(f) { const l = LockService.getScriptLock(); l.waitLock(25000); try { const r = f(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }

/* ---------- 도구 ---------- */
let book_ = null;
function sheet(name) { if (!book_) book_ = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BOOK')); return book_.getSheetByName(name); }
function rows(name, cols) { const s = sheet(name), n = s ? s.getLastRow() - 1 : 0; return n > 0 ? s.getRange(2, 1, n, cols || HEADS[name][0].length).getDisplayValues() : []; }
// 작품 목록. 작은 그림은 무거워서 보여 줄 작품이 있는 줄만 읽는다
function works(want, max, thumbs) {
  const v = rows(WORKS, 13), hit = [];
  for (let i = v.length - 1; i >= 0 && hit.length < max; i--) if (want(v[i])) hit.push(i);
  const top = hit.slice(0, thumbs), low = top[top.length - 1];
  const t = top.length ? sheet(WORKS).getRange(low + 2, 14, top[0] - low + 1, 1).getDisplayValues() : [];
  return hit.map(function (i, k) { v[i][13] = k < top.length ? t[i - low][0] : ''; return v[i]; });
}
// 나중에 더한 탭은 처음 쓸 때 만든다. 그래서 setup 을 다시 실행하지 않아도 된다
function tab(name) {
  let s = sheet(name);
  if (!s) {
    s = book_.insertSheet(name); head(s, HEADS[name][0], HEADS[name][1]);
    if (name === WORKS) s.hideColumns(14);
    const c = sheet(ROOMS).getRange(1, 4); if (!c.getDisplayValue()) c.setValue('작품 바로 걸기 (예/아니요)');
  }
  return s;
}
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
// 사람이 읽을 글: 물음표와 따옴표는 두고, 수식으로 읽히는 첫 글자만 없앤다
function line(s, n) { return String(s || '').replace(/[\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').replace(/^[\s=+\-@]+/, '').trim().slice(0, n); }
function pick(n) { let s = ''; while (s.length < n) s += ABC[Math.floor(Math.random() * ABC.length)]; return s; }
function digits(n) { let s = ''; while (s.length < n) s += Math.floor(Math.random() * 10); return s; }
function now() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'); }
function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
