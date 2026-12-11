/**
 * 교육활동 특기사항 모음 - 구글 시트 서버 (Apps Script)
 *
 * 이 코드는 구글 시트에 붙어서 동작합니다. 설치 방법은 README.md를 보세요.
 * 자료는 이 스프레드시트의 '활동', '기록', '부서' 시트에 저장됩니다.
 */

// 모든 선생님이 함께 쓰는 암호입니다. 바꾸려면 여기만 고치고 '새 배포'를 다시 하세요.
const PASSWORD = '1511926';

const SH = { acts: '활동', recs: '기록', depts: '부서' };
const HEAD = {
  acts: ['id', '활동명', '영역', '부서', '담당교사', '기간', '시간', '등록일시', '학생수'],
  recs: ['활동id', '학년', '반', '번호', '이름', '특기사항'],
  depts: ['부서']
};

function doGet() {
  return out({ ok: true, msg: '교육활동 특기사항 모음 서버가 동작 중입니다.' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: '잘못된 요청입니다.' }); }
  const fn = ACTIONS[req.action];
  if (!fn) return out({ ok: false, error: '알 수 없는 요청입니다.' });
  // 부서 이름 목록만 암호 없이 볼 수 있습니다(들어가기 화면의 부서 고르기용).
  if (req.action !== 'depts' && String(req.pw) !== PASSWORD) return out({ ok: false, code: 'pw', error: '암호가 맞지 않습니다.' });
  try { return out(Object.assign({ ok: true }, fn(req))); }
  catch (err) { return out({ ok: false, error: String((err && err.message) || err) }); }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet(k) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SH[k]);
  if (!s) { s = ss.insertSheet(SH[k]); s.appendRow(HEAD[k]); s.setFrozenRows(1); }
  return s;
}
function rows(k) {
  const s = sheet(k), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, HEAD[k].length).getValues();
}
const dk = s => String(s || '').replace(/\s/g, '');
// 글자로 저장해서 '12/22'가 날짜로 바뀌거나 '='로 시작하는 문구가 수식이 되지 않게 합니다.
const q = v => "'" + String(v == null ? '' : v);
const str = v => String(v == null ? '' : v).trim();
function withLock(f) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return f(); } finally { l.releaseLock(); }
}

function deptNames() {
  return rows('depts').map(r => str(r[0])).filter(Boolean);
}
function addDeptRaw(name) {
  name = str(name);
  if (!name) return;
  if (deptNames().some(d => dk(d) === dk(name))) return;
  sheet('depts').appendRow([q(name)]);
}
function actMap() {
  const m = {};
  rows('acts').forEach(r => {
    if (!r[0]) return;
    m[r[0]] = { id: String(r[0]), act: str(r[1]), area: str(r[2]), dept: str(r[3]), tch: str(r[4]), per: str(r[5]), hr: str(r[6]), at: r[7] instanceof Date ? r[7].getTime() : 0, count: Number(r[8]) || 0 };
  });
  return m;
}

const ACTIONS = {
  depts() { return { depts: deptNames() }; },

  login() { return { depts: deptNames() }; },

  addDept(r) { withLock(() => addDeptRaw(r.name)); return { depts: deptNames() }; },

  // 담임: 고른 반의 기록만 돌려줍니다.
  classRecs(r) {
    const g = Number(r.g), c = Number(r.c), acts = actMap();
    const recs = rows('recs').filter(x => Number(x[1]) === g && Number(x[2]) === c && acts[x[0]]).map(x => {
      const a = acts[x[0]];
      return { aid: String(x[0]), g, c, n: Number(x[3]), name: str(x[4]), text: str(x[5]), act: a.act, area: a.area, dept: a.dept, tch: a.tch, per: a.per, hr: a.hr };
    });
    return { recs };
  },

  // 등록된 활동 목록(학생 기록은 빼고).
  listActs() { return { acts: Object.values(actMap()) }; },

  // 같은 부서만 활동의 학생 기록 전체를 봅니다.
  getAct(r) {
    const a = actMap()[r.id];
    if (!a) throw new Error('활동을 찾을 수 없습니다.');
    if (dk(a.dept) !== dk(r.dept)) throw new Error('다른 부서 자료는 볼 수 없습니다.');
    const list = rows('recs').filter(x => String(x[0]) === a.id).map(x => ({ g: Number(x[1]), c: Number(x[2]), n: Number(x[3]), name: str(x[4]), text: str(x[5]) }));
    return { act: a, rows: list };
  },

  addAct(r) {
    const m = r.meta || {}, list = Array.isArray(r.rows) ? r.rows : [];
    if (!str(m.act)) throw new Error('활동명이 없습니다.');
    if (!str(m.dept)) throw new Error('담당 부서가 없습니다.');
    const good = list.filter(x => [1, 2, 3].indexOf(Number(x.g)) >= 0 && Number(x.c) >= 1 && Number(x.c) <= 30 && Number(x.n) >= 1 && str(x.text));
    if (!good.length) throw new Error('등록할 학생 기록이 없습니다.');
    const id = 'a' + Date.now() + Math.floor(Math.random() * 1000);
    withLock(() => {
      sheet('acts').appendRow([id, q(m.act), q(m.area), q(m.dept), q(m.tch), q(m.per), q(m.hr), new Date(), good.length]);
      const s = sheet('recs');
      s.getRange(s.getLastRow() + 1, 1, good.length, 6).setValues(good.map(x => [id, Number(x.g), Number(x.c), Number(x.n), q(x.name), q(x.text)]));
      addDeptRaw(m.dept);
    });
    return { id, count: good.length };
  },

  delAct(r) {
    withLock(() => {
      const s = sheet('acts'), data = rows('acts');
      const i = data.findIndex(x => String(x[0]) === String(r.id));
      if (i < 0) throw new Error('활동을 찾을 수 없습니다.');
      if (dk(data[i][3]) !== dk(r.dept)) throw new Error('다른 부서 자료는 지울 수 없습니다.');
      s.deleteRow(i + 2);
      const rs = sheet('recs'), all = rows('recs'), keep = all.filter(x => String(x[0]) !== String(r.id));
      if (keep.length !== all.length) {
        rs.getRange(2, 1, all.length, 6).clearContent();
        if (keep.length) rs.getRange(2, 1, keep.length, 6).setValues(keep.map(x => [x[0], x[1], x[2], x[3], q(x[4]), q(x[5])]));
      }
    });
    return {};
  }
};

// 처음 한 번 실행하면 세 시트를 만들고 권한을 허용받습니다.
function setup() {
  sheet('acts'); sheet('recs'); sheet('depts');
}
