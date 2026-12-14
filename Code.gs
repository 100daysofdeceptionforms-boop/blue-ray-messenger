// ===== 100일의 거짓말 질문함 Apps Script (카톡 컨셉 v6 · 알림 포함) =====
// 질문 시트: id, to, body, from, pin, createdAt, likes
// 댓글 시트: cid, letterId, from, pin, body, createdAt
// 구독 시트: endpoint, nick, p256dh, auth, createdAt
//
// 스크립트 속성 (프로젝트 설정 → 스크립트 속성):
//   ADMIN_PW   운영자 비밀번호 (직접 정해서 넣어 주세요)
//   PUSH_URL   알림 서버 주소 (Vercel 배포 주소, 예: https://내프로젝트.vercel.app)
//   VAPID_PUBLIC, VAPID_PRIVATE  → setupPush() 를 실행하면 자동으로 채워져요

const ADMIN_PW = () => PropertiesService.getScriptProperties().getProperty('ADMIN_PW');
const PROP = k => PropertiesService.getScriptProperties().getProperty(k);
const isAdmin = pw => !!ADMIN_PW() && String(pw) === ADMIN_PW();
const isPin = p => /^\d{4}$/.test(String(p));
const same = (a, b) => String(a).trim().toLowerCase() === String(b).trim().toLowerCase();

function qSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('질문');
  if (!sh) { sh = ss.insertSheet('질문'); sh.appendRow(['id', 'to', 'body', 'from', 'pin', 'createdAt', 'likes']); }
  return sh;
}
function cSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('댓글');
  if (!sh) { sh = ss.insertSheet('댓글'); sh.appendRow(['cid', 'letterId', 'from', 'pin', 'body', 'createdAt']); }
  return sh;
}
function subSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('구독');
  if (!sh) { sh = ss.insertSheet('구독'); sh.appendRow(['endpoint', 'nick', 'p256dh', 'auth', 'createdAt']); }
  return sh;
}
// 처음 한 번만 실행하면 시트를 미리 만들어 둡니다.
function setup() { qSheet(); cSheet(); subSheet(); }

function rows(sh) { const v = sh.getDataRange().getValues(); v.shift(); return v; }
function rowOf(sh, id) {
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) return i + 1;
  return 0;
}
/* 시트가 0으로 시작하는 4자리 숫자를 숫자로 바꿔도(예: 0123 -> 123) 같은 비번으로 인식하도록 맞춰요 */
function pinOf(v) { return String(v).replace(/\D/g, '').padStart(4, '0'); }
function nickPin(nick) {
  const r = rows(qSheet()).find(x => same(x[3], nick));
  return r ? pinOf(r[4]) : null;
}

/* ===== 알림 ===== */
// 처음 한 번만 실행: 알림 서버(Vercel)에서 열쇠를 받아 저장합니다. PUSH_URL 을 먼저 넣어 두세요.
function setupPush() {
  const base = PROP('PUSH_URL');
  if (!base) throw new Error('PUSH_URL 속성을 먼저 넣어 주세요.');
  const r = JSON.parse(UrlFetchApp.fetch(base + '/api/push?action=keys', { muteHttpExceptions: true }).getContentText());
  if (!r.publicKey || !r.privateKey) throw new Error('열쇠를 받지 못했어요.');
  const sp = PropertiesService.getScriptProperties();
  sp.setProperties({ VAPID_PUBLIC: r.publicKey, VAPID_PRIVATE: r.privateKey });
  return 'OK';
}
function sendPush(nick, title, body, url) {
  try {
    const base = PROP('PUSH_URL'), pub = PROP('VAPID_PUBLIC'), priv = PROP('VAPID_PRIVATE');
    if (!base || !pub || !priv) return;
    const sh = subSheet(), v = sh.getDataRange().getValues();
    const targets = [];
    for (let i = 1; i < v.length; i++) if (same(v[i][1], nick)) targets.push({ row: i + 1, sub: { endpoint: String(v[i][0]), keys: { p256dh: String(v[i][2]), auth: String(v[i][3]) } } });
    if (!targets.length) return;
    const payload = JSON.stringify({ title: title, body: body, tag: 'q100-' + Date.now(), url: url || './index.html#alerts' });
    const messages = targets.map(t => ({ sub: t.sub, payload: payload }));
    const res = UrlFetchApp.fetch(base + '/api/push', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ vapid: { publicKey: pub, privateKey: priv, subject: 'mailto:admin@example.com' }, messages: messages })
    });
    const out = JSON.parse(res.getContentText());
    // 기기에서 구독을 해제했으면(404/410) 목록에서 지워요
    const dead = [];
    (out.results || []).forEach((code, i) => { if (code === 404 || code === 410) dead.push(targets[i].row); });
    dead.sort((x, y) => y - x).forEach(r => sh.deleteRow(r));
  } catch (err) { /* 알림이 실패해도 댓글은 저장돼요 */ }
}

function handle(d) {
  switch (d.action) {
    case 'login': {
      if (d.admin !== undefined) return { ok: isAdmin(d.admin) };
      const p = nickPin(d.nick);
      return { ok: p !== null && p === pinOf(d.pin), exists: p !== null };
    }
    case 'post': {
      if (!isPin(d.pin)) return { ok: false, error: 'pin' };
      const p = nickPin(d.from);
      if (p !== null && p !== pinOf(d.pin)) return { ok: false, error: 'taken' };
      const id = Utilities.getUuid();
      qSheet().appendRow([id, d.to, d.body, d.from, String(d.pin), new Date().toISOString(), 0]);
      return { ok: true, id: id };
    }
    case 'update': {
      const sh = qSheet(), r = rowOf(sh, d.id);
      if (!r) return { ok: false };
      const row = sh.getRange(r, 1, 1, 5).getValues()[0];
      if (!same(row[3], d.nick) || pinOf(row[4]) !== pinOf(d.pin)) return { ok: false };
      sh.getRange(r, 3).setValue(d.body);
      return { ok: true };
    }
    case 'delete': {
      if (!isAdmin(d.admin)) return { ok: false, error: 'auth' };
      const sh = qSheet(), r = rowOf(sh, d.id);
      if (r) sh.deleteRow(r);
      const cs = cSheet(), v = cs.getDataRange().getValues();
      for (let i = v.length - 1; i >= 1; i--) if (String(v[i][1]) === String(d.id)) cs.deleteRow(i + 1);
      return { ok: true };
    }
    case 'like': {
      const sh = qSheet(), r = rowOf(sh, d.id);
      if (!r) return { ok: false };
      const cur = Number(sh.getRange(r, 7).getValue()) || 0;
      const next = Math.max(0, cur + (Number(d.delta) > 0 ? 1 : -1));
      sh.getRange(r, 7).setValue(next);
      return { ok: true, likes: next };
    }
    case 'comment': {
      if (!isPin(d.pin)) return { ok: false, error: 'pin' };
      const p = nickPin(d.from);
      if (p !== null && p !== pinOf(d.pin)) return { ok: false, error: 'taken' };
      const sh = qSheet(), r = rowOf(sh, d.id);
      if (!r) return { ok: false, error: 'not_found' };
      const cid = Utilities.getUuid();
      cSheet().appendRow([cid, d.id, d.from, String(d.pin), d.body, new Date().toISOString()]);
      const author = String(sh.getRange(r, 4).getValue());
      if (!same(author, d.from)) sendPush(author, '내 질문에 새 댓글이 달렸어요', String(d.from) + ': ' + String(d.body).slice(0, 60), './index.html#alerts');
      return { ok: true, cid: cid };
    }
    case 'subscribe': {
      if (!d.sub || !d.sub.endpoint || !d.sub.keys) return { ok: false, error: 'sub' };
      const p = nickPin(d.nick);
      if (p === null || p !== pinOf(d.pin)) return { ok: false, error: 'auth' };
      const sh = subSheet(), v = sh.getDataRange().getValues();
      for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(d.sub.endpoint)) sh.deleteRow(i + 1);
      sh.appendRow([String(d.sub.endpoint), String(d.nick), String(d.sub.keys.p256dh), String(d.sub.keys.auth), new Date().toISOString()]);
      return { ok: true };
    }
    case 'delcomment': {
      if (!isAdmin(d.admin)) return { ok: false, error: 'auth' };
      const cs = cSheet(), r = rowOf(cs, d.cid);
      if (r) cs.deleteRow(r);
      return { ok: true };
    }
    case 'translate': {
      // 구글 LanguageApp 번역 (별도 API 키 필요 없음)
      const sh = qSheet(), r = rowOf(sh, d.id);
      if (!r) return { ok: false, error: 'not_found' };
      const body = String(sh.getRange(r, 3).getValue()).replace(/^\[[^\]]*\]\s*/, '');
      const map = { ko: 'ko', en: 'en', ja: 'ja', zh: 'zh-CN' };
      const to = map[d.to];
      if (!to) return { ok: false, error: 'bad_lang' };
      return { ok: true, text: LanguageApp.translate(body, '', to) };
    }
    default:
      return { ok: false, error: 'unknown_action' };
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    return json(handle(JSON.parse(e.postData.contents)));
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  } finally {
    // 쓰기가 일어났으니 저장해 둔 목록을 버려서 다음 조회에 바로 반영되게 함
    try { CacheService.getScriptCache().remove(LETTERS_KEY); } catch (x) {}
    try { lock.releaseLock(); } catch (x) {}
  }
}

const LETTERS_KEY = 'letters_v2';
function doGet(e) {
  try {
    const action = e && e.parameter && e.parameter.action;
    if (action === 'vapid') return json({ ok: true, publicKey: PROP('VAPID_PUBLIC') || '' });
    const cache = CacheService.getScriptCache();
    const hit = cache.get(LETTERS_KEY);
    if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
    // 댓글을 질문 id별로 한 번에 묶어 둠 (질문마다 전체 댓글을 뒤지지 않게)
    const byLetter = {};
    rows(cSheet()).forEach(c => {
      const k = String(c[1]);
      (byLetter[k] = byLetter[k] || []).push({ id: c[0], from: c[2], body: c[4], createdAt: c[5] });
    });
    const letters = rows(qSheet()).map(x => ({
      id: x[0], to: x[1], body: x[2], from: x[3], createdAt: x[5], likes: Number(x[6]) || 0,
      comments: byLetter[String(x[0])] || []
    }));
    const out = JSON.stringify({ ok: true, letters: letters });
    try { cache.put(LETTERS_KEY, out, 20); } catch (x) { /* 목록이 너무 크면 저장을 건너뜀 */ }
    return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  }
}

/* ===================== 배우별 시트 (질문 시트를 자동으로 나눠 보여줌) =====================
 * 한 번만 실행: 편집기에서 setupByActor 선택 → 실행 → 권한 허용.
 * '질문' 시트에 새 질문이 들어오면 배우별 탭에 자동으로 나타납니다 (FILTER 수식).
 * 새 배우를 추가하면 ACTOR_TABS 목록에 이름을 넣고 setupByActor 를 다시 실행하세요.
 */
// 탭 구성: 한 사람(또는 한 항목)당 탭 하나, 받는 사람(B열) 값으로 거른다
const SINGLE_TABS = [
  {name: '김유정', key: '김유정'},
  {name: '박진영', key: '박진영'},
  {name: '김현주', key: '김현주'},
  {name: '이무생', key: '이무생'},
  {name: '진선규', key: '진선규'},
  {name: '커플인터뷰_김유정박진영', key: '김유정·박진영'},
  {name: '커플인터뷰_김현주이무생', key: '김현주·이무생'},
  {name: '유인식감독님', key: '유인식감독님'},
  {name: '김윤진감독님', key: '김윤진감독님'},
  {name: '류보리작가님', key: '류보리작가님'},
  {name: '기타제작진', key: '기타 제작진'},
  {name: '백거짓에게궁금한점', key: '백거짓에게궁금한점'}
];
// 제작진: 음악감독님~의상팀 질문을 한 탭에
const STAFF_KEYS = ['음악감독님', '촬영감독님', '소품팀', '미술팀', '의상팀'];
function setupByActor() {
  const ss = SpreadsheetApp.getActive();
  const q = "'" + qSheet().getName() + "'!";
  const data = "{" + [q+"A2:A", q+"B2:B", q+"C2:C", q+"D2:D", q+"F2:F", q+"G2:G"].join(",") + "}";
  const header = ['id', '받는 사람', '질문', '보낸 사람', '보낸 시각', '좋아요'];
  const sheetFor = name => {
    let sh = ss.getSheetByName(name);
    if (sh) sh.clear(); else sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(3, 420);
    return sh;
  };
  // 1) 배우·커플·감독·작가·기타제작진·백거짓에게 궁금한 점: 탭마다 따로
  SINGLE_TABS.forEach(t => {
    const sh = sheetFor(t.name);
    sh.getRange(2, 1).setFormula("=IFERROR(FILTER(" + data + ", " + q + "B2:B=\"" + t.key + "\"),\"\")");
  });
  // 2) 제작진(음악감독님~의상팀): 한 탭
  const keyList = '{' + STAFF_KEYS.map(k => '"' + k + '"').join(';') + '}';
  const staff = sheetFor('제작진');
  staff.getRange(2, 1).setFormula("=IFERROR(FILTER(" + data + ", ISNUMBER(MATCH(" + q + "B2:B, " + keyList + ", 0))),\"\")");
  // 3) 그 외 인물: 전부 한 탭, 받는 사람 이름을 따로 빼서 표시
  const etc = sheetFor('그 외 인물');
  etc.getRange(2, 1).setFormula("=IFERROR(FILTER({" + q + "A2:A, ARRAYFORMULA(IFERROR(REGEXEXTRACT(" + q + "C2:C, \"받는 분: ([^\\]]+)\"), \"\")), ARRAYFORMULA(REGEXREPLACE(" + q + "C2:C, \"^\\[받는 분: [^\\]]*\\] \", \"\")), " + q + "D2:D, " + q + "F2:F, " + q + "G2:G}, " + q + "B2:B=\"free\"),\"\")");
}

// 예전에 만든 탭을 정리한다. 남길 탭 목록에 없는 탭만 삭제한다.
// 1) cleanupTabs_dryRun 으로 지워질 탭 이름을 먼저 확인(실행 로그)
// 2) 맞으면 cleanupTabs 실행 (되돌릴 수 없음)
function keepTabNames_() {
  const keep = [qSheet().getName()];
  SINGLE_TABS.forEach(t => keep.push(t.name));
  keep.push('제작진', '그 외 인물');
  return keep;
}
function cleanupTabs_dryRun() {
  const keep = keepTabNames_();
  SpreadsheetApp.getActive().getSheets().forEach(sh => {
    if (!keep.includes(sh.getName())) Logger.log('지워질 탭: ' + sh.getName());
  });
}
function cleanupTabs() {
  const ss = SpreadsheetApp.getActive();
  const keep = keepTabNames_();
  const targets = ss.getSheets().filter(sh => !keep.includes(sh.getName()));
  if (ss.getSheets().length - targets.length < 1) throw new Error('남는 탭이 없어서 중단합니다.');
  targets.forEach(sh => { Logger.log('삭제: ' + sh.getName()); ss.deleteSheet(sh); });
}
