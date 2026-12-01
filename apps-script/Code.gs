/**
 * LIVE WORKS 홈페이지 문의 백엔드 (Google Apps Script)
 * - 제작 문의 → '제작문의' 시트에 저장 + 이메일 알림
 * - Q&A 글쓰기 → 'QnA' 시트에 저장 + 이메일 알림
 * - Q&A 답변: 'QnA' 시트의 '답변' 칸에 내용을 입력하면 홈페이지에 표시됩니다.
 * 설치 방법은 apps-script/README.md 참고.
 */

// 알림 받을 이메일. 비워두면 이 스크립트를 배포한 Google 계정으로 발송됩니다.
const NOTIFY_EMAIL = 'kimsucc30@gmail.com';

const INQ = '제작문의';
const QNA = 'QnA';
const INQ_HEAD = ['접수일시', '프로젝트', '이메일', '연락처', '회사/담당자', '예산', '일정', '내용'];
const QNA_HEAD = ['ID', '작성일시', '작성자', '제목', '내용', '비밀글(Y/N)', '비밀번호(해시)', '답변', '답변일시'];

function doPost(e) {
  try {
    const d = JSON.parse((e.postData && e.postData.contents) || '{}');
    if (d.website) return out({ ok: true }); // 스팸 봇(숨김 필드 입력) 무시
    switch (d.action) {
      case 'inquiry': return out(saveInquiry(d));
      case 'question': return out(saveQuestion(d));
      case 'list': return out(listQna(d));
      case 'view': return out(viewQna(d));
    }
    return out({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  }
}

function doGet() {
  return out({ ok: true, service: 'liveworks-contact' });
}

// 시트에서 '답변' 칸을 수정하면 답변일시를 자동 기록 (설치형 트리거 불필요: 단순 onEdit)
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== QNA || e.range.getRow() < 2) return;
  if (e.range.getColumn() === 8) {
    sh.getRange(e.range.getRow(), 9).setValue(e.value ? new Date() : '');
  }
}

/* ---------- 제작 문의 ---------- */
function saveInquiry(d) {
  const email = clean(d.email, 120);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('invalid_email');
  const tel = String(d.tel || '').replace(/[^0-9-]/g, '').slice(0, 20);
  const row = [
    new Date(),
    clean(d.projects, 300),
    email,
    tel ? "'" + tel : '',
    clean(d.company, 100),
    clean(d.budget, 50),
    clean(d.schedule, 50),
    clean(d.message, 3000),
  ];
  withLock(() => sheet(INQ, INQ_HEAD).appendRow(row));
  const body = INQ_HEAD.map((h, i) => h + ': ' + plain(row[i])).join('\n');
  notify('[LIVE WORKS] 새 제작 문의 - ' + (plain(row[4]) || email), body, email);
  return { ok: true };
}

/* ---------- Q&A ---------- */
function saveQuestion(d) {
  const name = clean(d.name, 20);
  const title = clean(d.title, 80);
  const content = clean(d.content, 3000);
  const pw = String(d.password || '');
  if (!name || !title || !content) throw new Error('missing_fields');
  if (pw.length < 4 || pw.length > 30) throw new Error('bad_password_format');
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  const secret = d.secret !== false;
  withLock(() => sheet(QNA, QNA_HEAD).appendRow([id, new Date(), name, title, content, secret ? 'Y' : 'N', hash(pw, id), '', '']));
  notify('[LIVE WORKS] 새 Q&A 글 - ' + plain(title),
    '작성자: ' + plain(name) + '\n비밀글: ' + (secret ? 'Y' : 'N') + '\n제목: ' + plain(title) + '\n\n' + plain(content) +
    '\n\n답변은 시트의 QnA 탭 \'답변\' 칸에 입력하면 홈페이지에 표시됩니다.');
  return { ok: true, id: id };
}

function listQna(d) {
  const q = String(d.q || '').trim().toLowerCase().slice(0, 50);
  const per = Math.min(Math.max(Number(d.per) || 10, 1), 50);
  const page = Math.max(Number(d.page) || 1, 1);
  let all = qnaRows();
  if (q) {
    all = all.filter(r => r.name.toLowerCase().indexOf(q) > -1 ||
      (!r.secret && (r.title + ' ' + r.content).toLowerCase().indexOf(q) > -1));
  }
  const items = all.slice((page - 1) * per, page * per).map(r => {
    const o = { id: r.id, date: fmt(r.date), name: mask(r.name), secret: r.secret, answered: !!r.answer };
    if (!r.secret) { o.title = r.title; o.content = r.content; o.answer = r.answer; }
    return o;
  });
  return { ok: true, total: all.length, items: items };
}

function viewQna(d) {
  const id = String(d.id || '').slice(0, 20);
  const cache = CacheService.getScriptCache();
  const key = 'try_' + id;
  const tries = Number(cache.get(key) || 0);
  if (tries >= 10) throw new Error('too_many_attempts');
  const r = qnaRows().find(x => x.id === id);
  if (!r) throw new Error('not_found');
  if (r.secret && hash(String(d.password || ''), id) !== r.hash) {
    cache.put(key, String(tries + 1), 600);
    throw new Error('bad_password');
  }
  return { ok: true, item: { title: r.title, content: r.content, answer: r.answer } };
}

/* ---------- 유틸 ---------- */
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function qnaRows() {
  const sh = sheet(QNA, QNA_HEAD);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, QNA_HEAD.length).getValues()
    .filter(r => r[0])
    .map(r => ({
      id: String(r[0]), date: r[1], name: String(r[2]), title: String(r[3]), content: String(r[4]),
      secret: String(r[5]).trim().toUpperCase() !== 'N', hash: String(r[6]), answer: String(r[7] || ''),
    }))
    .reverse();
}

function sheet(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  return sh;
}

// 시트 수식 주입 방지 + 길이 제한
function clean(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function plain(v) { return v instanceof Date ? fmt(v, true) : String(v).replace(/^'/, ''); }

function hash(pw, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + ':' + pw, Utilities.Charset.UTF_8));
}

function mask(name) {
  return name.length <= 1 ? name : name.charAt(0) + '*'.repeat(Math.min(name.length - 1, 3));
}

function fmt(d, withTime) {
  return d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', withTime ? 'yyyy.MM.dd HH:mm' : 'yyyy.MM.dd') : String(d);
}

function withLock(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(10000);
  try { return fn(); } finally { l.releaseLock(); }
}

function notify(subject, body, replyTo) {
  try {
    const to = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
    const opt = { name: 'LIVE WORKS 홈페이지' };
    if (replyTo) opt.replyTo = replyTo;
    MailApp.sendEmail(to, subject, body + '\n\n시트에서 보기: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl(), opt);
  } catch (err) {
    console.error('메일 발송 실패', err); // 저장은 이미 완료됐으므로 접수는 성공 처리
  }
}
