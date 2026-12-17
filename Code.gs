/***** Reading Journal – 앱스 스크립트 *****
 * 설치 (처음 한 번)
 *  1) 구글 시트를 새로 만들고 [확장 프로그램 → Apps Script]에 이 코드를 통째로 붙여 넣고 저장해요.
 *  2) [배포 → 새 배포 → 웹 앱] 실행: 나 / 액세스 권한: 모든 사용자 → 배포 → 권한 허용
 *  3) 나온 웹 앱 주소(…/exec)를 독서 기록 사이트의 '내 시트 주소' 칸에 넣고,
 *     닉네임과 비밀번호를 정해 열기 → 처음 넣은 비밀번호가 그대로 내 비밀번호(스크립트 속성 TOKEN)가 돼요.
 *  (선택) 줄거리 요약을 쓰려면 [프로젝트 설정 ⚙ → 스크립트 속성]에 GEMINI_KEY = Gemini API 키 를 넣어요.
 * 코드를 고쳐 붙여 넣은 뒤에는 [배포 관리 → 연필 → 새 버전 → 배포]를 해야 반영돼요. 주소는 그대로예요.
 * 표지·책등·쪽수·책 소개·장르는 키 없이 알라딘 웹페이지에서 읽어 와요.
 */
// 비밀번호와 Gemini 키는 코드가 아니라 [프로젝트 설정 ⚙ → 스크립트 속성]에 저장해요.
// 그래서 이 코드를 새로 붙여 넣어도 비밀번호가 바뀌지 않아요.
//   속성 TOKEN = 웹에서 입력하는 비밀번호 / 속성 GEMINI_KEY = Gemini API 키
const PROPS_ = PropertiesService.getScriptProperties();
const TOKEN = PROPS_.getProperty('TOKEN') || '';
// 줄거리 요약용 Gemini API 키 (aistudio.google.com 에서 무료로 받은 키를 따옴표 안에 붙여 넣기)
const GEMINI_KEY = PROPS_.getProperty('GEMINI_KEY') || '';
const SHEET = 'books';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(['id', 'data', 'updated']); }
  return sh;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'who') { try { return out_(who_(p.code || p.c)); } catch (err) { return out_({ error: String(err) }); } }   // 짧은 친구 코드 → 친구 주소   // 주의: 'c'는 구글이 예약한 주소 이름이라 쓰면 오류 페이지가 떠요. 'code'로 받아요
  if (p.action === 'pphoto') { try { return out_(publicPhoto_(p.s, p.id)); } catch (err) { return out_({ error: String(err) }); } }   // 친구용: 공개한 문장의 필사 사진
  if (p.action === 'public') { try { return out_(publicCached_(p.s)); } catch (err) { return out_({ error: String(err) }); } }   // 친구용: 공유 코드로 공개한 것만
  const a = auth_(p.token); if (a) return out_({ error: a });
  try {
    if (p.action === 'search') return out_(search_(p.q || '', p.t || ''));
    if (p.action === 'debug') return out_(debug_(p.id || ''));
    if (p.action === 'photo') return out_(photoGet_(p.id || ''));
    if (p.action === 'plot') return out_(plotTest_(p));
    return out_(list_());
  } catch (err) { return out_({ error: String(err) }); }
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad json' }); }
  if (d.action === 'reg') { try { return out_(reg_(d)); } catch (err) { return out_({ error: String(err) }); } }   // 짧은 친구 코드 발급
  if (d.action === 'follow' && !d.token) { try { return out_(follow_(d)); } catch (err) { return out_({ error: String(err) }); } }   // 누가 나를 친구로 추가했다는 알림
  if (d.action === 'comment' && !d.token) { try { return out_(friendComment_(d)); } catch (err) { return out_({ error: String(err) }); } }   // 친구가 다는 댓글
  const a = auth_(d.token); if (a) return out_({ error: a });
  if (d.action === 'plot') return out_(plot_(d));
  if (d.action === 'share') return out_({ key: shareKey_(!!d.rotate) });
  if (d.action === 'photoPut') { try { return out_(photoPut_(d.id, d.data)); } catch (err) { return out_({ error: String(err) }); } }
  if (d.action === 'photoDel') { try { photoDel_(d.id); return out_({ ok: true }); } catch (err) { return out_({ error: String(err) }); } }
  if (d.action === 'ocr') { try { return out_(ocr_(d.data)); } catch (err) { return out_({ error: String(err) }); } }
  pubClear_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (d.action === 'save' && d.book && d.book.id) { put_(String(d.book.id), d.book); return out_({ ok: true }); }
    if (d.action === 'delete' && d.id) { del_(String(d.id)); return out_({ ok: true }); }
    if (d.action === 'comment') { return out_({ ok: true, comment: addComment_(d.on, (list_().settings || {}).nick || '나', '', d.t, true, d.re) }); }   // 내 기록에 내가 다는 답글
    if (d.action === 'delcomment' && d.id) { if (String(d.id).indexOf('__c_') === 0) del_(String(d.id)); return out_({ ok: true }); }
    if (d.action === 'delfollower' && d.code) { const r = row_('__followers'), L = r ? JSON.parse(sheet_().getRange(r, 2).getValue()) : []; put_('__followers', L.filter(function (f) { return f.code !== d.code; })); return out_({ ok: true }); }
    if (d.action === 'settings' && d.settings) { put_('__settings', d.settings); return out_({ ok: true }); }
    if (d.action === 'import' && Array.isArray(d.books)) { return out_({ ok: true, count: import_(d.books) }); }
    return out_({ error: 'unknown action' });
  } catch (err) { return out_({ error: String(err) }); }
  finally { lock.releaseLock(); }
}

function list_() {
  const v = sheet_().getDataRange().getValues();
  const books = [], comments = []; let settings = null, followers = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    let o; try { o = JSON.parse(v[i][1]); } catch (err) { continue; }
    if (String(v[i][0]) === '__settings') { settings = o; continue; }
    if (String(v[i][0]) === '__followers') { followers = Array.isArray(o) ? o : []; continue; }
    if (String(v[i][0]).indexOf('__c_') === 0) { o.id = String(v[i][0]); comments.push(o); continue; }
    if (String(v[i][0]).indexOf('__') !== 0 && o) books.push(o);
  }
  return { books: books, settings: settings, comments: comments, followers: followers, ai: !!GEMINI_KEY };
}
function row_(id) {
  const sh = sheet_(), n = sh.getLastRow();
  if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}
function put_(id, obj) {
  // 구글 시트 한 칸에는 5만 글자까지만 들어가서, 넘치면 다시 받을 수 있는 책 소개·줄거리부터 덜어 냄
  let js = JSON.stringify(obj);
  if (js.length > 49000) { obj = Object.assign({}, obj); delete obj.desc; js = JSON.stringify(obj); }
  if (js.length > 49000) { delete obj.plot; js = JSON.stringify(obj); }
  if (js.length > 49000) throw new Error('toolong');
  const sh = sheet_(), r = row_(id), vals = [[id, js, new Date()]];
  if (r) sh.getRange(r, 1, 1, 3).setValues(vals); else sh.appendRow(vals[0]);
}
function del_(id) { const r = row_(id); if (r) sheet_().deleteRow(r); }

/* 알라딘 검색 (키 없이 알라딘 웹페이지에서 읽기): 표지, 쪽수, 판형 세로(mm)
   검색 결과 페이지에는 광고·추천 상품도 섞여 있어서, 상품 페이지 제목이 적은 제목과 맞는 책만 돌려줌 */
function norm_(s) { return String(s || '').normalize('NFC').replace(/\([^)]*\)|\[[^\]]*\]/g, '').replace(/[\s\p{P}\p{S}]/gu, '').toLowerCase(); }
function search_(q, t) {
  if (!q.trim()) return { items: [] };
  t = t || q;
  const cache = CacheService.getScriptCache(), ck = 'v9:' + Utilities.base64EncodeWebSafe(q + '|' + t).slice(0, 200);
  const hit = cache.get(ck); if (hit) return JSON.parse(hit);
  let items = find_(q, t);
  if (!items.length && q !== t) items = find_(t, t);
  const out = { items: items };
  try { cache.put(ck, JSON.stringify(out), 21600); } catch (err) {}
  return out;
}
function find_(q, t) {
  const opt = { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)', 'Accept-Language': 'ko-KR,ko' } };
  const urls = [
    'https://www.aladin.co.kr/search/wsearchresult.aspx?SearchTarget=Book&SearchWord=' + encodeURIComponent(q),
    'https://www.aladin.co.kr/m/msearch.aspx?SearchTarget=Book&SearchWord=' + encodeURIComponent(q)
  ];
  const want = norm_(t);
  for (let u = 0; u < urls.length; u++) {
    let html = UrlFetchApp.fetch(urls[u], opt).getContentText();
    const k = html.indexOf('검색한 결과'); if (k > 0) html = html.slice(k);
    const ids = [], re = /ItemId=(\d{5,})/g; let m;
    while ((m = re.exec(html)) && ids.length < 10) if (ids.indexOf(m[1]) < 0) ids.push(m[1]);
    if (!ids.length) continue;
    const pages = UrlFetchApp.fetchAll(ids.map(function (id) { return Object.assign({ url: 'https://www.aladin.co.kr/shop/wproduct.aspx?ItemId=' + id }, opt); }));
    const items = [];
    pages.forEach(function (res, i) {
      try {
        const it = parse_(res.getContentText(), ids[i]); if (!it) return;
        const n = norm_(it.title);
        if (!n || !(n.indexOf(want) >= 0 || want.indexOf(n) >= 0)) return;   // 제목이 다른 책은 버림
        it.score = (n === want ? 0 : 1) + (/큰글자|세트|전\d+권/.test(it.title) ? 2 : 0);
        items.push(it);
      } catch (err) {}
    });
    if (items.length) {
      items.sort(function (a, b) { return a.score - b.score; });
      return items.slice(0, 5);
    }
  }
  return [];
}
function parse_(h, id) {
  const pick = function (r) { const x = h.match(r); return x ? decode_(x[1].trim()) : ''; };
  const cover = pick(/<meta[^>]+property="og:image"[^>]+content="([^"]+)"/i).replace(/^http:/, 'https:');
  if (!/^https:\/\/image\.aladin\.co\.kr\//.test(cover)) return null;
  const title = (pick(/<meta[^>]+property="og:title"[^>]+content="([^"]+)"/i) || pick(/<title>([^<]+)/i)).replace(/\s*\|.*$/, '');
  if (!/wletslookViewer|AddBook=|쪽/.test(h)) return null;
  const size = h.match(/(\d{2,3})\s*\*\s*(\d{2,3})\s*mm/);
  const pg = h.match(/>\s*(\d{2,4})쪽\s*</);
  return {
    title: title,
    author: author_(h),
    publisher: pick(/PublisherSearch=[^"]*"[^>]*>([^<]+)</),
    pubDate: pick(/(\d{4}-\d{2}-\d{2})/),
    desc: fullDesc_(h, id, desc_(h)) || desc_(h), genre: genre_(h, id),
    itemId: id, cover: cover, spine: spine_(h, cover),
    pages: pg ? +pg[1] : null,
    height: size ? +size[2] : null, depth: null
  };
}
const TOPS_ = ['소설/시/희곡','에세이','인문학','사회과학','과학','역사','예술/대중문화','종교/역학','경제경영','자기계발','건강/취미','건강/취미/레저','여행','요리/살림','가정/요리/뷰티','외국어','컴퓨터/모바일','만화','장르소설','청소년','어린이','유아','좋은부모','수험서/자격증','대학교재/전문서적','고전','잡지','전집/중고전집','달력/기타','초등학교참고서','중학교참고서','고등학교참고서'];
function links_(h, key) {
  const re = new RegExp(key + '[^>]*>([\\s\\S]{0,160}?)<\\/a>', 'g'); const out = []; let m;
  while ((m = re.exec(h))) {
    const t = decode_(m[1].replace(/<[^>]+>/g, '')).replace(/\s+/g, ' ').trim();
    if (t && !/접기|더보기|펼치기|열기|닫기|전체보기/.test(t)) out.push({ pos: m.index, end: re.lastIndex, t: t });
  }
  return out;
}
function genreFrom_(h) {
  // 1) 분류 경로 링크: [큰 분류] 바로 뒤에 [작은 분류] 링크가 붙어 있는 곳을 찾음
  const k = h.indexOf('주제 분류');
  const tryIn = function (part) {
    const a = links_(part, 'wbrowse\\.aspx\\?CID=\\d+');
    for (let i = 0; i < a.length - 1; i++) {
      if (TOPS_.indexOf(a[i].t) < 0) continue;
      const nx = a[i + 1];
      if (nx.pos - a[i].end > 400 || TOPS_.indexOf(nx.t) >= 0) continue;   // 메뉴처럼 큰 분류만 나열된 곳은 건너뜀
      return a[i].t === '소설/시/희곡' ? nx.t : a[i].t;
    }
    return '';
  };
  let g = k > 0 ? tryIn(h.slice(k, k + 20000)) : '';
  if (!g) g = tryIn(h);
  if (g) return g;
  // 2) 페이지 안 스크립트에 '국내도서>소설/시/희곡>한국소설' 같은 경로 글자가 있으면 사용
  const p = h.match(/(?:국내도서|외국도서)\s*(?:>|&gt;)\s*([^"'<>&]+?)\s*(?:>|&gt;)\s*([^"'<>&]+?)\s*(?:>|&gt;|["'<])/);
  if (p) return p[1].trim() === '소설/시/희곡' ? p[2].trim() : p[1].trim();
  return '';
}
function genre_(h, id) {
  let g = genreFrom_(h);
  if (!g && id) {   // 3) PC 페이지에 없으면 모바일 상품 페이지에서 한 번 더
    try { g = genreFrom_(UrlFetchApp.fetch('https://www.aladin.co.kr/m/mproduct.aspx?ItemId=' + id, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X)' } }).getContentText()); } catch (err) {}
  }
  return g;
}
function author_(h) {
  const a = links_(h, 'AuthorSearch=');
  if (a.length) return a[0].t;
  const m = h.match(/<meta[^>]+name=["']author["'][^>]+content=["']([^"']+)/i);
  return m ? decode_(m[1]).trim() : '';
}

function fullDesc_(h, id, og) {
  // 알라딘 '책소개' 전문을 가져오되, 진짜 책 소개인지(짧은 소개 문장과 겹치는지) 확인한 뒤에만 사용
  try {
    const code = (h.match(/wletslookViewer\.aspx\?ISBN=([0-9A-Za-z]+)/) || h.match(/AddBook=([0-9A-Za-z]+)/) || [])[1];
    if (!code || !og) return '';
    const res = UrlFetchApp.fetch('https://www.aladin.co.kr/shop/product/getContents.aspx?ISBN=' + code + '&name=Introduce&type=0&date=' + new Date().getHours(), {
      muteHttpExceptions: true,
      headers: { 'Referer': 'https://www.aladin.co.kr/shop/wproduct.aspx?ItemId=' + id, 'X-Requested-With': 'XMLHttpRequest', 'User-Agent': 'Mozilla/5.0' }
    });
    if (res.getResponseCode() !== 200) return '';
    let t = decode_(res.getContentText()
        .replace(/<(script|style)[\s\S]*?<\/\1>/gi, '')
        .replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li)>/gi, '\n').replace(/<[^>]+>/g, ''))
      .replace(/\r/g, '').replace(/[ \t ]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
    // 짧은 소개(og:description)의 첫 부분이 들어 있는 곳부터 잘라 씀 — 없으면 엉뚱한 내용이므로 버림
    const key = og.replace(/(\.\.\.|…)\s*$/, '').replace(/\s+/g, '').slice(0, 20);
    if (key.length < 10) return '';
    const flat = [], map = [];
    for (let k = 0; k < t.length; k++) if (!/\s/.test(t[k])) { flat.push(t[k]); map.push(k); }
    const at = flat.join('').indexOf(key);
    if (at < 0) return '';
    t = t.slice(map[at]);
    // 소개 뒤에 붙는 다른 항목은 잘라냄
    const cut = t.search(/\n\s*(목차|저자 소개|저자소개|출판사 리뷰|출판사 제공 책소개|추천글|책속에서|접기|펼치기)\s*(\n|$)/);
    if (cut > 0) t = t.slice(0, cut);
    t = t.trim();
    return t.length > og.replace(/(\.\.\.|…)\s*$/, '').length ? t.slice(0, 5000) : '';
  } catch (err) { return ''; }
}
function desc_(h) {
  const m = h.match(/<meta[^>]+property="og:description"[^>]+content="([^"]*)"/i) || h.match(/<meta[^>]+name="description"[^>]+content="([^"]*)"/i);
  return m ? decode_(m[1]).replace(/\s+/g, ' ').trim().slice(0, 1500) : '';
}
function spine_(h, cover) {
  const code = (h.match(/wletslookViewer\.aspx\?ISBN=([0-9A-Za-z]+)/) || h.match(/AddBook=([0-9A-Za-z]+)/) || [])[1];
  const path = (cover.match(/\/product\/(\d+\/\d+)\//) || [])[1];
  return code && path ? 'https://image.aladin.co.kr/product/' + path + '/spineflip/' + code + '_d.jpg' : '';
}
function decode_(s) {
  return s.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
          .replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(+n); });
}

/* 문제 확인용: ?token=…&action=debug&id=알라딘상품번호 */
function debug_(id) {
  const h = UrlFetchApp.fetch('https://www.aladin.co.kr/shop/wproduct.aspx?ItemId=' + id, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)' } }).getContentText();
  const around = function (w) { const k = h.indexOf(w); return k < 0 ? '(없음)' : h.slice(Math.max(0, k - 100), k + 700); };
  return { len: h.length, genre: genre_(h, id), author: author_(h), 주제분류: around('주제 분류'), wbrowse: around('wbrowse'), author링크: around('AuthorSearch') };
}

/* ---------- 줄거리: Gemini가 책마다 한 번 정리 (모르는 책은 지어내지 않고 비워 둠) ---------- */
// 위에서부터 차례로 시도 (붐비거나 없어진 모델은 건너뜀). 잘 되는 모델은 6시간 동안 기억해서 바로 씀
const MODELS_ = ['gemini-3.5-flash', 'gemini-3.6-flash', 'gemini-3.7-flash', 'gemini-3.8-flash', 'gemini-flash-latest', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite'];
function gem_(model, prompt, useSearch) {
  const body = { contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.2 } };
  if (useSearch) body.tools = [{ google_search: {} }];
  const t0 = Date.now();
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': GEMINI_KEY }, payload: JSON.stringify(body)
  });
  const code = res.getResponseCode(), raw = res.getContentText();
  let text = '';
  if (code === 200) {
    try {
      const c = JSON.parse(raw).candidates[0];
      text = c.content.parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('').trim();
    } catch (err) {}
  }
  return { code: code, text: text, ms: Date.now() - t0, err: code === 200 ? '' : raw.slice(0, 300) };
}
function plotPrompt_(d, src) {
  return '책: 『' + d.title + '』' + (d.author ? ' / 지은이: ' + d.author : '') + (d.publisher ? ' / 출판사: ' + d.publisher : '') + '\n' +
    (src ? '\n[알라딘·예스24·교보문고에 실린 이 책의 글 — 책 소개·출판사 리뷰·책속에서(본문 발췌) 등. 홍보 문구와 사이트 메뉴 글자가 섞여 있음]\n' + src + '\n[여기까지]\n' : '') +
    '\n위 글은 서점에 실린 이 책의 공식 소개야. 이 글과 네가 아는 내용을 바탕으로 이 책의 줄거리를 한국어로 정리해 줘.\n' +
    '- 위 글에 주인공·상황·처음 벌어지는 일이 한 줄이라도 나와 있으면 반드시 그것을 바탕으로 줄거리를 써. 네가 이 책을 몰라도 괜찮아. 다만 글에 없는 사건을 지어내지는 말 것.\n' +
    '- 아직 읽는 중인 사람이 보는 글이니 스포일러는 절대 쓰지 말 것: 결말, 반전, 누가 죽는지·떠나는지, 숨겨진 비밀의 정체, 후반부 사건은 빼고 이야기의 배경·인물·처음 벌어지는 일과 앞으로 무엇이 문제가 되는지까지만.\n' +
    '- 소설이면 배경과 주요 인물, 이야기의 출발점과 중심 갈등을 6~8문장으로, 2문단으로 나눠서.\n' +
    '- 단편집이면 수록작을 되도록 모두, 작품마다 「작품 제목」 줄을 쓰고 그 아래 설정만 1~2문장으로(결말 없이).\n' +
    '- 소설이 아닌 책(에세이·인문서 등)이면 무엇을 다루는 책인지와 흐름을 5~7문장으로.\n' +
    '- 홍보 문구, 수상 이력, 문체 칭찬, 작가 소개는 빼고 내용만.\n' +
    '- 머리말·맺음말 없이 본문만. 마크다운 기호(*, #) 쓰지 말 것.\n' +
    '- 위 글에 이야기 내용이 전혀 없고 너도 이 책을 모를 때만 UNKNOWN 한 단어로 답할 것.';
}
function plotRun_(d, log) {
  const cache = CacheService.getScriptCache();
  const good = cache.get('gmodel2');
  const order = good ? [good].concat(MODELS_.filter(function (m) { return m !== good; })) : MODELS_;
  const tidy = function (s) { return String(s).replace(/\r/g, '').replace(/[ \t]+\n/g, '\n').replace(/\n{2,}/g, '\n').trim(); };
  const al = tidy(aladinText_(d.itemId, d.desc)), os = tidy(otherStores_(d.title, d.author)), src = (al + '\n\n' + os).trim();
  if (log) { log.push('알라딘 글 ' + al.length + '자: ' + al.slice(0, 300)); log.push('다른 서점 글 ' + os.length + '자: ' + os.slice(0, 300)); }
  const prompt = plotPrompt_(d, src), start = Date.now();
  const limit = log ? 25000 : 60000;   // 확인 주소는 빨리 끝나게
  let unknown = 0, last = null;
  for (let i = 0; i < order.length && Date.now() - start < limit; i++) {
    const r = gem_(order[i], prompt, false);   // 무료 키는 구글 검색 기능이 막혀 있어서 검색 없이
    if (log) log.push(order[i] + ' ' + r.code + ' ' + r.ms + 'ms ' + (r.err || r.text.slice(0, 60)));
    if (r.code === 401 || r.code === 403) return { ok: false, code: r.code };
    if (r.code !== 200) continue;
    last = r;
    if (/UNKNOWN/i.test(r.text.slice(0, 40)) || r.text.length < 30) { if (++unknown >= 2) break; continue; }   // 모른다고 하면 다른 모델에게 한 번 더
    cache.put('gmodel2', order[i], 21600);
    return { ok: true, text: r.text };
  }
  if (last) return { ok: true, text: last.text };
  return { ok: false, code: 'all' };
}
function plot_(d) {
  if (!GEMINI_KEY) return { error: 'nokey' };
  const title = String(d.title || '').trim(); if (!title) return { plot: '' };
  const cache = CacheService.getScriptCache(), ck = 'plot7:' + Utilities.base64EncodeWebSafe(title + '|' + (d.author || '')).slice(0, 200);
  const hit = cache.get(ck); if (hit) return { plot: hit };
  const r = plotRun_({ title: title, author: d.author || '', publisher: d.publisher || '', desc: d.desc || '', itemId: d.itemId || '' });
  if (!r.ok) return { error: 'ai ' + r.code };
  let t = (r.text || '').replace(/[*#]+/g, '').replace(/\n{3,}/g, '\n\n').trim();
  if (!t || /UNKNOWN/i.test(t.slice(0, 40)) || t.length < 30) t = '';
  if (t) { try { cache.put(ck, t, 21600); } catch (err) {} }
  return { plot: t.slice(0, 5000) };
}

/* 줄거리 확인용: ?token=…&action=plot&title=책제목&author=작가 */
function plotTest_(p) {
  if (!GEMINI_KEY) return { 결과: 'GEMINI_KEY가 비어 있어요' };
  const log = [], t0 = Date.now();
  const r = plotRun_({ title: p.title || '바깥은 여름', author: p.author || '김애란', itemId: p.itemId || '' }, log);
  return { 걸린시간: Math.round((Date.now() - t0) / 1000) + '초', 성공: r.ok, 줄거리: r.text || '', 기록: log };
}

/* 알라딘 상품 페이지의 책 소개·출판사 리뷰·책속에서 등을 모아 AI에게 참고 자료로 줌 */
function aladinText_(itemId, desc) {
  const parts = []; const add = function (t) {
    t = String(t || '').replace(/\s+\n/g, '\n').replace(/[ \t ]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
    if (t.length > 60 && !parts.some(function (p) { return p.indexOf(t.slice(0, 40)) >= 0; })) parts.push(t);
  };
  const clean = function (h) {
    return decode_(String(h).replace(/<(script|style)[\s\S]*?<\/\1>/gi, '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li)>/gi, '\n').replace(/<[^>]+>/g, ''));
  };
  if (desc) add(desc);
  if (!itemId) return parts.join('\n\n').slice(0, 7000);
  try {
    const opt = { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)' } };
    const h = UrlFetchApp.fetch('https://www.aladin.co.kr/shop/wproduct.aspx?ItemId=' + itemId, opt).getContentText();
    ['책속에서', '출판사 리뷰', '출판사 제공 책소개', '줄거리'].forEach(function (w) {
      const k = h.indexOf(w); if (k > 0) add(clean(h.slice(k, k + 9000)).slice(0, 2500));
    });
    const code = (h.match(/wletslookViewer\.aspx\?ISBN=([0-9A-Za-z]+)/) || h.match(/AddBook=([0-9A-Za-z]+)/) || [])[1];
    if (code) {
      const names = ['Introduce', 'PublisherDesc', 'Phrase', 'Story', 'Review'];
      const res = UrlFetchApp.fetchAll(names.map(function (n) {
        return { url: 'https://www.aladin.co.kr/shop/product/getContents.aspx?ISBN=' + code + '&name=' + n + '&type=0&date=' + new Date().getHours(),
          muteHttpExceptions: true, headers: { 'Referer': 'https://www.aladin.co.kr/shop/wproduct.aspx?ItemId=' + itemId, 'X-Requested-With': 'XMLHttpRequest', 'User-Agent': 'Mozilla/5.0' } };
      }));
      res.forEach(function (r) { if (r.getResponseCode() === 200) add(clean(r.getContentText()).slice(0, 3000)); });
    }
  } catch (err) {}
  return parts.join('\n\n---\n\n').slice(0, 9000);
}

/* 예스24·교보문고에서도 같은 책을 찾아 책 소개·출판사 서평·책 속으로를 모음 */
function storeClean_(h) {
  let t = String(h).replace(/<(script|style|noscript)[\s\S]*?<\/\1>/gi, '');
  t = decode_(t);   // 예스24는 소개 글이 한 번 더 감싸져 있어서 먼저 풀고 태그를 지움
  t = t.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, '');
  return decode_(t).replace(/[ \t ]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
function storeGrab_(h, words) {
  const out = [];
  words.forEach(function (w) {
    let k = -1, n = 0;
    while ((k = h.indexOf(w, k + 1)) >= 0 && n < 4) {
      n++;
      const t = storeClean_(h.slice(k, k + 12000)).slice(0, 1800);
      if (t.replace(/\s/g, '').length > 80 && !out.some(function (o) { return o.indexOf(t.slice(0, 60)) >= 0 || t.indexOf(o.slice(0, 60)) >= 0; })) out.push(t);
    }
  });
  return out.join('\n\n').slice(0, 4000);
}
function otherStores_(title, author) {
  const want = norm_(title); if (!want) return '';
  const q = encodeURIComponent((title + ' ' + (author || '')).trim());
  const opt = { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36', 'Accept-Language': 'ko-KR,ko' } };
  const out = [];
  try {
    const sr = UrlFetchApp.fetchAll([
      Object.assign({ url: 'https://www.yes24.com/Product/Search?domain=BOOK&query=' + q }, opt),
      Object.assign({ url: 'https://search.kyobobook.co.kr/search?keyword=' + q + '&gbCode=TOT&target=total' }, opt)
    ]);
    const y = (sr[0].getContentText().match(/\/Product\/Goods\/(\d+)/i) || [])[1];
    const k = (sr[1].getContentText().match(/product\.kyobobook\.co\.kr\/detail\/(S\d+)/i) || [])[1];
    const reqs = [], tags = [];
    if (y) { reqs.push(Object.assign({ url: 'https://www.yes24.com/Product/Goods/' + y }, opt)); tags.push('예스24'); }
    if (k) { reqs.push(Object.assign({ url: 'https://product.kyobobook.co.kr/detail/' + k }, opt)); tags.push('교보문고'); }
    if (!reqs.length) return '';
    UrlFetchApp.fetchAll(reqs).forEach(function (r, i) {
      if (r.getResponseCode() !== 200) return;
      const h = r.getContentText();
      const tt = (h.match(/<meta[^>]+property="og:title"[^>]+content="([^"]+)"/i) || h.match(/<title>([^<]+)/i) || [])[1] || '';
      const n = norm_(decode_(tt));
      if (want.length >= 2 && n.indexOf(want) < 0) return;   // 다른 책이면 버림
      const t = storeGrab_(h, ['줄거리', '책소개', '책 소개', '출판사 리뷰', '출판사 서평', '책속으로', '책 속으로', '추천평']);
      if (t) out.push('(' + tags[i] + ')\n' + t);
    });
  } catch (err) {}
  return out.length ? '\n\n---\n\n' + out.join('\n\n---\n\n') : '';
}

/* 비밀번호 확인: 15분 동안 20번 넘게 틀리면 잠시 잠금 (아무나 비밀번호를 계속 넣어 보는 것을 막음) */
function auth_(tok) {
  const c = CacheService.getScriptCache(), n = +(c.get('fail') || 0);
  if (n >= 20) return 'locked';
  if (TOKEN && tok === TOKEN) return '';
  // 처음 쓰는 시트: 비밀번호가 아직 없으면, 처음 입력한 비밀번호(4자 이상)를 내 비밀번호로 정해요
  if (!TOKEN && tok && String(tok).length >= 4) {
    const lk = LockService.getScriptLock(); lk.waitLock(10000);
    try { if (!PROPS_.getProperty('TOKEN')) { PROPS_.setProperty('TOKEN', String(tok)); return ''; } }
    finally { lk.releaseLock(); }
    return PROPS_.getProperty('TOKEN') === tok ? '' : 'token';
  }
  c.put('fail', String(n + 1), 900);
  return 'token';
}

/* 백업 파일 불러오기: 같은 id는 덮어쓰고, 없는 것은 새로 추가 (한 번에 씀) */
function import_(list) {
  const sh = sheet_(), v = sh.getDataRange().getValues(), at = {}, now = new Date();
  for (let i = 1; i < v.length; i++) if (v[i][0]) at[String(v[i][0])] = i;
  const add = []; let n = 0;
  list.forEach(function (b) {
    if (!b || !b.id || !b.title || String(b.id).indexOf('__') === 0) return;
    const row = [String(b.id), JSON.stringify(b), now]; n++;
    if (at[row[0]] !== undefined) v[at[row[0]]] = row; else { at[row[0]] = -1; add.push(row); }
  });
  if (v.length > 1) sh.getRange(1, 1, v.length, 3).setValues(v);
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
  return n;
}

/* ---------- 친구와 공유 ----------
   공유 코드 = 이 웹 앱 주소 + 공유 키. 공유 키로는 '공개'로 표시한 것만 읽을 수 있고, 아무것도 바꿀 수 없어요. */
function shareKey_(rotate) {
  let k = PROPS_.getProperty('SHARE');
  if (!k || rotate) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 20); PROPS_.setProperty('SHARE', k); }
  return k;
}
// 친구용 공개 서재는 5분 동안 캐시해서 빨리 보내요. 내가 기록을 바꾸면 바로 지워요.
function publicCached_(s) {
  const k = PROPS_.getProperty('SHARE');
  if (!k || !s || s !== k) return { error: 'share' };
  const c = CacheService.getScriptCache(), hit = c.get('pub');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const r = public_(s), t = JSON.stringify(r);
  if (t.length < 95000) c.put('pub', t, 300);
  return r;
}
function pubClear_() { try { CacheService.getScriptCache().remove('pub'); } catch (e) {} }
// 한마디를 쓴 사람의 코드를 알아볼 수 없게 줄인 표식: 본인만 자기 한마디인지 알아봐요 (답글 알림용)
function fh_(code) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(code), Utilities.Charset.UTF_8)).slice(0, 12); }
function public_(s) {
  const k = PROPS_.getProperty('SHARE');
  if (!k || !s || s !== k) return { error: 'share' };
  const all = list_(), st = all.settings || {};
  const books = all.books.filter(function (b) { return b && b.title; }).map(function (b) {
    const o = { id: b.id, title: b.title, author: b.author || '', publisher: b.publisher || '', cover: b.cover || '', spine: b.spine || '',
      status: b.status, start: b.start || null, end: b.end || null, rating: b.rating || 0, pages: b.pages || null, genre: b.genre || '', bh: b.bh || null, thick: b.thick || null };
    if (b.olPub && b.oneLine) o.oneLine = b.oneLine;
    o.quotes = (b.quotes || []).map(function (q, i) { return { q: q, i: i }; }).filter(function (o2) { return o2.q && o2.q.pub && (o2.q.t || o2.q.ph); }).map(function (o2) {
      const q = o2.q, x = { id: q.id || ('i' + o2.i), p: q.p || '', t: q.t, d: q.d || '' }; if (q.npub && q.n) x.n = q.n; if (q.bm) x.bm = true; if (q.ph) { x.ph = q.ph; if (q.ocr) x.ocr = q.ocr; } return x;
    });
    return o;
  });
  const ids = {}; books.forEach(function (b) { ids[b.id] = 1; });
  const comments = all.comments.filter(function (c) { return ids[String(c.on).split(':')[0]]; }).map(function (c) { return { id: c.id, on: c.on, by: c.by, me: !!c.me, t: c.t, at: c.at, re: c.re || '', fh: c.from ? fh_(c.from) : '' }; });
  return { nick: st.nick || '', books: books, comments: comments };
}

/* ---------- 댓글 ----------
   on = '책id' 또는 '책id:문장id'. 친구 댓글은 서로 공유 코드를 추가한 친구만 달 수 있어요. */
function addComment_(on, by, from, t, me, re) {
  t = String(t || '').trim().slice(0, 500); on = String(on || '').slice(0, 80);
  if (!t || !on) throw new Error('empty');
  const c = { on: on, by: String(by || '친구').slice(0, 20), from: from || '', t: t, at: new Date().toISOString() };
  if (me) c.me = true;
  if (re && /^__c_\w{1,40}$/.test(String(re))) c.re = String(re);   // 답글이면 어느 한마디에 단 건지
  const id = '__c_' + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  put_(id, c); c.id = id; delete c.from; return c;
}
function friendComment_(d) {
  const k = PROPS_.getProperty('SHARE');
  if (!k || d.s !== k) return { error: 'share' };
  const fr = ((list_().settings || {}).friends || []).map(function (f) { return f.code; });
  if (!d.from || fr.indexOf(d.from) < 0) return { error: 'notfriend' };   // 내가 친구로 추가한 사람만
  const cache = CacheService.getScriptCache(), ck = 'cm:' + Utilities.base64EncodeWebSafe(d.from).slice(0, 60), n = +(cache.get(ck) || 0);
  if (n >= 60) return { error: 'toomany' };
  cache.put(ck, String(n + 1), 3600);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { pubClear_(); return { ok: true, comment: addComment_(d.on, d.nick, d.from, d.t, false, d.re) }; } finally { lock.releaseLock(); }
}

/* ---------- 필사 사진 ----------
   사진은 이 시트의 'photos' 탭에 저장해요(새 권한이 필요 없어요). 한 장을 4만 글자씩 여러 칸에 나눠 담아요. */
const PHOTO_SHEET = 'photos', PH_CHUNK_ = 40000;
function photoSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PHOTO_SHEET);
  if (!sh) { sh = ss.insertSheet(PHOTO_SHEET); sh.appendRow(['id', 'updated', 'parts']); }
  return sh;
}
function photoRow_(sh, id) {
  const n = sh.getLastRow(); if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}
function photoPut_(id, data) {
  id = String(id || ''); data = String(data || '');
  if (!/^[\w-]{4,40}$/.test(id) || !/^[A-Za-z0-9+/=]+$/.test(data)) return { error: 'bad' };
  if (data.length > 1200000) return { error: 'big' };
  const parts = []; for (let i = 0; i < data.length; i += PH_CHUNK_) parts.push(data.slice(i, i + PH_CHUNK_));
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = photoSheet_(); let r = photoRow_(sh, id);
    if (r) sh.getRange(r, 1, 1, sh.getLastColumn()).clearContent(); else r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, 3 + parts.length).setValues([[id, new Date(), parts.length].concat(parts)]);
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}
function photoGet_(id) {
  const sh = photoSheet_(), r = photoRow_(sh, String(id || '')); if (!r) return { error: 'nophoto' };
  const n = +sh.getRange(r, 3).getValue() || 0; if (!n) return { error: 'nophoto' };
  return { id: id, data: sh.getRange(r, 4, 1, n).getValues()[0].join('') };
}
function photoDel_(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const sh = photoSheet_(), r = photoRow_(sh, String(id || '')); if (r) sh.deleteRow(r); } finally { lock.releaseLock(); }
}
function publicPhoto_(s, id) {
  const k = PROPS_.getProperty('SHARE'); if (!k || !s || s !== k) return { error: 'share' };
  id = String(id || '');
  const ok = list_().books.some(function (b) { return (b.quotes || []).some(function (q) { return q && q.pub && q.ph === id; }); });
  if (!ok) return { error: 'nophoto' };   // 공개한 문장에 붙은 사진만
  return photoGet_(id);
}
// 사진 속 글자 읽기 (Gemini 키가 있을 때만)
function ocr_(data) {
  if (!GEMINI_KEY) return { error: 'nokey' };
  data = String(data || ''); if (!data) return { error: 'bad' };
  const prompt = '이 사진은 책 문장을 손으로 옮겨 쓴 필사 노트이거나 책 페이지예요. 사진 속 글자를 보이는 그대로 한국어로 옮겨 적어 주세요. 줄바꿈은 문장이 이어지면 붙여 쓰고, 설명이나 따옴표 없이 글자만 답하세요. 글자를 읽을 수 없으면 UNKNOWN 이라고만 답하세요.';
  for (let i = 0; i < MODELS_.length; i++) {
    const body = { contents: [{ parts: [{ inline_data: { mime_type: 'image/jpeg', data: data } }, { text: prompt }] }], generationConfig: { temperature: 0 } };
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + MODELS_[i] + ':generateContent', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': GEMINI_KEY }, payload: JSON.stringify(body) });
    if (res.getResponseCode() !== 200) continue;
    let t = ''; try { t = JSON.parse(res.getContentText()).candidates[0].content.parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('').trim(); } catch (e) {}
    if (t && !/^UNKNOWN$/i.test(t)) return { text: t.slice(0, 3000) };
    if (/^UNKNOWN$/i.test(t)) return { text: '' };
  }
  return { error: 'ocr' };
}

/* ---------- 나를 추가한 사람 ----------
   친구가 내 코드를 추가하면 그 사람 화면이 여기로 알려 줘요. 그 사람의 공유 코드가 진짜인지 확인한 뒤에만 남겨요. */
function follow_(d) {
  const k = PROPS_.getProperty('SHARE');
  if (!k || d.s !== k) return { error: 'share' };
  const from = String(d.from || '');
  let o = null;
  try { let b = from.replace(/^RJ-/, ''); while (b.length % 4) b += '='; o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString()); } catch (err) { return { error: 'from' }; }
  if (!o || !/^https:\/\/script\.google\.com\/(a\/macros\/[^/]+|macros)\/s\/[\w-]+\/exec$/.test(String(o.u || '')) || !/^\w{8,40}$/.test(String(o.k || ''))) return { error: 'from' };
  const cache = CacheService.getScriptCache(), ck = 'fw:' + Utilities.base64EncodeWebSafe(o.u).slice(0, 80), n = +(cache.get(ck) || 0);
  if (n >= 10) return { error: 'toomany' };
  cache.put(ck, String(n + 1), 3600);
  const chk = JSON.parse(UrlFetchApp.fetch(o.u + '?action=public&s=' + encodeURIComponent(o.k), { muteHttpExceptions: true }).getContentText() || '{}');
  if (chk.error) return { error: 'from' };
  const sc = String(d.short || '').toUpperCase(), nick = String(chk.nick || d.nick || '친구').slice(0, 20);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const r = row_('__followers'); let L = r ? JSON.parse(sheet_().getRange(r, 2).getValue() || '[]') : [];
    L = L.filter(function (f) { try { let b = String(f.code).replace(/^RJ-/, ''); while (b.length % 4) b += '='; return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString()).u !== o.u; } catch (e) { return true; } });
    L.unshift({ code: from, nick: nick, short: /^[A-Z0-9]{5}$/.test(sc) ? sc : '', at: new Date().toISOString() });
    put_('__followers', L.slice(0, 200));
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* ---------- 짧은 친구 코드 (5자리) ----------
   하연샘 앱스 스크립트가 '주소록' 역할: 코드 → 그 사람의 웹 앱 주소 + 공유 키.
   공유 키로는 그 사람이 '공개'한 것만 볼 수 있어요. */
const CODE_CH_ = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
// 제작자 고정 코드: 이 주소로 등록하면 늘 이 코드를 받아요 (O가 섞여 있어 무작위 코드와 겹치지 않아요)
const FIXED_CODES_ = { 'https://script.google.com/macros/s/AKfycbxBjXEQYRoGpEx5VN2xMikc5lZcgpIhleQvfrY8v6wZPd7-zFDcQTwOaCXK2EMs5THAEw/exec': 'HAYOM' };
function reg_(d) {
  const u = String(d.u || ''), k = String(d.k || '');
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(u) || !/^\w{8,40}$/.test(k)) return { error: 'bad' };
  // 진짜 그 사람의 공유 키인지 확인 (남의 주소로 코드를 만들 수 없게)
  const chk = JSON.parse(UrlFetchApp.fetch(u + '?action=public&s=' + encodeURIComponent(k), { muteHttpExceptions: true }).getContentText() || '{}');
  if (chk.error) return { error: 'share' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(), v = sh.getDataRange().getValues();
    let old = null;
    for (let i = 1; i < v.length; i++) if (String(v[i][0]).indexOf('__r_') === 0) { try { const o = JSON.parse(v[i][1]); if (o.u === u) { old = String(v[i][0]).slice(4); break; } } catch (e) {} }
    const fixed = FIXED_CODES_[u];
    if (fixed) {
      if (old && old !== fixed) del_('__r_' + old);
      put_('__r_' + fixed, { u: u, k: k, nick: String(d.nick || '').slice(0, 20) });
      return { code: fixed };
    }
    if (old && !d.rotate) { put_('__r_' + old, { u: u, k: k, nick: String(d.nick || '').slice(0, 20) }); return { code: old }; }
    if (old) del_('__r_' + old);
    let c = '';
    for (let t = 0; t < 20; t++) { c = ''; for (let j = 0; j < 5; j++) c += CODE_CH_[Math.floor(Math.random() * CODE_CH_.length)]; if (!row_('__r_' + c)) break; }
    put_('__r_' + c, { u: u, k: k, nick: String(d.nick || '').slice(0, 20) });
    return { code: c };
  } finally { lock.releaseLock(); }
}
function who_(c) {
  c = String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (c.length !== 5) return { error: 'nocode' };
  const cache = CacheService.getScriptCache(), n = +(cache.get('who') || 0);
  if (n > 600) return { error: 'busy' };   // 마구 찔러 보는 것을 막음
  cache.put('who', String(n + 1), 60);
  const r = row_('__r_' + c); if (!r) return { error: 'nocode' };
  const o = JSON.parse(sheet_().getRange(r, 2).getValue());
  return { u: o.u, k: o.k, nick: o.nick || '' };
}
