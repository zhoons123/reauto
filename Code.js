/**
 * 로스트아크(KR) 업데이트 밸런스 요약 — Google Apps Script
 *
 * 하는 일
 *  1) 매주 수요일 10시~11시(Asia/Seoul) 공지 목록(또는 RSS)에서 "업데이트 내역 안내" 글을 찾는다
 *  2) 본문의 '클래스 밸런스 패치' 부분에서 직업 → 스킬 → 기존/변경 수치를 뽑아 스프레드시트에 저장
 *  3) 웹앱(doGet)으로 직업군·직업별 카드 페이지를 보여주고, ?view=rss 로 요약 RSS 피드를 발행
 *
 * 처음 한 번: clasp push → 편집기에서 setup() 실행 → 권한 허용 → 배포 > 새 배포 > 웹 앱
 */

// ───────────────────────── 설정 ─────────────────────────
const CONFIG = {
  LIST_URL: 'https://lostark.game.onstove.com/News/Notice/List?noticetype=all',
  VIEW_URL: 'https://lostark.game.onstove.com/News/Notice/Views/',
  // 외부 RSS 주소가 있으면 넣으세요(예: RSS 변환 서비스). 비워두면 공지 목록 페이지를 직접 읽습니다.
  SOURCE_RSS_URL: '',
  TITLE_RE: /업데이트\s*내역\s*안내/,
  SHEET_PATCHES: '패치목록',
  SHEET_CHANGES: '변경내역',
  SHEET_ICONS: '아이콘',
  RSS_ITEMS: 10,
  TRIGGER_HOUR: 10, // 10 → 10:00~11:00 사이 실행
  BACKUP_HOURS: [13, 16], // 수요일 오후 백업 수집 (공지가 늦게 올라오는 주 대비) · 13시대, 16시대
};

// 직업군(클래스) → 직업. 신규 직업이 나오면 여기에 추가하세요. (없는 직업은 '기타'로 분류됩니다)
const JOB_GROUPS = {
  '전사': ['버서커', '디스트로이어', '워로드', '홀리나이트', '슬레이어', '발키리', '가디언나이트'],
  '무도가': ['배틀마스터', '인파이터', '기공사', '창술사', '스트라이커', '브레이커'],
  '헌터': ['데빌헌터', '블래스터', '호크아이', '스카우터', '건슬링어'],
  '마법사': ['바드', '서머너', '아르카나', '소서리스'],
  '암살자': ['블레이드', '데모닉', '리퍼', '소울이터'],
  '스페셜리스트': ['도화가', '기상술사', '환수사', '차원술사'],
};
const GROUP_ORDER = ['공통', '전사', '무도가', '헌터', '마법사', '암살자', '스페셜리스트', '기타'];

// 스킬명이 아니라 소제목으로 취급할 줄
const CATEGORY_WORDS = new Set([
  '스킬', '트라이포드', '아이덴티티', '아크 패시브', '깨달음', '도약', '진화', '각인',
  '직업 각인', '스킬 변경', '아크 패시브 변경', '전투 특성', '공통', '변경 사항', '기타', '아크 그리드',
]);
const END_RE = /^(개선\s*및\s*오류\s*수정|알려진\s*이슈|신규\s*콘텐츠|이벤트\s*안내|상점\s*업데이트)/;
const PAIR_RE = /^(기존|변경\s*전|변경\s*후|변경)\s*(?:[:：]\s*(.*)|$)/;
const BULLET_RE = /^[\-–—•·ㆍ▶►▷■□◆◇○●>]+\s*/;

// ───────────────────────── 설치 / 트리거 ─────────────────────────
function setup() {
  const ss = getSpreadsheet_();
  ensureSheet_(ss, CONFIG.SHEET_PATCHES, ['공지ID', '패치일', '제목', 'URL', '변경수', '직업목록', '수집시각']);
  ensureSheet_(ss, CONFIG.SHEET_CHANGES, ['공지ID', '패치일', '직업군', '직업', '분류', '스킬', '대상', '설명', '기존', '변경', '수치변화(JSON)', '유형']);
  const icons = ensureSheet_(ss, CONFIG.SHEET_ICONS, ['직업', '스킬(비우면 직업 아이콘)', '아이콘 URL']);
  if (icons.getLastRow() === 1) {
    const rows = [];
    Object.keys(JOB_GROUPS).forEach(g => JOB_GROUPS[g].forEach(j => rows.push([j, '', ''])));
    icons.getRange(2, 1, rows.length, 3).setValues(rows);
  }
  installTrigger();
  weeklyCollect();
  Logger.log('완료. 스프레드시트: ' + ss.getUrl());
}

/** 매주 수요일 10시~11시 사이 실행되는 트리거 (Apps Script의 atHour는 그 1시간 안 임의 시각에 실행) */
function installTrigger() {
  // 이전 버전(syncLostArkKR) 트리거가 남아 있으면 함께 정리
  ScriptApp.getProjectTriggers()
    .filter(t => ['weeklyCollect', 'syncLostArkKR'].includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
  // 본 수집 + 오후 백업 수집. 같은 공지를 여러 번 읽어도 기존 행을 지우고 다시 쓰므로 중복되지 않음
  [CONFIG.TRIGGER_HOUR].concat(CONFIG.BACKUP_HOURS || []).forEach(h => {
    ScriptApp.newTrigger('weeklyCollect')
      .timeBased()
      .onWeekDay(ScriptApp.WeekDay.WEDNESDAY)
      .atHour(h)
      .inTimezone('Asia/Seoul')
      .create();
  });
  Logger.log('설치된 수집 트리거: ' + ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'weeklyCollect').length + '개 (수요일 '
    + [CONFIG.TRIGGER_HOUR].concat(CONFIG.BACKUP_HOURS || []).map(h => h + '시').join(', ') + ')');
}

// ───────────────────────── 수집 ─────────────────────────
/** 트리거 진입점. 목록에 보이는 업데이트 공지를 (재)처리 — "(내용 수정)"된 공지도 다시 반영됩니다. */
function weeklyCollect() {
  const notices = fetchUpdateNotices_();
  if (!notices.length) { Logger.log('업데이트 내역 공지를 찾지 못했습니다.'); return; }
  const done = getPatchIds_();
  notices.forEach((n, idx) => {
    // 최신 글은 항상 다시 파싱(수정 반영), 나머지는 처음 보는 글만 처리
    if (idx === 0 || !done.has(n.id)) processNotice_(n);
  });
}

/** 수동 실행용: 특정 공지 번호를 다시 파싱 (예: reprocess_(13598)) */
function reprocess_(id) {
  processNotice_({ id: String(id), title: '', url: CONFIG.VIEW_URL + id });
}

function fetchUpdateNotices_() {
  return CONFIG.SOURCE_RSS_URL ? fetchFromRss_() : fetchFromList_();
}

function fetchFromList_() {
  const html = fetch_(CONFIG.LIST_URL);
  const re = /href="[^"]*\/News\/Notice\/(?:Notice)?Views\/(\d+)[^"]*"[^>]*>([\s\S]*?)<\/a>/g;
  const seen = {}, out = [];
  let m;
  while ((m = re.exec(html))) {
    const id = m[1];
    const text = decode_(m[2].replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim();
    if (seen[id] || !CONFIG.TITLE_RE.test(text)) continue;
    seen[id] = true;
    const title = (text.match(/\d{1,2}월\s*\d{1,2}일\s*\([^)]\)[^0-9]*?업데이트\s*내역\s*안내(?:\s*\([^)]*\))?/) || [text])[0];
    const listDate = (text.match(/(\d{4})\.(\d{2})\.(\d{2})/) || []);
    out.push({ id, title: title.trim(), url: CONFIG.VIEW_URL + id, listDate: listDate[0] ? listDate.slice(1).join('-') : '' });
  }
  return out.sort((a, b) => Number(b.id) - Number(a.id));
}

function fetchFromRss_() {
  const xml = XmlService.parse(fetch_(CONFIG.SOURCE_RSS_URL));
  const channel = xml.getRootElement().getChild('channel');
  return channel.getChildren('item')
    .map(it => ({ title: it.getChildText('title') || '', url: it.getChildText('link') || '' }))
    .filter(it => CONFIG.TITLE_RE.test(it.title))
    .map(it => ({ id: (it.url.match(/Views\/(\d+)/) || [, it.url])[1], title: it.title, url: it.url }))
    .sort((a, b) => Number(b.id) - Number(a.id));
}

function processNotice_(n) {
  const html = fetch_(n.url);
  const lines = htmlToLines_(html);
  if (!n.title) n.title = (lines.find(l => CONFIG.TITLE_RE.test(l)) || '업데이트 내역 안내');
  const date = patchDate_(n.title, n.listDate);
  const items = parseBalance_(lines);

  const ss = getSpreadsheet_();
  // 변경내역: 같은 공지 행 삭제 후 다시 기록
  const sh = ss.getSheetByName(CONFIG.SHEET_CHANGES);
  deleteRowsById_(sh, n.id);
  if (items.length) {
    const q = v => String(v).replace(/^'/, '‘'); // 시트는 맨 앞 ' 를 숨기므로 ‘ 로 바꿔 저장
    const rows = items.map(it => [n.id, date, it.group, it.job, it.category, q(it.skill), q(it.target), q(it.desc),
      q(it.before), q(it.after), JSON.stringify(it.diffs), it.type]);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
  // 패치목록
  const ps = ss.getSheetByName(CONFIG.SHEET_PATCHES);
  deleteRowsById_(ps, n.id);
  const jobs = [...new Set(items.map(i => i.job))];
  ps.appendRow([n.id, date, n.title, n.url, items.filter(i => i.type === 'change').length, jobs.join(', '), new Date()]);
  ps.getRange(2, 1, Math.max(ps.getLastRow() - 1, 1), 7).sort({ column: 1, ascending: false });

  addMissingIconRows_(items);
  Logger.log(`[${n.id}] ${n.title} → ${items.length}건 (${jobs.join(', ')})`);
}

// ───────────────────────── 파서 ─────────────────────────
/** 공지 본문 줄 배열 → 변경 항목 배열 */
function parseBalance_(rawLines) {
  const lines = [].concat(...rawLines.map(splitGlued_)).map(l => l.replace(BULLET_RE, '').trim()).filter(Boolean);
  const jobIndex = {};
  Object.keys(JOB_GROUPS).forEach(g => JOB_GROUPS[g].forEach(j => { jobIndex[j] = g; }));

  const out = [];
  let started = false, inJobs = false;
  let job = null, group = '', category = '', skill = '', desc = '', descUsed = true;

  const pushNote = (text) => {
    if (!job || !text) return;
    out.push({ group, job, category, skill, target: extractTarget_(text), desc: text, before: '', after: '', diffs: [],
      type: text.length > 160 ? 'comment' : 'note' });
  };
  const flushDesc = () => { if (!descUsed) pushNote(desc); descUsed = true; };
  const isAfter = l => { const p = l.match(PAIR_RE); return p && /^변경(\s*후)?$/.test(p[1]); };
  const isHeading = l => /^\[[^\]]{1,15}\]$/.test(l);

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!started) { if (/클래스\s*밸런스/.test(line)) started = true; continue; }
    if (inJobs && END_RE.test(line)) break;

    // [직업] 제목
    const h = line.match(/^\[\s*([^\]]{1,15}?)\s*\]$/);
    if (h) {
      const name = h[1];
      const known = jobIndex[name] || (name === '공통' ? '공통' : '');
      if (known || (inJobs && !/코멘트|안내|참고|주의/.test(name) && name.length <= 8)) {
        flushDesc();
        job = name; group = known || '기타'; category = ''; skill = ''; desc = ''; inJobs = true;
        if (group === '공통') job = null;   // 공통(전 직업 공통 시스템) 변경은 수집하지 않음 — 다음 [직업] 제목까지 건너뜀
        continue;
      }
    }
    if (!job) continue;

    // 기존 / 변경 쌍
    const p = line.match(PAIR_RE);
    if (p) {
      if (/^(기존|변경\s*전)$/.test(p[1])) {
        const before = p[2] ? [p[2]] : [];
        let j = i + 1;
        while (j < lines.length && !isAfter(lines[j]) && !isHeading(lines[j]) && before.length < 8) before.push(lines[j++]);
        if (j >= lines.length || !isAfter(lines[j])) { pushNote(before.join(' ')); i = j - 1; continue; }
        const ap = lines[j].match(PAIR_RE);
        const after = ap[2] ? [ap[2]] : [];
        let k = j + 1;
        while (after.length < Math.max(1, before.length) && k < lines.length &&
               !PAIR_RE.test(lines[k]) && !isHeading(lines[k])) after.push(lines[k++]);
        i = k - 1;
        const b = before.join(' '), a = after.join(' ');
        out.push({ group, job, category, skill, target: extractTarget_(desc), desc,
          before: b, after: a, diffs: diffNumbers_(b, a, desc), type: 'change' });
        descUsed = true;
      }
      continue;
    }

    // 문맥 줄: 소제목 / 설명 문장 / 스킬명
    if (CATEGORY_WORDS.has(line)) { flushDesc(); category = line; skill = ''; desc = ''; continue; }
    if (/(다|요)\s*\.?$/.test(line) || line.length > 40 || /^※/.test(line)) {
      flushDesc(); desc = line; descUsed = false; continue;
    }
    flushDesc(); skill = line; desc = '';
  }
  flushDesc();
  return out;
}

/**
 * 공지 본문은 스킬명·설명·"기존 :"이 줄바꿈 없이 붙어 있는 경우가 많아 내용 기준으로 다시 나눈다.
 *  "빛의 충격'빛의 흔적' 트라이포드를 ~변경하였습니다.기존 : ~" → 스킬명 / 설명 / 기존 줄
 */
const CATEGORY_SORTED = () => [...CATEGORY_WORDS].sort((a, b) => b.length - a.length);
function splitGlued_(line) {
  const parts = String(line)
    .replace(/(\S)\s*((?:기존|변경(?:\s*[전후])?)\s*[:：])/g, '$1\n$2')   // "…다.기존 :" → 줄바꿈
    .replace(/(다\.)(?=[^\s.)\]】])/g, '$1\n')                         // "…다.다음문장" → 줄바꿈
    .split('\n');
  const out = [];
  parts.forEach(part => {
    let p = part.trim();
    if (!p) return;
    if (PAIR_RE.test(p)) { out.push(p); return; }
    // 앞에 붙은 소제목("아크 패시브진화'…'", "깨달음'…'")
    for (let k = 0; k < 3; k++) {
      const c = CATEGORY_SORTED().find(w => p.startsWith(w) && p.length > w.length && !/^\s/.test(p.slice(w.length)));
      if (!c) break;
      out.push(c); p = p.slice(c.length).trim();
    }
    // 스킬명 + 'xx' 트라이포드/패시브/효과…
    let m = p.match(/^([^'‘’"“”]{2,24}?)(['‘"“][^'’"”]{1,30}['’"”]\s*(?:트라이포드|패시브|효과|노드|스킬).*)$/);  // 스킬명에 ':' 허용 (묵법 : 해그리기)
    if (m) { out.push(m[1].trim(), m[2]); return; }
    // 스킬명 + 마나 소모량/재사용 대기시간…이 붙은 문장 ("천상의 축복마나 소모량이 …")
    m = p.match(/^([^\s'‘"“:：][^'‘"“:：]{1,18}?[^\s'‘"“:：])((?:마나 소모량|PVE 시|PVP 시|재사용 대기시간|공격력|치명타 적중률|치명타 피해|이동 속도|공격 속도)[\s\S]*다\.?)$/);
    if (m) { out.push(m[1].trim(), m[2]); return; }
    out.push(p);
  });
  return out;
}

/** "'빛의 흔적' 트라이포드를 ..." → "빛의 흔적" */
function extractTarget_(s) {
  const m = (s || '').match(/['‘’"“”「『]([^'‘’"“”」』]{1,30})['‘’"“”」』]/);
  return m ? m[1].trim() : '';
}

// 숫자 하나 또는 '7.5/15.0' 같은 단계별 묶음
const NUM_ONE = '[+-]?(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d+)?';
const NUM_RE_SRC = NUM_ONE + '(?:\\s*/\\s*' + NUM_ONE + ')*';
const UNIT_RE = /^\s?(%p|%|초|m|미터|회|개|스택|중첩|배|레벨|칸|명)/;
const INVERSE_RE = /재사용|대기\s*시간|쿨타임|소모|시전\s*시간|차지\s*시간|캐스팅/;

function numTokens_(s) {
  const re = new RegExp(NUM_RE_SRC, 'g'), out = [];
  let m;
  while ((m = re.exec(s))) {
    const unit = (s.slice(re.lastIndex).match(UNIT_RE) || ['', ''])[1];
    const vals = m[0].split('/').map(x => parseFloat(x.replace(/[,\s]/g, '')));
    out.push({ raw: m[0].replace(/\s+/g, '') + unit, n: vals[vals.length - 1], key: vals.join('/'),
      index: m.index, end: re.lastIndex + unit.length });
  }
  return out;
}

/** 기존/변경 문장에서 같은 위치의 숫자끼리 비교 */
function diffNumbers_(before, after, desc) {
  const A = numTokens_(before), B = numTokens_(after);
  if (!A.length || A.length !== B.length) return [];
  const diffs = [];
  let lastLabel = '';
  for (let i = 0; i < A.length; i++) {
    const label = numLabel_(after, B, i, lastLabel, desc);
    lastLabel = label.replace(/\s*최대$/, '');
    if (A[i].key === B[i].key && A[i].raw === B[i].raw) continue;
    const inverse = INVERSE_RE.test(label) || (!label && INVERSE_RE.test(desc || ''));
    diffs.push({ i, label, from: A[i].raw, to: B[i].raw, up: B[i].n > A[i].n, good: inverse ? B[i].n < A[i].n : B[i].n > A[i].n });
  }
  return diffs;
}

const STAT_RE = new RegExp('(' + [
  '재사용 대기\\s?시간', '치명타 적중률', '치명타 피해량?', '추가 피해', '주는 피해', '받는 피해', '진화형 피해', '피해량',
  '공격력', '공격 속도', '공격속도', '이동 속도', '이동속도', '지속\\s?시간', '마나 소모량', '마나', '무력화', '부위 파괴',
  '아이덴티티 게이지', '게이지 획득량', '게이지', '보호막', '회복량', '방어력', '범위', '쿨타임', '시전 시간', '차지 시간',
].join('|') + ')');

/** 숫자 앞 문맥에서 '치명타 적중률' 같은 라벨을 고른다 */
function numLabel_(text, toks, i, lastLabel, desc) {
  const seg = text.slice(i > 0 ? toks[i - 1].end : 0, toks[i].index);
  if (/^\s*(간|동안)/.test(text.slice(toks[i].end))) return '지속시간';
  const m = seg.match(STAT_RE);
  if (m) return m[1].replace(/\s+/g, ' ');
  if (/최대/.test(seg) && lastLabel) return lastLabel + ' 최대';
  if (i === 0 && desc) { const d = desc.match(STAT_RE); if (d) return d[1]; }
  const words = seg.replace(/[(),.]/g, ' ').trim().split(/\s+/).filter(w => !/^(씩|및|간|당|에서|만큼)$/.test(w));
  return words.slice(-2).join(' ').replace(/(이|가|을|를|은|는|으로|로|에게|에)$/, '').slice(0, 14);
}

// ───────────────────────── 웹앱 / RSS ─────────────────────────
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.view === 'rss') {
    return ContentService.createTextOutput(buildRss_()).setMimeType(ContentService.MimeType.RSS);
  }
  const data = getViewData_(p.patch);
  if (p.view === 'json') {
    return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.dataJson = JSON.stringify(data).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle('로아 밸런스 패치 한눈에 보기')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 웹페이지 '버그신고' → 메일 발송 (너무 잦은 신고는 10분에 10건으로 제한) */
function sendBugReport(report) {
  const text = String((report && report.text) || '').trim().slice(0, 3000);
  if (!text) throw new Error('버그설명을 입력해 주세요.');
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('bugReportCount') || 0);
  if (n >= 10) throw new Error('신고가 많아 잠시 후 다시 시도해 주세요.');
  cache.put('bugReportCount', String(n + 1), 600);
  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  MailApp.sendEmail({
    to: 'gytjd5501@naver.com',
    subject: '[LOA:PATCH 버그신고] ' + text.split('\n')[0].slice(0, 40),
    body: text + '\n\n────────\n시각: ' + now +
      '\n페이지: ' + String(report.page || '').slice(0, 300) +
      '\n브라우저: ' + String(report.ua || '').slice(0, 300),
    name: 'LOA:PATCH 버그신고'
  });
  return true;
}

function getViewData_(patchId) {
  const ss = getSpreadsheet_();
  const patches = readRows_(ss.getSheetByName(CONFIG.SHEET_PATCHES))
    .map(r => ({ id: String(r[0]), date: fmtDate_(r[1]), title: r[2], url: r[3], count: r[4] }));
  const current = patches.find(x => x.id === String(patchId)) || patches[0] || null;
  const icons = readIcons_(ss);
  const groups = {};
  if (current) {
    readRows_(ss.getSheetByName(CONFIG.SHEET_CHANGES))
      .filter(r => String(r[0]) === current.id)
      .forEach(r => {
        const [, , group, job, category, skill, target, desc, before, after, diffs, type] = r;
        const g = groups[group] = groups[group] || {};
        const j = g[job] = g[job] || { name: job, icon: icons[job + '|'] || (typeof JOB_ICON_DATA !== 'undefined' && JOB_ICON_DATA[job]) || '', items: [] };
        j.items.push({ category, skill, target, desc, before, after, type,
          icon: icons[job + '|' + skill] || '', diffs: safeJson_(diffs) });
      });
  }
  return {
    patches, current,
    groups: GROUP_ORDER.filter(g => groups[g]).map(g => ({ name: g, jobs: Object.values(groups[g]) })),
    rootIcons: typeof ROOT_ICON_DATA !== 'undefined' ? ROOT_ICON_DATA : {},
    jobIcons: typeof JOB_ICON_DATA !== 'undefined' ? JOB_ICON_DATA : {},
    appUrl: ScriptApp.getService().getUrl() || '',
  };
}

function buildRss_() {
  const ss = getSpreadsheet_();
  const appUrl = ScriptApp.getService().getUrl() || '';
  const changes = readRows_(ss.getSheetByName(CONFIG.SHEET_CHANGES));
  const items = readRows_(ss.getSheetByName(CONFIG.SHEET_PATCHES)).slice(0, CONFIG.RSS_ITEMS).map(r => {
    const id = String(r[0]);
    const lines = changes.filter(c => String(c[0]) === id && c[11] === 'change').map(c => {
      const d = safeJson_(c[10]);
      const nums = d.length ? d.map(x => `${x.label ? x.label + ' ' : ''}${x.from}→${x.to}`).join(', ') : '문구 변경';
      return `[${c[3]}] ${c[5]}${c[6] ? ' · ' + c[6] : ''}: ${nums}`;
    });
    return `<item><title>${esc_(fmtDate_(r[1]) + ' ' + r[2])}</title>` +
      `<link>${esc_(appUrl + '?patch=' + id)}</link><guid isPermaLink="false">loa-${id}</guid>` +
      `<pubDate>${new Date(r[6] || r[1]).toUTCString()}</pubDate>` +
      `<description>${esc_(lines.join('\n') || '밸런스 변경 없음')}</description></item>`;
  });
  return '<?xml version="1.0" encoding="UTF-8"?><rss version="2.0"><channel>' +
    '<title>로스트아크 밸런스 패치 요약</title>' +
    `<link>${esc_(appUrl)}</link><description>매주 수요일 업데이트 내역의 직업별 수치 변화</description>` +
    items.join('') + '</channel></rss>';
}

// ───────────────────────── 아이콘 ─────────────────────────
function readIcons_(ss) {
  const map = {};
  readRows_(ss.getSheetByName(CONFIG.SHEET_ICONS)).forEach(r => {
    if (r[0] && r[2]) map[String(r[0]).trim() + '|' + String(r[1] || '').trim()] = String(r[2]).trim();
  });
  return map;
}

/** 파싱된 스킬 중 아이콘 시트에 없는 것을 빈 URL로 추가 → 나중에 채우기 쉽게 */
function addMissingIconRows_(items) {
  const sh = getSpreadsheet_().getSheetByName(CONFIG.SHEET_ICONS);
  const have = new Set(readRows_(sh).map(r => r[0] + '|' + (r[1] || '')));
  const add = [];
  items.forEach(it => {
    if (!it.job || it.group === '공통') return;
    [[it.job, ''], [it.job, it.skill]].forEach(([j, s]) => {
      const k = j + '|' + (s || '');
      if (!have.has(k)) { have.add(k); add.push([j, s || '', '']); }
    });
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
}

// ───────────────────────── 유틸 ─────────────────────────
function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (!id) {
    const active = SpreadsheetApp.getActiveSpreadsheet && SpreadsheetApp.getActiveSpreadsheet();
    id = active ? active.getId() : SpreadsheetApp.create('로아 밸런스 패치 DB').getId();
    props.setProperty('SHEET_ID', id);
  }
  return SpreadsheetApp.openById(id);
}

function ensureSheet_(ss, name, header) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) { sh.appendRow(header); sh.setFrozenRows(1); sh.getRange(1, 1, 1, header.length).setFontWeight('bold'); }
  return sh;
}

function readRows_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function getPatchIds_() {
  return new Set(readRows_(getSpreadsheet_().getSheetByName(CONFIG.SHEET_PATCHES)).map(r => String(r[0])));
}

function deleteRowsById_(sh, id) {
  const vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]) === String(id)) sh.deleteRow(i + 2);
}

function fetch_(url) {
  const res = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true, followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (AppsScript; LoaPatchSummary)', 'Accept-Language': 'ko-KR' },
  });
  if (res.getResponseCode() !== 200) throw new Error(`HTTP ${res.getResponseCode()} : ${url}`);
  return res.getContentText('UTF-8');
}

function htmlToLines_(html) {
  return decode_(html
    .replace(/<(script|style|noscript)[\s\S]*?<\/\1>/gi, '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|tr|td|th|h[1-6]|table|ul|ol|section|article|blockquote)>/gi, '\n')
    .replace(/<[^>]+>/g, ''))
    .split('\n').map(s => s.replace(/[\s ​]+/g, ' ').trim()).filter(Boolean);
}

function decode_(s) {
  return s.replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'").replace(/&lsquo;/g, '‘').replace(/&rsquo;/g, '’')
    .replace(/&ldquo;/g, '“').replace(/&rdquo;/g, '”').replace(/&rarr;/g, '→')
    .replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&amp;/g, '&');
}

function patchDate_(title, listDate) {
  if (listDate) return listDate;
  const m = (title || '').match(/(\d{1,2})월\s*(\d{1,2})일/);
  const now = new Date();
  if (!m) return Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd');
  let y = now.getFullYear();
  if (+m[1] > now.getMonth() + 2) y--; // 1월에 12월 공지를 읽는 경우
  return `${y}-${('0' + m[1]).slice(-2)}-${('0' + m[2]).slice(-2)}`;
}

function fmtDate_(v) {
  return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v || '');
}
function safeJson_(s) { try { return JSON.parse(s) || []; } catch (e) { return []; } }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

/** 상세 화면에서 직업 아이콘을 크게 띄울 때 호출 (google.script.run) */
function getJobIconHD(name) {
  return (typeof JOB_ICON_HD !== 'undefined' && JOB_ICON_HD[name]) || '';
}

/** 페이지가 열리자마자 고해상도 직업 아이콘 전체를 한 번에 미리 받음 (상세 화면에서 바로 선명하게) */
function getAllJobIconsHD() {
  return typeof JOB_ICON_HD !== 'undefined' ? JOB_ICON_HD : {};
}

/** 로딩 화면용: 고해상도 직업 아이콘을 나눠서 받음 (받은 만큼 진행률 표시) */
function getJobIconsHDBatch(names) {
  const out = {};
  (names || []).forEach(n => { if (typeof JOB_ICON_HD !== 'undefined' && JOB_ICON_HD[n]) out[n] = JOB_ICON_HD[n]; });
  return out;
}
