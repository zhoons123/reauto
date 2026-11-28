const FEED_URL =
  'https://news.google.com/rss/search?q=' +
  encodeURIComponent('site:lostark.game.onstove.com (업데이트 OR 패치 OR 밸런스 OR 신규)') +
  '&hl=ko&gl=KR&ceid=KR:ko';

// false = 최신순(내림차순), true = 과거순(오름차순)
const SORT_ASCENDING = false;

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configs = [
    {
      name: 'KR_Notices',
      headers: ['notice_id', 'collected_at', 'published_at', 'source_type', 'category', 'title', 'url']
    },
    {
      name: 'Logs',
      headers: ['executed_at', 'status', 'added_count', 'duration_ms', 'error_message']
    },
    {
      name: 'Dashboard',
      headers: []
    }
  ];

  configs.forEach(cfg => {
    let sheet = ss.getSheetByName(cfg.name) || ss.insertSheet(cfg.name);
    if (cfg.headers.length > 0) {
      sheet
        .getRange(1, 1, 1, cfg.headers.length)
        .setValues([cfg.headers])
        .setFontWeight('bold')
        .setBackground('#f3f4f6');
      sheet.setFrozenRows(1);
    }
  });
}

function syncLostArkKR() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('KR_Notices');
  const logSheet = ss.getSheetByName('Logs');
  const startTime = Date.now();

  const existingKeys = new Set(
    sheet.getLastRow() > 1
      ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat().filter(Boolean)
      : []
  );

  const newRows = [];
  let status = 'OK';
  let errorMessage = '-';

  try {
    const response = UrlFetchApp.fetch(FEED_URL, { muteHttpExceptions: true });
    if (response.getResponseCode() !== 200) {
      throw new Error(`HTTP ${response.getResponseCode()}`);
    }

    const items = parseRssItems(response.getContentText());

    items.forEach(item => {
      const cleanTitle = item.title.replace(/\s+-\s+[^-]+$/, '').replace(/\s+/g, ' ').trim();
      if (!isUpdateOnly(cleanTitle)) return;

      const dedupKey = normalizeKey(cleanTitle);
      if (!dedupKey || existingKeys.has(dedupKey)) return;
      existingKeys.add(dedupKey);

      newRows.push([
        dedupKey,
        Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
        formatPubDate(item.pubDate),
        'OFFICIAL_UPDATE',
        classifyCategory(cleanTitle),
        cleanTitle,
        item.link
      ]);
    });

    if (newRows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    }

    const totalRows = sheet.getLastRow();
    if (totalRows > 2) {
      sheet.getRange(2, 1, totalRows - 1, 7).sort({ column: 3, ascending: SORT_ASCENDING });
    }
  } catch (err) {
    status = 'ERR';
    errorMessage = err.message;
  }

  logSheet.appendRow([
    Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
    status,
    newRows.length,
    Date.now() - startTime,
    errorMessage
  ]);
}

function parseRssItems(xmlText) {
  const channel = XmlService.parse(xmlText).getRootElement().getChild('channel');
  if (!channel) return [];

  return channel.getChildren('item').map(node => ({
    title: node.getChildText('title') || '',
    link: node.getChildText('link') || '',
    pubDate: node.getChildText('pubDate') || ''
  }));
}

function isUpdateOnly(title) {
  const hasUpdateKeyword = /업데이트|패치|밸런스|개편|신규|레이드|클래스|스킬|아크패시브/.test(title);
  const isExcludedNoise = /정기점검|임시점검|긴급점검|이벤트|쿠폰|웹 ?샵|드롭스|굿즈|당첨자/.test(title);
  return hasUpdateKeyword && !isExcludedNoise;
}

function classifyCategory(title) {
  if (/밸런스|클래스|스킬|아크패시브/.test(title)) return 'Balance';
  if (/업데이트|패치|개편|신규|레이드/.test(title)) return 'Update';
  return 'General';
}

function normalizeKey(str) {
  return str
    .replace(/\[[^\]]*\]/g, '')
    .replace(/[^가-힣a-zA-Z0-9]/g, '')
    .toLowerCase()
    .slice(0, 40);
}

function formatPubDate(raw) {
  const d = raw ? new Date(raw) : new Date();
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
}

/**
 * 웹 앱 URL 접속 시 Index.html 화면을 렌더링합니다.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Lost Ark KR Official Update Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Index.html에서 google.script.run으로 호출해 KR_Notices 및 Logs 시트 데이터를 반환합니다.
 */
function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const noticeSheet = ss.getSheetByName('KR_Notices');
  const logSheet = ss.getSheetByName('Logs');

  const notices = [];
  if (noticeSheet && noticeSheet.getLastRow() > 1) {
    const rows = noticeSheet.getRange(2, 1, noticeSheet.getLastRow() - 1, 7).getValues();
    rows.forEach(r => {
      notices.push({
        notice_id: String(r[0]),
        collected_at: String(r[1]),
        published_at: String(r[2]),
        source_type: String(r[3]),
        category: String(r[4]),
        title: String(r[5]),
        url: String(r[6])
      });
    });
  }

  const logs = [];
  if (logSheet && logSheet.getLastRow() > 1) {
    const startRow = Math.max(2, logSheet.getLastRow() - 19); // 최근 20건만
    const numRows = logSheet.getLastRow() - startRow + 1;
    const rows = logSheet.getRange(startRow, 1, numRows, 5).getValues().reverse();
    rows.forEach(r => {
      logs.push({
        executed_at: String(r[0]),
        status: String(r[1]),
        added_count: Number(r[2]),
        duration_ms: Number(r[3]),
        error_message: String(r[4])
      });
    });
  }

  return { notices, logs };
}