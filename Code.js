// ================= 설정 영역 (API 연동 없음) =================
const APP_CONFIG = {
  SHEET_NAME: '대회피드',

  // HTML 직접 파싱할 공개 웹페이지 URL 목록 (3곳)
  WEB_PAGES: [
    { source: '대한피클볼협회', region: '기타/전국', url: 'https://koreapa.org/' },
    { source: '토탈피클볼_클럽', region: '기타/전국', url: 'https://totalpickleball.kr/clubs/' },
    { source: '한국피클볼연맹', region: '기타/전국', url: 'https://koreapf.org/news/notice' }
  ],

  // RSS 피드 URL 목록 (구글 알리미 RSS, 협회/블로그 RSS 등)
  // 예: { source: '인스타(RSS)', defaultRegion: '대구', url: 'https://www.google.co.kr/alerts/feeds/...' }
  RSS_FEEDS: [
  ],

  // 텔레그램 봇 토큰 (사용할 때만 따옴표 안에 입력, 미사용 시 '')
  TELEGRAM_BOT_TOKEN: '',

  // 시·군·구 키워드 목록 (필요한 시·군·구 추가/수정 가능)
  SUBREGIONS: [
    '대구 중구', '대구 동구', '대구 서구', '대구 남구', '대구 북구',
    '대구 수성구', '대구 달서구', '대구 달성군', '대구 군위군', '대구',
    '포항시', '경주시', '김천시', '안동시', '구미시', '영주시', '영천시',
    '상주시', '문경시', '경산시', '의성군', '청송군', '영양군', '영덕군',
    '청도군', '고령군', '성주군', '칠곡군', '예천군', '봉화군', '울진군', '울릉군', '경북'
  ]
};
// ==============================================================

/**
 * [메인 수집 함수] 수동 실행 및 시간 기반 트리거에 등록하세요.
 */
function collectPickleballFeed() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(APP_CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(APP_CONFIG.SHEET_NAME);
    sheet.appendRow([
      '수집일시', '출처', '지역(시군구)', '분류',
      '제목/요약', '담당자 성명', '담당자 전화번호', '원본링크', '고유키'
    ]);
  }

  const lastRow = sheet.getLastRow();
  const existingKeys = new Set(
    lastRow > 1 ? sheet.getRange(2, 9, lastRow - 1, 1).getValues().flat() : []
  );

  const candidates = [
    ...fetchFromWebPages(APP_CONFIG.WEB_PAGES),
    ...fetchFromRssFeeds(APP_CONFIG.RSS_FEEDS),
    ...fetchFromTelegramUpdates(APP_CONFIG.TELEGRAM_BOT_TOKEN)
  ];

  const now = new Date();
  let addedCount = 0;

  candidates.forEach(item => {
    const combined = `${item.title} ${item.summary}`;
    if (!isRelevantPickleballPost(combined)) return;

    const region = (item.region && item.region !== '기타/전국')
      ? item.region
      : detectSubregion(combined);
    const category = detectCategory(combined);
    const contactName = extractContactName(combined);
    const contactPhone = extractPhoneNumber(combined);
    const uniqueKey = item.link || `${item.source}_${region}_${item.title}`;

    if (!item.title || existingKeys.has(uniqueKey)) return;

    const summaryText = item.summary ? `${item.title} - ${item.summary}` : item.title;

    sheet.appendRow([
      now,
      item.source,
      region,
      category,
      summaryText.substring(0, 400),
      contactName,
      contactPhone,
      item.link,
      uniqueKey
    ]);

    existingKeys.add(uniqueKey);
    addedCount++;
  });

  Logger.log(`수집 완료: 신규 ${addedCount}건 추가`);
}

/**
 * 공개 웹페이지 HTML에서 링크 및 주변 텍스트 추출
 */
function fetchFromWebPages(pages) {
  const list = [];
  (pages || []).forEach(page => {
    if (!page.url) return;
    try {
      const res = UrlFetchApp.fetch(page.url, { muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) {
        Logger.log(`웹페이지 응답 코드 [${page.url}]: ${res.getResponseCode()}`);
        return;
      }

      const html = res.getContentText();
      const plainText = stripTags(html);
      const linkRegex = /<a\s+(?:[^>]*?\s+)?href=(["'])(.*?)\1[^>]*>(.*?)<\/a>/gi;
      let match;
      let count = 0;

      while ((match = linkRegex.exec(html)) !== null && count < 120) {
        let href = (match[2] || '').trim();
        const anchorText = stripTags(match[3] || '');
        if (!anchorText || anchorText.length < 3 || href.startsWith('javascript:') || href.startsWith('#')) {
          continue;
        }

        if (href.startsWith('/')) {
          const originMatch = page.url.match(/^https?:\/\/[^\/]+/);
          if (originMatch) href = originMatch[0] + href;
        }

        const contextSnippet = extractContextAround(plainText, anchorText, 120);

        list.push({
          source: page.source || '웹페이지',
          region: page.region || '',
          title: anchorText,
          summary: contextSnippet,
          link: href
        });
        count++;
      }
    } catch (e) {
      Logger.log(`웹페이지 파싱 오류 [${page.url}]: ${e}`);
    }
  });
  return list;
}

/**
 * RSS 피드(Atom / RSS2) 수집
 */
function fetchFromRssFeeds(feeds) {
  const list = [];
  (feeds || []).forEach(feed => {
    if (!feed.url) return;
    try {
      const res = UrlFetchApp.fetch(feed.url, { muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) return;

      const doc = XmlService.parse(res.getContentText());
      const root = doc.getRootElement();
      const ns = root.getNamespace();

      let entries = root.getChildren('entry', ns);
      if (entries.length === 0) {
        const channel = root.getChild('channel', ns);
        entries = channel ? channel.getChildren('item', ns) : [];
      }

      entries.forEach(entry => {
        const title = stripTags(entry.getChildText('title', ns) || '');
        const rawSummary =
          entry.getChildText('content', ns) ||
          entry.getChildText('description', ns) ||
          entry.getChildText('summary', ns) ||
          '';
        const summary = stripTags(rawSummary).substring(0, 260);

        let link = '';
        const linkEl = entry.getChild('link', ns);
        if (linkEl) {
          link = linkEl.getAttribute('href') ? linkEl.getAttribute('href').getValue() : (linkEl.getText() || '');
        }

        let source = feed.source || 'RSS';
        if (link.includes('instagram.com')) source = '인스타그램(RSS)';
        else if (link.includes('band.us')) source = '네이버밴드(RSS)';
        else if (link.includes('daangn.com')) source = '당근(RSS)';
        else if (link.includes('cafe.naver.com')) source = '네이버카페(RSS)';
        else if (link.includes('blog.naver.com')) source = '네이버블로그(RSS)';

        if (title) {
          list.push({
            source: source,
            region: feed.defaultRegion || '',
            title: title,
            summary: summary,
            link: link
          });
        }
      });
    } catch (e) {
      Logger.log(`RSS 수집 오류 [${feed.url}]: ${e}`);
    }
  });
  return list;
}

/**
 * 텔레그램 봇 getUpdates 직접 호출
 */
function fetchFromTelegramUpdates(token) {
  const list = [];
  if (!token) return list;

  try {
    const res = UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/getUpdates`, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return list;

    const json = JSON.parse(res.getContentText());
    if (!json.ok || !Array.isArray(json.result)) return list;

    json.result.forEach(upd => {
      const msg = upd.message || upd.channel_post;
      if (!msg || !msg.text) return;

      const lines = msg.text.split('\n').map(s => s.trim()).filter(Boolean);
      const chatTitle = (msg.chat && msg.chat.title) ? msg.chat.title : '텔레그램';
      const cleanChatId = String(msg.chat.id || '').replace(/^-100/, '');

      list.push({
        source: `텔레그램(${chatTitle})`,
        region: '',
        title: (lines[0] || '피클볼 소식').substring(0, 80),
        summary: msg.text.replace(/\s+/g, ' ').substring(0, 260),
        link: cleanChatId && msg.message_id ? `https://t.me/c/${cleanChatId}/${msg.message_id}` : ''
      });
    });
  } catch (e) {
    Logger.log(`텔레그램 수집 오류: ${e}`);
  }
  return list;
}

function isRelevantPickleballPost(text) {
  const t = String(text || '');
  return t.includes('피클볼') || t.toLowerCase().includes('pickleball');
}

function detectSubregion(text) {
  const t = String(text || '');
  const sorted = [...APP_CONFIG.SUBREGIONS].sort((a, b) => b.length - a.length);
  for (let i = 0; i < sorted.length; i++) {
    if (t.includes(sorted[i])) return sorted[i];
  }
  return '기타/전국';
}

function detectCategory(text) {
  const t = String(text || '');
  if (t.includes('대회') || t.includes('오픈') || t.includes('리그') || t.includes('챔피언십')) return '대회';
  if (t.includes('코트') || t.includes('구장') || t.includes('체육관') || t.includes('테니스장')) return '코트';
  if (t.includes('동호회') || t.includes('클럽') || t.includes('회원모집')) return '동호회';
  if (t.includes('모임') || t.includes('번개') || t.includes('정모') || t.includes('레슨')) return '모임';
  return '기타';
}

function extractPhoneNumber(text) {
  const m = String(text || '').match(/(?:01[016789]|02|0[3-6][1-5])[-.\s]?\d{3,4}[-.\s]?\d{4}/);
  return m ? m[0].trim() : '-';
}

function extractContactName(text) {
  const t = String(text || '');
  const patterns = [
    /(?:담당자|문의|연락처|회장|코치|총무|매니저|주최|주관|대표)\s*[:：\-]?\s*([가-힣]{2,4})(?:\s*(?:님|씨|프로|코치|회장|총무|매니저|대표))?/,
    /([가-힣]{2,4})\s*(?:회장|코치|총무|매니저|담당|대표)/
  ];
  const stopWords = ['피클볼', '동호회', '클럽', '대회', '모임', '문의', '연락', '신청', '접수', '안내', '지역', '코트', '협회', '연맹'];
  for (let i = 0; i < patterns.length; i++) {
    const m = t.match(patterns[i]);
    if (m && m[1] && !stopWords.includes(m[1])) return m[1];
  }
  return '-';
}

function extractContextAround(fullText, needle, radius) {
  if (!fullText || !needle) return '';
  const idx = fullText.indexOf(needle);
  if (idx === -1) return fullText.substring(0, radius * 2);
  const start = Math.max(0, idx - 40);
  const end = Math.min(fullText.length, idx + needle.length + radius);
  return fullText.substring(start, end).trim();
}

function stripTags(str) {
  return String(str || '')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * [공개 웹페이지 진입점]
 * 배포 후 생성되는 웹 앱 URL로 접속하면 시트 데이터를 보여줍니다.
 */
function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEET_NAME);
  let items = [];

  if (sheet && sheet.getLastRow() >= 2) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
    items = rows.reverse().map(r => ({
      date: r[0] ? Utilities.formatDate(new Date(r[0]), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : '',
      source: String(r[1] || ''),
      region: String(r[2] || ''),
      category: String(r[3] || ''),
      summary: String(r[4] || ''),
      contactName: String(r[5] || '-'),
      contactPhone: String(r[6] || '-'),
      link: String(r[7] || '')
    }));
  }

  const template = HtmlService.createTemplateFromFile('Index');
  template.items = items;
  template.updatedAt = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');

  return template.evaluate()
    .setTitle('피클볼 소식 공개 피드')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}