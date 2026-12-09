/**
 * Akashi勤務実績チェック自動化スクリプト (Google Apps Script)
 * 
 * 【概要】
 * - AKASHIの管理者ページから従業員の月次勤務データを取得し、勤怠ルール違反をチェック。
 * - Google Chatに指摘事項を通知。
 * - AKASHIの20日締め勤怠期間を対象にチェック。
 * - 毎月1日～21日、28日～末日は現在期間のみチェック。
 * - 毎月22日～27日は修正猶予期間として前期間もチェック。
 * - 実行当日および未来日の勤怠はチェック対象外。
 * - 1日に複数の指摘がある場合は、すべて通知。
 * 
 * 【使用方法】
 * 1. スクリプトプロパティ設定: COMPANY_ID, LOGIN_ID, PASSWORD, CHAT_WEBHOOK_URL
 * 2. TARGET_EMPLOYEE_IDS に従業員ID配列設定。
 * 3. 週次（月曜）および月次（21日）に main を実行。
 */

// ==============================================================================
// 1. 定数設定
// ==============================================================================

const TARGET_EMPLOYEE_IDS = [336546, 336415, 336530, 336540]; // 対象従業員番号 (複数可)
const LOGIN_URL = 'https://atnd.ak4.jp/ja/login';
const MANAGER_URL = 'https://atnd.ak4.jp/ja/manager';
const ROOT_JA_URL = 'https://atnd.ak4.jp/ja'; 
const USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36';

// ==============================================================================
// 2. ユーティリティ関数
// ==============================================================================
/**
 * スクリプトプロパティから認証情報を取得
 * @return {Object} { companyId, loginId, password }
 */
function getCredentials() {
  const companyId = PropertiesService.getScriptProperties().getProperty('COMPANY_ID');
  const loginId = PropertiesService.getScriptProperties().getProperty('LOGIN_ID');
  const password = PropertiesService.getScriptProperties().getProperty('PASSWORD');
  if (!companyId || !loginId || !password) throw new Error('認証情報が設定されていません。');
  return { companyId, loginId, password };
}

/**
 * JST現在日時とyyyyMMdd文字列を取得
 * @return {Object} { date: Date (JST準拠), dateStr: string }
 */
function getCurrentJSTAndDateString() {
  const now = new Date();
  const dateStr = Utilities.formatDate(now, "JST", "yyyyMMdd");
  
  // dateStrからJSTの日付をDateオブジェクトとして作成
  const year = parseInt(dateStr.substring(0, 4), 10);
  const month = parseInt(dateStr.substring(4, 6), 10) - 1;  // 月は0ベース
  const day = parseInt(dateStr.substring(6, 8), 10);
  
  const date = new Date(year, month, day, 0, 0, 0);  // JSTの日付0時0分0秒
  
  return { date, dateStr };
}

/**
 * ランダムディレイ (ms)
 * @param {number} minMs 最小遅延
 * @param {number} maxMs 最大遅延
 */
function addRandomDelay(minMs, maxMs) {
  const delay = Math.floor(Math.random() * (maxMs - minMs + 1)) + minMs;
  Utilities.sleep(delay);
}

/**
 * Cookieマップ更新
 * @param {Object} cookieMap 既存マップ
 * @param {string|Array} setCookieHeaders Set-Cookieヘッダー
 * @return {Object} 更新後マップ
 */
function updateCookieMap(cookieMap, setCookieHeaders) {
  if (!setCookieHeaders) return cookieMap;
  if (!Array.isArray(setCookieHeaders)) setCookieHeaders = [setCookieHeaders];
  setCookieHeaders.forEach(header => {
    if (!header) return;
    const cookies = header.split(/,\s*(?=[^;]+=[^;])/);
    cookies.forEach(cookie => {
      const [keyValue, ...attrs] = cookie.split(';');
      const [key, value] = keyValue.split('=', 2);
      if (key && value !== undefined) cookieMap[key.trim()] = value.trim();
    });
  });
  return cookieMap;
}

/**
 * Cookieマップをヘッダー文字列に変換
 * @param {Object} cookieMap
 * @return {string}
 */
function formatCookieHeader(cookieMap) {
  return Object.entries(cookieMap).map(([k, v]) => `${k}=${v}`).join('; ');
}

/**
 * Refererヘッダー取得 (簡易)
 * @param {string} url
 * @return {string}
 */
function getReferer(url) {
  if (url.includes('attendance')) return MANAGER_URL;
  return LOGIN_URL;
}

/**
 * Google Chatにメッセージ送信
 * @param {string} message
 * @param {boolean} includeMention @all付与
 */
function sendToGoogleChat(message, includeMention = true) {
  const webhookUrl = PropertiesService.getScriptProperties().getProperty('CHAT_WEBHOOK_URL');
  if (!webhookUrl) return;
  const payload = { text: (includeMention ? '@all ' : '') + message };
  UrlFetchApp.fetch(webhookUrl, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload)
  });
}

/**
 * ログインリトライラッパー
 * @param {number} maxRetries
 * @return {string|null} Cookie文字列
 */
function loginToAkashiWithRetry(maxRetries = 3) {
  for (let i = 0; i < maxRetries; i++) {
    const cookie = loginToAkashi();
    if (cookie) return cookie;
    addRandomDelay(5000, 10000);
  }
  return null;
}

/**
 * AKASHIログイン処理
 * @return {string|null} 最終Cookie文字列
 */
function loginToAkashi() {
  Logger.log('お知らせ: ログイン処理開始');
  const credentials = getCredentials();
  if (!credentials.companyId || !credentials.loginId || !credentials.password) {
    Logger.log('エラー: 認証情報が不足しています。');
    return null;
  }

  let cookieMap = {};
  const getOptions = {
    method: 'GET',
    muteHttpExceptions: true,
    headers: {
      'User-Agent': USER_AGENT,
      'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
      'Accept-Language': 'ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7',
      'Upgrade-Insecure-Requests': '1',
      'DNT': '1'
    }
  };
  
  try {
    const getResponse = UrlFetchApp.fetch(LOGIN_URL, getOptions);
    const html = getResponse.getContentText('UTF-8');
    const headers = getResponse.getAllHeaders();
    const match = html.match(/<input[^>]*name="authenticity_token"[^>]*value="([^"]*)"/);
    if (!match || !match[1]) {
      Logger.log('エラー: CSRFトークンが見つかりませんでした。');
      return null;
    }
    const csrfToken = match[1];

    cookieMap = updateCookieMap(cookieMap, headers['Set-Cookie'] || headers['set-cookie']);
    
    addRandomDelay(500, 1000);

    const mandatoryParams = {
      'authenticity_token': csrfToken,
      'form[company_id]': credentials.companyId,
      'form[login_id]': credentials.loginId,
      'form[password]': credentials.password,
      'form[next]': '/ja',
      'commit': 'ログイン'
    };

    const repeatingParams = [
      ['form[fill_company_id_and_login_id]', '0'],
      ['form[fill_company_id_and_login_id]', '1']
    ];

    const allEntries = Object.entries(mandatoryParams).concat(repeatingParams);
    const payloadString = allEntries.map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`).join('&');

    const postOptions = {
      method: 'POST',
      payload: payloadString,
      contentType: 'application/x-www-form-urlencoded',
      followRedirects: false,
      muteHttpExceptions: true,
      headers: {
        'User-Agent': USER_AGENT,
        'Cookie': formatCookieHeader(cookieMap),
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
        'Accept-Language': 'ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7',
        'Referer': LOGIN_URL,
        'Origin': 'https://atnd.ak4.jp',
        'Upgrade-Insecure-Requests': '1',
        'DNT': '1'
      }
    };

    const postResponse = UrlFetchApp.fetch(LOGIN_URL, postOptions);
    const statusCode = postResponse.getResponseCode();
    const postHeaders = postResponse.getAllHeaders();
    
    cookieMap = updateCookieMap(cookieMap, postHeaders['Set-Cookie'] || postHeaders['set-cookie']);

    if (statusCode === 302 || statusCode === 303) {
      const location = postHeaders['Location'] || postHeaders['location'];
      const locationUrl = location ? (location.startsWith('http') ? location : 'https://atnd.ak4.jp' + location) : '';
      
      if (locationUrl && (locationUrl.includes(MANAGER_URL) || locationUrl === ROOT_JA_URL)) {
        addRandomDelay(1500, 2500);
        
        const finalOptions = {
          method: 'GET',
          headers: {
            'User-Agent': USER_AGENT,
            'Cookie': formatCookieHeader(cookieMap),
            'Referer': LOGIN_URL,
            'Upgrade-Insecure-Requests': '1',
            'DNT': '1'
          },
          muteHttpExceptions: true,
          followRedirects: true
        };
        
        const finalResponse = UrlFetchApp.fetch(locationUrl, finalOptions);
        cookieMap = updateCookieMap(cookieMap, finalResponse.getAllHeaders()['Set-Cookie'] || finalResponse.getAllHeaders()['set-cookie']);
        
        const finalCookieString = formatCookieHeader(cookieMap);
        Logger.log('成功: ログイン成功。');
        addRandomDelay(3000, 5000);
        return finalCookieString;
      } else {
        Logger.log(`エラー: リダイレクト先不正: ${locationUrl}`);
        return null;
      }
    } 
    
    const postHtml = postResponse.getContentText('UTF-8');
    const toastMatch = postHtml.match(/<div class="c-toast\s*p-toast--runtime">([\s\S]*?)<\/div>/i);
    let errorMessage = 'エラーメッセージなし';
    if (toastMatch && toastMatch[1].trim() !== '') {
      errorMessage = toastMatch[1].trim().replace(/<[^>]*>/g, '').replace(/\s+/g, ' ').trim();
    }
    Logger.log(`エラー: ログイン失敗: ${statusCode}, ${errorMessage}`);
    return null;

  } catch (e) {
    Logger.log('エラー: ログイン例外: ' + e.message);
    return null;
  }
}

/**
 * HTMLページ取得 (Cookie維持、再ログイン対応)
 * @param {Object} initialCookieMap
 * @param {string} url
 * @return {Object} { html: string, cookieMap: Object }
 */
function fetchPageHTML(initialCookieMap, url) {
  let currentCookieMap = {...initialCookieMap};
  let retryCount = 0;
  const maxRetries = 3;

  while (retryCount < maxRetries) {
    addRandomDelay(2000, 4000);
    const options = {
      method: 'GET',
      headers: {
        'Cookie': formatCookieHeader(currentCookieMap),
        'User-Agent': USER_AGENT,
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
        'Accept-Language': 'ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7',
        'Referer': getReferer(url),
        'Upgrade-Insecure-Requests': '1',
        'DNT': '1'
      },
      muteHttpExceptions: true,
      followRedirects: true
    };

    try {
      const response = UrlFetchApp.fetch(url, options);
      const statusCode = response.getResponseCode();
      const html = response.getContentText('UTF-8');

      currentCookieMap = updateCookieMap(currentCookieMap, response.getAllHeaders()['Set-Cookie'] || response.getAllHeaders()['set-cookie']);
      
      if (html.includes('<title>AKASHI - ログイン</title>')) {
        const newCookieString = loginToAkashiWithRetry();
        if (!newCookieString) return { html: '', cookieMap: currentCookieMap };
        currentCookieMap = cookieStringToMap(newCookieString);
        retryCount++;
        continue;
      }

      if (statusCode === 200) {
        return { html, cookieMap: currentCookieMap };
      } else {
        retryCount++;
      }
    } catch (e) {
      retryCount++;
    }
  }

  return { html: '', cookieMap: currentCookieMap };
}

/**
 * 時間文字列判定
 * @param {string} str
 * @return {boolean}
 */
function isTime(str) {
  if (!str || str === '--:--' || str === '') return false;
  const parts = str.split(':');
  if (parts.length !== 2) return false;
  const h = parseInt(parts[0], 10);
  const m = parseInt(parts[1], 10);
  return !isNaN(h) && !isNaN(m) && h >= 0 && h < 24 && m >= 0 && m < 60;
}

/**
 * 時間を分に変換
 * @param {string} str
 * @return {number}
 */
function timeToMinutes(str) {
  if (!isTime(str)) return 0;
  const [h, m] = str.split(':').map(Number);
  return h * 60 + m;
}

/**
 * 分を時間文字列に変換
 * @param {number} mins
 * @return {string}
 */
function minutesToTime(mins) {
  if (mins < 0) mins = 0;
  const h = Math.floor(mins / 60);
  const m = mins % 60;
  return `${h.toString().padStart(2, '0')}:${m.toString().padStart(2, '0')}`;
}

/**
 * 理由キーワードチェック
 * @param {string} str
 * @return {boolean}
 */
function checkReason(str) {
  if (!str) return false;
  const keywords = ['理由', 'ため', '為', 'に基づく', '会議', 'による', 'につき'];
  return keywords.some(k => str.includes(k));
}

/**
 * チェック対象に対応する理由が記載されているか判定
 *
 * 対象ワードと理由を表すワードのAND条件。
 * 理由欄全体を検索する。
 *
 * @param {string} reason 理由欄
 * @param {string} targetKeyword 対象ワード
 * @return {boolean}
 */
function checkSpecificReason(reason, targetKeyword) {
  if (!reason) return false;

  return (
    reason.includes(targetKeyword) &&
    checkReason(reason)
  );
}

/**
 * CSRFトークン抽出
 * @param {string} html
 * @return {string|null}
 */
function extractCsrfToken(html) {
  const match = html.match(/<meta name="csrf-token" content="([^"]+)" \/>/);
  return match ? match[1] : null;
}

/**
 * 勤怠記録を取得
 * @param {Map} cookieMap
 * @param {number} empId
 * @param {string} yearMonth
 * @param {string} csrfToken
 * @return {string|null}
 */
function fetchAttendanceRecords(cookieMap, empId, yearMonth, csrfToken) {
  const timestamp = Date.now();
  const url = `https://atnd.ak4.jp/ja/manager/attendance/records/${empId}/${yearMonth}/?_=${timestamp}`;
  const headers = {
    'User-Agent': USER_AGENT,
    'Accept': 'text/javascript, application/javascript, application/ecmascript, application/x-ecmascript, */*; q=0.01',
    'X-CSRF-Token': csrfToken,
    'X-Requested-With': 'XMLHttpRequest',
    'Referer': `https://atnd.ak4.jp/ja/manager/attendance/${empId}/${yearMonth}`,
    'Cookie': formatCookieHeader(cookieMap),
    'Accept-Language': 'ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7',
    'DNT': '1'
  };
  const options = { method: 'get', headers, muteHttpExceptions: true, followRedirects: true, validateHttpsCertificates: false };
  const response = UrlFetchApp.fetch(url, options);
  const code = response.getResponseCode();
  const text = response.getContentText();
  if (code !== 200) {
    Logger.log(`XHR失敗 Code: ${code}`);
    return null;
  }
  updateCookieMap(cookieMap, response.getHeaders()['Set-Cookie'] || []);
  return text;
}

/**
 * 現在のチェック対象となるAKASHI勤怠期間の年月を取得する。
 *
 * AKASHIは毎月20日締め。
 * yyyyMMは暦月ではなく、勤怠期間を表す。
 *
 * 実行日による切り替え：
 *   1日～21日  → 当月のyyyyMM
 *   22日～末日 → 翌月のyyyyMM
 *
 * @return {string} AKASHI勤怠期間のyyyyMM
 */
function getTargetYearMonth() {
  const { date: nowJST } = getCurrentJSTAndDateString();
  const day = nowJST.getDate();
  let year = nowJST.getFullYear();
  let month = nowJST.getMonth() + 1;
  if (day >= 22) {
    month++;
    if (month > 12) { month = 1; year++; }
  }
  return `${year}${month.toString().padStart(2, '0')}`;
}

/**
 * 指定されたyyyyMMの前月を取得
 * @param {string} yearMonth yyyyMM
 * @return {string} 前月のyyyyMM
 */
function getPreviousYearMonth(yearMonth) {
  let year = parseInt(yearMonth.substring(0, 4), 10);
  let month = parseInt(yearMonth.substring(4, 6), 10);
  month--;
  if (month < 1) {
    month = 12;
    year--;
  }
  return `${year}${month.toString().padStart(2, '0')}`;
}

/**
 * Cookie文字列をマップに変換
 * @param {string} cookieStr
 * @return {Object}
 */
function cookieStringToMap(cookieStr) {
  const map = {};
  if (cookieStr) {
    cookieStr.split('; ').forEach(pair => {
      const [k, v] = pair.split('=');
      if (k) map[k.trim()] = v.trim();
    });
  }
  return map;
}

/**
 * スクリプトプロパティからURLを取得し、特定日マスタを取得
 * @return {Object} { "20260106": "部会議" }
 */
function getSpecialDaysMaster() {
  const url = PropertiesService.getScriptProperties().getProperty('EVENT_SHEET_URL');
  if (!url) {
    Logger.log('警告: EVENT_SHEET_URL が設定されていません。');
    return {};
  }
  try {
    const ss = SpreadsheetApp.openByUrl(url);
    const sheet = ss.getSheets()[0]; // 1番目のシート
    const data = sheet.getDataRange().getValues();
    const master = {};
    for (let i = 1; i < data.length; i++) {
      const dateObj = data[i][0];
      const eventName = data[i][1];
      if (dateObj instanceof Date && eventName) {
        const yyyymmdd = Utilities.formatDate(dateObj, "JST", "yyyyMMdd");
        master[yyyymmdd] = eventName.toString();
      }
    }
    return master;
  } catch (e) {
    Logger.log('エラー: スプレッドシートの取得に失敗しました。' + e.message);
    return {};
  }
}

/**
 * JSから記録解析
 * @param {string} jsText
 * @param {string} pageHtml
 * @param {number} empId
 * @return {Object|null} { name, formatType, days[] }
 */
function parseRecordsFromJs(jsText, pageHtml, empId) {
  // 名前抽出: ruby/rt除去、漢字のみ
  const nameMatch = pageHtml.match(/<h2 class="p-roster-header__name">([\s\S]*?)<\/h2>/);
  let name = `従業員${empId}`;
  if (nameMatch) {
    const rubyText = nameMatch[1].replace(/<rt>[\s\S]*?<\/rt>/g, '').replace(/<\/?ruby>/g, '');
    name = rubyText.replace(/\s+/g, '').trim();
  }
  Logger.log(name + 'さんのチェック');

  // formatType & recordsId
  let recordsId = '', formatType = '';
  const flexMatch = jsText.match(/data-attendance-records="flex_(\d+)"/);
  const normalMatch = jsText.match(/data-attendance-records="normal_labor_(\d+)"/);
  if (flexMatch) {
    recordsId = `flex_${flexMatch[1]}`; formatType = 'flex';
  } else if (normalMatch) {
    recordsId = `normal_labor_${normalMatch[1]}`; formatType = 'normal';
  } else {
    return null;
  }

  // replaceWith 内の HTML 抽出
  let tableHtml = '';
  const htmlMatch = jsText.match(/replaceWith\s*\(\s*(["'])((?:\\[\s\S]|[^\\])*?)\1\s*\)/);
  if (htmlMatch && htmlMatch[2]) {
    let rawHtml = htmlMatch[2]
      .replace(/\\"/g, '"')
      .replace(/\\\//g, '/')
      .replace(/\\t/g, '\t')
      .replace(/\\r/g, '')
      .replace(/\\n/g, '\n')
      .replace(/=\\"/g, '="')
      .replace(/\\">/g, '">');
    const tableMatch = rawHtml.match(/<table\s+class=(?:["']c-main-table-none-sidespace p-roster-main-table polyfill-sticky["']|\\"c-main-table-none-sidespace p-roster-main-table polyfill-sticky\\")[^>]*>([\s\S]*<\/table>)/);
    if (tableMatch && tableMatch[0]) {
      tableHtml = tableMatch[0];
    } else {
      Logger.log(`<table> 抽出失敗 from jsText: ${rawHtml.substring(0, 6000)}`);
    }
  } else {
    // フォールバック: jsText 全体から <table> を検索
    const tableMatch = jsText.match(/<table\s+class=(?:["']c-main-table-none-sidespace p-roster-main-table polyfill-sticky["']|\\"c-main-table-none-sidespace p-roster-main-table polyfill-sticky\\")[^>]*>([\s\S]*<\/table>)/);
    if (tableMatch && tableMatch[0]) {
      tableHtml = tableMatch[0];
    } else {
      // 最終手段: pageHtml からテーブルを抽出
      const pageTableMatch = pageHtml.match(/<table[^>]*class=["']c-main-table-none-sidespace p-roster-main-table polyfill-sticky["'][^>]*>[\s\S]*?<\/table>/);
      if (pageTableMatch) {
        tableHtml = pageTableMatch[0];
      } else {
        Logger.log(`pageHtmlからテーブル抽出失敗: ${pageHtml.substring(0, 1000)}`);
        return null;
      }
    }
  }

  const days = [];
  // <tr> 要素を抽出（各行を個別にキャプチャし、理由行も含む）
  const rowMatches = tableHtml.match(/<tr id="working_report_\d{8}"[\s\S]*?(?:<tr class="c-main-table-body__row--\w+"[\s\S]*?<\/tr>|\s*(?=<tr id="working_report_\d{8}"|\s*<\/tbody>))/g) || [];

  if (!rowMatches.length) {
    Logger.log(`rowMatches が見つかりません: ${tableHtml.substring(0, 6000)}`);
  }

  rowMatches.forEach(block => {
    const dateMatch = block.match(/working_report_(\d{8})/);
    if (!dateMatch) {
      Logger.log(`日付マッチ失敗: ${block.substring(0, 500)}`);
      return;
    }
    const dateStr = dateMatch[1];

    // 理由抽出: second-line-fields 内の理由を対象
    let reason = '';
    const reasonBlockMatch = block.match(/<tr class="c-main-table-body__row--\w+"[\s\S]*?<td[^>]*class="c-main-table-body__cell second-line-fields"[^>]*>[\s\S]*?理由[\s\S]*?<\/td>[\s\S]*?<\/tr>/);
    if (reasonBlockMatch) {
      let tdContent = reasonBlockMatch[0].match(/<td[^>]*class="c-main-table-body__cell second-line-fields"[^>]*>([\s\S]*?)<\/td>/)[1].trim();
      //reason = tdContent.replace(/<span[^>]*>理由<\/span>/i, '').trim() || '';
      const reasonRegex = /理由\n\s*?<\/span>[\s\S]*?([^<]+)[\s\S]*?<\/td>/;
      const reasonMatch = block.match(reasonRegex);
      if (reasonMatch && reasonMatch.length > 1) {
       reason = reasonMatch[1].trim(); 
      } else {
         reason = '';
      }
    } else {
       reason = '';
    }

    const mainTrMatch = block.match(/<tr id="working_report_.*?>([\s\S]*?)<\/tr>/);
    if (!mainTrMatch) {
      Logger.log(`メインTRマッチ失敗 (${dateStr}): ${block.substring(0, 500)}`);
      return;
    }
    const cells = mainTrMatch[1].match(/<td[^>]*>([\s\S]*?)<\/td>/g) || [];
    if (cells.length < (formatType === 'flex' ? 9 : 10)) {
      Logger.log(`セル数不足 (${dateStr}): ${cells.length} 個見つかりました`);
      return;
    }

    const getCellText = (index) => cells[index] ? cells[index].replace(/<td[^>]*>/, '').replace(/<\/td>/g, '').trim().replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim() : '';
    const getTimesFromCell = (index, lines) => {
      const cellHtml = cells[index] || '';
      const spans = cellHtml.match(/<span[^>]*>([^<]+)<\/span>/g) || [];
      const times = spans.map(s => s.match(/<span[^>]*>([^<]+)<\/span>/)[1].trim());
      return times.length >= lines ? times.slice(0, lines) : times.concat(Array(lines - times.length).fill('--:--'));
    };

    const clockTimes = getTimesFromCell(2, 2);
    const actualTimes = getTimesFromCell(3, 2);
    const plannedTimes = getTimesFromCell(4, 2);
    const statusCell = getCellText(5);
    const totalTime = getCellText(6);
    const breakTime = getCellText(7);
    const nightTime = getCellText(8);
    let overtime = formatType === 'normal' ? getCellText(9) : (isTime(totalTime) ? minutesToTime(timeToMinutes(totalTime) - 450) : '0:00');
    const lateTime = getCellText(formatType === 'normal' ? 10 : 9);

    // 処理欄の申請状態を取得
    const approvalStatusMatch = block.match(
      /<span[^>]*class="[^"]*p-application-attendance__badge[^"]*"[^>]*>\s*([^<]*)<\/span>/
    );
    const approvalStatus = approvalStatusMatch
      ? approvalStatusMatch[1].trim()
      : '';

    days.push({
      dateStr, clockIn: clockTimes[0], clockOut: clockTimes[1],
      actualIn: actualTimes[0], actualOut: actualTimes[1],
      plannedIn: plannedTimes[0], plannedOut: plannedTimes[1],
      status: statusCell, totalTime, breakTime, overtime, nightTime, lateTime, 
      reason, approvalStatus
    });
  });

  return days.length > 0 ? { name, formatType, days } : null;
}

// ==============================================================================
// 3. チェック処理
// ==============================================================================
/**
 * 1日分の勤怠情報をチェックする
 *
 * @param {Object} day 1日分の勤怠情報
 * @param {string} formatType flex または normal
 * @param {Object} specialDays 特定日マスタ
 * @return {Array<string>} 指摘メッセージ一覧
 */
function checkAttendanceDay(day, formatType, specialDays) {

  const errorMessages = [];

  const addError = message => {
    if (!errorMessages.includes(message)) {
      errorMessages.push(message);
    }
  };

  const dateStr = day.dateStr;

  let reason = day.reason || '';
  if (reason.startsWith('理由 ')) {
    reason = reason.substring(3).trim();
  }

  let overtime = day.overtime;

  // 理由の判定
  const hasClockReason =
    checkSpecificReason(reason, '打刻');
  const hasLateReason =
    checkSpecificReason(reason, '遅刻');
  const hasEarlyReason =
    checkSpecificReason(reason, '早退');
  const hasOvertimeReason =
    checkSpecificReason(reason, '残業');
  const hasOvertimeInstruction =
    reason.includes('指示');

  // 特定日イベント
  if (
    specialDays[dateStr] &&
    !day.status.includes('休')
  ) {
    const targetEventString = specialDays[dateStr];
    const keywords = targetEventString
      .split(',')
      .map(k => k.trim());
    const isOk = keywords.some(
      keyword => reason.includes(keyword)
    );
    if (!isOk) {
      addError(
        `「${keywords[0]}」の開催日ですが、不参加でしょうか`
      );
    }
  }

  // 実績未入力
  if (
    ![
      '年休',
      '記念日休暇',
      '振替休日',
      '代休',
      '休日',
      '休業',
      '欠勤'
    ].some(k => day.status.includes(k))
  ) {
    if (
      isTime(day.plannedIn) &&
      !isTime(day.actualIn)
    ) {
      addError(
        '出勤予定がありますが、出勤実績が入力されていません'
      );
    }

    if (
      isTime(day.plannedOut) &&
      !isTime(day.actualOut)
    ) {
      addError(
        '退勤予定がありますが、退勤実績が入力されていません'
      );
    }
  }

  // 勤務予定未入力
  if (
    !day.status.trim() &&
    (
      isTime(day.clockIn) ||
      isTime(day.clockOut) ||
      isTime(day.actualIn) ||
      isTime(day.actualOut)
    )
  ) {
    if (
      !isTime(day.plannedIn) ||
      !isTime(day.plannedOut)
    ) {
      addError(
        '打刻または勤務実績がありますが、勤務予定が入力されていません'
      );
    }
  }

  // 打刻忘れ
  if (
    (
      (!isTime(day.clockIn) && isTime(day.actualIn)) ||
      (!isTime(day.clockOut) && isTime(day.actualOut))
    ) &&
    !hasClockReason
  ) {
    addError(
      '打刻忘れがありますが、打刻理由が記載されていません'
    );
  }

  // 出勤打刻と実績の乖離
  if (
    isTime(day.clockIn) &&
    isTime(day.actualIn)
  ) {
    const diff =
      timeToMinutes(day.clockIn) -
      timeToMinutes(day.actualIn);
    if (!hasClockReason) {
      if (diff > 0) {
        addError(
          `出勤打刻が実績より${diff}分遅れていますが、打刻理由が記載されていません`
        );
      } else if (diff <= -30) {
        addError(
          '出勤打刻が実績より30分以上早くなっていますが、打刻理由が記載されていません'
        );
      }
    }
  }

  // 退勤打刻と実績の乖離
  if (
    isTime(day.clockOut) &&
    isTime(day.actualOut)
  ) {
    const diff =
      timeToMinutes(day.clockOut) -
      timeToMinutes(day.actualOut);

    if (!hasClockReason) {
      if (diff < 0) {
        addError(
          `退勤打刻が実績より${Math.abs(diff)}分早くなっていますが、打刻理由が記載されていません`
        );
      } else if (diff >= 30) {
        addError(
          '退勤打刻が実績より30分以上遅くなっていますが、打刻理由が記載されていません'
        );
      }
    }
  }

  // 遅刻・早退の理由チェック
  if (
    day.status.includes('遅刻') &&
    !hasLateReason
  ) {
    addError(
      '勤務状況に遅刻がありますが、遅刻理由が記載されていない可能性があります'
    );
  }
  if (
    day.status.includes('早退') &&
    !hasEarlyReason
  ) {
    addError(
      '勤務状況に早退がありますが、早退理由が記載されていない可能性があります'
    );
  }

  // 遅刻・早退と予定・実績の整合性チェック
  // 遅刻なのに実績が予定以前
  if (
    day.status.includes('遅刻') &&
    isTime(day.plannedIn) &&
    isTime(day.actualIn) &&
    timeToMinutes(day.actualIn) <=
    timeToMinutes(day.plannedIn)
  ) {
    addError(
      '勤務状況が遅刻ですが、出勤実績が予定時刻以前となっています。勤務状況または実績を確認してください'
    );
  }
  // 早退なのに実績が予定以降
  if (
    day.status.includes('早退') &&
    isTime(day.plannedOut) &&
    isTime(day.actualOut) &&
    timeToMinutes(day.actualOut) >=
    timeToMinutes(day.plannedOut)
  ) {
    addError(
      '勤務状況が早退ですが、退勤実績が予定時刻以降となっています。勤務状況または実績を確認してください'
    );
  }

  // 遅刻時の休憩時間
  if (
    day.status.includes('遅刻') &&
    isTime(day.plannedIn) &&
    isTime(day.actualIn)
  ) {
    const breakMin = timeToMinutes(day.breakTime);
    const lateMin = timeToMinutes(day.lateTime);
    if (
      lateMin >= 180 &&
      breakMin > 30
    ) {
      addError(
        '休憩時間が遅刻時間として換算されている可能性があります'
      );
    }
  }

  // 早退時の休憩時間
  if (
    day.status.includes('早退') &&
    isTime(day.plannedOut) &&
    isTime(day.actualOut)
  ) {
    const breakMin = timeToMinutes(day.breakTime);
    const lateMin = timeToMinutes(day.lateTime);
    if (
      lateMin >= 240 &&
      breakMin > 30
    ) {
      addError(
        '休憩時間が早退時間として換算されている可能性があります'
      );
    }
  }

  // 予定より前の退勤
  if (
    isTime(day.clockOut) &&
    isTime(day.plannedOut) &&
    timeToMinutes(day.clockOut) <
    timeToMinutes(day.plannedOut) &&
    !day.status.includes('午後半年休') &&
    !hasEarlyReason
  ) {
    addError(
      '退勤予定前に打刻されていますが、早退理由が記載されていない可能性があります'
    );
  }

  // 在宅勤務
  if (
    reason.includes('在宅勤務') &&
    !day.status.includes('在宅勤務') &&
    !['出社', '出勤', '移動'].some(
      k => reason.includes(k)
    )
  ) {
    addError(
      '理由欄に在宅勤務とあるが勤務状況に未記載です、出社していなければ勤務状況を更新してください'
    );
  }
  if (
    day.status.includes('在宅勤務') &&
    ['出社', 'へ出勤', 'に出勤', '移動'].some(
      k => reason.includes(k)
    )
  ) {
    addError(
      '勤務状況が在宅勤務とありますが理由欄に出社があるので確認してください'
    );
  }

  // 休憩時間
  if (
    isTime(day.totalTime) &&
    isTime(day.breakTime)
  ) {
    let totalMin = timeToMinutes(day.totalTime);
    const breakMin = timeToMinutes(day.breakTime);

    if (day.status.includes('午前半年休')) {
      totalMin -= 180;
    } else if (day.status.includes('午後半年休')) {
      totalMin -= 270;
    } else if (day.status.match(/年休|記念日休暇/)) {
      totalMin -= 450;
    }
    if (
      totalMin > 480 &&
      breakMin < 60
    ) {
      addError(
        '実働8時間超なのに休憩1時間未満です'
      );
    } else if (
      totalMin > 360 &&
      breakMin < 45
    ) {
      addError(
        '実働6時間超なのに休憩45分未満です'
      );
    }
  }

  // 電車遅延
  if (day.status.includes('電車遅延')) {

    if (
      isTime(day.actualIn) &&
      isTime(day.plannedIn) &&
      day.actualIn === day.plannedIn
    ) {
      addError(
        '電車遅延理由があるが実績出勤時間が予定と同一となっています'
      );
    }
    if (day.status.includes('遅刻')) {
      addError(
        '電車遅延にも関わらず勤務状況に遅刻が含まれています'
      );
    }
  }

  // 残業
  if (
    isTime(overtime) &&
    timeToMinutes(overtime) > 0 &&
    (
      !hasOvertimeReason ||
      !hasOvertimeInstruction
    )
  ) {
    // フレックスの1時間以内は除外
    if (
      !(
        formatType === 'flex' &&
        timeToMinutes(overtime) <= 60
      )
    ) {
      addError(
        '残業がありますが、残業理由または指示者が記載されていません'
      );
    }
  }

  // 残業理由と退勤実績の矛盾
  if (
    hasOvertimeReason &&
    isTime(day.actualOut) &&
    isTime(day.plannedOut) &&
    timeToMinutes(day.actualOut) <=
    timeToMinutes(day.plannedOut)
  ) {
    addError(
      '残業理由が記載されていますが、退勤実績が予定時刻以前となっています。退勤実績を確認してください'
    );
  }

  // 半日休暇
  if (
    (
      day.status.includes('午前半年休') ||
      day.status.includes('午後半年休')
    ) &&
    isTime(overtime) &&
    timeToMinutes(overtime) > 0
  ) {
    addError(
      '半日休暇にもかかわらず残業が入力されています'
    );
  }
  if (
    (
      day.status.includes('午前半年休') ||
      day.status.includes('午後半年休')
    ) &&
    isTime(day.breakTime) &&
    timeToMinutes(day.breakTime) >= 45
  ) {
    addError(
      '半日休暇にもかかわらず勤務時間外の不要な休憩時間が入力されている可能性があります'
    );
  }

  // 半日休暇の遅刻・早退チェック
  // 午前半休：13:00を過ぎて出勤
  if (
    day.status.includes('午前半年休') &&
    isTime(day.actualIn) &&
    timeToMinutes(day.actualIn) > 780
  ) {
    addError(
      '午前半休ですが、出勤実績が13:00を過ぎています。遅刻の状況を確認してください'
    );
  }
  // 午後半休：12:00より前に退勤
  if (
    day.status.includes('午後半年休') &&
    isTime(day.actualOut) &&
    timeToMinutes(day.actualOut) < 720
  ) {
    addError(
      '午後半休ですが、退勤実績が12:00より前となっています。早退の状況を確認してください'
    );
  }

  // 振替出勤
  if (
    day.status.includes('振替出勤') &&
    (
      !checkReason(reason) ||
      !reason.includes('指示')
    )
  ) {
    addError(
      '振替出勤にもかかわらず、休出理由または指示者が記載されていません'
    );
  }

  // 振替休日
  if (
    day.status.includes('振替休日') &&
    !['の振休', 'の振替休日'].some(
      k => reason.includes(k)
    )
  ) {
    addError(
      '振替休日にもかかわらず、振替元の日付が記載されていません'
    );
  }

  // 休日出勤
  if (
    day.status.includes('休日出勤') &&
    (
      !checkReason(reason) ||
      !reason.includes('指示')
    )
  ) {
    addError(
      '休日出勤にもかかわらず、休出理由または指示者が記載されていません'
    );
  }

  // 代休
  if (
    day.status.includes('代休') &&
    !reason.includes('代休')
  ) {
    addError(
      '代休にもかかわらず、代休元の日付が記載されていません'
    );
  }

  // 年休＋在宅勤務
  if (
    day.status.includes('年休') &&
    !day.status.includes('半年休') &&
    day.status.includes('在宅勤務')
  ) {
    addError(
      '有休と在宅勤務が同時に記載されています'
    );
  }

  // 年休・半日休暇の理由チェック
  if (
    (
      day.status.includes('年休') ||
      day.status.includes('記念日休暇')
    ) &&
    !reason.trim()
  ) {
    addError(
      '休暇を取得していますが、理由欄が空欄です'
    );
  }
  return errorMessages;
}

// ==============================================================================
// 4. メイン
// ==============================================================================
function main() {
  const sessionCookie = loginToAkashiWithRetry();
  if (!sessionCookie) {
    Logger.log('エラー: AKASHIログイン失敗');
    sendToGoogleChat(
      `【勤怠チェック失敗】対象月: ${getTargetYearMonth()} ログイン失敗`,
      false
    );
    Logger.log('Google Chat通知完了');
    return;
  }
  checkMonthlyAttendance(sessionCookie);
}

/**
 * 勤怠実績チェックおよびGoogle Chat通知を行う。
 *
 * @param {string} sessionCookie ログイン済みCookie文字列
 * @return {void}
 */
function checkMonthlyAttendance(sessionCookie) {
  const currentYearMonth = getTargetYearMonth();
  const previousYearMonth = getPreviousYearMonth(currentYearMonth);
  const { dateStr: todayStr } = getCurrentJSTAndDateString();
  const dayOfMonth = parseInt(todayStr.substring(6, 8), 10);
  // 22日～27日は前期間もチェック
  const targetYearMonths =
    dayOfMonth >= 22 && dayOfMonth <= 27
      ? [previousYearMonth, currentYearMonth]
      : [currentYearMonth];
  let cookieMap = cookieStringToMap(sessionCookie);
  const errorsByEmployee = {};
  let totalErrors = 0;
  Logger.log(
    `勤怠チェック開始: 対象期間=${targetYearMonths.join(',')}, ` +
    `対象従業員数=${TARGET_EMPLOYEE_IDS.length}`
  );

  // 特定日マスタの取得
  const specialDays = getSpecialDaysMaster();

  // マネージャーページ取得
  Logger.log(`ページ取得開始: URL=${MANAGER_URL}`);
  let res = fetchPageHTML(cookieMap, MANAGER_URL);
  const managerHtmlLength =
    res && res.html ? res.html.length : 0;
  const managerLoginPage =
    res && res.html
      ? res.html.includes('<title>AKASHI - ログイン</title>')
      : false;
  if (!res || !res.html || managerLoginPage) {
    Logger.log(
      `エラー: ページ取得失敗: URL=${MANAGER_URL}, ` +
      `htmlLength=${managerHtmlLength}, ` +
      `loginPage=${managerLoginPage}`
    );
    sendToGoogleChat(
      `【勤怠チェック失敗】対象月: ${targetYearMonths.join('-')} マネージャーページ取得失敗`,
      false
    );
    Logger.log('Google Chat通知完了');
    return;
  }
  cookieMap = res.cookieMap;

  // 従業員別チェック
  TARGET_EMPLOYEE_IDS.forEach(empId => {
    targetYearMonths.forEach(yearMonth => {
      const pageUrl =
        `https://atnd.ak4.jp/ja/manager/attendance/${empId}/${yearMonth}`;
      // ページ取得開始
      Logger.log(`ページ取得開始: URL=${pageUrl}`);
      res = fetchPageHTML(cookieMap, pageUrl);
      const htmlLength =
        res && res.html ? res.html.length : 0;
      const loginPage =
        res && res.html
          ? res.html.includes('<title>AKASHI - ログイン</title>')
          : false;
      if (!res || !res.html || loginPage) {
        Logger.log(
          `エラー: ページ取得失敗: URL=${pageUrl}, ` +
          `htmlLength=${htmlLength}, ` +
          `loginPage=${loginPage}`
        );
        return;
      }
      cookieMap = res.cookieMap;

      // CSRFトークン取得
      const csrfToken = extractCsrfToken(res.html);
      if (!csrfToken) {
        Logger.log(
          `エラー: CSRFトークン取得失敗: URL=${pageUrl}`
        );
        return;
      }
      Logger.log(`CSRFトークン取得成功: URL=${pageUrl}`);

      // 勤怠実績取得
      const jsText = fetchAttendanceRecords(
        cookieMap,
        empId,
        yearMonth,
        csrfToken
      );
      if (!jsText) {
        Logger.log(
          `エラー: 勤怠実績取得失敗: URL=${pageUrl}`
        );
        return;
      }

      Logger.log(`勤怠実績取得成功: URL=${pageUrl}`);

      // 勤怠データ解析
      const employeeData = parseRecordsFromJs(
        jsText,
        res.html,
        empId
      );
      if (!employeeData || employeeData.days.length === 0) {
        Logger.log(
          `エラー: 勤怠データ解析失敗: URL=${pageUrl}`
        );
        return;
      }
      const employeeName = employeeData.name;
      if (!errorsByEmployee[employeeName]) {
        errorsByEmployee[employeeName] = [];
      }
      employeeData.days.forEach(day => {
        // 当日および未来日は除外
        if (day.dateStr >= todayStr) return;
        const errorMessages = checkAttendanceDay(
          day,
          employeeData.formatType,
          specialDays
        );
        let reason = day.reason || '';
        if (reason.startsWith('理由 ')) {
          reason = reason.substring(3).trim();
        }
        errorMessages.forEach(errorMessage => {
          errorsByEmployee[employeeName].push({
            dateStr: day.dateStr,
            yearMonth,
            errorMessage,
            status: day.status,
            reason,
            approvalStatus: day.approvalStatus
          });
          totalErrors++;
        });
      });
    });
  });

  // ============================================================
  // Google Chat通知
  // ============================================================
  let message = '';
  if (totalErrors > 0) {
    message =
      `【勤怠指摘事項_${targetYearMonths.join('-')}】 ${totalErrors}件\n`;
    for (
      const [name, empErrors]
      of Object.entries(errorsByEmployee)
    ) {
      if (empErrors.length === 0) continue;
      message += `\n対象者=${name} さん\n`;
      empErrors.forEach(err => {
        message +=
          `日付=${err.dateStr}, ` +
          `指摘=${err.errorMessage}, ` +
          `勤務状況=${err.status}, ` +
          `理由欄=${err.reason}\n`;
        if (err.approvalStatus === '申請中') {
          message +=
            ' ※現在申請中のため、修正内容がまだ反映されていない可能性があります。\n';
        }
      });
    }
    sendToGoogleChat(message, true);
  } else {
    message =
      `【勤怠チェック完了】対象月: ${targetYearMonths.join('-')}\n` +
      `指摘事項なし（0件）です。全て問題ありませんでした。`;
    sendToGoogleChat(message, false);
  }
  Logger.log(
    `Google Chat通知完了: 指摘件数=${totalErrors}`
  );
}

function testJSTDate() {
  const { date: nowJST, dateStr } = getCurrentJSTAndDateString();
  Logger.log(`現在JST: ${nowJST}, dateStr: ${dateStr}`);
}
