const SHEET_NAME = 'NewsItems';
const HEADERS = ['id', 'title', 'link', 'description', 'pubDate', 'source', 'category', 'thumbnail', 'addedAt'];
const RSS_CACHE_SECONDS = 600; // 10 minutes

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function handleRssProxy(rawUrl) {
  const url = String(rawUrl || '').trim();
  if (!/^https?:\/\//i.test(url)) {
    return createJsonResponse({ status: 'error', message: 'Invalid RSS URL.' });
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'rss_' + Utilities.base64EncodeWebSafe(url).slice(0, 180);
  const cachedXml = cache.get(cacheKey);
  if (cachedXml) {
    return createJsonResponse({ status: 'ok', xml: cachedXml, cached: true });
  }

  const response = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'User-Agent': 'Mozilla/5.0 (compatible; RSSReader/1.0)',
      'Accept': 'application/rss+xml, application/xml, text/xml, */*'
    }
  });

  const code = response.getResponseCode();
  if (code < 200 || code >= 300) {
    return createJsonResponse({ status: 'error', message: 'Upstream RSS HTTP ' + code });
  }

  const xml = response.getContentText();
  if (xml && xml.length < 95000) { // CacheService per-entry limit is ~100KB
    cache.put(cacheKey, xml, RSS_CACHE_SECONDS);
  }

  return createJsonResponse({ status: 'ok', xml: xml, cached: false });
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === 'rss') {
      return handleRssProxy(e.parameter.url);
    }

    const sheet = getSheet();
    const values = sheet.getDataRange().getValues();
    const categoryFilter = e && e.parameter && e.parameter.category ? e.parameter.category.trim() : '';

    if (values.length <= 1) {
      return createJsonResponse({ status: 'ok', items: [] });
    }

    const headers = values[0];
    const items = [];

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (!row[0] && !row[1]) continue;

      const obj = {};
      headers.forEach((h, idx) => {
        obj[h] = row[idx];
      });

      if (!categoryFilter || categoryFilter === 'All' || obj.category === categoryFilter) {
        items.push(obj);
      }
    }

    items.reverse();
    return createJsonResponse({ status: 'ok', items: items });
  } catch (err) {
    return createJsonResponse({ status: 'error', message: err.toString() });
  }
}
