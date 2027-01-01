/**
 * Google Sheets backend for RSS Editor <-> Reader sync
 * Includes parallel server-side RSS proxy (UrlFetchApp.fetchAll) with 6-hour chunked caching
 */

const SHEET_NAME = 'NewsItems';
const HEADERS = ['id', 'title', 'link', 'description', 'pubDate', 'source', 'category', 'thumbnail', 'addedAt'];
const RSS_CACHE_SECONDS = 21600; // 6 hours max for CacheService
const CHUNK_SIZE = 80000;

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

function putChunkedCache(cache, baseKey, xml, ttlSeconds) {
  try {
    const chunks = [];
    for (let i = 0; i < xml.length; i += CHUNK_SIZE) {
      chunks.push(xml.slice(i, i + CHUNK_SIZE));
    }
    if (chunks.length > 10) return false;
    chunks.forEach((part, idx) => cache.put(baseKey + '_' + idx, part, ttlSeconds));
    cache.put(baseKey + '_meta', String(chunks.length), ttlSeconds);
    return true;
  } catch (err) {
    return false;
  }
}

function getChunkedCache(cache, baseKey) {
  const countStr = cache.get(baseKey + '_meta');
  if (!countStr) return null;
  const count = Number(countStr);
  const parts = [];
  for (let i = 0; i < count; i++) {
    const part = cache.get(baseKey + '_' + i);
    if (part === null) return null;
    parts.push(part);
  }
  return parts.join('');
}

function handleRssProxy(rawUrl, bypassCache) {
  const url = String(rawUrl || '').trim();
  if (!/^https?:\/\//i.test(url)) {
    return createJsonResponse({ status: 'error', message: 'Invalid RSS URL.' });
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'rss_' + Utilities.base64EncodeWebSafe(url).slice(0, 160);

  if (!bypassCache) {
    const cachedXml = getChunkedCache(cache, cacheKey);
    if (cachedXml) {
      return createJsonResponse({ status: 'ok', xml: cachedXml, cached: true });
    }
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
  if (xml) {
    putChunkedCache(cache, cacheKey, xml, RSS_CACHE_SECONDS);
  }

  return createJsonResponse({ status: 'ok', xml: xml, cached: false });
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === 'rss') {
      const bypass = e.parameter.bypass === '1';
      return handleRssProxy(e.parameter.url, bypass);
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

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse(e.postData.contents);
    const action = body.action || 'add';
    const sheet = getSheet();

    if (action === 'add') {
      const item = body.item || {};
      const link = String(item.link || '').trim();
      const category = String(item.category || 'Updates').trim();

      const existing = sheet.getDataRange().getValues();
      for (let i = 1; i < existing.length; i++) {
        if (existing[i][2] === link && existing[i][6] === category) {
          return createJsonResponse({ status: 'exists', message: 'Item already in this category.' });
        }
      }

      const id = 'news_' + new Date().getTime() + '_' + Math.floor(Math.random() * 1000);
      const row = [
        id,
        String(item.title || '').trim(),
        link,
        String(item.description || '').trim(),
        String(item.pubDate || '').trim(),
        String(item.source || '').trim(),
        category,
        String(item.thumbnail || '').trim(),
        new Date().toISOString()
      ];

      sheet.appendRow(row);
      return createJsonResponse({ status: 'ok', message: 'Added to ' + category, id: id });
    }

    if (action === 'delete') {
      const targetId = String(body.id || '').trim();
      const rows = sheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === targetId) {
          sheet.deleteRow(i + 1);
          return createJsonResponse({ status: 'ok', message: 'Deleted item.' });
        }
      }
      return createJsonResponse({ status: 'error', message: 'Item not found.' });
    }

    return createJsonResponse({ status: 'error', message: 'Unknown action: ' + action });
  } catch (err) {
    return createJsonResponse({ status: 'error', message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}
