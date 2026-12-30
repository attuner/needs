/**
 * Google Sheets backend for RSS Editor <-> Reader sync + cached RSS proxy
 */

const SHEET_NAME = 'NewsItems';
const HEADERS = ['id', 'title', 'link', 'description', 'pubDate', 'source', 'category', 'thumbnail', 'addedAt'];
const FEED_CACHE_SECONDS = 900; // 15 minutes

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

function stripTags(html) {
  return String(html || '')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/\s+/g, ' ')
    .trim();
}

function extractThumbFromHtml(html) {
  const m = String(html || '').match(/<img[^>]+src=["']([^"']+)["']/i);
  return m ? m[1] : '';
}

function getChildText(parent, names) {
  for (let i = 0; i < names.length; i++) {
    const el = parent.getChild(names[i]);
    if (el && el.getText) return el.getText().trim();
  }
  return '';
}

function fetchAndParseRss(url, limit) {
  const maxItems = Math.min(Math.max(Number(limit) || 100, 1), 150);
  const cache = CacheService.getScriptCache();
  const cacheKey = 'rss_' + Utilities.base64EncodeWebSafe(url).slice(0, 180);

  const cached = cache.get(cacheKey);
  if (cached) {
    const parsed = JSON.parse(cached);
    parsed.items = (parsed.items || []).slice(0, maxItems);
    parsed.cached = true;
    return parsed;
  }

  const resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    validateHttpsCertificates: true,
    headers: {
      'User-Agent': 'Mozilla/5.0 (compatible; RSSReader/1.0)',
      'Accept': 'application/rss+xml, application/xml, text/xml, */*'
    }
  });

  const code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('Upstream HTTP ' + code);
  }

  const xml = resp.getContentText();
  const doc = XmlService.parse(xml);
  const root = doc.getRootElement();
  const rootName = root.getName();

  let sourceTitle = '';
  const items = [];

  if (rootName === 'rss') {
    const channel = root.getChild('channel');
    sourceTitle = channel ? getChildText(channel, ['title']) : '';
    const entries = channel ? channel.getChildren('item') : [];

    for (let i = 0; i < entries.length && items.length < maxItems; i++) {
      const entry = entries[i];
      const title = getChildText(entry, ['title']);
      const link = getChildText(entry, ['link', 'guid']);
      const rawDesc = getChildText(entry, ['encoded', 'description', 'summary']);
      const pubDate = getChildText(entry, ['pubDate', 'date']);

      let thumb = extractThumbFromHtml(rawDesc);
      const enclosure = entry.getChild('enclosure');
      if (!thumb && enclosure && enclosure.getAttribute('url')) {
        thumb = enclosure.getAttribute('url').getValue();
      }

      const mediaNs = XmlService.getNamespace('http://search.yahoo.com/mrss/');
      if (!thumb) {
        const mediaContent = entry.getChild('content', mediaNs) || entry.getChild('thumbnail', mediaNs);
        if (mediaContent && mediaContent.getAttribute('url')) {
          thumb = mediaContent.getAttribute('url').getValue();
        }
      }

      items.push({
        title: stripTags(title),
        link: link,
        description: stripTags(rawDesc),
        pubDate: pubDate,
        thumbnail: thumb
      });
    }
  } else {
    // Atom fallback
    const ns = root.getNamespace();
    sourceTitle = getChildText(root, ['title']) || (root.getChild('title', ns) ? root.getChild('title', ns).getText() : '');
    const entries = root.getChildren('entry', ns);
    if (!entries.length) entries.push.apply(entries, root.getChildren('entry'));

    for (let i = 0; i < entries.length && items.length < maxItems; i++) {
      const entry = entries[i];
      const titleEl = entry.getChild('title', ns) || entry.getChild('title');
      const summaryEl = entry.getChild('summary', ns) || entry.getChild('content', ns) || entry.getChild('summary');
      const updatedEl = entry.getChild('updated', ns) || entry.getChild('published', ns);
      const linkEl = entry.getChild('link', ns) || entry.getChild('link');

      const rawDesc = summaryEl ? summaryEl.getText() : '';
      items.push({
        title: stripTags(titleEl ? titleEl.getText() : ''),
        link: linkEl && linkEl.getAttribute('href') ? linkEl.getAttribute('href').getValue() : '',
        description: stripTags(rawDesc),
        pubDate: updatedEl ? updatedEl.getText() : '',
        thumbnail: extractThumbFromHtml(rawDesc)
      });
    }
  }

  const payload = {
    status: 'ok',
    source: sourceTitle,
    items: items,
    cached: false
  };

  try {
    cache.put(cacheKey, JSON.stringify(payload), FEED_CACHE_SECONDS);
  } catch (e) {
    // Ignore if payload exceeds CacheService 100KB entry limit
  }

  return payload;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (params.action === 'feed' && params.url) {
      const data = fetchAndParseRss(params.url, params.limit || 100);
      return createJsonResponse(data);
    }

    const sheet = getSheet();
    const values = sheet.getDataRange().getValues();
    const categoryFilter = params.category ? String(params.category).trim() : '';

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
      const category = String(item.category || 'General').trim();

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
