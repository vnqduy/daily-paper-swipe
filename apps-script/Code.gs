/**
 * Daily Paper Swipe — Google Apps Script Backend (v2: Sheet-Controlled OpenAlex + Gmail)
 * -----------------------------------------------------------------------------
 * Serverless Google Apps Script backend that reads active journals & blocklist from
 * Google Sheets ("Journal_List", "Block_List", "Queue_State"), pulls 5-year
 * daily publications from OpenAlex + optional Gmail/Scholar alerts, extracts &
 * summarizes articles via Gemini Interactions API (with automatic fallback),
 * saves selected papers to "Daily_Papers", trashes processed Gmail alerts (if any),
 * and advances the persistent Queue Pointer.
 *
 * NEVER modifies "Sheet1" (legacy archive).
 */

var CONFIG = {
  DEFAULT_SPREADSHEET_ID: '',
  DAILY_PAPERS_TAB: 'Daily_Papers',
  JOURNAL_LIST_TAB: 'Journal_List',
  BLOCK_LIST_TAB: 'Block_List',
  STATE_TAB: 'Queue_State',
  DRAFT_TAB: 'Session_Draft',
  DRAFT_CHUNK_SIZE: 40000,
  DEFAULT_SOURCE_MODE: 'openalex_and_gmail', // openalex_only | openalex_and_scholar | openalex_and_gmail
  DEFAULT_OPENALEX_LOOKBACK_YEARS: 5,
  MAX_OPENALEX_PER_DAY: 200,
  OPENALEX_CHUNK_SIZE: 35,
  DEFAULT_GEMINI_MODEL: 'gemini-3.5-flash-lite',
  TIMEZONE: 'Asia/Tokyo',
  MIN_GMAIL_YEAR: 2020,
  MAX_BATCH_EMAILS: 12,
  MAX_BATCH_CHARS: 26000,
  MAX_OPENALEX_SUMMARIZE_BATCH: 25,
  DEFAULT_EXCLUDED_SOURCES: [
    'university world news',
    'international journal of lifelong education',
    'journal of adult and continuing education',
    'the chronicle of higher education',
    'publishing perspectives'
  ]
};

var VALID_SOURCE_MODES = {
  openalex_only: true,
  openalex_and_scholar: true,
  openalex_and_gmail: true
};

/**
 * Healthcheck endpoint (never leaks mailbox or sheet data).
 */
function doGet(e) {
  return jsonResponse({
    ok: true,
    service: 'Daily Paper Swipe Backend v2',
    timezone: getAppTimezone()
  });
}

/**
 * Main JSON RPC endpoint.
 * Frontend sends POST with Content-Type: text/plain;charset=utf-8 to avoid CORS preflight.
 */
function doPost(e) {
  try {
    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var req = JSON.parse(rawBody);
    var props = PropertiesService.getScriptProperties();
    var expectedPin = (props.getProperty('APP_PIN') || '').trim();

    if (!expectedPin) {
      return jsonResponse({
        ok: false,
        error: 'SERVER_PIN_NOT_CONFIGURED',
        message: 'Chưa cấu hình APP_PIN trong Script Properties của Google Apps Script.'
      });
    }

    if (String(req.pin || '').trim() !== expectedPin) {
      return jsonResponse({
        ok: false,
        error: 'INVALID_PIN',
        message: 'Mã PIN không đúng.'
      });
    }

    var action = String(req.action || 'status').trim();
    if (action === 'status') {
      return jsonResponse(buildStatusPayload());
    }
    if (action === 'scan_next') {
      return jsonResponse(handleScanNext(req));
    }
    if (action === 'commit_day') {
      return jsonResponse(handleCommitDay(req));
    }
    if (action === 'set_last_completed') {
      return jsonResponse(handleSetLastCompleted(req));
    }
    if (action === 'update_settings') {
      return jsonResponse(handleUpdateSettings(req));
    }
    if (action === 'save_progress') {
      return jsonResponse(handleSaveProgress(req));
    }
    if (action === 'load_draft') {
      return jsonResponse(handleLoadDraft());
    }
    if (action === 'clear_draft') {
      return jsonResponse(handleClearDraft());
    }

    return jsonResponse({
      ok: false,
      error: 'UNKNOWN_ACTION',
      message: 'Unsupported action: ' + action
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: 'SERVER_ERROR',
      message: err && err.message ? err.message : String(err)
    });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================================
 * Spreadsheet, Journal_List, Block_List & Queue_State Management
 * ========================================================================== */

function getAppTimezone() {
  var props = PropertiesService.getScriptProperties();
  var tz = (props.getProperty('TIMEZONE') || '').trim();
  return tz || CONFIG.TIMEZONE;
}

function getDefaultLastCompletedDate() {
  return addDaysYmd(getTodayJst(), -1);
}

function getSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var sheetId = (props.getProperty('SPREADSHEET_ID') || CONFIG.DEFAULT_SPREADSHEET_ID).trim();
  if (sheetId) {
    return SpreadsheetApp.openById(sheetId);
  }
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }
  throw new Error('Chưa cấu hình SPREADSHEET_ID trong Script Properties (hoặc mở Extensions > Apps Script trực tiếp từ Google Sheet của bạn).');
}

function getOrCreateDailyPapersSheet(ss) {
  var sheet = ss.getSheetByName(CONFIG.DAILY_PAPERS_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.DAILY_PAPERS_TAB);
    sheet.getRange('A1:E1').setValues([
      ['Paper_ID', 'Title', 'Source', 'Summary', 'Note']
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Idempotent initial setup: creates required tabs without touching existing ones.
 */
function setupSheets() {
  var ss = getSpreadsheet();
  getOrCreateDailyPapersSheet(ss);
  getOrCreateStateSheet(ss);
  getOrCreateDraftSheet(ss);

  var journalSheet = ss.getSheetByName(CONFIG.JOURNAL_LIST_TAB);
  if (!journalSheet) {
    journalSheet = ss.insertSheet(CONFIG.JOURNAL_LIST_TAB);
    journalSheet.getRange('A1:H1').setValues([
      ['Active', 'Journal_Name', 'OpenAlex_Source_ID', 'Track', 'Tier', 'Publisher', 'Keyword_Filter', 'Notes']
    ]);
    journalSheet.setFrozenRows(1);
    var checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    journalSheet.getRange('A2:A200').setDataValidation(checkboxRule);
  }

  var blockSheet = ss.getSheetByName(CONFIG.BLOCK_LIST_TAB);
  if (!blockSheet) {
    blockSheet = ss.insertSheet(CONFIG.BLOCK_LIST_TAB);
    blockSheet.getRange('A1').setValue('Blocked_Source');
    blockSheet.setFrozenRows(1);
  }

  Logger.log('Daily Paper Swipe tabs initialized successfully.');
  return 'OK';
}

function getOrCreateStateSheet(ss) {
  var sheet = ss.getSheetByName(CONFIG.STATE_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.STATE_TAB);
    sheet.getRange('A1:B6').setValues([
      ['key', 'value'],
      ['last_completed_date', getDefaultLastCompletedDate()],
      ['scans_date_jst', getTodayJst()],
      ['scans_completed_today', '0'],
      ['source_mode', CONFIG.DEFAULT_SOURCE_MODE],
      ['openalex_lookback_years', String(CONFIG.DEFAULT_OPENALEX_LOOKBACK_YEARS)]
    ]);
    sheet.getRange('A8:E8').setValues([
      ['timestamp_jst', 'queue_date', 'extraction_code', 'saved_count', 'trashed_count']
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readQueueState(ss) {
  var sheet = getOrCreateStateSheet(ss);
  var kvRows = sheet.getRange('A2:B6').getValues();
  var defaultLast = getDefaultLastCompletedDate();
  var state = {
    last_completed_date: defaultLast,
    scans_date_jst: getTodayJst(),
    scans_completed_today: 0,
    source_mode: CONFIG.DEFAULT_SOURCE_MODE,
    openalex_lookback_years: CONFIG.DEFAULT_OPENALEX_LOOKBACK_YEARS
  };
  for (var i = 0; i < kvRows.length; i++) {
    var k = String(kvRows[i][0] || '').trim();
    var v = kvRows[i][1];
    if (k === 'last_completed_date' && v) {
      state.last_completed_date = formatCellAsYmd(v) || defaultLast;
    } else if (k === 'scans_date_jst' && v) {
      state.scans_date_jst = formatCellAsYmd(v) || getTodayJst();
    } else if (k === 'scans_completed_today') {
      state.scans_completed_today = Number(v) || 0;
    } else if (k === 'source_mode' && v) {
      var sm = String(v).trim();
      if (VALID_SOURCE_MODES[sm]) state.source_mode = sm;
    } else if (k === 'openalex_lookback_years' && v) {
      var yrs = Math.round(Number(v));
      if (yrs >= 1 && yrs <= 10) state.openalex_lookback_years = yrs;
    }
  }
  var todayJst = getTodayJst();
  if (state.scans_date_jst !== todayJst) {
    state.scans_date_jst = todayJst;
    state.scans_completed_today = 0;
  }
  return state;
}

function writeQueueState(ss, state, logRow) {
  var sheet = getOrCreateStateSheet(ss);
  sheet.getRange('A2:B6').setValues([
    ['last_completed_date', String(state.last_completed_date)],
    ['scans_date_jst', String(state.scans_date_jst)],
    ['scans_completed_today', String(state.scans_completed_today)],
    ['source_mode', String(state.source_mode)],
    ['openalex_lookback_years', String(state.openalex_lookback_years)]
  ]);
  if (logRow) {
    sheet.appendRow(logRow);
  }
}

function readBlockList(ss) {
  var sheet = ss.getSheetByName(CONFIG.BLOCK_LIST_TAB);
  if (!sheet || sheet.getLastRow() < 2) {
    return CONFIG.DEFAULT_EXCLUDED_SOURCES.slice();
  }
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  var list = [];
  var seen = {};
  for (var i = 0; i < rows.length; i++) {
    var name = String(rows[i][0] || '').trim().toLowerCase();
    if (name && !seen[name]) {
      seen[name] = true;
      list.push(name);
    }
  }
  return list;
}

function readJournalListAndResolve(ss, resolveMissing) {
  var sheet = ss.getSheetByName(CONFIG.JOURNAL_LIST_TAB);
  if (!sheet || sheet.getLastRow() < 2) {
    return { active: [], total_rows: 0, auto_resolved: 0 };
  }
  var lastRow = sheet.getLastRow();
  var vals = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var active = [];
  var autoResolved = 0;

  for (var i = 0; i < vals.length; i++) {
    var rowIdx = i + 2;
    var activeVal = vals[i][0];
    var isActive = (activeVal === true || String(activeVal).trim().toUpperCase() === 'TRUE');
    var name = String(vals[i][1] || '').trim();
    var oaId = extractShortSourceId(String(vals[i][2] || '').trim());
    var track = String(vals[i][3] || '').trim();
    var tier = String(vals[i][4] || '').trim();
    var publisher = String(vals[i][5] || '').trim();
    var kwFilter = String(vals[i][6] || '').trim();

    if (!isActive || !name) continue;

    if (!oaId && resolveMissing) {
      var resolved = resolveOpenAlexSourceByName(name);
      if (resolved && resolved.id) {
        oaId = resolved.id;
        sheet.getRange(rowIdx, 3).setValue(oaId);
        if (!publisher && resolved.publisher) {
          publisher = resolved.publisher;
          sheet.getRange(rowIdx, 6).setValue(publisher);
        }
        autoResolved++;
      }
    }

    if (oaId) {
      active.push({
        row: rowIdx,
        name: name,
        openalex_id: oaId,
        track: track,
        tier: tier,
        publisher: publisher,
        keyword_filter: kwFilter
      });
    }
  }

  return {
    active: active,
    total_rows: vals.length,
    auto_resolved: autoResolved
  };
}

function extractShortSourceId(raw) {
  if (!raw) return '';
  var m = raw.match(/(S\d+)\b/i);
  return m ? m[1].toUpperCase() : '';
}

function buildStatusPayload(ssOpt) {
  var ss = ssOpt || getSpreadsheet();
  var state = readQueueState(ss);
  var props = PropertiesService.getScriptProperties();
  var todayJst = getTodayJst();
  var nextQueueDate = addDaysYmd(state.last_completed_date, 1);
  var nextTargetEmailDate = addDaysYmd(nextQueueDate, -1);
  var isCaughtUp = nextQueueDate > todayJst;
  var pendingDays = Math.max(0, daysBetweenYmd(state.last_completed_date, todayJst));

  var journalsInfo = readJournalListAndResolve(ss, false);
  var blockList = readBlockList(ss);

  return {
    ok: true,
    today_jst: todayJst,
    last_completed_date: state.last_completed_date,
    last_completed_code: ymdToCode(state.last_completed_date),
    next_queue_date: nextQueueDate,
    next_extraction_code: ymdToCode(nextQueueDate),
    next_target_email_date: nextTargetEmailDate,
    pending_days_count: pendingDays,
    scans_completed_today: state.scans_completed_today,
    is_caught_up: isCaughtUp,
    source_mode: state.source_mode,
    openalex_lookback_years: state.openalex_lookback_years,
    active_journal_count: journalsInfo.active.length,
    block_list_count: blockList.length,
    has_gemini_key: Boolean((props.getProperty('GEMINI_API_KEY') || '').trim()),
    has_openalex_key: Boolean((props.getProperty('OPENALEX_API_KEY') || '').trim()),
    cloud_draft: readCloudDraftSummary(ss)
  };
}

function handleSetLastCompleted(req) {
  return handleUpdateSettings({ last_completed_date: req.last_completed_date });
}

function handleUpdateSettings(req) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet();
    var state = readQueueState(ss);

    if (req.last_completed_date !== undefined && req.last_completed_date !== null && String(req.last_completed_date).trim() !== '') {
      var target = String(req.last_completed_date).trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(target)) {
        return {
          ok: false,
          error: 'INVALID_DATE',
          message: 'Ngày phải theo định dạng YYYY-MM-DD.'
        };
      }
      state.last_completed_date = target;
    }

    if (req.source_mode !== undefined && req.source_mode !== null && String(req.source_mode).trim() !== '') {
      var sm = String(req.source_mode).trim();
      if (!VALID_SOURCE_MODES[sm]) {
        return {
          ok: false,
          error: 'INVALID_SOURCE_MODE',
          message: 'source_mode phải là openalex_only, openalex_and_scholar, hoặc openalex_and_gmail.'
        };
      }
      state.source_mode = sm;
    }

    if (req.openalex_lookback_years !== undefined && req.openalex_lookback_years !== null && String(req.openalex_lookback_years).trim() !== '') {
      var yrs = Math.round(Number(req.openalex_lookback_years));
      if (!(yrs >= 1 && yrs <= 10)) {
        return {
          ok: false,
          error: 'INVALID_LOOKBACK_YEARS',
          message: 'Số năm OpenAlex phải từ 1 đến 10.'
        };
      }
      state.openalex_lookback_years = yrs;
    }

    writeQueueState(ss, state, null);
    return buildStatusPayload(ss);
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * Phase 1 Equivalent: Scan Next Queue Day (OpenAlex 5yr + Optional Gmail)
 * ========================================================================== */

function handleScanNext(req) {
  var ss = getSpreadsheet();
  var status = buildStatusPayload(ss);

  if (status.is_caught_up && !req.force) {
    return {
      ok: true,
      caught_up: true,
      status: status,
      cards: []
    };
  }

  var queueDate = status.next_queue_date;
  var extractionCode = status.next_extraction_code;
  var targetEmailDate = status.next_target_email_date;
  var sourceMode = status.source_mode;
  var lookbackYears = status.openalex_lookback_years;

  var blockList = readBlockList(ss);
  var journalInfo = readJournalListAndResolve(ss, true);

  // 1. Fetch OpenAlex works across active Journal_List for 5-year window
  var oaScan = fetchOpenAlexForDate(targetEmailDate, lookbackYears, journalInfo.active, blockList);

  // 2. Fetch Gmail alerts if mode requires Gmail or Scholar
  var gmailScan = {
    target_dates_scanned: [],
    regular_emails: [],
    skipped_excluded: [],
    all_scanned_message_ids: []
  };
  if (sourceMode === 'openalex_and_scholar' || sourceMode === 'openalex_and_gmail') {
    var scholarOnly = (sourceMode === 'openalex_and_scholar');
    gmailScan = fetchPaperEmailsForDate(targetEmailDate, blockList, scholarOnly);
  }

  // 3. Summarize OpenAlex articles & Gmail emails via Gemini (with graceful fallback)
  var oaResult = { ai_used: false, fallback_reason: '', articles: [] };
  if (oaScan.works.length > 0) {
    oaResult = summarizeOpenAlexWithGeminiOrFallback(oaScan.works);
  }

  var gmResult = { ai_used: false, fallback_reason: '', articles: [] };
  if (gmailScan.regular_emails.length > 0) {
    gmResult = extractArticlesWithGeminiOrFallback(gmailScan.regular_emails);
  }

  // 4. Merge, deduplicate across OpenAlex + Gmail, sort newest year first, assign <DDMM>-<XX>
  var cards = mergeDeduplicateAndAssignIds(oaResult.articles, gmResult.articles, extractionCode, blockList);

  var anyWork = (oaScan.works.length + gmailScan.regular_emails.length) > 0;
  var aiUsed = anyWork ? (
    (oaScan.works.length === 0 || oaResult.ai_used) &&
    (gmailScan.regular_emails.length === 0 || gmResult.ai_used)
  ) : true;
  var fallbackNotes = [];
  if (oaResult.fallback_reason) fallbackNotes.push('OpenAlex: ' + oaResult.fallback_reason);
  if (gmResult.fallback_reason) fallbackNotes.push('Gmail: ' + gmResult.fallback_reason);

  return {
    ok: true,
    caught_up: false,
    queue_date: queueDate,
    extraction_code: extractionCode,
    target_email_date: targetEmailDate,
    source_mode: sourceMode,
    openalex_lookback_years: lookbackYears,
    openalex_truncated: oaScan.truncated,
    auto_resolved_journals: journalInfo.auto_resolved,
    target_dates_scanned: oaScan.target_dates,
    counts: {
      total_emails: gmailScan.regular_emails.length + gmailScan.skipped_excluded.length,
      regular_emails: gmailScan.regular_emails.length,
      skipped_excluded: gmailScan.skipped_excluded.length,
      openalex_articles: oaResult.articles.length,
      gmail_articles: gmResult.articles.length,
      articles: cards.length
    },
    all_scanned_message_ids: gmailScan.all_scanned_message_ids,
    ai_used: aiUsed,
    fallback_reason: fallbackNotes.join(' | '),
    shuffled: true,
    cards: cards,
    status: status
  };
}

/* ============================================================================
 * OpenAlex 5-Year Works Fetcher & Abstract Reconstruction
 * ========================================================================== */

function getOpenAlexApiKey() {
  var props = PropertiesService.getScriptProperties();
  return (props.getProperty('OPENALEX_API_KEY') || '').trim();
}

function resolveOpenAlexSourceByName(name) {
  try {
    var apiKey = getOpenAlexApiKey();
    var url = 'https://api.openalex.org/sources?search=' + encodeURIComponent(name) + '&per-page=3';
    if (apiKey) url += '&api_key=' + encodeURIComponent(apiKey);
    var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) return null;
    var data = JSON.parse(resp.getContentText());
    var results = data.results || [];
    if (results.length === 0) return null;

    var low = name.toLowerCase();
    var best = results[0];
    for (var i = 0; i < results.length; i++) {
      if ((results[i].display_name || '').toLowerCase() === low) {
        best = results[i];
        break;
      }
    }
    if (!best || best.type !== 'journal') return null;
    return {
      id: String(best.id || '').split('/').pop(),
      display_name: best.display_name || '',
      publisher: best.host_organization_name || ''
    };
  } catch (e) {
    return null;
  }
}

function fetchOpenAlexForDate(targetYmd, lookbackYears, activeJournals, blockList) {
  var parts = parseYmd(targetYmd);
  var targetDates = [];
  var minYear = parts.y - Math.max(1, lookbackYears) + 1;
  for (var yr = parts.y; yr >= minYear; yr--) {
    if (isValidYmd(yr, parts.m, parts.d)) {
      targetDates.push(formatYmdParts(yr, parts.m, parts.d));
    }
  }

  if (!activeJournals || activeJournals.length === 0 || targetDates.length === 0) {
    return { target_dates: targetDates, works: [], truncated: false };
  }

  // Group journals by exact keyword_filter (blank string = unfiltered)
  var groups = {};
  for (var i = 0; i < activeJournals.length; i++) {
    var j = activeJournals[i];
    var kf = (j.keyword_filter || '').trim();
    if (!groups[kf]) groups[kf] = [];
    groups[kf].push(j.openalex_id);
  }

  var dateExpr = targetDates.join('|');
  var apiKey = getOpenAlexApiKey();
  var seenWorkIds = {};
  var works = [];
  var truncated = false;

  var filterKeys = shuffleArray(Object.keys(groups));
  for (var k = 0; k < filterKeys.length; k++) {
    var kw = filterKeys[k];
    var ids = shuffleArray(groups[kw]);

    for (var c = 0; c < ids.length; c += CONFIG.OPENALEX_CHUNK_SIZE) {
      if (works.length >= CONFIG.MAX_OPENALEX_PER_DAY) {
        truncated = true;
        break;
      }
      var chunk = ids.slice(c, c + CONFIG.OPENALEX_CHUNK_SIZE);
      var filterExpr = 'primary_location.source.id:' + chunk.join('|') +
        ',publication_date:' + dateExpr +
        ',type:article|review|editorial';
      if (kw) {
        filterExpr += ',title_and_abstract.search:(' + kw + ')';
      }

      var url = 'https://api.openalex.org/works?filter=' + encodeURIComponent(filterExpr) +
        '&per-page=100&sort=publication_year:desc' +
        '&select=id,display_name,publication_year,publication_date,primary_location,abstract_inverted_index';
      if (apiKey) url += '&api_key=' + encodeURIComponent(apiKey);

      var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      var code = resp.getResponseCode();
      if (code < 200 || code >= 300) {
        // Don't fail entire scan if one chunk hits a rate limit or syntax edge case
        continue;
      }
      var data = JSON.parse(resp.getContentText());
      var metaCount = (data.meta && data.meta.count) ? Number(data.meta.count) : 0;
      var results = data.results || [];
      if (metaCount > results.length) truncated = true;

      for (var r = 0; r < results.length; r++) {
        var w = results[r];
        if (!w || !w.id || !w.display_name) continue;
        if (seenWorkIds[w.id]) continue;

        var srcName = (w.primary_location && w.primary_location.source && w.primary_location.source.display_name)
          ? String(w.primary_location.source.display_name).trim()
          : 'OpenAlex Journal';
        if (isBlockedName(srcName, blockList)) continue;

        seenWorkIds[w.id] = true;
        var absText = reconstructAbstract(w.abstract_inverted_index);
        works.push({
          id: w.id,
          year: Number(w.publication_year) || Number(String(w.publication_date || '').slice(0, 4)) || parts.y,
          title: String(w.display_name).trim(),
          source: srcName,
          abstract_text: absText.slice(0, 4000)
        });

        if (works.length >= CONFIG.MAX_OPENALEX_PER_DAY) {
          truncated = true;
          break;
        }
      }
    }
  }

  return {
    target_dates: targetDates,
    works: works,
    truncated: truncated
  };
}

function reconstructAbstract(invertedIndex) {
  if (!invertedIndex || typeof invertedIndex !== 'object') return '';
  var words = [];
  var keys = Object.keys(invertedIndex);
  for (var i = 0; i < keys.length; i++) {
    var token = keys[i];
    var positions = invertedIndex[token];
    if (!Array.isArray(positions)) continue;
    for (var p = 0; p < positions.length; p++) {
      var pos = positions[p];
      if (pos >= 0 && pos < 1200) {
        words[pos] = token;
      }
    }
  }
  var out = [];
  for (var k = 0; k < words.length; k++) {
    if (words[k]) out.push(words[k]);
  }
  return out.join(' ').replace(/\s+/g, ' ').trim();
}

function summarizeOpenAlexWithGeminiOrFallback(works) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = (props.getProperty('GEMINI_API_KEY') || '').trim();
  var model = (props.getProperty('GEMINI_MODEL') || CONFIG.DEFAULT_GEMINI_MODEL).trim();

  if (!apiKey) {
    return {
      ai_used: false,
      fallback_reason: 'Chưa gắn GEMINI_API_KEY (hiển thị trích đoạn abstract OpenAlex).',
      articles: fallbackSummarizeOpenAlexWorks(works)
    };
  }

  var articles = [];
  var notes = [];
  var anySuccess = false;

  for (var i = 0; i < works.length; i += CONFIG.MAX_OPENALEX_SUMMARIZE_BATCH) {
    var batch = works.slice(i, i + CONFIG.MAX_OPENALEX_SUMMARIZE_BATCH);
    try {
      var summarized = callGeminiSummarizeOpenAlexBatch(batch, apiKey, model);
      anySuccess = true;
      for (var k = 0; k < summarized.length; k++) {
        articles.push(summarized[k]);
      }
    } catch (err) {
      notes.push('Batch ' + (Math.floor(i / CONFIG.MAX_OPENALEX_SUMMARIZE_BATCH) + 1) + ': ' + (err && err.message ? err.message : String(err)));
      var fb = fallbackSummarizeOpenAlexWorks(batch);
      for (var f = 0; f < fb.length; f++) {
        articles.push(fb[f]);
      }
    }
  }

  return {
    ai_used: anySuccess && notes.length === 0,
    fallback_reason: notes.join(' | '),
    articles: articles
  };
}

function callGeminiSummarizeOpenAlexBatch(batchWorks, apiKey, model) {
  var compactInput = [];
  for (var i = 0; i < batchWorks.length; i++) {
    compactInput.push({
      idx: i,
      year: batchWorks[i].year,
      source: batchWorks[i].source,
      title: batchWorks[i].title,
      abstract: (batchWorks[i].abstract_text || '').slice(0, 1800)
    });
  }

  var promptLines = [
    'For each academic article in the JSON list below, write a crisp 1-2 sentence English summary for quick mobile scanning.',
    'Rules:',
    '1. Return an item for EVERY input idx (0..N-1). Keep exact title, source, and year.',
    '2. Base the summary strictly on the provided abstract; if abstract is empty, write a brief 1-sentence topic description inferred conservatively from the title without inventing findings.',
    '3. Skip non-article boilerplate only if the title is literally "Editorial Board" or "Reviewer Acknowledgments".',
    '',
    'ARTICLES JSON:',
    JSON.stringify(compactInput)
  ];

  var payload = {
    model: model,
    input: promptLines.join('\n'),
    response_format: {
      type: 'text',
      mime_type: 'application/json',
      schema: {
        type: 'object',
        properties: {
          items: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                idx: { type: 'integer' },
                summary: { type: 'string' }
              },
              required: ['idx', 'summary']
            }
          }
        },
        required: ['items']
      }
    }
  };

  var bodyText = postGeminiInteraction(payload, apiKey);
  var parsed = JSON.parse(bodyText);
  var items = Array.isArray(parsed.items) ? parsed.items : [];
  var summaryByIdx = {};
  for (var k = 0; k < items.length; k++) {
    summaryByIdx[items[k].idx] = String(items[k].summary || '').trim();
  }

  var out = [];
  for (var j = 0; j < batchWorks.length; j++) {
    var w = batchWorks[j];
    var sum = summaryByIdx[j] || buildAbstractFallbackText(w);
    out.push({
      year: w.year,
      title: w.title,
      source: w.source,
      summary: sum,
      abstract: w.abstract_text || '',
      origin: 'OpenAlex'
    });
  }
  return out;
}

function fallbackSummarizeOpenAlexWorks(works) {
  var out = [];
  for (var i = 0; i < works.length; i++) {
    var w = works[i];
    out.push({
      year: w.year,
      title: w.title,
      source: w.source,
      summary: buildAbstractFallbackText(w),
      abstract: w.abstract_text || '',
      origin: 'OpenAlex'
    });
  }
  return out;
}

function buildAbstractFallbackText(w) {
  if (w.abstract_text) {
    var sents = w.abstract_text.match(/[^.!?]+[.!?]+/g);
    if (sents && sents.length > 0) {
      return sents.slice(0, 2).join(' ').trim().slice(0, 280);
    }
    return w.abstract_text.slice(0, 260) + (w.abstract_text.length > 260 ? '…' : '');
  }
  return 'Published in ' + w.source + ' (' + w.year + ').';
}

/* ============================================================================
 * Gmail Fetcher & HTML Cleaning (Optional Hybrid / Scholar-Only)
 * ========================================================================== */

function fetchPaperEmailsForDate(targetYmd, blockList, scholarOnly) {
  var parts = parseYmd(targetYmd);
  var targetDates = [];
  var targetDateSet = {};

  for (var yr = parts.y; yr >= CONFIG.MIN_GMAIL_YEAR; yr--) {
    if (isValidYmd(yr, parts.m, parts.d)) {
      var ymd = formatYmdParts(yr, parts.m, parts.d);
      targetDates.push(ymd);
      targetDateSet[ymd] = true;
    }
  }

  var seenMsgIds = {};
  var regularEmails = [];
  var skippedExcluded = [];

  for (var i = 0; i < targetDates.length; i++) {
    var td = targetDates[i];
    var dayBefore = addDaysYmd(td, -1).replace(/-/g, '/');
    var dayAfter = addDaysYmd(td, 2).replace(/-/g, '/');
    var query = scholarOnly
      ? ('label:Paper from:scholaralerts-noreply@google.com after:' + dayBefore + ' before:' + dayAfter)
      : ('label:Paper after:' + dayBefore + ' before:' + dayAfter);
    var threads = GmailApp.search(query, 0, 100);

    for (var t = 0; t < threads.length; t++) {
      var msgs = threads[t].getMessages();
      for (var m = 0; m < msgs.length; m++) {
        var msg = msgs[m];
        var msgId = msg.getId();
        if (seenMsgIds[msgId]) continue;
        if (msg.isInTrash()) continue;

        var fromStr = msg.getFrom() || '';
        if (scholarOnly && fromStr.toLowerCase().indexOf('scholaralerts-noreply@google.com') === -1) {
          continue;
        }

        var msgDate = msg.getDate();
        var tz = getAppTimezone();
        var jstYmd = Utilities.formatDate(msgDate, tz, 'yyyy-MM-dd');
        if (!targetDateSet[jstYmd]) continue;

        var jstHm = Utilities.formatDate(msgDate, tz, 'HH:mm');
        if (jstHm < '00:01') continue;

        seenMsgIds[msgId] = true;

        var subjectStr = msg.getSubject() || '';
        var haystack = (fromStr + ' ' + subjectStr).toLowerCase();

        var excludedMatch = findBlockedMatch(haystack, blockList);
        var record = {
          id: msgId,
          date_jst: Utilities.formatDate(msgDate, tz, 'yyyy-MM-dd HH:mm:ss'),
          year: Number(jstYmd.slice(0, 4)),
          from: fromStr,
          subject: subjectStr
        };

        if (excludedMatch) {
          record.excluded_source = excludedMatch;
          skippedExcluded.push(record);
        } else {
          var rawBody = msg.getBody() || msg.getPlainBody() || '';
          record.text = cleanHtmlToText(rawBody);
          regularEmails.push(record);
        }
      }
    }
  }

  regularEmails.sort(function(a, b) {
    return a.date_jst < b.date_jst ? 1 : (a.date_jst > b.date_jst ? -1 : 0);
  });
  skippedExcluded.sort(function(a, b) {
    return a.date_jst < b.date_jst ? 1 : (a.date_jst > b.date_jst ? -1 : 0);
  });

  var allIds = [];
  for (var r = 0; r < regularEmails.length; r++) allIds.push(regularEmails[r].id);
  for (var s = 0; s < skippedExcluded.length; s++) allIds.push(skippedExcluded[s].id);

  return {
    target_dates_scanned: targetDates,
    regular_emails: regularEmails,
    skipped_excluded: skippedExcluded,
    all_scanned_message_ids: allIds
  };
}

function findBlockedMatch(haystackLower, blockList) {
  for (var i = 0; i < blockList.length; i++) {
    if (blockList[i] && haystackLower.indexOf(blockList[i]) !== -1) {
      return blockList[i];
    }
  }
  return null;
}

function isBlockedName(name, blockList) {
  return Boolean(findBlockedMatch(String(name || '').toLowerCase(), blockList));
}

function cleanHtmlToText(rawBody) {
  if (!rawBody) return '';
  var text = rawBody;
  if (/<(?:html|body|table|div|p|br|tr)\b/i.test(text)) {
    text = text
      .replace(/<(style|script|head|title|noscript|xml)\b[^>]*>[\s\S]*?<\/\1>/gi, ' ')
      .replace(/<!--[\s\S]*?-->/g, ' ')
      .replace(/<\/?(?:p|div|br|tr|li|h[1-6]|table|section|article|header|footer|hr|td|th)\b[^>]*>/gi, '\n')
      .replace(/<[^>]+>/g, ' ');
  }
  text = decodeHtmlEntities(text);

  var lines = text.split(/\r?\n/);
  var out = [];
  var dropPrefixes = [
    'to update which email alerts',
    'please do not reply to this email',
    'taylor & francis, an informa business',
    'if you need any further help',
    'by using email or alert services',
    'you received this email because you signed up',
    'elsevier b.v.',
    'subscription id:',
    'manage my alerts',
    'this message was sent by google scholar',
    'you are receiving this content alert',
    'you can manage all of your wiley',
    'if you no longer wish to receive',
    'for further information or enquiries',
    'biomed central ltd',
    'privacy policy',
    '© 20',
    'copyright ©',
    'unsubscribe',
    'list alerts',
    'cancel alert',
    'save',
    'quick read'
  ];

  for (var i = 0; i < lines.length; i++) {
    var cleaned = lines[i].replace(/[\t\r\f\v\u00a0 ]+/g, ' ').trim();
    if (!cleaned) continue;
    if (/^[\(<]?https?:\/\/\S+[\)>]?$/i.test(cleaned)) continue;
    if (cleaned === '--> Abstract' || cleaned === '--> Full text HTML' || cleaned === '--> Full text PDF') continue;

    var low = cleaned.toLowerCase();
    var skip = false;
    for (var p = 0; p < dropPrefixes.length; p++) {
      if (low.indexOf(dropPrefixes[p]) === 0) {
        skip = true;
        break;
      }
    }
    if (skip) continue;
    if (out.length === 0 || out[out.length - 1] !== cleaned) {
      out.push(cleaned);
    }
  }
  return out.join('\n');
}

function decodeHtmlEntities(str) {
  return str
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, function(_, n) { return String.fromCharCode(Number(n)); })
    .replace(/&#x([0-9a-f]+);/gi, function(_, h) { return String.fromCharCode(parseInt(h, 16)); });
}

/* ============================================================================
 * Gemini Interactions API (Gmail Extraction + Shared POST Helper)
 * ========================================================================== */

function extractArticlesWithGeminiOrFallback(regularEmails) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = (props.getProperty('GEMINI_API_KEY') || '').trim();
  var model = (props.getProperty('GEMINI_MODEL') || CONFIG.DEFAULT_GEMINI_MODEL).trim();

  if (!apiKey) {
    return {
      ai_used: false,
      fallback_reason: 'Chưa gắn GEMINI_API_KEY (đang chạy bộ tách cơ bản).',
      articles: fallbackExtractFromEmails(regularEmails)
    };
  }

  var batches = buildEmailBatches(regularEmails);
  var allArticles = [];
  var fallbackNotes = [];
  var anyAiSuccess = false;

  for (var b = 0; b < batches.length; b++) {
    try {
      var extracted = callGeminiExtractBatch(batches[b], apiKey, model);
      anyAiSuccess = true;
      for (var k = 0; k < extracted.length; k++) {
        extracted[k].origin = 'Gmail';
        allArticles.push(extracted[k]);
      }
    } catch (err) {
      fallbackNotes.push('Batch ' + (b + 1) + ': ' + (err && err.message ? err.message : String(err)));
      var fb = fallbackExtractFromEmails(batches[b]);
      for (var f = 0; f < fb.length; f++) {
        allArticles.push(fb[f]);
      }
    }
  }

  return {
    ai_used: anyAiSuccess && fallbackNotes.length === 0,
    fallback_reason: fallbackNotes.join(' | '),
    articles: allArticles
  };
}

function buildEmailBatches(emails) {
  var batches = [];
  var cur = [];
  var curChars = 0;

  for (var i = 0; i < emails.length; i++) {
    var em = emails[i];
    var trimmedText = (em.text || '').slice(0, 7000);
    var cost = trimmedText.length + (em.subject || '').length + 200;
    if (cur.length > 0 && (cur.length >= CONFIG.MAX_BATCH_EMAILS || curChars + cost > CONFIG.MAX_BATCH_CHARS)) {
      batches.push(cur);
      cur = [];
      curChars = 0;
    }
    cur.push({
      id: em.id,
      year: em.year,
      from: em.from,
      subject: em.subject,
      text: trimmedText
    });
    curChars += cost;
  }
  if (cur.length > 0) batches.push(cur);
  return batches;
}

function callGeminiExtractBatch(batchEmails, apiKey, model) {
  var promptLines = [
    'You are extracting academic research articles from cleaned journal/Google Scholar alert emails for a Daily Paper Digest.',
    'Rules:',
    '1. Extract 100% of distinct academic articles/chapters/editorials mentioned across the emails below.',
    '2. Skip ONLY non-article boilerplate (e.g., "Editorial Board", "Reviewer Acknowledgments", ads, subscription footers).',
    '3. Keep the EXACT article title (no DOI or URL).',
    '4. For source: use the journal name (e.g., "Learning, Media and Technology"), or "Google Scholar / <Venue>" if from Google Scholar Alerts (or "Google Scholar" if no venue is shown).',
    '5. For summary: write a concise 1-2 sentence English summary based on the email snippet (or briefly describe the topic inferred from the title if only title & authors are given).',
    '6. Keep year as the integer email year provided for each email.',
    '',
    'EMAILS JSON:',
    JSON.stringify(batchEmails)
  ];

  var payload = {
    model: model,
    input: promptLines.join('\n'),
    response_format: {
      type: 'text',
      mime_type: 'application/json',
      schema: {
        type: 'object',
        properties: {
          articles: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                year: { type: 'integer' },
                title: { type: 'string' },
                source: { type: 'string' },
                summary: { type: 'string' }
              },
              required: ['year', 'title', 'source', 'summary']
            }
          }
        },
        required: ['articles']
      }
    }
  };

  var bodyText = postGeminiInteraction(payload, apiKey);
  var parsed = JSON.parse(bodyText);
  return Array.isArray(parsed.articles) ? parsed.articles : [];
}

function postGeminiInteraction(payload, apiKey) {
  var url = 'https://generativelanguage.googleapis.com/v1beta/interactions';
  var resp = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-goog-api-key': apiKey,
      'Api-Revision': '2026-05-20'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  var code = resp.getResponseCode();
  var bodyText = resp.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error('Gemini HTTP ' + code + ': ' + bodyText.slice(0, 200));
  }

  var data = JSON.parse(bodyText);
  var jsonOutText = extractInteractionText(data);
  if (!jsonOutText) {
    throw new Error('Empty text in Gemini Interactions response');
  }
  return jsonOutText;
}

function extractInteractionText(data) {
  if (!data) return '';
  if (Array.isArray(data.steps)) {
    for (var i = data.steps.length - 1; i >= 0; i--) {
      var step = data.steps[i];
      if (step && step.type === 'model_output' && Array.isArray(step.content)) {
        for (var c = 0; c < step.content.length; c++) {
          if (step.content[c] && step.content[c].type === 'text' && step.content[c].text) {
            return step.content[c].text;
          }
        }
      }
    }
  }
  if (Array.isArray(data.outputs)) {
    for (var j = data.outputs.length - 1; j >= 0; j--) {
      if (data.outputs[j] && data.outputs[j].type === 'text' && data.outputs[j].text) {
        return data.outputs[j].text;
      }
    }
  }
  return '';
}

function fallbackExtractFromEmails(emails) {
  var out = [];
  for (var i = 0; i < emails.length; i++) {
    var em = emails[i];
    var subj = (em.subject || '').trim();
    var lines = (em.text || '').split('\n').filter(function(x) { return x.trim().length > 12; });
    var guessSource = inferSourceFromHeader(em.from || '', subj);
    var summary = lines.slice(0, 3).join(' ').slice(0, 260) || ('Alert email from ' + guessSource + '.');
    out.push({
      year: em.year,
      title: subj || '(Untitled Email Alert)',
      source: guessSource,
      summary: summary + ' [Fallback parser — chưa có tóm tắt AI]',
      origin: 'Gmail'
    });
  }
  return out;
}

function inferSourceFromHeader(frm, subj) {
  if (/scholaralerts/i.test(frm)) return 'Google Scholar';
  var mSd = subj.match(/^(.*?):\s*(?:Alert|Volume)/i);
  if (mSd) return mSd[1].trim();
  var mTf = subj.match(/(?:for|From)\s+(.+?)(?:\s+are now available|\s+is available|$)/i);
  if (mTf) return mTf[1].trim();
  var cleanFrom = frm.replace(/<[^>]+>/g, '').replace(/"/g, '').trim();
  return cleanFrom || 'Journal Alert';
}

/* ============================================================================
 * Merge, Blocklist Filter, Deduplicate & Continuous Paper ID Assignment
 * ========================================================================== */

function normalizePaperTitle(raw) {
  return String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/[\u2010-\u2015\-–—]+/g, ' ')
    .replace(/[^\w\s]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function mergeDeduplicateAndAssignIds(oaArticles, gmailArticles, extractionCode, blockList) {
  var combined = [];
  for (var i = 0; i < oaArticles.length; i++) combined.push(oaArticles[i]);
  for (var j = 0; j < gmailArticles.length; j++) combined.push(gmailArticles[j]);

  var seenByNorm = {};
  var clean = [];

  for (var k = 0; k < combined.length; k++) {
    var a = combined[k];
    if (!a || !a.title) continue;
    var title = String(a.title).trim();
    var source = String(a.source || '').trim();
    var summary = String(a.summary || '').trim();
    var abstractText = String(a.abstract || '').trim();
    var year = Number(a.year) || 0;
    var origin = String(a.origin || 'OpenAlex').trim();

    var lowTitle = title.toLowerCase();
    if (/^(?:editorial board|reviewer acknowledg|acknowledg(?:e)?ments?\b|erratum|corrigendum)/i.test(lowTitle)) {
      continue;
    }
    if (isBlockedName(source, blockList)) {
      continue;
    }

    var norm = normalizePaperTitle(title);
    if (!norm) continue;

    if (seenByNorm[norm]) {
      var existing = seenByNorm[norm];
      if (existing.origin.indexOf(origin) === -1) {
        existing.origin = existing.origin + ' + ' + origin;
      }
      if (summary.length > existing.summary.length && summary.indexOf('[Fallback') === -1) {
        existing.summary = summary;
      }
      if (abstractText.length > (existing.abstract || '').length) {
        existing.abstract = abstractText;
      }
      continue;
    }

    var entry = {
      year: year,
      title: title,
      source: source,
      summary: summary,
      origin: origin
    };
    if (abstractText) {
      entry.abstract = abstractText;
    }
    seenByNorm[norm] = entry;
    clean.push(entry);
  }

  clean = shuffleAndSpreadBySource(clean);

  var use3Digits = clean.length >= 100;
  for (var idx = 0; idx < clean.length; idx++) {
    var num = String(idx + 1);
    var pad = use3Digits ? ('000' + num).slice(-3) : ('00' + num).slice(-2);
    clean[idx].paper_id = extractionCode + '-' + pad;
  }

  return clean;
}

function shuffleArray(arr) {
  var list = Array.isArray(arr) ? arr.slice() : [];
  for (var i = list.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var tmp = list[i];
    list[i] = list[j];
    list[j] = tmp;
  }
  return list;
}

function shuffleAndSpreadBySource(arr) {
  var list = shuffleArray(arr);
  if (list.length <= 2) return list;

  function normSource(item) {
    return item && item.source ? String(item.source).trim().toLowerCase() : '';
  }

  for (var k = 1; k < list.length; k++) {
    var curSrc = normSource(list[k]);
    var prevSrc = normSource(list[k - 1]);
    if (!curSrc || curSrc !== prevSrc) continue;

    var swapped = false;
    for (var m = k + 1; m < list.length; m++) {
      if (normSource(list[m]) !== curSrc) {
        var tmpFwd = list[k];
        list[k] = list[m];
        list[m] = tmpFwd;
        swapped = true;
        break;
      }
    }

    if (!swapped) {
      for (var p = 0; p <= k - 2; p++) {
        var pSrc = normSource(list[p]);
        var pPrevSrc = p > 0 ? normSource(list[p - 1]) : '';
        var pNextSrc = normSource(list[p + 1]);
        if (pSrc !== curSrc && pPrevSrc !== curSrc && pNextSrc !== curSrc) {
          var tmpBack = list[k];
          list[k] = list[p];
          list[p] = tmpBack;
          break;
        }
      }
    }
  }
  return list;
}

/* ============================================================================
 * Cloud Draft Persistence (Hidden "Session_Draft" Tab)
 * ========================================================================== */

function getOrCreateDraftSheet(ss) {
  var sheet = ss.getSheetByName(CONFIG.DRAFT_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.DRAFT_TAB);
    sheet.getRange('A1:H1').setValues([
      ['type', 'updated_at_jst', 'queue_date', 'extraction_code', 'index', 'total_cards', 'saved_count', 'flushed_count']
    ]);
    sheet.setFrozenRows(1);
    try {
      sheet.hideSheet();
    } catch (e) {}
  }
  return sheet;
}

function normalizeExtractionCode(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  if (/^\d{1,4}$/.test(s)) {
    return ('0000' + s).slice(-4);
  }
  return s;
}

function readCloudDraftSummary(ss) {
  var sheet = ss.getSheetByName(CONFIG.DRAFT_TAB);
  if (!sheet || sheet.getLastRow() < 2) return null;
  var row = sheet.getRange('A2:H2').getValues()[0];
  if (String(row[0] || '').trim() !== 'meta' || !row[2]) return null;
  var queueDate = formatCellAsYmd(row[2]) || String(row[2]).trim();
  if (!queueDate) return null;
  return {
    updated_at_jst: String(row[1] || '').trim(),
    queue_date: queueDate,
    extraction_code: normalizeExtractionCode(row[3]) || ymdToCode(queueDate),
    index: Number(row[4]) || 0,
    total_cards: Number(row[5]) || 0,
    saved_count: Number(row[6]) || 0,
    flushed_count: Number(row[7]) || 0
  };
}

function writeCloudDraft(ss, sessionObj) {
  var sheet = getOrCreateDraftSheet(ss);
  var jsonStr = JSON.stringify(sessionObj);
  var chunks = [];
  for (var i = 0; i < jsonStr.length; i += CONFIG.DRAFT_CHUNK_SIZE) {
    chunks.push(jsonStr.slice(i, i + CONFIG.DRAFT_CHUNK_SIZE));
  }
  if (chunks.length === 0) chunks.push('{}');

  var savedList = Array.isArray(sessionObj.saved) ? sessionObj.saved : [];
  var flushedCount = 0;
  for (var s = 0; s < savedList.length; s++) {
    if (savedList[s] && savedList[s].flushed) flushedCount++;
  }

  var nowJst = Utilities.formatDate(new Date(), getAppTimezone(), 'yyyy-MM-dd HH:mm:ss');
  var queueDate = String(sessionObj.queue_date || '').trim();
  var extractionCode = normalizeExtractionCode(sessionObj.extraction_code || ymdToCode(queueDate));
  var index = Number(sessionObj.index) || 0;
  var totalCards = Array.isArray(sessionObj.cards) ? sessionObj.cards.length : 0;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 8).clearContent();
  }

  var rows = [
    ['meta', nowJst, queueDate, extractionCode, String(index), String(totalCards), String(savedList.length), String(flushedCount)]
  ];
  for (var c = 0; c < chunks.length; c++) {
    rows.push(['chunk', chunks[c], '', '', '', '', '', '']);
  }

  var targetRange = sheet.getRange(2, 1, rows.length, 8);
  targetRange.setNumberFormat('@');
  targetRange.setValues(rows);
}

function readCloudDraftFull(ss) {
  var sheet = ss.getSheetByName(CONFIG.DRAFT_TAB);
  if (!sheet || sheet.getLastRow() < 3) return null;
  var lastRow = sheet.getLastRow();
  var rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  if (String(rows[0][0] || '').trim() !== 'meta') return null;

  var parts = [];
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === 'chunk' && rows[i][1]) {
      parts.push(String(rows[i][1]));
    }
  }
  if (parts.length === 0) return null;
  try {
    return JSON.parse(parts.join(''));
  } catch (e) {
    return null;
  }
}

function clearCloudDraft(ss) {
  var sheet = ss.getSheetByName(CONFIG.DRAFT_TAB);
  if (!sheet || sheet.getLastRow() < 2) return;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).clearContent();
}

function appendUniquePapersToSheet(ss, items) {
  var sheet = getOrCreateDailyPapersSheet(ss);

  var existingIds = {};
  var existingTitles = {};
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var colAB = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
    for (var i = 0; i < colAB.length; i++) {
      var idVal = String(colAB[i][0] || '').trim();
      var titleVal = normalizePaperTitle(colAB[i][1]);
      if (idVal) existingIds[idVal] = true;
      if (titleVal) existingTitles[titleVal] = true;
    }
  }

  var rows = [];
  var skipped = 0;
  for (var k = 0; k < items.length; k++) {
    var it = items[k] || {};
    var pid = String(it.paper_id || '').trim();
    var titleStr = String(it.title || '').trim();
    var normTitle = normalizePaperTitle(titleStr);
    if ((pid && existingIds[pid]) || (normTitle && existingTitles[normTitle])) {
      skipped++;
      continue;
    }
    if (pid) existingIds[pid] = true;
    if (normTitle) existingTitles[normTitle] = true;
    rows.push([
      pid,
      titleStr,
      String(it.source || '').trim(),
      String(it.summary || '').trim(),
      String(it.note || '').trim()
    ]);
  }

  if (rows.length > 0) {
    var startRow = lastRow + 1;
    sheet.getRange(startRow, 1, rows.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 1, rows.length, 5).setValues(rows);
  }

  return {
    saved_count: rows.length,
    skipped_duplicates: skipped
  };
}

function handleSaveProgress(req) {
  var sess = req && req.session;
  if (!sess || !/^\d{4}-\d{2}-\d{2}$/.test(String(sess.queue_date || '').trim()) || !Array.isArray(sess.cards)) {
    return {
      ok: false,
      error: 'INVALID_SESSION',
      message: 'Dữ liệu phiên lưu tạm không hợp lệ.'
    };
  }

  var flushToSheet = Boolean(req.flush_to_sheet);
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet();
    var flushedCount = 0;
    var skippedDuplicates = 0;

    if (flushToSheet && Array.isArray(sess.saved) && sess.saved.length > 0) {
      var pending = [];
      for (var i = 0; i < sess.saved.length; i++) {
        if (sess.saved[i] && !sess.saved[i].flushed) {
          pending.push(sess.saved[i]);
        }
      }
      if (pending.length > 0) {
        var appendRes = appendUniquePapersToSheet(ss, pending);
        flushedCount = appendRes.saved_count;
        skippedDuplicates = appendRes.skipped_duplicates;
      }
      for (var j = 0; j < sess.saved.length; j++) {
        if (sess.saved[j]) {
          sess.saved[j].flushed = true;
        }
      }
    }

    writeCloudDraft(ss, sess);

    return {
      ok: true,
      saved_to_cloud: true,
      flushed_count: flushedCount,
      skipped_duplicates: skippedDuplicates,
      session: sess,
      status: buildStatusPayload(ss)
    };
  } finally {
    lock.releaseLock();
  }
}

function handleLoadDraft() {
  var ss = getSpreadsheet();
  var sess = readCloudDraftFull(ss);
  if (!sess) {
    return {
      ok: false,
      error: 'NO_CLOUD_DRAFT',
      message: 'Không tìm thấy phiên lưu tạm trên Cloud.'
    };
  }
  return {
    ok: true,
    session: sess,
    status: buildStatusPayload(ss)
  };
}

function handleClearDraft() {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet();
    clearCloudDraft(ss);
    return {
      ok: true,
      status: buildStatusPayload(ss)
    };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * Phase 2 Equivalent: Commit Saved Papers + Trash Scanned Emails + Advance Queue
 * ========================================================================== */

function handleCommitDay(req) {
  var queueDate = String(req.queue_date || '').trim();
  var extractionCode = String(req.extraction_code || ymdToCode(queueDate)).trim();
  var savedItems = Array.isArray(req.saved_items) ? req.saved_items : [];
  var messageIds = Array.isArray(req.all_scanned_message_ids) ? req.all_scanned_message_ids : [];

  if (!/^\d{4}-\d{2}-\d{2}$/.test(queueDate)) {
    return {
      ok: false,
      error: 'INVALID_QUEUE_DATE',
      message: 'Thiếu queue_date hợp lệ.'
    };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet();

    // 1. Append newly selected papers to Daily_Papers (idempotent, NEVER touch Sheet1)
    var appendRes = appendUniquePapersToSheet(ss, savedItems);
    var savedCount = appendRes.saved_count;
    var alreadyFlushed = Math.max(0, Number(req.already_flushed_count) || 0);
    var totalSaved = savedCount + alreadyFlushed;

    // 2. Clear any cloud mid-session draft
    clearCloudDraft(ss);

    // 3. Move all scanned Gmail messages (if any) to Trash
    var trashedCount = 0;
    var trashErrors = [];
    for (var m = 0; m < messageIds.length; m++) {
      var mid = String(messageIds[m] || '').trim();
      if (!mid) continue;
      try {
        var msg = GmailApp.getMessageById(mid);
        if (msg && !msg.isInTrash()) {
          msg.moveToTrash();
          trashedCount++;
        }
      } catch (eMsg) {
        trashErrors.push(mid + ': ' + (eMsg && eMsg.message ? eMsg.message : String(eMsg)));
      }
    }

    // 4. Advance Queue_State pointer & increment today's completed counter
    var state = readQueueState(ss);
    if (queueDate > state.last_completed_date) {
      state.last_completed_date = queueDate;
    }
    state.scans_completed_today = (Number(state.scans_completed_today) || 0) + 1;
    var nowJst = Utilities.formatDate(new Date(), getAppTimezone(), 'yyyy-MM-dd HH:mm:ss');
    writeQueueState(ss, state, [nowJst, queueDate, extractionCode, totalSaved, trashedCount]);

    return {
      ok: true,
      committed_queue_date: queueDate,
      committed_code: extractionCode,
      saved_count: savedCount,
      total_saved_count: totalSaved,
      trashed_count: trashedCount,
      trash_errors: trashErrors,
      status: buildStatusPayload(ss)
    };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * JST Calendar Date Utilities (DST-safe UTC noon math)
 * ========================================================================== */

function getTodayJst() {
  return Utilities.formatDate(new Date(), getAppTimezone(), 'yyyy-MM-dd');
}

function parseYmd(ymd) {
  var parts = String(ymd).split('-');
  return { y: Number(parts[0]), m: Number(parts[1]), d: Number(parts[2]) };
}

function formatYmdParts(y, m, d) {
  return String(y) + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}

function isValidYmd(y, m, d) {
  var dt = new Date(Date.UTC(y, m - 1, d, 12, 0, 0));
  return dt.getUTCFullYear() === y && (dt.getUTCMonth() + 1) === m && dt.getUTCDate() === d;
}

function addDaysYmd(ymd, deltaDays) {
  var p = parseYmd(ymd);
  var dt = new Date(Date.UTC(p.y, p.m - 1, p.d + deltaDays, 12, 0, 0));
  return formatYmdParts(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
}

function daysBetweenYmd(ymdStart, ymdEnd) {
  var a = parseYmd(ymdStart);
  var b = parseYmd(ymdEnd);
  var msA = Date.UTC(a.y, a.m - 1, a.d, 12, 0, 0);
  var msB = Date.UTC(b.y, b.m - 1, b.d, 12, 0, 0);
  return Math.round((msB - msA) / 86400000);
}

function ymdToCode(ymd) {
  var p = parseYmd(ymd);
  return ('0' + p.d).slice(-2) + ('0' + p.m).slice(-2);
}

function formatCellAsYmd(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, getAppTimezone(), 'yyyy-MM-dd');
  }
  var s = String(val || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}
