/**
 * 直近スケジュールをGitHubリポジトリに書き込む。
 * 
 * 
 * ### アップロードされるファイル
 * 
 * - `upcoming.json` : 直近数日間のイベントをJSON形式に変換したファイルです。
 *   - 書き込み先：`raw.githubusercontent.com/{githubOwner}/{githubRepo}/{githubBranch}/{upcomingPath}`
 * - `recurring.json` : 今月以降の繰り返し定義（単発を含む）をJSON形式に変換したファイルです。
 *   - 書き込み先：`raw.githubusercontent.com/{githubOwner}/{githubRepo}/{githubBranch}/{recurringPath}`
 * 
 * ### upcoming.json
 * 
 * - display: 共通構造。イベントシートの内容。ユーザーに表示するテキスト中心。
 * - occurrence: 実際の単一イベントの開始日時・終了日時。
 * 
 * ```json
 * {
 *   "events": [
 *     {
 *       "title": "someka会",
 *       "display": {
 *         "dateText": "毎週月・水",
 *         "timeText": "11:00〜12:00",
 *         "platform": ["PC", "Android", "iOS"], // PC/Android/iOS
 *         "instance": "Group+",
 *         "attributes": [
 *           {
 *             "key": "ルール",
 *             "type": "text",
 *             "value": "大きすぎるアバターはご遠慮ください"
 *           },
 *           {
 *             "key": "代表者X",
 *             "type": "xId",
 *             "value": "someka_vrc"
 *           },
 *           ...
 *         ]
 *       },
 *       "occurrence": {
 *         "startsAt": "2026-07-12T11:00:00.000Z",
 *         "endsAt": "2026-07-12T12:00:00.000Z"
 *       }
 *     },
 *     ...
 *   ]
 * }
 * ```
 * 
 * ### recurring.json
 * 
 * - display: 共通構造。
 * - recurrence: 繰り返し予定の定義。カレンダー登録用の厳密な定義。
 * 
 * ```json
 * {
 *   "events": [
 *     {
 *       "title": "someka会",
 *       "display": {...},
 *       "recurrence": {
 *         "startsAt": "2026-07-12T11:00:00.000Z",
 *         "endsAt": "2099-12-31T12:00:00.000Z",
 *         "repeatInterval": 1,
 *         "repeatRuleType": "weekly", // daily/weekly/monthlyByMonthDay/monthlyByNthWeekday/single
 *         "repeatWeekNumbers": [],
 *         "repeatWeekdayCodes": ["MO", "WE"], // MO/TU/WE/TH/FR/SA/SU
 *         "repeatMonthDays": [],
 *         "startsAtTime": "11:00",
 *         "endsAtTime": "12:00",
 *         "calendarEventId": "xxxxx"
 *       }
 *     },
 *     ...
 *   ]
 * }
 * ```
 */
function updateJsonAndPublish() {
  log("処理を開始します。");
  flushLogToSheet();
  try {
    const config = getConfig_();

    // カレンダーから直近N日分の予定を取得
    const events = fetchUpcomingEvents_(config.calendarId, config.upcomingDaysAhead);

    // JSON化
    const upcomingJson = buildUpcomingJson_(events);
    const recurringJson = buildRecurringJson_();

    // GitHubへpush
    publishToGitHub_(upcomingJson, config, config.upcomingPath);
    publishToGitHub_(recurringJson, config, config.recurringPath);

    log(`${events.length} 件の直近イベントをGitHubにアップロードしました。`);
    log(`https://raw.githubusercontent.com/${config.githubOwner}/${config.githubRepo}/${config.githubBranch}/${config.upcomingPath}`);
    log(`https://raw.githubusercontent.com/${config.githubOwner}/${config.githubRepo}/${config.githubBranch}/${config.recurringPath}`);
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}

/**
 * JSON文字列を組み立てる。
 *
 * @param {CalendarApp.CalendarEvent[]} events
 * @return {string} GitHubに書き込むJSON文字列
 */
function buildUpcomingJson_(events) {
  const master = loadEventMasterContext_();

  const data = events.map(e => {
    const eventRow = master.eventMap[e.getTitle()] || null;
    const display = buildDisplayFromEventRow_(eventRow, master.eventColumns);
    return {
      title: e.getTitle(),
      display: display,
      occurrence: {
        startsAt: e.getStartTime().toISOString(),
        endsAt: e.getEndTime().toISOString()
      }
    };
  });

  return JSON.stringify({ events: data }, null, 2);
}

/**
 * recurring.json を組み立てる。
 * 対象: 繰り返し予定は全件、単発は先月以前を除外。
 *
 * @return {string} GitHubに書き込むJSON文字列
 */
function buildRecurringJson_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) {
    throw "スプレッドシートが見つかりません。";
  }

  const calendarSheet = book.getSheetByName(CALENDAR_SHEET_NAME);
  if (!calendarSheet) {
    throw "予定表シートが見つかりません。";
  }

  const lastRow = calendarSheet.getLastRow();
  const rows = lastRow > 1
    ? calendarSheet.getRange(2, 1, lastRow - 1, COLS_SIZE).getValues()
    : [];

  const master = loadEventMasterContext_();
  const minSingleDate = getPreviousMonthStart_();

  const events = rows
    .map(function (row) { return parseCalendarRow_(row); })
    .filter(function (parsedRow) {
      if (!parsedRow.eventTitle) {
        return false;
      }
      if (!parsedRow.startsOn || !parsedRow.startsAtTime || !parsedRow.endsAtTime) {
        return false;
      }
      if (!parsedRow.repeatRule || parsedRow.repeatRule.type === "unknown") {
        return false;
      }
      if (parsedRow.repeatRule.type === "single") {
        return parsedRow.startsOn.getTime() >= minSingleDate.getTime();
      }
      return parsedRow.repeatInterval != null;
    })
    .map(function (parsedRow) {
      const display = buildDisplayFromEventRow_(master.eventMap[parsedRow.eventTitle] || null, master.eventColumns);
      const startDateTime = combineDateAndTime_(parsedRow.startsOn, parsedRow.startsAtTime);
      const endDateBase = parsedRow.repeatRule.type === "single" ? parsedRow.startsOn : (parsedRow.endsOn || new Date(2099, 11, 31));
      const endDateTime = combineDateAndTime_(endDateBase, parsedRow.endsAtTime);

      return {
        title: parsedRow.eventTitle,
        display: display,
        recurrence: {
          startsAt: startDateTime.toISOString(),
          endsAt: endDateTime.toISOString(),
          repeatInterval: parsedRow.repeatRule.type === "single" ? 1 : parsedRow.repeatInterval,
          repeatRuleType: parsedRow.repeatRule.type,
          repeatWeekNumbers: parsedRow.repeatWeekNumbers.values,
          repeatWeekdayCodes: parsedRow.repeatWeekdayCodes.values,
          repeatMonthDays: parsedRow.repeatMonthDays.values,
          startsAtTime: formatTimeText_(parsedRow.startsAtTime),
          endsAtTime: formatTimeText_(parsedRow.endsAtTime),
          calendarEventId: parsedRow.calendarEventId
        }
      };
    });

  return JSON.stringify({ events: events }, null, 2);
}

const EVENT_MASTER_HEADER_ROW = 1;
const EVENT_MASTER_TYPE_ROW = 2;
const EVENT_MASTER_DATA_START_ROW = 3;

/** 補助関数: イベントシートを読み込み、タイトルマップを返す */
function loadEventMasterContext_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) {
    throw "スプレッドシートが見つかりません。";
  }
  const eventsSheet = book.getSheetByName(EVENTS_SHEET_NAME);
  if (!eventsSheet) {
    throw "イベントシートが見つかりません。";
  }
  const lastColumn = eventsSheet.getLastColumn();
  const headerAndTypeRows = lastColumn > 0
    ? eventsSheet.getRange(EVENT_MASTER_HEADER_ROW, 1, EVENT_MASTER_TYPE_ROW, lastColumn).getValues()
    : [[], []];
  const eventHeaders = headerAndTypeRows[0] || [];
  const eventFieldTypes = headerAndTypeRows[1] || [];
  const eventColumns = eventHeaders.map(function (header, colIndex) {
    return {
      key: normalizeCellText_(header),
      type: normalizeEventFieldType_(eventFieldTypes[colIndex]),
      columnIndex: colIndex
    };
  });
  const eventsRows = lastColumn > 0 && eventsSheet.getLastRow() >= EVENT_MASTER_DATA_START_ROW
    ? eventsSheet.getRange(EVENT_MASTER_DATA_START_ROW, 1, eventsSheet.getLastRow() - EVENT_MASTER_DATA_START_ROW + 1, lastColumn).getValues()
    : [];
  validateEventTitles_(eventsRows);
  const eventMap = {};
  eventsRows.forEach(function (row) {
    const key = row[0] == null ? "" : String(row[0]).trim();
    if (key) {
      eventMap[key] = row;
    }
  });

  return {
    eventColumns: eventColumns,
    eventMap: eventMap
  };
}

/** 補助関数: イベントシート1行から display オブジェクトを作る */
function buildDisplayFromEventRow_(eventRow, eventColumns) {
  const platformText = getEventFieldValue_(eventRow, eventColumns, "プラットフォーム");
  const attributes = buildEventAttributesFromRow_(eventRow, eventColumns);

  return {
    dateText: getEventFieldValue_(eventRow, eventColumns, "開催日"),
    timeText: getEventFieldValue_(eventRow, eventColumns, "時間"),
    platform: splitListText_(platformText),
    instance: getEventFieldValue_(eventRow, eventColumns, "インスタンス"),
    attributes: attributes
  };
}

/** 補助関数: イベントシートの型定義セルを正規化する */
function normalizeEventFieldType_(typeValue) {
  const normalizedType = normalizeCellText_(typeValue);
  return normalizedType || "text";
}

/** 補助関数: イベントシート1行から属性配列を作る */
function buildEventAttributesFromRow_(eventRow, eventColumns) {
  if (!eventRow) {
    return [];
  }

  return eventColumns
    .filter(function (column) {
      return column.key && !isEventDisplayBaseField_(column.key);
    })
    .map(function (column) {
      const value = normalizeCellText_(eventRow[column.columnIndex]);
      if (!value) {
        return null;
      }
      return {
        key: column.key,
        type: column.type,
        value: value
      };
    })
    .filter(Boolean);
}

/** 補助関数: displayトップレベルの基本項目かどうかを返す */
function isEventDisplayBaseField_(key) {
  return ["イベント名", "開催日", "時間", "インスタンス", "プラットフォーム"].includes(key);
}

/** 補助関数: 指定キーの最初の値を返す */
function getEventFieldValue_(eventRow, eventColumns, key) {
  if (!eventRow) {
    return "";
  }

  for (let i = 0; i < eventColumns.length; i++) {
    const column = eventColumns[i];
    if (column.key !== key) {
      continue;
    }
    const value = normalizeCellText_(eventRow[column.columnIndex]);
    if (value) {
      return formatEventFieldValue_(column.type, value);
    }
  }
  return "";
}

/** 補助関数: 型ごとの表示用文字列に整形する */
function formatEventFieldValue_(type, value) {
  if (type === "xId" && value.charAt(0) !== "@") {
    return `@${value}`;
  }
  return value;
}

/** 補助関数: 候補キーから最初に見つかった値を返す */
function pickFirstByKeys_(lookup, keys) {
  for (let i = 0; i < keys.length; i++) {
    const value = lookup[keys[i]];
    if (value != null && String(value).trim() !== "") {
      return String(value).trim();
    }
  }
  return "";
}

/** 補助関数: 区切り文字付きテキストを配列化する */
function splitListText_(text) {
  const normalized = text == null ? "" : String(text).trim();
  if (!normalized) {
    return [];
  }
  return normalized.split(/[\s,、/]+/).filter(Boolean);
}

/** 補助関数: 先月1日の 00:00:00 を返す */
function getPreviousMonthStart_() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth() - 1, 1, 0, 0, 0, 0);
}

/** 補助関数: {hours, minutes} を HH:mm 文字列へ変換する */
function formatTimeText_(timeObj) {
  const hours = String(timeObj.hours).padStart(2, "0");
  const minutes = String(timeObj.minutes).padStart(2, "0");
  return `${hours}:${minutes}`;
}

/**
 * 指定カレンダーから「今〜N日後」の予定を取得する。
 * 繰り返し予定は CalendarApp が自動的にインスタンスへ展開してくれる。
 */
function fetchUpcomingEvents_(calendarId, daysAhead) {
  const calendar = CalendarApp.getCalendarById(calendarId);
  if (!calendar) {
    throw new Error(`カレンダーが見つかりません。スクリプトプロパティを設定してください: ${calendarId}`);
  }

  const now = new Date();
  const until = new Date(now.getTime() + daysAhead * 24 * 60 * 60 * 1000);

  return calendar.getEvents(now, until);
}

/**
 * GitHubのContents APIを使ってファイルを作成/更新する。
 * 既存ファイルがあればSHAを取得してから上書きする。
 */
function publishToGitHub_(content, config, path) {
  const apiUrl = `https://api.github.com/repos/${config.githubOwner}/${config.githubRepo}/contents/${path}`;
  const headers = {
    Authorization: `Bearer ${config.githubToken}`,
    Accept: 'application/vnd.github+json'
  };

  // 既存ファイルのSHAを取得（新規作成時は404になるのでnullのまま進める）
  let sha = null;
  const getRes = UrlFetchApp.fetch(
    `${apiUrl}?ref=${encodeURIComponent(config.githubBranch)}`,
    { headers, muteHttpExceptions: true }
  );
  if (getRes.getResponseCode() === 200) {
    sha = JSON.parse(getRes.getContentText()).sha;
  } else if (getRes.getResponseCode() !== 404) {
    throw new Error(`既存ファイルの取得に失敗しました。: ${getRes.getResponseCode()} ${getRes.getContentText()}`);
  }

  const payload = {
    message: `chore: update ${path} (${new Date().toISOString()})`,
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8),
    branch: config.githubBranch
  };
  if (sha) payload.sha = sha;

  const putRes = UrlFetchApp.fetch(apiUrl, {
    method: 'put',
    contentType: 'application/json',
    headers,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = putRes.getResponseCode();
  if (code !== 200 && code !== 201) {
    throw new Error(`GitHubへのプッシュに失敗しました: ${code} ${putRes.getContentText()}`);
  }
}

const UPDATE_JSON_TRIGGER_HANDLER = 'updateJsonAndPublish';

/** 補助関数: アップロード用トリガーを削除し、削除件数を返す */
function removeUploadTriggers_() {
  let removedCount = 0;
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === UPDATE_JSON_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  return removedCount;
}

/**
 * エントリーポイント：トリガー設定（初回に一度だけ手動実行する）。
 * 既存の同名トリガーは重複作成を避けるため一度削除してから作り直す。
 */
function setupTrigger() {
  log("トリガーを設定します。")
  flushLogToSheet();
  try {
    const config = getConfig_();
    const removedCount = removeUploadTriggers_();
    ScriptApp.newTrigger(UPDATE_JSON_TRIGGER_HANDLER)
      .timeBased()
      .everyMinutes(config.uploadIntervalMin)
      .create();
    log("トリガーを設定しました。")
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}

/** エントリーポイント：トリガー削除 */
function removeTrigger() {
  log("トリガーを解除します。")
  flushLogToSheet();
  try {
    const removedCount = removeUploadTriggers_();
    log(`トリガーを解除しました。（${removedCount}件）`)
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}