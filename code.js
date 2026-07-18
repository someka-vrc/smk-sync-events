const EVENTS_SHEET_NAME = "イベント";
const CALENDAR_SHEET_NAME = "予定表";
const MAX_ROWS = 500;
let colIndex = 0;
// 0始まりなのでRangeなどで使うときは注意
const COL_TITLE = colIndex++;
const COL_STARTDATE = colIndex++;
const COL_ENDDATE = colIndex++;
const COL_REPEATVALUE = colIndex++;
const COL_REPEATUNIT = colIndex++;
const COL_WEEKNUMBERS = colIndex++;
const COL_WEEKDAYTEXT = colIndex++;
const COL_MONTHDAYTEXT = colIndex++;
const COL_STARTTIME = colIndex++;
const COL_ENDTIME = colIndex++;
const COL_ROWCOMMENT = colIndex++;
const COL_EVENTID = colIndex++;
const COL_ISDELETE = colIndex++;
const COLS_SIZE = colIndex;

const config = getConfig_();

/** エントリーポイント：Googleカレンダーへの同期 */
function syncEventsToCalendar() {
  const timeZone = "Asia/Tokyo";

  log("Googleカレンダーへの反映を開始します。")
  flushLogToSheet();

  /** @type SpreadsheetApp.Range | null */
  let dataRange = null;
  let backgrounds = null;
  try {
    const syncContext = loadCalendarSyncContext_();
    dataRange = syncContext.dataRange;
    backgrounds = syncContext.backgrounds;

    const eventIds = syncScheduleRows_(syncContext.data, syncContext, timeZone);
    saveEventIdsToSheet_(syncContext.sheet, eventIds);
    log("処理完了");
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    // 途中で例外が発生した場合も含め、溜まっているログを必ずシートへ書き込む
    flushLogToSheet();
    // バリデーションエラー着色（前処理が未完了の場合はスキップ）
    if (dataRange && backgrounds) {
      dataRange.setBackgrounds(backgrounds);
    }
  }
}

/** 補助関数: 同期に必要なシート・データ・マップを準備する */
function loadCalendarSyncContext_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = book.getSheetByName(CALENDAR_SHEET_NAME);
  if (!sheet) {
    throw new Error("予定表シートが見つかりません。");
  }
  const eventsSheet = book.getSheetByName(EVENTS_SHEET_NAME);
  if (!eventsSheet) {
    throw new Error("イベントシートが見つかりません。");
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    throw new Error("データがありません。");
  }
  try {
    Calendar.CalendarList.get(config.calendarId);
  } catch (e) {
    throw new Error("カレンダーの取得に失敗しました。カレンダーIDが正しいか確認してください。");
  }

  // すべての列を取得
  const data = sheet.getRange(2, 1, lastRow - 1, COLS_SIZE).getValues();

  // 背景初期化
  const backgrounds = new Array(MAX_ROWS).fill(null)
    .map(_ => new Array(COLS_SIZE).fill(null));
  const dataRange = sheet.getRange(2, 1, MAX_ROWS, COLS_SIZE);
  dataRange.setBackgrounds(backgrounds);

  // イベントシートのヘッダと行を読み込み、タイトルで対応できるようにマップ化
  const eventHeaders = eventsSheet.getRange(1, 1, 1, eventsSheet.getLastColumn()).getValues()[0];
  const eventsRows = eventsSheet.getLastRow() > 1
    ? eventsSheet.getRange(2, 1, eventsSheet.getLastRow() - 1, eventsSheet.getLastColumn()).getValues()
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
    sheet: sheet,
    data: data,
    dataRange: dataRange,
    backgrounds: backgrounds,
    eventHeaders: eventHeaders,
    eventMap: eventMap,
    bgError: "#ffcfc9"
  };
}

/** 補助関数: 予定表データ全行を処理し予定ID列へ書き戻す、予定ID配列を作成する */
function syncScheduleRows_(rows, syncContext, timeZone) {
  const eventIds = [];
  rows.forEach(function (row, index) {
    eventIds.push(syncScheduleRow_(row, index, syncContext, timeZone));
  });
  return eventIds;
}

/** 補助関数: 予定ID列へ値を書き戻す */
function saveEventIdsToSheet_(sheet, eventIds) {
  if (eventIds.length === 0) {
    return;
  }
  sheet.getRange(2, COL_EVENTID + 1, eventIds.length, 1).setValues(eventIds);
}

/** 補助関数: 予定表の1行を処理し、予定ID列へ書き戻す予定IDを返す */
function syncScheduleRow_(row, index, syncContext, timeZone) {
  const parsedRow = parseCalendarRow_(row);
  const rowNumber = index + 2;

  // 削除列に「削除」と書かれていて、かつ予定IDがある場合のみ削除処理を行う
  if (parsedRow.deleteFlag === "削除") {
    return deleteRowCalendarEvent_(parsedRow, rowNumber);
  }

  log(`処理中 (${rowNumber}行目): ${parsedRow.eventTitle}`);

  if (!parsedRow.eventTitle) {
    return [""];
  }

  const isValidRow = validateParsedRow_(parsedRow, index, syncContext.backgrounds, syncContext.bgError);
  if (!isValidRow) {
    return [parsedRow.calendarEventId || ""];
  }

  const description = buildEventDescriptionFromMaster_(parsedRow.eventTitle, syncContext.eventMap, syncContext.eventHeaders);
  const eventBuildResult = buildCalendarEventResource_(parsedRow, description, timeZone);
  return upsertCalendarEventAndReturnId_(parsedRow, eventBuildResult.event, eventBuildResult.rrule);
}

/** 補助関数: 削除対象行を処理し、予定ID列へ書き戻す予定IDを返す */
function deleteRowCalendarEvent_(parsedRow, rowNumber) {
  log(`処理中 (${rowNumber}行目): ${parsedRow.eventTitle}`);
  if (parsedRow.calendarEventId) {
    try {
      Calendar.Events.remove(config.calendarId, parsedRow.calendarEventId);
      log(`  削除完了: ${parsedRow.eventTitle || "(タイトルなし)"} (ID: ${parsedRow.calendarEventId})`);
    } catch (e) {
      // 手動で既に削除済みなどのケースもエラーとして通知しつつ、予定IDはクリアする
      log(`  削除に失敗しました (${rowNumber}行目 / ${parsedRow.eventTitle || "(タイトルなし)"}): ${e}`);
    }
    return [""];
  }

  // 削除指定だが予定IDが空 → スキップ
  log(`  削除済みのためスキップ: ${parsedRow.eventTitle || "(タイトルなし)"}`);
  return [""];
}

/** 補助関数: イベントシートをもとに説明文を組み立てる */
function buildEventDescriptionFromMaster_(title, eventMap, eventHeaders) {
  const eventRow = eventMap[title];
  if (!eventRow) {
    return "";
  }
  return eventHeaders
    .map(function (header, colIndex) {
      const value = eventRow[colIndex];
      if (header == null || value == null || String(value).trim() === "") {
        return null;
      }
      return `${header}: ${value}`;
    })
    .filter(Boolean)
    .join("\n");
}

/** 補助関数: 1行分のカレンダー登録ペイロードを作成する */
function buildCalendarEventResource_(parsedRow, description, timeZone) {
  const startDateObj = parsedRow.startsOn;
  // 終了日が空欄の場合は 2099/12/31 を使用
  const untilDateObj = parsedRow.endsOn || new Date(2099, 11, 31);

  // DTSTART（実際にカレンダーへ登録する開始日）
  // ※RRULEの仕様上、DTSTARTはBYDAY/BYMONTHDAYの条件に合致していなくても
  //   必ず最初の出現として扱われてしまうため、開始日列の日付をそのまま使うと
  //   ルールに合わない日にも余分な予定が登録されてしまう。
  //   そのため「開始日列の日付以降で実際にルールへ合致する最初の日」を
  //   別途計算し、それをDTSTARTとして使用する。
  const recurrenceInfo = buildRecurrenceInfo_(parsedRow, startDateObj, untilDateObj);
  const rrule = recurrenceInfo.rrule;
  const effectiveStartDateObj = recurrenceInfo.effectiveStartDateObj;
  const recurrence = parsedRow.repeatRule.type !== "single" && rrule ? [rrule] : null;

  // 開始日時・終了日時を組み立て（時刻指定イベント）
  const startDateTime = combineDateAndTime_(effectiveStartDateObj, parsedRow.startsAtTime);
  let endDateTime = combineDateAndTime_(effectiveStartDateObj, parsedRow.endsAtTime);
  if (endDateTime.getTime() <= startDateTime.getTime()) {
    // 24:00や開始時刻より前の時刻の場合は翌日扱いにする
    endDateTime.setDate(endDateTime.getDate() + 1);
  }

  const event = {
    summary: parsedRow.eventTitle,
    description: description,
    start: {
      dateTime: Utilities.formatDate(startDateTime, timeZone, "yyyy-MM-dd'T'HH:mm:ss"),
      timeZone: timeZone
    },
    end: {
      dateTime: Utilities.formatDate(endDateTime, timeZone, "yyyy-MM-dd'T'HH:mm:ss"),
      timeZone: timeZone
    }
  };
  if (recurrence) {
    event.recurrence = recurrence;
  }

  return {
    event: event,
    rrule: rrule
  };
}

/** 補助関数: 予定の更新/新規登録を行い、予定ID列へ書き戻す予定IDを返す */
function upsertCalendarEventAndReturnId_(parsedRow, event, rrule) {
  // 予定IDが既にある場合は更新、なければ新規登録
  if (parsedRow.calendarEventId) {
    try {
      Calendar.Events.update(event, config.calendarId, parsedRow.calendarEventId);
      log(`  更新完了: ${parsedRow.eventTitle} / ${rrule}`);
      return [parsedRow.calendarEventId];
    } catch (e) {
      // 既存予定が手動削除済みなど、更新に失敗した場合は新規登録にフォールバック
      log(`  更新に失敗したため新規登録します (${parsedRow.eventTitle}): ${e}`);
      const createdEvent = Calendar.Events.insert(event, config.calendarId);
      log(`  新規登録完了: ${parsedRow.eventTitle} / ${rrule}`);
      return [createdEvent.id];
    }
  }

  const createdEvent = Calendar.Events.insert(event, config.calendarId);
  log(`  新規登録完了: ${parsedRow.eventTitle} / ${rrule}`);
  return [createdEvent.id];
}

/** 補助関数: イベント名列の重複を検証する */
function validateEventTitles_(eventsRows) {
  const titleCountMap = {};
  eventsRows.forEach(function (row) {
    const key = row[0] == null ? "" : String(row[0]).trim();
    if (!key) {
      return;
    }
    titleCountMap[key] = (titleCountMap[key] || 0) + 1;
  });
  const dupTitles = Object.keys(titleCountMap).filter(function (title) {
    return titleCountMap[title] > 1;
  });
  if (dupTitles.length > 0) {
    throw new Error(`イベント名列に重複があります。${dupTitles.join(", ")}`);
  }
}

/** 補助関数: 日付からRRULE用の曜日コード（MO, TU, WE...）を返す */
function getIcalDayCode_(date) {
  const codes = ["SU", "MO", "TU", "WE", "TH", "FR", "SA"];
  return codes[date.getDay()];
}

/** 補助関数: 行データから RRULE と DTSTART 補正値を組み立てる */
function buildRecurrenceInfo_(parsedRow, startDateObj, untilDateObj) {
  let rrule = "";
  let effectiveStartDateObj = startDateObj;

  switch (parsedRow.repeatRule.type) {
    case "daily":
      rrule = `RRULE:FREQ=DAILY;INTERVAL=${parsedRow.repeatInterval}`;
      break;
    case "weekly":
      rrule = `RRULE:FREQ=WEEKLY;INTERVAL=${parsedRow.repeatInterval};BYDAY=${parsedRow.repeatWeekdayCodes.values.join(",")}`;
      effectiveStartDateObj = findFirstOccurrenceByWeekday_(startDateObj, parsedRow.repeatWeekdayCodes.values);
      break;
    case "monthlyByMonthDay":
      rrule = `RRULE:FREQ=MONTHLY;INTERVAL=${parsedRow.repeatInterval};BYMONTHDAY=${parsedRow.repeatMonthDays.values.join(",")}`;
      effectiveStartDateObj = findFirstOccurrenceByMonthDay_(startDateObj, parsedRow.repeatMonthDays.values);
      break;
    case "monthlyByNthWeekday": {
      const byDayList = [];
      parsedRow.repeatWeekdayCodes.values.forEach(function (dayCode) {
        parsedRow.repeatWeekNumbers.values.forEach(function (weekNumber) {
          byDayList.push(`${weekNumber}${dayCode}`);
        });
      });
      rrule = `RRULE:FREQ=MONTHLY;INTERVAL=${parsedRow.repeatInterval};BYDAY=${byDayList.join(",")}`;
      effectiveStartDateObj = findFirstOccurrenceByNthWeekday_(startDateObj, parsedRow.repeatWeekNumbers.values, parsedRow.repeatWeekdayCodes.values);
      break;
    }
    case "single":
    case "unknown":
    default:
      break;
  }

  if (parsedRow.repeatRule.type !== "single" && rrule) {
    rrule += `;UNTIL=${formatUntilUtc_(untilDateObj)}`;
  }

  return {
    rrule: rrule,
    effectiveStartDateObj: effectiveStartDateObj
  };
}

/** 補助関数: 日付部分(dateObj)と時刻部分(timeObj)を合成したDateを返す */
function combineDateAndTime_(dateObj, timeObj) {
  const combined = new Date(dateObj);
  const time = timeObj && typeof timeObj.hours === "number" ? timeObj : parseTimeValue_(timeObj);
  combined.setHours(time.hours, time.minutes, time.seconds, 0);
  if (time.extraDays) {
    combined.setDate(combined.getDate() + time.extraDays);
  }
  return combined;
}

/**
 * 補助関数: RRULEのUNTILに使うUTC形式（yyyyMMddTHHmmssZ）の文字列を返す
 * その日の23:59:59（Asia/Tokyo）までを繰り返し対象とする
 */
function formatUntilUtc_(dateObj) {
  const endOfDay = new Date(dateObj);
  endOfDay.setHours(23, 59, 59, 0);
  return Utilities.formatDate(endOfDay, "UTC", "yyyyMMdd'T'HHmmss'Z'");
}

/** 補助関数: 開始日以降で、指定した曜日コード群のいずれかに最初に一致する日を返す（週次用） */
function findFirstOccurrenceByWeekday_(startDateObj, dayCodes) {
  const codeSet = new Set(dayCodes);
  const d = new Date(startDateObj);
  for (let i = 0; i < 7; i++) {
    if (codeSet.has(getIcalDayCode_(d))) return new Date(d);
    d.setDate(d.getDate() + 1);
  }
  return startDateObj; // 万一見つからない場合は元の日付を返す
}

/** 補助関数: 開始日以降で、指定した「日にち」群のいずれかに最初に一致する日を返す（月次・BYMONTHDAY用） */
function findFirstOccurrenceByMonthDay_(startDateObj, monthDays) {
  const daySet = new Set(monthDays);
  const d = new Date(startDateObj);
  for (let i = 0; i < 62; i++) { // 最大約2ヶ月先まで探索
    if (daySet.has(d.getDate())) return new Date(d);
    d.setDate(d.getDate() + 1);
  }
  return startDateObj; // 万一見つからない場合は元の日付を返す
}

/** 補助関数: 開始日以降で、指定した「第n◯曜日」の組み合わせに最初に一致する日を返す（月次・BYDAY+週番号用） */
function findFirstOccurrenceByNthWeekday_(startDateObj, weeks, dayCodes) {
  const weekSet = new Set(weeks);
  const codeSet = new Set(dayCodes);
  const d = new Date(startDateObj);
  for (let i = 0; i < 60; i++) { // 最大約2ヶ月先まで探索
    if (codeSet.has(getIcalDayCode_(d))) {
      const nthOfMonth = Math.ceil(d.getDate() / 7); // その月における第何◯曜日か（1〜5）
      if (weekSet.has(nthOfMonth)) return new Date(d);
    }
    d.setDate(d.getDate() + 1);
  }
  return startDateObj; // 万一見つからない場合は元の日付を返す
}

/** エントリーポイント：対象カレンダーのすべての予定を削除する */
function clearAllCalendarEvents() {
  var ui = SpreadsheetApp.getUi();
  // メッセージと「OK」「キャンセル」ボタン
  var response = ui.alert("カレンダーからすべての予定が削除されます。続行しますか？", ui.ButtonSet.OK_CANCEL);
  if(response != ui.Button.OK) {
    return;
  }

  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) {
    throw new Error("スプレッドシートが見つかりません。");
  }

  log("全件削除を開始します。")
  flushLogToSheet();
  try {
    let pageToken;
    let deletedCount = 0;
    do {
      const response = Calendar.Events.list(config.calendarId, {
        maxResults: 250,
        pageToken: pageToken,
        singleEvents: false,
        showDeleted: false
      });
      const items = response.items || [];
      items.forEach(function (event) {
        try {
          Calendar.Events.remove(config.calendarId, event.id);
          deletedCount++;
        } catch (e) {
          log(`削除に失敗しました: ${event.id || "(unknown)"} - ${e}`);
        }
        if (deletedCount % 5 == 0) {
          log(`${deletedCount} 件完了`)
        }
      });
      pageToken = response.nextPageToken;
    } while (pageToken);

    log(`削除完了: ${deletedCount} 件の予定を削除しました。`);
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}