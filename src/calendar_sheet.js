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

/** 補助関数: 同期に必要なシート・データ・マップを準備する */
function loadCalendarSyncContext_(config) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = book.getSheetByName(CALENDAR_SHEET_NAME);
  if (!sheet) {
    throw new Error("予定表シートが見つかりません。");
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

  const data = sheet.getRange(2, 1, lastRow - 1, COLS_SIZE).getValues();
  const backgrounds = new Array(MAX_ROWS).fill(null)
    .map(function () { return new Array(COLS_SIZE).fill(null); });
  const dataRange = sheet.getRange(2, 1, MAX_ROWS, COLS_SIZE);
  dataRange.setBackgrounds(backgrounds);

  const eventMaster = loadEventMasterContext_();

  return {
    sheet: sheet,
    data: data,
    dataRange: dataRange,
    backgrounds: backgrounds,
    eventColumns: eventMaster.eventColumns,
    eventMap: eventMaster.eventMap,
    bgError: "#ffcfc9",
    calendarId: config.calendarId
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

  if (parsedRow.deleteFlag === "削除") {
    return deleteRowCalendarEvent_(parsedRow, rowNumber, syncContext.calendarId);
  }

  log("処理中 (" + rowNumber + "行目): " + parsedRow.eventTitle);

  if (!parsedRow.eventTitle) {
    return [""];
  }

  const isValidRow = validateParsedRow_(parsedRow, index, syncContext.backgrounds, syncContext.bgError);
  if (!isValidRow) {
    return [parsedRow.calendarEventId || ""];
  }

  const description = buildEventDescriptionFromMaster_(parsedRow.eventTitle, syncContext.eventMap, syncContext.eventColumns);
  const eventBuildResult = buildCalendarEventResource_(parsedRow, description, timeZone);
  return upsertCalendarEventAndReturnId_(parsedRow, eventBuildResult.event, eventBuildResult.rrule, syncContext.calendarId);
}

/** 補助関数: 削除対象行を処理し、予定ID列へ書き戻す予定IDを返す */
function deleteRowCalendarEvent_(parsedRow, rowNumber, calendarId) {
  log("処理中 (" + rowNumber + "行目): " + parsedRow.eventTitle);
  if (parsedRow.calendarEventId) {
    try {
      Calendar.Events.remove(calendarId, parsedRow.calendarEventId);
      log("  削除完了: " + (parsedRow.eventTitle || "(タイトルなし)") + " (ID: " + parsedRow.calendarEventId + ")");
    } catch (e) {
      log("  削除に失敗しました (" + rowNumber + "行目 / " + (parsedRow.eventTitle || "(タイトルなし)") + "): " + e);
    }
    return [""];
  }

  log("  削除済みのためスキップ: " + (parsedRow.eventTitle || "(タイトルなし)"));
  return [""];
}

/** 補助関数: イベントシートをもとに説明文を組み立てる */
function buildEventDescriptionFromMaster_(title, eventMap, eventColumns) {
  const eventRow = eventMap[title];
  if (!eventRow) {
    return "";
  }
  const lines = [];

  for (let i = 0; i < eventColumns.length; i++) {
    const column = eventColumns[i];
    if (!column.key) {
      continue;
    }

    const nextColumn = eventColumns[i + 1];
    const canMergeWithNext = nextColumn && nextColumn.key === column.key;

    if (canMergeWithNext) {
      const mergedLine = buildMergedDescriptionLine_(column, nextColumn, eventRow);
      if (mergedLine) {
        lines.push(mergedLine);
        i++;
        continue;
      }
    }

    const value = normalizeCellText_(eventRow[column.columnIndex]);
    if (!value) {
      continue;
    }
    lines.push(column.key + ": " + formatEventFieldValue_(column.type, value));
  }

  return lines.join("\n");
}

/** 補助関数: 連続する同一キー列の説明文を統合できる場合は1行を返す */
function buildMergedDescriptionLine_(column, nextColumn, eventRow) {
  const pairTypes = [column.type, nextColumn.type];
  const leftValue = normalizeCellText_(eventRow[column.columnIndex]);
  const rightValue = normalizeCellText_(eventRow[nextColumn.columnIndex]);

  if (isSameTypes_(pairTypes, "linkText", "linkUrl")) {
    const linkText = column.type === "linkText" ? leftValue : rightValue;
    const linkUrl = column.type === "linkUrl" ? leftValue : rightValue;
    if (!linkText || !linkUrl) {
      return null;
    }
    return column.key + ": " + linkText + " (" + linkUrl + ")";
  }

  if (isSameTypes_(pairTypes, "xName", "xId")) {
    const xName = column.type === "xName" ? leftValue : rightValue;
    const rawXId = column.type === "xId" ? leftValue : rightValue;
    const xId = normalizeXIdForHandle_(rawXId);
    if (!xName || !xId) {
      return null;
    }
    return column.key + ": " + xName + " (<a href=\"https://x.com/" + xId + "\">@" + xId + "</a>)";
  }

  return null;
}

/** 補助関数: 2つの型が順不同で一致するかを返す */
function isSameTypes_(pairTypes, expectedTypeA, expectedTypeB) {
  return pairTypes.includes(expectedTypeA) && pairTypes.includes(expectedTypeB);
}

/** 補助関数: xId の先頭 @ を除去し、表示・リンク用IDに正規化する */
function normalizeXIdForHandle_(xId) {
  const normalized = normalizeCellText_(xId);
  if (!normalized) {
    return "";
  }
  return normalized.charAt(0) === "@" ? normalized.substring(1) : normalized;
}

/** 補助関数: 1行分のカレンダー登録ペイロードを作成する */
function buildCalendarEventResource_(parsedRow, description, timeZone) {
  const startDateObj = parsedRow.startsOn;
  const untilDateObj = parsedRow.endsOn || new Date(2099, 11, 31);

  const recurrenceInfo = buildRecurrenceInfo_(parsedRow, startDateObj, untilDateObj);
  const rrule = recurrenceInfo.rrule;
  const effectiveStartDateObj = recurrenceInfo.effectiveStartDateObj;
  const recurrence = parsedRow.repeatRule.type !== "single" && rrule ? [rrule] : null;

  const startDateTime = combineDateAndTime_(effectiveStartDateObj, parsedRow.startsAtTime);
  let endDateTime = combineDateAndTime_(effectiveStartDateObj, parsedRow.endsAtTime);
  if (endDateTime.getTime() <= startDateTime.getTime()) {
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
function upsertCalendarEventAndReturnId_(parsedRow, event, rrule, calendarId) {
  if (parsedRow.calendarEventId) {
    try {
      Calendar.Events.update(event, calendarId, parsedRow.calendarEventId);
      log("  更新完了: " + parsedRow.eventTitle + " / " + rrule);
      return [parsedRow.calendarEventId];
    } catch (e) {
      log("  更新に失敗したため新規登録します (" + parsedRow.eventTitle + "): " + e);
      const createdEventOnUpdateError = Calendar.Events.insert(event, calendarId);
      log("  新規登録完了: " + parsedRow.eventTitle + " / " + rrule);
      return [createdEventOnUpdateError.id];
    }
  }

  const createdEvent = Calendar.Events.insert(event, calendarId);
  log("  新規登録完了: " + parsedRow.eventTitle + " / " + rrule);
  return [createdEvent.id];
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
      rrule = "RRULE:FREQ=DAILY;INTERVAL=" + parsedRow.repeatInterval;
      break;
    case "weekly":
      rrule = "RRULE:FREQ=WEEKLY;INTERVAL=" + parsedRow.repeatInterval + ";BYDAY=" + parsedRow.repeatWeekdayCodes.values.join(",");
      effectiveStartDateObj = findFirstOccurrenceByWeekday_(startDateObj, parsedRow.repeatWeekdayCodes.values);
      break;
    case "monthlyByMonthDay":
      rrule = "RRULE:FREQ=MONTHLY;INTERVAL=" + parsedRow.repeatInterval + ";BYMONTHDAY=" + parsedRow.repeatMonthDays.values.join(",");
      effectiveStartDateObj = findFirstOccurrenceByMonthDay_(startDateObj, parsedRow.repeatMonthDays.values);
      break;
    case "monthlyByNthWeekday": {
      const byDayList = [];
      parsedRow.repeatWeekdayCodes.values.forEach(function (dayCode) {
        parsedRow.repeatWeekNumbers.values.forEach(function (weekNumber) {
          byDayList.push(String(weekNumber) + dayCode);
        });
      });
      rrule = "RRULE:FREQ=MONTHLY;INTERVAL=" + parsedRow.repeatInterval + ";BYDAY=" + byDayList.join(",");
      effectiveStartDateObj = findFirstOccurrenceByNthWeekday_(startDateObj, parsedRow.repeatWeekNumbers.values, parsedRow.repeatWeekdayCodes.values);
      break;
    }
    case "single":
    case "unknown":
    default:
      break;
  }

  if (parsedRow.repeatRule.type !== "single" && rrule) {
    rrule += ";UNTIL=" + formatUntilUtc_(untilDateObj);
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

/** 補助関数: RRULEのUNTILに使うUTC形式（yyyyMMddTHHmmssZ）の文字列を返す */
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
    if (codeSet.has(getIcalDayCode_(d))) {
      return new Date(d);
    }
    d.setDate(d.getDate() + 1);
  }
  return startDateObj;
}

/** 補助関数: 開始日以降で、指定した「日にち」群のいずれかに最初に一致する日を返す（月次・BYMONTHDAY用） */
function findFirstOccurrenceByMonthDay_(startDateObj, monthDays) {
  const daySet = new Set(monthDays);
  const d = new Date(startDateObj);
  for (let i = 0; i < 62; i++) {
    if (daySet.has(d.getDate())) {
      return new Date(d);
    }
    d.setDate(d.getDate() + 1);
  }
  return startDateObj;
}

/** 補助関数: 開始日以降で、指定した「第n◯曜日」の組み合わせに最初に一致する日を返す（月次・BYDAY+週番号用） */
function findFirstOccurrenceByNthWeekday_(startDateObj, weeks, dayCodes) {
  const weekSet = new Set(weeks);
  const codeSet = new Set(dayCodes);
  const d = new Date(startDateObj);
  for (let i = 0; i < 60; i++) {
    if (codeSet.has(getIcalDayCode_(d))) {
      const nthOfMonth = Math.ceil(d.getDate() / 7);
      if (weekSet.has(nthOfMonth)) {
        return new Date(d);
      }
    }
    d.setDate(d.getDate() + 1);
  }
  return startDateObj;
}
