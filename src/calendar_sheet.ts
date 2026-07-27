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

/** 補助関数: Calendar 高度なサービスが有効化されていることを保証して返す */
function getCalendarService_(): GoogleAppsScript.Calendar {
  if (!Calendar) {
    throw new Error("Calendar 高度なサービスが有効化されていません。プロジェクトの設定を確認してください。");
  }
  return Calendar;
}

/** 補助関数: 同期に必要なシート・データ・マップを準備する */
function loadCalendarSyncContext_(config: AppConfig): CalendarSyncContext {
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
    getCalendarService_().CalendarList.get(config.calendarId);
  } catch (e) {
    throw new Error("カレンダーの取得に失敗しました。カレンダーIDが正しいか確認してください。");
  }

  const data: CellValue[][] = sheet.getRange(2, 1, lastRow - 1, COLS_SIZE).getValues();
  const backgroundContext = resetCalendarValidationBackgrounds_(sheet);
  const bgError = "#ffcfc9";
  const parsedRows = parseCalendarRows_(data);
  const hasValidationError = validateParsedCalendarRows_(parsedRows, backgroundContext.backgrounds, bgError);

  return {
    sheet: sheet,
    parsedRows: parsedRows,
    dataRange: backgroundContext.dataRange,
    backgrounds: backgroundContext.backgrounds,
    hasValidationError: hasValidationError,
    calendarId: config.calendarId
  };
}

/** 補助関数: 予定表データ全行を処理し予定ID列へ書き戻す、予定ID配列を作成する */
function syncScheduleRows_(parsedRows: ParsedCalendarRow[], syncContext: CalendarSyncContext, timeZone: string): Array<Array<string | undefined>> {
  const eventIds: Array<Array<string | undefined>> = [];
  parsedRows.forEach(function (parsedRow, index) {
    eventIds.push(syncScheduleRow_(parsedRow, index, syncContext, timeZone));
  });
  return eventIds;
}

/** 補助関数: 予定ID列へ値を書き戻す */
function saveEventIdsToSheet_(sheet: GoogleAppsScript.Spreadsheet.Sheet, eventIds: Array<Array<string | undefined>>): void {
  if (eventIds.length === 0) {
    return;
  }
  sheet.getRange(2, COL_EVENTID + 1, eventIds.length, 1).setValues(eventIds);
}

/** 補助関数: 予定表の1行を処理し、予定ID列へ書き戻す予定IDを返す */
function syncScheduleRow_(parsedRow: ParsedCalendarRow, index: number, syncContext: CalendarSyncContext, timeZone: string): Array<string | undefined> {
  const rowNumber = index + 2;

  if (parsedRow.deleteFlag === "削除") {
    return deleteRowCalendarEvent_(parsedRow, rowNumber, syncContext.calendarId);
  }

  log("処理中 (" + rowNumber + "行目): " + parsedRow.eventTitle);

  if (!parsedRow.eventTitle) {
    return [""];
  }

  const description = buildEventDescriptionFromMaster_(parsedRow.eventTitle, syncContext.eventMap, syncContext.eventColumns);
  const eventBuildResult = buildCalendarEventResource_(parsedRow, description, timeZone);
  return upsertCalendarEventAndReturnId_(parsedRow, eventBuildResult.event, eventBuildResult.rrule, syncContext.calendarId);
}

/** 補助関数: 削除対象行を処理し、予定ID列へ書き戻す予定IDを返す */
function deleteRowCalendarEvent_(parsedRow: ParsedCalendarRow, rowNumber: number, calendarId: string): Array<string | undefined> {
  log("処理中 (" + rowNumber + "行目): " + parsedRow.eventTitle);
  if (parsedRow.calendarEventId) {
    try {
      getCalendarService_().Events.remove(calendarId, parsedRow.calendarEventId);
      log("  削除完了: " + (parsedRow.eventTitle || "(タイトルなし)") + " (ID: " + parsedRow.calendarEventId + ")");
    } catch (e) {
      log("  削除に失敗しました (" + rowNumber + "行目 / " + (parsedRow.eventTitle || "(タイトルなし)") + "): " + String(e));
    }
    return [""];
  }

  log("  削除済みのためスキップ: " + (parsedRow.eventTitle || "(タイトルなし)"));
  return [""];
}

/** 補助関数: イベントシートをもとに説明文を組み立てる */
function buildEventDescriptionFromMaster_(title: string, eventMap: EventMap | undefined, eventColumns: EventColumn[] | undefined): string {
  if (!eventMap || !eventColumns) {
    return "";
  }
  const eventRow = eventMap[title];
  if (!eventRow) {
    return "";
  }
  const lines: string[] = [];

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
function buildMergedDescriptionLine_(column: EventColumn, nextColumn: EventColumn, eventRow: CellValue[]): string | null {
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
function isSameTypes_(pairTypes: string[], expectedTypeA: string, expectedTypeB: string): boolean {
  return pairTypes.includes(expectedTypeA) && pairTypes.includes(expectedTypeB);
}

/** 補助関数: xId の先頭 @ を除去し、表示・リンク用IDに正規化する */
function normalizeXIdForHandle_(xId: CellValue | null | undefined): string {
  const normalized = normalizeCellText_(xId);
  if (!normalized) {
    return "";
  }
  return normalized.charAt(0) === "@" ? normalized.substring(1) : normalized;
}

/** 補助関数: 1行分のカレンダー登録ペイロードを作成する */
function buildCalendarEventResource_(parsedRow: ParsedCalendarRow, description: string, timeZone: string): CalendarEventBuildResult {
  const startDateObj = parsedRow.startsOn as Date;
  const untilDateObj = parsedRow.endsOn || new Date(2099, 11, 31);

  const recurrenceInfo = buildRecurrenceInfo_(parsedRow, startDateObj, untilDateObj);
  const rrule = recurrenceInfo.rrule;
  const effectiveStartDateObj = recurrenceInfo.effectiveStartDateObj;
  const recurrence = parsedRow.repeatRule.type !== "single" && rrule ? [rrule] : null;

  const startDateTime = combineDateAndTime_(effectiveStartDateObj, parsedRow.startsAtTime);
  const endDateTime = combineDateAndTime_(effectiveStartDateObj, parsedRow.endsAtTime);
  if (endDateTime.getTime() <= startDateTime.getTime()) {
    endDateTime.setDate(endDateTime.getDate() + 1);
  }

  const event: GoogleAppsScript.Calendar.Schema.Event = {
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
function upsertCalendarEventAndReturnId_(parsedRow: ParsedCalendarRow, event: GoogleAppsScript.Calendar.Schema.Event, rrule: string, calendarId: string): Array<string | undefined> {
  const calendarService = getCalendarService_();
  if (parsedRow.calendarEventId) {
    try {
      calendarService.Events.update(event, calendarId, parsedRow.calendarEventId);
      log("  更新完了: " + parsedRow.eventTitle + " / " + rrule);
      return [parsedRow.calendarEventId];
    } catch (e) {
      log("  更新に失敗したため新規登録します (" + parsedRow.eventTitle + "): " + String(e));
      const createdEventOnUpdateError = calendarService.Events.insert(event, calendarId);
      log("  新規登録完了: " + parsedRow.eventTitle + " / " + rrule);
      return [createdEventOnUpdateError.id];
    }
  }

  const createdEvent = calendarService.Events.insert(event, calendarId);
  log("  新規登録完了: " + parsedRow.eventTitle + " / " + rrule);
  return [createdEvent.id];
}

/** 補助関数: 日付からRRULE用の曜日コード（MO, TU, WE...）を返す */
function getIcalDayCode_(date: Date): string {
  const codes = ["SU", "MO", "TU", "WE", "TH", "FR", "SA"];
  return codes[date.getDay()];
}

/** 補助関数: 行データから RRULE と DTSTART 補正値を組み立てる */
function buildRecurrenceInfo_(parsedRow: ParsedCalendarRow, startDateObj: Date, untilDateObj: Date): RecurrenceInfo {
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
      const byDayList: string[] = [];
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
function combineDateAndTime_(dateObj: Date, timeObj: ParsedTime | null): Date {
  const combined = new Date(dateObj);
  const time = timeObj || { hours: 0, minutes: 0, seconds: 0, extraDays: 0 };
  combined.setHours(time.hours, time.minutes, time.seconds, 0);
  if (time.extraDays) {
    combined.setDate(combined.getDate() + time.extraDays);
  }
  return combined;
}

/** 補助関数: RRULEのUNTILに使うUTC形式（yyyyMMddTHHmmssZ）の文字列を返す */
function formatUntilUtc_(dateObj: Date): string {
  const endOfDay = new Date(dateObj);
  endOfDay.setHours(23, 59, 59, 0);
  return Utilities.formatDate(endOfDay, "UTC", "yyyyMMdd'T'HHmmss'Z'");
}

/** 補助関数: 開始日以降で、指定した曜日コード群のいずれかに最初に一致する日を返す（週次用） */
function findFirstOccurrenceByWeekday_(startDateObj: Date, dayCodes: string[]): Date {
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
function findFirstOccurrenceByMonthDay_(startDateObj: Date, monthDays: number[]): Date {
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
function findFirstOccurrenceByNthWeekday_(startDateObj: Date, weeks: number[], dayCodes: string[]): Date {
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

