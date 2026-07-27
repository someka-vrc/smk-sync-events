/** 補助関数: セル値を比較・パースしやすい文字列に正規化する */
function normalizeCellText_(value: CellValue | null | undefined): string {
  return value == null ? "" : String(value).trim();
}

/** 補助関数: 入力エラー時の共通例外を投げる */
function throwInputValidationError_(): never {
  throw new Error("入力エラーがありました。詳細はログシートを確認してください");
}

/** 補助関数: 予定表シートのバリデーション背景色をリセットし、更新用オブジェクトを返す */
function resetCalendarValidationBackgrounds_(sheet: GoogleAppsScript.Spreadsheet.Sheet): CalendarValidationBackgroundContext {
  const backgrounds = createCalendarValidationBackgrounds_();
  const dataRange = sheet.getRange(2, 1, MAX_ROWS, COLS_SIZE);
  dataRange.setBackgrounds(backgrounds);
  return {
    backgrounds: backgrounds,
    dataRange: dataRange
  };
}

/** 補助関数: 予定表の背景配列を作成する */
function createCalendarValidationBackgrounds_(): (string | null)[][] {
  return new Array(MAX_ROWS).fill(null)
    .map(function (): (string | null)[] { return new Array(COLS_SIZE).fill(null); });
}

/** 補助関数: 予定表行配列を一括でパースする */
function parseCalendarRows_(rows: CellValue[][]): ParsedCalendarRow[] {
  return rows.map(function (row) {
    return parseCalendarRow_(row);
  });
}

/** 補助関数: 予定表の全行バリデーションを行い、エラー有無を返す */
function validateParsedCalendarRows_(parsedRows: ParsedCalendarRow[], backgrounds: (string | null)[][], bgError: string): boolean {
  let hasValidationError = false;

  parsedRows.forEach(function (parsedRow, index) {
    if (!parsedRow || parsedRow.deleteFlag === "削除" || !parsedRow.eventTitle) {
      return;
    }
    const isValidRow = validateParsedRow_(parsedRow, index, backgrounds, bgError);
    if (!isValidRow) {
      hasValidationError = true;
    }
  });

  return hasValidationError;
}

/** 補助関数: 未入力と形式不正を切り分けた自然なバリデーション文言を返す */
function getValidationMessage_(fieldLabel: string, rawText: string, emptySuffix: string, invalidSuffix: string): string {
  const normalizedText = normalizeCellText_(rawText);
  if (!normalizedText) {
    return `${fieldLabel}${emptySuffix}`;
  }
  return `${fieldLabel}${invalidSuffix}`;
}

/** 補助関数: スプレッドシートの日付値を Date または null に変換する */
function parseDateValue_(dateValue: CellValue | null | undefined): Date | null {
  if (dateValue instanceof Date && !isNaN(dateValue.getTime())) {
    return new Date(dateValue);
  }

  const text = normalizeCellText_(dateValue);
  if (!text) {
    return null;
  }

  const parsedDate = new Date(text);
  if (isNaN(parsedDate.getTime())) {
    return null;
  }

  return parsedDate;
}

/** 補助関数: 整数セルを範囲付きでパースする */
function parseIntegerValue_(value: CellValue | null | undefined, minValue: number, maxValue: number): number | null {
  const text = normalizeCellText_(value);
  if (!text || !/^[-]?\d+$/.test(text)) {
    return null;
  }

  const parsedValue = parseInt(text, 10);
  if (parsedValue < minValue || parsedValue > maxValue) {
    return null;
  }

  return parsedValue;
}

/** 補助関数: 区切り文字で並んだ整数セルを配列としてパースする */
function parseIntegerListValue_(value: CellValue | null | undefined, minValue: number, maxValue: number): IntegerListResult {
  const text = normalizeCellText_(value);
  if (!text) {
    return { values: [], isValid: true };
  }

  const tokens = text.split(/[\s,、]+/).filter(Boolean);
  const values: number[] = [];
  let isValid = true;

  tokens.forEach(function (token) {
    if (!/^[-]?\d+$/.test(token)) {
      isValid = false;
      return;
    }

    const parsedValue = parseInt(token, 10);
    if (parsedValue < minValue || parsedValue > maxValue) {
      isValid = false;
      return;
    }

    if (values.indexOf(parsedValue) === -1) {
      values.push(parsedValue);
    }
  });

  return { values: values, isValid: isValid };
}

/** 補助関数: 曜日テキストを iCal 用コード配列としてパースする */
function parseWeekdayCodes_(text: string): WeekdayCodesResult {
  const normalizedText = normalizeCellText_(text);
  if (!normalizedText) {
    return { values: [], isValid: true };
  }

  const map: Record<string, string> = { "日": "SU", "月": "MO", "火": "TU", "水": "WE", "木": "TH", "金": "FR", "土": "SA" };
  const tokens = normalizedText.split(/[\s,、]+/).filter(Boolean);
  const values: string[] = [];
  let isValid = true;

  tokens.forEach(function (token) {
    const dayCode = map[token];
    if (!dayCode) {
      isValid = false;
      return;
    }

    if (values.indexOf(dayCode) === -1) {
      values.push(dayCode);
    }
  });

  return { values: values, isValid: isValid };
}

/** 補助関数: 繰り返し単位を正規化し、内部判定用の型に変換する */
function parseRepeatUnitValue_(text: string): RepeatRule {
  const normalizedText = normalizeCellText_(text);

  switch (normalizedText) {
    case "日":
      return { type: "daily", label: "日" };
    case "週":
      return { type: "weekly", label: "週" };
    case "月日付":
      return { type: "monthlyByMonthDay", label: "月日付" };
    case "月週曜日":
      return { type: "monthlyByNthWeekday", label: "月週曜日" };
    case "単発":
      return { type: "single", label: "単発" };
    default:
      return { type: "unknown", label: normalizedText };
  }
}

/** 補助関数: スプレッドシートの時刻値を {hours, minutes, seconds, extraDays} に変換する */
function parseTimeValueOrNull_(timeObj: CellValue | null | undefined): ParsedTime | null {
  if (timeObj instanceof Date && !isNaN(timeObj.getTime())) {
    return {
      hours: timeObj.getHours(),
      minutes: timeObj.getMinutes(),
      seconds: timeObj.getSeconds(),
      extraDays: 0
    };
  }

  const text = normalizeCellText_(timeObj);
  if (!text) {
    return null;
  }

  const match = text.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?/);
  if (match) {
    let hours = parseInt(match[1], 10);
    const minutes = parseInt(match[2], 10);
    const seconds = match[3] ? parseInt(match[3], 10) : 0;
    if (hours >= 0 && minutes >= 0 && minutes < 60 && seconds >= 0 && seconds < 60) {
      const extraDays = Math.floor(hours / 24);
      hours = hours % 24;
      return { hours: hours, minutes: minutes, seconds: seconds, extraDays: extraDays };
    }
  }

  if (typeof timeObj === "number" && !isNaN(timeObj)) {
    const totalSeconds = Math.round(timeObj * 24 * 60 * 60);
    const extraDays = Math.floor(totalSeconds / (24 * 60 * 60));
    const remainder = totalSeconds % (24 * 60 * 60);
    const hours = Math.floor(remainder / 3600);
    const minutes = Math.floor((remainder % 3600) / 60);
    const seconds = remainder % 60;
    return { hours: hours, minutes: minutes, seconds: seconds, extraDays: extraDays };
  }

  return null;
}

/** 補助関数: 行データを一度だけパースして、以降の処理で共通利用できる形にする */
function parseCalendarRow_(row: CellValue[]): ParsedCalendarRow {
  const eventTitle = normalizeCellText_(row[COL_TITLE]);
  const startDateText = normalizeCellText_(row[COL_STARTDATE]);
  const endDateText = normalizeCellText_(row[COL_ENDDATE]);
  const repeatIntervalText = normalizeCellText_(row[COL_REPEATVALUE]);
  const repeatWeekNumbersText = normalizeCellText_(row[COL_WEEKNUMBERS]);
  const repeatWeekdayText = normalizeCellText_(row[COL_WEEKDAYTEXT]);
  const repeatWeekdayCodes = parseWeekdayCodes_(repeatWeekdayText);
  const repeatMonthDaysText = normalizeCellText_(row[COL_MONTHDAYTEXT]);
  const repeatMonthDays = parseIntegerListValue_(row[COL_MONTHDAYTEXT], 1, 31);
  const repeatUnitText = normalizeCellText_(row[COL_REPEATUNIT]);
  const repeatWeekNumbers = parseIntegerListValue_(repeatWeekNumbersText, 1, 5);
  const repeatRule = parseRepeatUnitValue_(repeatUnitText);
  const startsOn = parseDateValue_(startDateText);
  const endsOn = parseDateValue_(endDateText);
  const repeatInterval = parseIntegerValue_(repeatIntervalText, 1, 10);
  const startTimeText = normalizeCellText_(row[COL_STARTTIME]);
  const endTimeText = normalizeCellText_(row[COL_ENDTIME]);

  return {
    eventTitle: eventTitle,
    startDateText: startDateText,
    endDateText: endDateText,
    repeatIntervalText: repeatIntervalText,
    repeatWeekNumbersText: repeatWeekNumbersText,
    startTimeText: startTimeText,
    endTimeText: endTimeText,
    startsOn: startsOn,
    endsOn: endsOn,
    repeatInterval: repeatInterval,
    repeatUnitText: repeatUnitText,
    repeatRule: repeatRule,
    repeatWeekNumbers: repeatWeekNumbers,
    repeatWeekdayText: repeatWeekdayText,
    repeatWeekdayCodes: repeatWeekdayCodes,
    repeatMonthDaysText: repeatMonthDaysText,
    repeatMonthDays: repeatMonthDays,
    startsAtTime: parseTimeValueOrNull_(startTimeText),
    endsAtTime: parseTimeValueOrNull_(endTimeText),
    commentText: normalizeCellText_(row[COL_ROWCOMMENT]),
    calendarEventId: normalizeCellText_(row[COL_EVENTID]),
    deleteFlag: normalizeCellText_(row[COL_ISDELETE])
  };
}

/** 補助関数: 行データのバリデーションを行い、結果を返す */
function validateParsedRow_(parsedRow: ParsedCalendarRow, index: number, backgrounds: (string | null)[][], bgError: string): boolean {
  let isValidRow = true;
  const rowNumber = index + 2;

  if (!parsedRow.startsOn) {
    log(`  ${rowNumber}行目: ${getValidationMessage_("開始日", parsedRow.startDateText, "が入力されていません。", "には日付を入力してください。")}`);
    backgrounds[index][COL_STARTDATE] = bgError;
    isValidRow = false;
  }
  if (!parsedRow.startsAtTime) {
    log(`  ${rowNumber}行目: ${getValidationMessage_("開始時刻", parsedRow.startTimeText, "が入力されていません。", "には時刻を入力してください。")}`);
    backgrounds[index][COL_STARTTIME] = bgError;
    isValidRow = false;
  }
  if (!parsedRow.endsAtTime) {
    log(`  ${rowNumber}行目: ${getValidationMessage_("終了時刻", parsedRow.endTimeText, "が入力されていません。", "には時刻を入力してください。")}`);
    backgrounds[index][COL_ENDTIME] = bgError;
    isValidRow = false;
  }
  if (!parsedRow.repeatRule.type || parsedRow.repeatRule.type === "unknown") {
    log("  " + rowNumber + "行目: 繰り返し単位には「日」「週」「月日付」「月週曜日」「単発」のいずれかを入力してください。");
    backgrounds[index][COL_REPEATUNIT] = bgError;
    isValidRow = false;
  }
  if (parsedRow.repeatRule.type !== "single") {
    if (parsedRow.repeatInterval == null) {
      log(`  ${rowNumber}行目: ${getValidationMessage_("繰り返し値", parsedRow.repeatIntervalText, "が入力されていません。", "には1～10の整数を入力してください。")}`);
      backgrounds[index][COL_REPEATVALUE] = bgError;
      isValidRow = false;
    }
  }
  if (parsedRow.repeatRule.type === "weekly") {
    if (!parsedRow.repeatWeekdayCodes.isValid || parsedRow.repeatWeekdayCodes.values.length === 0) {
      log(`  ${rowNumber}行目: ${getValidationMessage_("曜日", parsedRow.repeatWeekdayText, "が入力されていません。", "には月, 火, 水のように曜日を入力してください。")}`);
      backgrounds[index][COL_WEEKDAYTEXT] = bgError;
      isValidRow = false;
    }
  }
  if (parsedRow.repeatRule.type === "monthlyByMonthDay") {
    if (!parsedRow.repeatMonthDays.isValid || parsedRow.repeatMonthDays.values.length === 0) {
      log(`  ${rowNumber}行目: ${getValidationMessage_("日付", parsedRow.repeatMonthDaysText, "が入力されていません。", "には1～31の整数を入力してください。")}`);
      backgrounds[index][COL_MONTHDAYTEXT] = bgError;
      isValidRow = false;
    }
  }
  if (parsedRow.repeatRule.type === "monthlyByNthWeekday") {
    if (!parsedRow.repeatWeekNumbers.isValid || parsedRow.repeatWeekNumbers.values.length === 0) {
      log(`  ${rowNumber}行目: ${getValidationMessage_("週番号", parsedRow.repeatWeekNumbersText, "が入力されていません。", "には1～5の整数を入力してください。")}`);
      backgrounds[index][COL_WEEKNUMBERS] = bgError;
      isValidRow = false;
    }
    if (!parsedRow.repeatWeekdayCodes.isValid || parsedRow.repeatWeekdayCodes.values.length === 0) {
      log(`  ${rowNumber}行目: ${getValidationMessage_("曜日", parsedRow.repeatWeekdayText, "が入力されていません。", "には月, 火, 水のように曜日を入力してください。")}`);
      backgrounds[index][COL_WEEKDAYTEXT] = bgError;
      isValidRow = false;
    }
  }

  return isValidRow;
}