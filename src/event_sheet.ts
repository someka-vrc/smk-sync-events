const EVENTS_SHEET_NAME = "イベント";

const EVENT_MASTER_HEADER_ROW = 1;
const EVENT_MASTER_TYPE_ROW = 2;
const EVENT_MASTER_DATA_START_ROW = 3;

/** 補助関数: イベントシートを読み込み、タイトルマップを返す */
function loadEventMasterContext_(): EventMasterContext {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) {
    throw new Error("スプレッドシートが見つかりません。");
  }
  const eventsSheet = book.getSheetByName(EVENTS_SHEET_NAME);
  if (!eventsSheet) {
    throw new Error("イベントシートが見つかりません。");
  }
  const lastColumn = eventsSheet.getLastColumn();
  const headerAndTypeRows: CellValue[][] = lastColumn > 0
    ? eventsSheet.getRange(EVENT_MASTER_HEADER_ROW, 1, EVENT_MASTER_TYPE_ROW, lastColumn).getValues()
    : [[], []];
  const eventHeaders = headerAndTypeRows[0] || [];
  const eventFieldTypes = headerAndTypeRows[1] || [];
  const eventColumns: EventColumn[] = eventHeaders.map(function (header, columnIndex) {
    return {
      key: normalizeCellText_(header),
      type: normalizeEventFieldType_(eventFieldTypes[columnIndex]),
      columnIndex: columnIndex
    };
  });
  const eventsRows: CellValue[][] = lastColumn > 0 && eventsSheet.getLastRow() >= EVENT_MASTER_DATA_START_ROW
    ? eventsSheet.getRange(EVENT_MASTER_DATA_START_ROW, 1, eventsSheet.getLastRow() - EVENT_MASTER_DATA_START_ROW + 1, lastColumn).getValues()
    : [];
  validateEventTitles_(eventsRows);
  validateEventPairColumnsAndRows_(eventColumns, eventsRows);
  const eventMap: EventMap = {};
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
function buildDisplayFromEventRow_(eventRow: CellValue[] | undefined, eventColumns: EventColumn[]): EventDisplay {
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

/** 補助関数: イベントマスタ（イベントシート全行）をイベント名キーの辞書にする */
function buildEventMasterDictionary_(master: EventMasterContext): Record<string, EventMasterEntry> {
  return Object.keys(master.eventMap).reduce(function (acc: Record<string, EventMasterEntry>, title) {
    const display = buildDisplayFromEventRow_(master.eventMap[title], master.eventColumns);
    acc[title] = Object.assign({ title: title }, display);
    return acc;
  }, {});
}

/** 補助関数: イベントシートの型定義セルを正規化する */
function normalizeEventFieldType_(typeValue: CellValue | null | undefined): string {
  const normalizedType = normalizeCellText_(typeValue);
  return normalizedType || "text";
}

/** 補助関数: イベントシート1行から属性配列を作る */
function buildEventAttributesFromRow_(eventRow: CellValue[] | undefined, eventColumns: EventColumn[]): EventAttribute[] {
  if (!eventRow) {
    return [];
  }

  return eventColumns
    .filter(function (column) {
      return column.key && !isEventDisplayBaseField_(column.key);
    })
    .map(function (column): EventAttribute | null {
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
    .filter((attribute): attribute is EventAttribute => attribute !== null);
}

/** 補助関数: displayトップレベルの基本項目かどうかを返す */
function isEventDisplayBaseField_(key: string): boolean {
  return ["イベント名", "開催日", "時間", "インスタンス", "プラットフォーム"].includes(key);
}

/** 補助関数: 指定キーの最初の値を返す */
function getEventFieldValue_(eventRow: CellValue[] | undefined, eventColumns: EventColumn[], key: string): string {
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
function formatEventFieldValue_(type: string, value: string): string {
  if (type === "xId" && value.charAt(0) !== "@") {
    return "@" + value;
  }
  return value;
}

/** 補助関数: 区切り文字付きテキストを配列化する */
function splitListText_(text: CellValue | null | undefined): string[] {
  const normalized = text == null ? "" : String(text).trim();
  if (!normalized) {
    return [];
  }
  return normalized.split(/[\s,、/]+/).filter(Boolean);
}

/** 補助関数: {hours, minutes} を HH:mm 文字列へ変換する */
function formatTimeText_(timeObj: ParsedTime): string {
  const hours = String(timeObj.hours).padStart(2, "0");
  const minutes = String(timeObj.minutes).padStart(2, "0");
  return hours + ":" + minutes;
}

/** 補助関数: 先月1日の 00:00:00 を返す */
function getPreviousMonthStart_(): Date {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth() - 1, 1, 0, 0, 0, 0);
}

/** 補助関数: イベント名列の重複を検証する */
function validateEventTitles_(eventsRows: CellValue[][]): void {
  const titleCountMap: Record<string, number> = {};
  eventsRows.forEach(function (row) {
    const key = row[0] == null ? "" : String(row[0]).trim();
    if (!key) {
      return;
    }
    titleCountMap[key] = (titleCountMap[key] || 0) + 1;
  });
  const duplicateTitles = Object.keys(titleCountMap).filter(function (title) {
    return titleCountMap[title] > 1;
  });
  if (duplicateTitles.length > 0) {
    log("  イベント名列に重複があります。" + duplicateTitles.join(", "));
    throwInputValidationError_();
  }
}

