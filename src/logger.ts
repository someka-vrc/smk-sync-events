/** ログを書き込むシート名 */
const LOG_SHEET_NAME = "ログ";
const LOG_BUFFER_SIZE = 10;

/** ログ1件分（書き込み日時とメッセージ） */
type LogEntry = [Date, unknown];

/** ログのバッファ。逐一書き込むと重いので最後にまとめて書き込む */
let logBuffer: LogEntry[] = [];
let logBook: GoogleAppsScript.Spreadsheet.Spreadsheet | null = null;
let loggerInitialized = false;

/**
 * ログシートをクリアし、バッファも初期化する。
 * 処理開始時（ブックの存在が確定した直後）に呼び出す。
 */
function initLogger_(): void {
  if (loggerInitialized) return;

  logBook = SpreadsheetApp.getActiveSpreadsheet();
  if (!logBook) {
    throw new Error("スプレッドシートが見つかりません。");
  }
  logBuffer = [];
  const logSheet = logBook.getSheetByName(LOG_SHEET_NAME);
  if (logSheet) {
    logSheet.clearContents();
  } else {
    logBook.insertSheet(LOG_SHEET_NAME, logBook.getNumSheets());
  }
  loggerInitialized = true;
}

/**
 * Logger.log をラップした関数。
 * コンソール(実行ログ)に出力しつつ、バッファにも溜めておく。
 * バッファの中身は flushLogToSheet() で最後にまとめてシートへ書き込む。
 */
function log(message: unknown): void {
  if (!loggerInitialized) {
    initLogger_();
  }
  Logger.log(message);
  logBuffer.push([new Date(), message]);
  if (logBuffer.length >= LOG_BUFFER_SIZE) {
    flushLogToSheet();
  }
}

/**
 * バッファに溜めたログをまとめてログシートの末尾へ追記する。
 * 書き込みが成功したらバッファを初期化する。
 */
function flushLogToSheet(): void {
  if (logBuffer.length === 0) return;
  if (!logBook) return;

  const logSheet = logBook.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet) return;

  // 現在のシートの最終行を取得
  const lastRow = logSheet.getLastRow();

  // 1行目から書くか、最終行の次の行から書くかを判定
  const startRow = lastRow === 0 ? 1 : lastRow + 1;

  // シートの末尾につづきを書き込む
  logSheet.getRange(startRow, 1, logBuffer.length, 2).setValues(logBuffer);

  // 次回呼び出しのために、書き込みが終わったバッファを空にする
  logBuffer = [];
}