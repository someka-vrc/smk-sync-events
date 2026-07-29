/**
 * プロジェクト全体で共有する型定義。
 *
 * GAS上では各 .ts (コンパイル後の .js) が1つの共有グローバルスコープとして実行されるため、
 * このファイルには import/export を一切書かず、グローバルな interface / type として定義する。
 */

/** スクリプトプロパティ等から取得する設定情報（詳細は appConfig.ts 冒頭のコメントを参照） */
interface AppConfig {
  /** 対象のGoogleカレンダーID ex) abcdefg1234567890@group.calendar.google.com */
  calendarId: string;
  /** GitHubのFine-grained PAT（Contents: Read and write 権限） */
  githubToken: string;
  /** GitHubリポジトリのオーナー名 ex) someka-vrc */
  githubOwner: string;
  /** GitHubリポジトリ名 ex) smk-vrc-calendar */
  githubRepo: string;
  /** 公開先のブランチ名 ex) main */
  githubBranch: string;
  /** リポジトリ内の書き込み先ファイルパス ex) data/events.json */
  githubJsonPath: string;
  /** 直近予定（upcoming）として取得する日数（今日から何日後まで） ex) 7 */
  upcomingDaysAhead: number;
  /** JSON自動アップロードのトリガー間隔（分） ex) 30 */
  uploadIntervalMin: number;
}

/** スプレッドシートのセルに入力される値として想定される型（Range#getValues() が返す1セル分の型） */
type CellValue = string | number | boolean | Date;

/** 整数値のリスト（カンマ・スペース・読点区切り等）をパースした結果 */
interface IntegerListResult {
  /** パースできた整数値（重複排除・入力順）。1つも入力が無ければ空配列 */
  values: number[];
  /** 全トークンが範囲内の整数として解釈できた場合は true。1つでも不正なトークンがあれば false */
  isValid: boolean;
}

/** 曜日テキスト（例: "月, 火"）を iCal 用コード（"SU"|"MO"|...）にパースした結果 */
interface WeekdayCodesResult {
  /** パースできた iCal 曜日コード（重複排除・入力順）。"SU"|"MO"|"TU"|"WE"|"TH"|"FR"|"SA" のいずれか */
  values: string[];
  /** 全トークンが既知の曜日表記として解釈できた場合は true */
  isValid: boolean;
}

/** 「繰り返し単位」セルの内部判定用の種別。"unknown" は未入力・不正な入力を表す */
type RepeatRuleType =
  | "daily"               // 「日」: 毎日（N日おき）
  | "weekly"              // 「週」: 毎週（曜日指定、N週おき）
  | "monthlyByMonthDay"   // 「月日付」: 毎月の特定日（例: 毎月1日, 15日）
  | "monthlyByNthWeekday" // 「月週曜日」: 毎月の第N週の特定曜日（例: 第2月曜）
  | "single"              // 「単発」: 繰り返しなしの単発予定
  | "unknown";            // 未入力または上記いずれにも一致しない不正な値

/** 「繰り返し単位」セルをパースした結果 */
interface RepeatRule {
  /** 内部判定用の種別 */
  type: RepeatRuleType;
  /** セルの生テキスト（"日"|"週"|"月日付"|"月週曜日"|"単発"、または不正な入力ならその原文） */
  label: string;
}

/** スプレッドシートの時刻値（Dateオブジェクト/"HH:mm[:ss]"文字列/シリアル値）をパースした結果 */
interface ParsedTime {
  /** 時（0-23。24時以降の入力は extraDays に繰り上げ済みなので常に0-23） */
  hours: number;
  /** 分（0-59） */
  minutes: number;
  /** 秒（0-59） */
  seconds: number;
  /** 24時を超える入力（例: "25:00"）で繰り上がった日数。通常は0 */
  extraDays: number;
}

/** 予定表シート1行分をパースした結果（列の意味は calendar_sheet.ts の COL_* 定数を参照） */
interface ParsedCalendarRow {
  /** イベント名（イベントシートの「イベント名」列と紐づくキー） */
  eventTitle: string;
  /** 開始日セルの生テキスト（バリデーションエラー文言の表示用） */
  startDateText: string;
  /** 終了日セルの生テキスト */
  endDateText: string;
  /** 繰り返し値（interval）セルの生テキスト */
  repeatIntervalText: string;
  /** 週番号セルの生テキスト（「月週曜日」で使用。例: "1, 3"） */
  repeatWeekNumbersText: string;
  /** 開始時刻セルの生テキスト */
  startTimeText: string;
  /** 終了時刻セルの生テキスト */
  endTimeText: string;
  /** パース済みの開始日。パース不可（未入力・不正）なら null */
  startsOn: Date | null;
  /** パース済みの終了日。単発予定や未入力の場合は null になり得る */
  endsOn: Date | null;
  /** 繰り返し間隔（1〜10の整数、例: 2週おきなら2）。単発予定や未入力・不正なら null */
  repeatInterval: number | null;
  /** 繰り返し単位セルの生テキスト（"日"|"週"|"月日付"|"月週曜日"|"単発"等） */
  repeatUnitText: string;
  /** 繰り返し単位のパース結果 */
  repeatRule: RepeatRule;
  /** 「月週曜日」で使う週番号（1〜5）のパース結果 */
  repeatWeekNumbers: IntegerListResult;
  /** 曜日セルの生テキスト（例: "月, 水, 金"） */
  repeatWeekdayText: string;
  /** 「週」「月週曜日」で使う曜日コードのパース結果 */
  repeatWeekdayCodes: WeekdayCodesResult;
  /** 「月日付」で使う日付（1〜31）セルの生テキスト */
  repeatMonthDaysText: string;
  /** 「月日付」で使う日付（1〜31）のパース結果 */
  repeatMonthDays: IntegerListResult;
  /** パース済みの開始時刻。未入力・不正なら null */
  startsAtTime: ParsedTime | null;
  /** パース済みの終了時刻。未入力・不正なら null */
  endsAtTime: ParsedTime | null;
  /** 備考セルの生テキスト（任意項目、バリデーション対象外） */
  commentText: string;
  /** 同期済みのGoogleカレンダーイベントID（未同期・新規行なら空文字） */
  calendarEventId: string;
  /** 削除フラグセルの生テキスト。"削除" ならこの行のイベントを削除対象として扱う */
  deleteFlag: string;
}

/** 予定表のバリデーション背景色配列と、それに対応するデータ範囲 */
interface CalendarValidationBackgroundContext {
  /** 各行×各列の背景色（エラー行は bgError 色、それ以外は null=クリア） */
  backgrounds: (string | null)[][];
  /** 背景色を書き戻す対象のデータ範囲（2行目からMAX_ROWS行分×全列） */
  dataRange: GoogleAppsScript.Spreadsheet.Range;
}

/** イベントシートの列定義（1行目:項目名 / 2行目:型） */
interface EventColumn {
  /** 項目名（1行目のヘッダーセル。例: "開催日", "時間", "URL" など） */
  key: string;
  /** 項目の型（2行目の型定義セル）。"text"（既定値・未指定時）の他、
   *  "xId"（Xアカウント名。表示時に先頭へ"@"を付与）、
   *  "xName"（Xの表示名。xIdとペア必須）、
   *  "linkText"（リンク文言。linkUrlとペア必須）、
   *  "linkUrl"（リンクURL。linkTextとペア必須）などを想定 */
  type: string;
  /** シート上の0始まり列インデックス */
  columnIndex: number;
}

/** イベント名 → イベントシート行データ（列の並びそのまま） のマップ */
type EventMap = Record<string, CellValue[]>;

/** イベントシートを読み込んだ結果 */
interface EventMasterContext {
  /** イベントシートの列定義一覧 */
  eventColumns: EventColumn[];
  /** イベント名をキーとした行データのマップ */
  eventMap: EventMap;
}

/** カレンダー同期処理全体で共有するコンテキスト */
interface CalendarSyncContext {
  /** 予定表シートオブジェクト */
  sheet: GoogleAppsScript.Spreadsheet.Sheet;
  /** 予定表の全行をパースした結果 */
  parsedRows: ParsedCalendarRow[];
  /** バリデーション背景色を書き戻す対象のデータ範囲 */
  dataRange: GoogleAppsScript.Spreadsheet.Range;
  /** バリデーション結果に応じた背景色配列 */
  backgrounds: (string | null)[][];
  /** 1行でもバリデーションエラーがあれば true */
  hasValidationError: boolean;
  /** 同期先のGoogleカレンダーID */
  calendarId: string;
  /** イベントシートの列定義（説明文組み立て時に後から設定されるため任意） */
  eventColumns?: EventColumn[];
  /** イベントシートの行データマップ（説明文組み立て時に後から設定されるため任意） */
  eventMap?: EventMap;
}

/** buildCalendarEventResource_ の戻り値 */
interface CalendarEventBuildResult {
  /** Calendar 高度なサービスへ insert/update する予定リソース */
  event: GoogleAppsScript.Calendar.Schema.Event;
  /** 組み立てたRRULE文字列（繰り返しなしの単発予定の場合は空文字） */
  rrule: string;
}

/** buildRecurrenceInfo_ の戻り値 */
interface RecurrenceInfo {
  /** 組み立てたRRULE文字列（"RRULE:FREQ=..."形式） */
  rrule: string;
  /** RRULEの起点として実際に使う開始日（繰り返しパターンに応じて調整済み） */
  effectiveStartDateObj: Date;
}

/** イベントシートのURL/Xペア列の定義コンテキスト（隣接する2列を1組として扱う） */
interface PairColumnContext {
  /** ペアとなる列の項目名（key） */
  key: string;
  /** ペアの左側（先に出現する）列定義 */
  leftColumn: EventColumn;
  /** ペアの右側（後に出現する）列定義 */
  rightColumn: EventColumn;
}

/** 「開催日」「時間」等の基本項目以外の、イベント個別の属性1件 */
interface EventAttribute {
  /** 項目名（EventColumn.key） */
  key: string;
  /** 項目の型（EventColumn.type） */
  type: string;
  /** 表示用に整形済みの値（空欄の場合はこのエントリ自体が生成されない） */
  value: string;
}

/** 「開催日」「時間」等の基本項目とその他属性を分けたイベント表示情報 */
interface EventDisplay {
  /** 開催日の表示用テキスト */
  dateText: string;
  /** 時間の表示用テキスト（"HH:mm"形式） */
  timeText: string;
  /** プラットフォーム（区切り文字で分割済みの配列。。Group / Group+ / Group Public / Friends+ / Friends */
  platform: string[];
  /** インスタンス情報の表示用テキスト。Group / Group+ / Group Public / Friends+ / Friends */
  instance: string;
  /** 上記以外の個別属性一覧 */
  attributes: EventAttribute[];
}

/** イベントマスタ辞書の1エントリ（イベント名を含む） */
interface EventMasterEntry extends EventDisplay {
  /** イベント名（イベントシートの1列目） */
  title: string;
}

/** 直近予定（upcoming）1件。Googleカレンダーから取得した実際の予定インスタンス */
interface UpcomingEntry {
  /** イベント名（Googleカレンダー予定のタイトル） */
  title: string;
  /** 開始日時（ISO 8601文字列） */
  startsAt: string;
  /** 終了日時（ISO 8601文字列） */
  endsAt: string;
}

/** 繰り返し予定（recurrence）1件。予定表シートの繰り返しルールをそのまま表現したもの（実インスタンスではない） */
interface RecurrenceEntry {
  /** イベント名 */
  title: string;
  /** 繰り返し開始日時（初回発生日時、ISO 8601文字列） */
  startsAt: string;
  /** 繰り返し終了日時（単発予定の場合は startsAt と同日、終了設定が無い場合は2099年末を仮設定、ISO 8601文字列） */
  endsAt: string;
  /** 繰り返し間隔（例: 週次で2なら2週おき）。単発予定の場合は1固定 */
  repeatInterval: number | null;
  /** 繰り返し種別 */
  repeatRuleType: RepeatRuleType;
  /** 「月週曜日」で使う週番号（1〜5）の一覧。対象外の種別では空配列 */
  repeatWeekNumbers: number[];
  /** 「週」「月週曜日」で使う曜日コード（"SU"|"MO"|...）の一覧。対象外の種別では空配列 */
  repeatWeekdayCodes: string[];
  /** 「月日付」で使う日付（1〜31）の一覧。対象外の種別では空配列 */
  repeatMonthDays: number[];
  /** 開始時刻（"HH:mm"形式） */
  startsAtTime: string;
  /** 終了時刻（"HH:mm"形式） */
  endsAtTime: string;
  /** 対応するGoogleカレンダーイベントID */
  calendarEventId: string;
}

/** U#（Udon Sharp）向けに整形した繰り返し予定バケット。曜日別・パターン別に事前分類・ソート済み */
interface RecurrenceUdonBuckets {
  /** 毎週月曜（月次第N週曜日も含む）の予定。開始時刻昇順にソート済み */
  MO: RecurrenceEntry[];
  /** 毎週火曜の予定 */
  TU: RecurrenceEntry[];
  /** 毎週水曜の予定 */
  WE: RecurrenceEntry[];
  /** 毎週木曜の予定 */
  TH: RecurrenceEntry[];
  /** 毎週金曜の予定 */
  FR: RecurrenceEntry[];
  /** 毎週土曜の予定 */
  SA: RecurrenceEntry[];
  /** 毎週日曜の予定 */
  SU: RecurrenceEntry[];
  /** 毎日繰り返しの予定（曜日指定が空の週次/月次予定もここに含まれる） */
  daily: RecurrenceEntry[];
  /** 毎月特定日（monthlyByMonthDay）の予定。日付昇順にソート済み */
  monthlyByMonthDay: RecurrenceEntry[];
  /** 単発（繰り返しなし）の予定。開始日時昇順にソート済み */
  single: RecurrenceEntry[];
}

/** GitHubに公開する統合JSONのデータ構造 */
interface PublishedData {
  /** メタ情報 */
  meta: {
    /** JSON生成日時（ISO 8601文字列） */
    generatedAt: string;
    /** upcoming（直近予定）として何日先まで含めたか */
    upcomingDaysAhead: number;
  };
  /** イベント名をキーとしたイベントマスタ辞書 */
  events: Record<string, EventMasterEntry>;
  /** 繰り返し予定ルールの一覧（予定表シートの各行に対応） */
  recurrence: RecurrenceEntry[];
  /** 直近予定（Googleカレンダーから取得した実インスタンス）の一覧 */
  upcoming: UpcomingEntry[];
  /** recurrence を曜日別・パターン別に再分類したもの（U#向け） */
  recurrence_udon: RecurrenceUdonBuckets;
}

