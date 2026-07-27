const UPDATE_JSON_TRIGGER_HANDLER = "updateJsonAndPublish";

/** 補助関数: 公開処理前にイベント/予定表シートを検証する */
function validatePublishInputs_(): void {
  loadEventMasterContext_();

  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) {
    throw new Error("スプレッドシートが見つかりません。");
  }

  const calendarSheet = book.getSheetByName(CALENDAR_SHEET_NAME);
  if (!calendarSheet) {
    throw new Error("予定表シートが見つかりません。");
  }

  const lastRow = calendarSheet.getLastRow();
  const rows: CellValue[][] = lastRow > 1
    ? calendarSheet.getRange(2, 1, lastRow - 1, COLS_SIZE).getValues()
    : [];
  const backgroundContext = resetCalendarValidationBackgrounds_(calendarSheet);
  const parsedRows = parseCalendarRows_(rows);
  const hasValidationError = validateParsedCalendarRows_(parsedRows, backgroundContext.backgrounds, "#ffcfc9");
  backgroundContext.dataRange.setBackgrounds(backgroundContext.backgrounds);
  if (hasValidationError) {
    throwInputValidationError_();
  }
}

/** 補助関数: 統合JSON文字列を組み立てる */
function buildPublished_(events: GoogleAppsScript.Calendar.CalendarEvent[]): PublishedData {
  const master = loadEventMasterContext_();
  const recurrenceEntries = buildRecurrenceEntries_(master);

  const data: PublishedData = {
    meta: {
      generatedAt: new Date().toISOString(),
      upcomingDaysAhead: getConfig_().upcomingDaysAhead
    },
    events: buildEventMasterDictionary_(master),
    recurrence: recurrenceEntries,
    upcoming: buildUpcomingEntries_(events, master)
  };

  return data;
}

/** 補助関数: "HH:mm[:ss]" 形式の時刻文字列を秒に変換する */
function parseTimeTextToSeconds_(timeText: string): number {
  if (!timeText || typeof timeText !== "string") {
    return 0;
  }

  const parts = timeText.split(":");
  const hours = parseInt(parts[0], 10) || 0;
  const minutes = parseInt(parts[1], 10) || 0;
  const seconds = parseInt(parts[2], 10) || 0;
  return hours * 3600 + minutes * 60 + seconds;
}

/** 補助関数: 予定タイトルで安定的に比較する */
function compareTitle_(a: RecurrenceEntry, b: RecurrenceEntry): number {
  if (a.title < b.title) {
    return -1;
  }
  if (a.title > b.title) {
    return 1;
  }
  return 0;
}

/** 補助関数: 数値配列を昇順・重複排除で正規化する */
function normalizeNumberArray_(values: number[] | null | undefined): number[] {
  if (!Array.isArray(values) || !values.length) {
    return [];
  }

  const normalized = values
    .map(function (v) { return parseInt(String(v), 10); })
    .filter(function (v) { return !isNaN(v); })
    .sort(function (a, b) { return a - b; });

  const unique: number[] = [];
  normalized.forEach(function (v) {
    if (!unique.length || unique[unique.length - 1] !== v) {
      unique.push(v);
    }
  });
  return unique;
}

/** 補助関数: 数値配列を辞書順で比較する（prefixは短い方が先） */
function compareNumberArrayLexicographically_(aValues: number[], bValues: number[]): number {
  const a = normalizeNumberArray_(aValues);
  const b = normalizeNumberArray_(bValues);
  const len = Math.min(a.length, b.length);

  for (let i = 0; i < len; i++) {
    if (a[i] < b[i]) {
      return -1;
    }
    if (a[i] > b[i]) {
      return 1;
    }
  }

  if (a.length < b.length) {
    return -1;
  }
  if (a.length > b.length) {
    return 1;
  }
  return 0;
}

/** 補助関数: 直近予定（upcoming）の配列を組み立てる。イベントマスタに存在しないものは除外する */
function buildUpcomingEntries_(events: GoogleAppsScript.Calendar.CalendarEvent[], master: EventMasterContext): UpcomingEntry[] {
  return events
    .filter(function (e) {
      return !!master.eventMap[e.getTitle()];
    })
    .map(function (e) {
      return {
        title: e.getTitle(),
        startsAt: e.getStartTime().toISOString(),
        endsAt: e.getEndTime().toISOString()
      };
    });
}

/** 補助関数: 繰り返し予定（recurrence）の配列を組み立てる。イベントマスタに存在しないものは除外する */
function buildRecurrenceEntries_(master: EventMasterContext): RecurrenceEntry[] {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) {
    throw new Error("スプレッドシートが見つかりません。");
  }

  const calendarSheet = book.getSheetByName(CALENDAR_SHEET_NAME);
  if (!calendarSheet) {
    throw new Error("予定表シートが見つかりません。");
  }

  const lastRow = calendarSheet.getLastRow();
  const rows: CellValue[][] = lastRow > 1
    ? calendarSheet.getRange(2, 1, lastRow - 1, COLS_SIZE).getValues()
    : [];

  const minSingleDate = getPreviousMonthStart_();

  return rows
    .map(function (row) { return parseCalendarRow_(row); })
    .filter(function (parsedRow) {
      if (!parsedRow.eventTitle || !master.eventMap[parsedRow.eventTitle]) {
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
    .map(function (parsedRow): RecurrenceEntry {
      const startsOn = parsedRow.startsOn as Date;
      const startsAtTime = parsedRow.startsAtTime as ParsedTime;
      const endsAtTime = parsedRow.endsAtTime as ParsedTime;
      const startDateTime = combineDateAndTime_(startsOn, startsAtTime);
      const endDateBase = parsedRow.repeatRule.type === "single" ? startsOn : (parsedRow.endsOn || new Date(2099, 11, 31));
      const endDateTime = combineDateAndTime_(endDateBase, endsAtTime);

      return {
        title: parsedRow.eventTitle,
        startsAt: startDateTime.toISOString(),
        endsAt: endDateTime.toISOString(),
        repeatInterval: parsedRow.repeatRule.type === "single" ? 1 : parsedRow.repeatInterval,
        repeatRuleType: parsedRow.repeatRule.type,
        repeatWeekNumbers: parsedRow.repeatWeekNumbers.values,
        repeatWeekdayCodes: parsedRow.repeatWeekdayCodes.values,
        repeatMonthDays: parsedRow.repeatMonthDays.values,
        startsAtTime: formatTimeText_(startsAtTime),
        endsAtTime: formatTimeText_(endsAtTime),
        calendarEventId: parsedRow.calendarEventId
      };
    });
}


/** 補助関数: 指定カレンダーから「今〜N日後」の予定を取得する */
function fetchUpcomingEvents_(calendarId: string, daysAhead: number): GoogleAppsScript.Calendar.CalendarEvent[] {
  const calendar = CalendarApp.getCalendarById(calendarId);
  if (!calendar) {
    throw new Error("カレンダーが見つかりません。スクリプトプロパティを設定してください: " + calendarId);
  }

  const now = new Date();
  const until = new Date(now.getTime() + daysAhead * 24 * 60 * 60 * 1000);

  return calendar.getEvents(now, until);
}

/** 補助関数: GitHubのContents APIを使ってファイルを作成/更新する */
function publishToGitHub_(content: string, config: AppConfig, path: string): void {
  const apiUrl = "https://api.github.com/repos/" + config.githubOwner + "/" + config.githubRepo + "/contents/" + path;
  const headers = {
    Authorization: "Bearer " + config.githubToken,
    Accept: "application/vnd.github+json"
  };

  let sha: string | null = null;
  const getRes = UrlFetchApp.fetch(
    apiUrl + "?ref=" + encodeURIComponent(config.githubBranch),
    { headers: headers, muteHttpExceptions: true }
  );
  if (getRes.getResponseCode() === 200) {
    sha = JSON.parse(getRes.getContentText()).sha;
  } else if (getRes.getResponseCode() !== 404) {
    throw new Error("既存ファイルの取得に失敗しました。: " + getRes.getResponseCode() + " " + getRes.getContentText());
  }

  const payload: { message: string; content: string; branch: string; sha?: string } = {
    message: "chore: update " + path + " (" + new Date().toISOString() + ")",
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8),
    branch: config.githubBranch
  };
  if (sha) {
    payload.sha = sha;
  }

  const putRes = UrlFetchApp.fetch(apiUrl, {
    method: "put",
    contentType: "application/json",
    headers: headers,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = putRes.getResponseCode();
  if (code !== 200 && code !== 201) {
    throw new Error("GitHubへのプッシュに失敗しました: " + code + " " + putRes.getContentText());
  }
}

/** 補助関数: アップロード用トリガーを削除し、削除件数を返す */
function removeUploadTriggers_(): number {
  let removedCount = 0;
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === UPDATE_JSON_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  return removedCount;
}

