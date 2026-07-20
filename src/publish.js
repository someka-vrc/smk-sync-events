const UPDATE_JSON_TRIGGER_HANDLER = "updateJsonAndPublish";

/** 補助関数: 公開処理前にイベント/予定表シートを検証する */
function validatePublishInputs_() {
  loadEventMasterContext_();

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
  const backgroundContext = resetCalendarValidationBackgrounds_(calendarSheet);
  const parsedRows = parseCalendarRows_(rows);
  const hasValidationError = validateParsedCalendarRows_(parsedRows, backgroundContext.backgrounds, "#ffcfc9");
  backgroundContext.dataRange.setBackgrounds(backgroundContext.backgrounds);
  if (hasValidationError) {
    throwInputValidationError_();
  }
}

/** 補助関数: 統合JSON文字列を組み立てる */
function buildPublishedJson_(events) {
  const master = loadEventMasterContext_();

  const data = {
    meta: {
      generatedAt: new Date().toISOString(),
      upcomingDaysAhead: getConfig_().upcomingDaysAhead
    },
    events: buildEventMasterList_(master),
    recurrence: buildRecurrenceEntries_(master),
    upcoming: buildUpcomingEntries_(events, master)
  };

  return JSON.stringify(data, null, 2);
}

/** 補助関数: 直近予定（upcoming）の配列を組み立てる。イベントマスタに存在しないものは除外する */
function buildUpcomingEntries_(events, master) {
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
function buildRecurrenceEntries_(master) {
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
    .map(function (parsedRow) {
      const startDateTime = combineDateAndTime_(parsedRow.startsOn, parsedRow.startsAtTime);
      const endDateBase = parsedRow.repeatRule.type === "single" ? parsedRow.startsOn : (parsedRow.endsOn || new Date(2099, 11, 31));
      const endDateTime = combineDateAndTime_(endDateBase, parsedRow.endsAtTime);

      return {
        title: parsedRow.eventTitle,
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
      };
    });
}


/** 補助関数: 指定カレンダーから「今〜N日後」の予定を取得する */
function fetchUpcomingEvents_(calendarId, daysAhead) {
  const calendar = CalendarApp.getCalendarById(calendarId);
  if (!calendar) {
    throw new Error("カレンダーが見つかりません。スクリプトプロパティを設定してください: " + calendarId);
  }

  const now = new Date();
  const until = new Date(now.getTime() + daysAhead * 24 * 60 * 60 * 1000);

  return calendar.getEvents(now, until);
}

/** 補助関数: GitHubのContents APIを使ってファイルを作成/更新する */
function publishToGitHub_(content, config, path) {
  const apiUrl = "https://api.github.com/repos/" + config.githubOwner + "/" + config.githubRepo + "/contents/" + path;
  const headers = {
    Authorization: "Bearer " + config.githubToken,
    Accept: "application/vnd.github+json"
  };

  let sha = null;
  const getRes = UrlFetchApp.fetch(
    apiUrl + "?ref=" + encodeURIComponent(config.githubBranch),
    { headers: headers, muteHttpExceptions: true }
  );
  if (getRes.getResponseCode() === 200) {
    sha = JSON.parse(getRes.getContentText()).sha;
  } else if (getRes.getResponseCode() !== 404) {
    throw new Error("既存ファイルの取得に失敗しました。: " + getRes.getResponseCode() + " " + getRes.getContentText());
  }

  const payload = {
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
