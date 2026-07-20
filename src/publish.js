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
  const recurrenceEntries = buildRecurrenceEntries_(master);

  const data = {
    meta: {
      generatedAt: new Date().toISOString(),
      upcomingDaysAhead: getConfig_().upcomingDaysAhead
    },
    events: buildEventMasterDictionary_(master),
    recurrence: recurrenceEntries,
    upcoming: buildUpcomingEntries_(events, master),
    recurrence_udon: buildRecurrenceUdonEntries_(recurrenceEntries)
  };

  return JSON.stringify(data, null, 2);
}

/** 補助関数: U#で扱いやすい繰り返し予定（recurrence_udon）を組み立てる */
function buildRecurrenceUdonEntries_(recurrenceEntries) {
  const buckets = {
    MO: [],
    TU: [],
    WE: [],
    TH: [],
    FR: [],
    SA: [],
    SU: [],
    daily: [],
    monthlyByMonthDay: [],
    single: []
  };

  recurrenceEntries.forEach(function (entry) {
    const ruleType = entry.repeatRuleType;

    if (ruleType === "weekly" || ruleType === "monthlyByNthWeekday") {
      const weekdayCodes = Array.isArray(entry.repeatWeekdayCodes)
        ? entry.repeatWeekdayCodes
        : [];

      if (!weekdayCodes.length) {
        buckets.daily.push(entry);
        return;
      }

      weekdayCodes.forEach(function (code) {
        if (buckets[code]) {
          buckets[code].push(entry);
        }
      });
      return;
    }

    if (ruleType === "daily") {
      buckets.daily.push(entry);
      return;
    }

    if (ruleType === "monthlyByMonthDay") {
      buckets.monthlyByMonthDay.push(entry);
      return;
    }

    if (ruleType === "single") {
      buckets.single.push(entry);
      return;
    }

    buckets.daily.push(entry);
  });

  sortRecurrenceBucketByWeekday_(buckets.MO);
  sortRecurrenceBucketByWeekday_(buckets.TU);
  sortRecurrenceBucketByWeekday_(buckets.WE);
  sortRecurrenceBucketByWeekday_(buckets.TH);
  sortRecurrenceBucketByWeekday_(buckets.FR);
  sortRecurrenceBucketByWeekday_(buckets.SA);
  sortRecurrenceBucketByWeekday_(buckets.SU);
  sortRecurrenceBucketDaily_(buckets.daily);
  sortRecurrenceBucketMonthlyByMonthDay_(buckets.monthlyByMonthDay);
  sortRecurrenceBucketSingle_(buckets.single);

  return buckets;
}

/** 補助関数: "HH:mm[:ss]" 形式の時刻文字列を秒に変換する */
function parseTimeTextToSeconds_(timeText) {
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
function compareTitle_(a, b) {
  if (a.title < b.title) {
    return -1;
  }
  if (a.title > b.title) {
    return 1;
  }
  return 0;
}

/** 補助関数: 数値配列を昇順・重複排除で正規化する */
function normalizeNumberArray_(values) {
  if (!Array.isArray(values) || !values.length) {
    return [];
  }

  const normalized = values
    .map(function (v) { return parseInt(v, 10); })
    .filter(function (v) { return !isNaN(v); })
    .sort(function (a, b) { return a - b; });

  const unique = [];
  normalized.forEach(function (v) {
    if (!unique.length || unique[unique.length - 1] !== v) {
      unique.push(v);
    }
  });
  return unique;
}

/** 補助関数: 数値配列を辞書順で比較する（prefixは短い方が先） */
function compareNumberArrayLexicographically_(aValues, bValues) {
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

/** 補助関数: weekday系（weekly / monthlyByNthWeekday）を時刻→週番号でソートする */
function sortRecurrenceBucketByWeekday_(items) {
  items.sort(function (a, b) {
    const aTime = parseTimeTextToSeconds_(a.startsAtTime);
    const bTime = parseTimeTextToSeconds_(b.startsAtTime);
    if (aTime < bTime) {
      return -1;
    }
    if (aTime > bTime) {
      return 1;
    }

    const weekNumbersResult = compareNumberArrayLexicographically_(
      a.repeatWeekNumbers,
      b.repeatWeekNumbers
    );
    if (weekNumbersResult !== 0) {
      return weekNumbersResult;
    }

    const titleResult = compareTitle_(a, b);
    if (titleResult !== 0) {
      return titleResult;
    }

    if (a.startsAt < b.startsAt) {
      return -1;
    }
    if (a.startsAt > b.startsAt) {
      return 1;
    }
    return 0;
  });
}

/** 補助関数: daily を時刻でソートする */
function sortRecurrenceBucketDaily_(items) {
  items.sort(function (a, b) {
    const aTime = parseTimeTextToSeconds_(a.startsAtTime);
    const bTime = parseTimeTextToSeconds_(b.startsAtTime);
    if (aTime < bTime) {
      return -1;
    }
    if (aTime > bTime) {
      return 1;
    }

    const titleResult = compareTitle_(a, b);
    if (titleResult !== 0) {
      return titleResult;
    }

    if (a.startsAt < b.startsAt) {
      return -1;
    }
    if (a.startsAt > b.startsAt) {
      return 1;
    }
    return 0;
  });
}

/** 補助関数: monthlyByMonthDay を日付→時刻でソートする */
function sortRecurrenceBucketMonthlyByMonthDay_(items) {
  items.sort(function (a, b) {
    const aMonthDay = Array.isArray(a.repeatMonthDays) && a.repeatMonthDays.length
      ? Math.min.apply(null, a.repeatMonthDays)
      : Number.POSITIVE_INFINITY;
    const bMonthDay = Array.isArray(b.repeatMonthDays) && b.repeatMonthDays.length
      ? Math.min.apply(null, b.repeatMonthDays)
      : Number.POSITIVE_INFINITY;
    if (aMonthDay < bMonthDay) {
      return -1;
    }
    if (aMonthDay > bMonthDay) {
      return 1;
    }

    const aTime = parseTimeTextToSeconds_(a.startsAtTime);
    const bTime = parseTimeTextToSeconds_(b.startsAtTime);
    if (aTime < bTime) {
      return -1;
    }
    if (aTime > bTime) {
      return 1;
    }

    const titleResult = compareTitle_(a, b);
    if (titleResult !== 0) {
      return titleResult;
    }

    if (a.startsAt < b.startsAt) {
      return -1;
    }
    if (a.startsAt > b.startsAt) {
      return 1;
    }
    return 0;
  });
}

/** 補助関数: single を日付時刻でソートする */
function sortRecurrenceBucketSingle_(items) {
  items.sort(function (a, b) {
    if (a.startsAt < b.startsAt) {
      return -1;
    }
    if (a.startsAt > b.startsAt) {
      return 1;
    }

    const titleResult = compareTitle_(a, b);
    if (titleResult !== 0) {
      return titleResult;
    }
    return 0;
  });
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
