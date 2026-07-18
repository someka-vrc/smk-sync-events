/** エントリーポイント：Googleカレンダーへの同期 */
function syncEventsToCalendar() {
  const timeZone = "Asia/Tokyo";

  log("Googleカレンダーへの反映を開始します。");
  flushLogToSheet();

  /** @type SpreadsheetApp.Range | null */
  let dataRange = null;
  let backgrounds = null;
  try {
    const config = getConfig_();
    const syncContext = loadCalendarSyncContext_(config);
    dataRange = syncContext.dataRange;
    backgrounds = syncContext.backgrounds;

    if (syncContext.hasValidationError) {
      throwInputValidationError_();
    }

    const eventMaster = loadEventMasterContext_();
    syncContext.eventColumns = eventMaster.eventColumns;
    syncContext.eventMap = eventMaster.eventMap;

    const eventIds = syncScheduleRows_(syncContext.parsedRows, syncContext, timeZone);
    saveEventIdsToSheet_(syncContext.sheet, eventIds);
    log("処理完了");
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
    if (dataRange && backgrounds) {
      dataRange.setBackgrounds(backgrounds);
    }
  }
}

/** エントリーポイント：対象カレンダーのすべての予定を削除する */
function clearAllCalendarEvents() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert("カレンダーからすべての予定が削除されます。続行しますか？", ui.ButtonSet.OK_CANCEL);
  if (response !== ui.Button.OK) {
    return;
  }

  const config = getConfig_();

  log("全件削除を開始します。");
  flushLogToSheet();
  try {
    let pageToken;
    let deletedCount = 0;
    do {
      const listResponse = Calendar.Events.list(config.calendarId, {
        maxResults: 250,
        pageToken: pageToken,
        singleEvents: false,
        showDeleted: false
      });
      const items = listResponse.items || [];
      items.forEach(function (event) {
        try {
          Calendar.Events.remove(config.calendarId, event.id);
          deletedCount++;
        } catch (e) {
          log("削除に失敗しました: " + (event.id || "(unknown)") + " - " + e);
        }
        if (deletedCount % 5 === 0) {
          log(deletedCount + " 件完了");
        }
      });
      pageToken = listResponse.nextPageToken;
    } while (pageToken);

    log("削除完了: " + deletedCount + " 件の予定を削除しました。");
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}

/** エントリーポイント：直近スケジュールをGitHubリポジトリに書き込む */
function updateJsonAndPublish() {
  log("処理を開始します。");
  flushLogToSheet();
  try {
    const config = getConfig_();
    validatePublishInputs_();

    const events = fetchUpcomingEvents_(config.calendarId, config.upcomingDaysAhead);
    const upcomingJson = buildUpcomingJson_(events);
    const recurringJson = buildRecurringJson_();

    publishToGitHub_(upcomingJson, config, config.upcomingPath);
    publishToGitHub_(recurringJson, config, config.recurringPath);

    log(events.length + " 件の直近イベントをGitHubにアップロードしました。");
    log("https://raw.githubusercontent.com/" + config.githubOwner + "/" + config.githubRepo + "/" + config.githubBranch + "/" + config.upcomingPath);
    log("https://raw.githubusercontent.com/" + config.githubOwner + "/" + config.githubRepo + "/" + config.githubBranch + "/" + config.recurringPath);
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}

/** エントリーポイント：トリガー設定（初回に一度だけ手動実行する） */
function setupTrigger() {
  log("トリガーを設定します。");
  flushLogToSheet();
  try {
    const config = getConfig_();
    removeUploadTriggers_();
    ScriptApp.newTrigger(UPDATE_JSON_TRIGGER_HANDLER)
      .timeBased()
      .everyMinutes(config.uploadIntervalMin)
      .create();
    log("トリガーを設定しました。");
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}

/** エントリーポイント：トリガー削除 */
function removeTrigger() {
  log("トリガーを解除します。");
  flushLogToSheet();
  try {
    const removedCount = removeUploadTriggers_();
    log("トリガーを解除しました。（" + removedCount + "件）");
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}
