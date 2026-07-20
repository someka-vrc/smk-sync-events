/** エントリーポイント：Googleカレンダーへの同期 */
function syncEventsToCalendar(): void {
  const timeZone = "Asia/Tokyo";

  log("Googleカレンダーへの反映を開始します。");
  flushLogToSheet();

  let dataRange: GoogleAppsScript.Spreadsheet.Range | null = null;
  let backgrounds: (string | null)[][] | null = null;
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
function clearAllCalendarEvents(): void {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert("カレンダーからすべての予定が削除されます。続行しますか？", ui.ButtonSet.OK_CANCEL);
  if (response !== ui.Button.OK) {
    return;
  }

  const config = getConfig_();
  const calendarService = getCalendarService_();

  log("全件削除を開始します。");
  flushLogToSheet();
  try {
    let pageToken: string | undefined;
    let deletedCount = 0;
    do {
      const listResponse = calendarService.Events.list(config.calendarId, {
        maxResults: 250,
        pageToken: pageToken,
        singleEvents: false,
        showDeleted: false
      });
      const items = listResponse.items || [];
      items.forEach(function (event) {
        try {
          calendarService.Events.remove(config.calendarId, event.id as string);
          deletedCount++;
        } catch (e) {
          log("削除に失敗しました: " + (event.id || "(unknown)") + " - " + String(e));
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
function updateJsonAndPublish(): void {
  log("処理を開始します。");
  flushLogToSheet();
  try {
    const config = getConfig_();
    validatePublishInputs_();

    const events = fetchUpcomingEvents_(config.calendarId, config.upcomingDaysAhead);
    const publishedJson = JSON.stringify(buildPublished_(events), null, 2);

    publishToGitHub_(publishedJson, config, config.githubJsonPath);

    log(events.length + " 件の直近イベントをGitHubにアップロードしました。");
    log("https://raw.githubusercontent.com/" + config.githubOwner + "/" + config.githubRepo + "/" + config.githubBranch + "/" + config.githubJsonPath);
  } catch (e) {
    log(e);
    log("エラー終了");
    throw e; // スプレッドシートにトースト通知される
  } finally {
    flushLogToSheet();
  }
}

/** エントリーポイント：トリガー設定（初回に一度だけ手動実行する） */
function setupTrigger(): void {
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
function removeTrigger(): void {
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

