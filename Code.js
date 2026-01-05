/**
 * 汎用カレンダー同期システム (Dynamic Header Ver.)
 *
 * 【シート構造の要件】
 * 1行目: システム定義ヘッダー (キーワードを入力)
 * 2行目: 人間用の表示ヘッダー
 * 3行目以降: データ
 *
 * 【1行目で使用可能なキーワード (大文字小文字区別なし)】
 * - Title       : [必須] イベントタイトル
 * - Date        : [必須] 終日イベントの日付 (StartDate/EndDateがない場合に使用)
 * - StartDate   : [任意] 開始日時 (指定がある場合はこちらを優先)
 * - EndDate     : [任意] 終了日時
 * - Description : [任意] 詳細 (複数列指定可。2行目のヘッダー名と値をセットで記述します)
 * - Location    : [任意] 場所
 * - Attendees   : [任意] ゲスト (メールアドレス。カンマ区切りで複数可)
 * - Attachments : [任意] 添付ファイル (URLを含むセル)
 * - Sync        : [任意] 同期フラグ (TRUEまたはチェックボックスがONの行のみ同期)
 * - EventId     : [必須] イベントID書き戻し用
 * - EventLink   : [任意] イベントリンク書き戻し用
 *
 * 【必須設定】
 * エディタ左側の「サービス +」から「Google Calendar API (識別子: Calendar)」を追加してください。
 */

// =================================================================
// ⚙️ 設定エリア (CONFIG)
// =================================================================

const DEFAULT_CALENDAR_ID = PropertiesService.getScriptProperties().getProperty("CALENDAR_ID");

const SHEET_CONFIGS = [
  {
    sheetName: 'キャンペーン',
    calendarId: DEFAULT_CALENDAR_ID
  },
  // {
  //   sheetName: '月次タスク',
  //   calendarId: DEFAULT_CALENDAR_ID
  // }
];

// =================================================================
// 🚀 実行関数
// =================================================================

function syncAllSheets() {
  checkAdvancedService();
  
  let totalCreated = 0;
  let totalUpdated = 0;

  SHEET_CONFIGS.forEach(config => {
    try {
      const result = processSheetSync(config);
      totalCreated += result.created;
      totalUpdated += result.updated;
    } catch (e) {
      console.error(`シート「${config.sheetName}」の処理中にエラーが発生しました: ${e.message}`);
    }
  });

  const msg = (totalCreated || totalUpdated)
    ? `全同期完了\n新規: ${totalCreated}件, 更新: ${totalUpdated}件`
    : "変更対象はありませんでした。";
  
  // トリガー実行時はmsgBoxを出さない
  if (typeof Browser !== 'undefined' && Browser.msgBox) {
    Browser.msgBox(msg);
  } else {
    console.log(msg);
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('⚡ ポイ活管理')
    .addItem('全シート カレンダー同期', 'syncAllSheets')
    .addToUi();
}

// =================================================================
// 🧠 コアロジック
// =================================================================

function processSheetSync(config) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.sheetName);
  if (!sheet) {
    console.warn(`シート「${config.sheetName}」が見つかりません。`);
    return { created: 0, updated: 0 };
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  // データは3行目から開始 (1=SysHeader, 2=HumanHeader)
  if (lastRow < 3) return { created: 0, updated: 0 };

  // カレンダー取得
  let calendarApp;
  try {
    calendarApp = CalendarApp.getCalendarById(config.calendarId);
    if (!calendarApp) throw new Error(`Calendar not found: ${config.calendarId}`);
  } catch (e) {
    console.error(e.message);
    return { created: 0, updated: 0 };
  }

  // 1. ヘッダー情報の解析 (1行目と2行目)
  const sysHeaderValues = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const humanHeaderValues = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  
  const map = parseHeaderMapping(sysHeaderValues);
  validateMapping(map, config.sheetName);

  // 2. データ取得 (3行目以降)
  const dataRange = sheet.getRange(3, 1, lastRow - 2, lastCol);
  const rawValues = dataRange.getValues();
  const displayValues = dataRange.getDisplayValues(); // Description生成用
  const richValues = dataRange.getRichTextValues();   // リンク取得用

  // 書き戻し用配列の準備
  const outputIds = rawValues.map(row => [row[map.eventId]]);
  const outputLinks = map.eventLink !== null ? rawValues.map(row => [row[map.eventLink]]) : [];

  // ★ 添付ファイルスキャン対象のカラムを統合 (Attachments + Title + Description)
  const attachmentTargetCols = new Set([
    ...map.attachments, 
    map.title,
    ...map.description
  ].filter(idx => idx !== null && idx !== undefined)); // null除去

  let createdCount = 0;
  let updatedCount = 0;
  let hasChanges = false;

  for (let i = 0; i < rawValues.length; i++) {
    const rowRaw = rawValues[i];
    
    // --- 必須チェック ---
    const title = rowRaw[map.title];
    const currentId = rowRaw[map.eventId];
    
    if (!title) continue;

    // --- Syncフラグ ---
    if (map.sync !== null) {
      const syncVal = rowRaw[map.sync];
      if (syncVal !== true && String(syncVal).toUpperCase() !== 'TRUE') continue;
    }

    // --- 日時決定 ---
    const startDateVal = map.startDate !== null ? rowRaw[map.startDate] : null;
    const endDateVal = map.endDate !== null ? rowRaw[map.endDate] : null;
    const dateVal = map.date !== null ? rowRaw[map.date] : null;

    let useTimeEvent = false;
    let eventStart = null;
    let eventEnd = null;

    if (isValidDate(startDateVal) && isValidDate(endDateVal)) {
      useTimeEvent = true;
      eventStart = new Date(startDateVal);
      eventEnd = new Date(endDateVal);
    } else if (isValidDate(dateVal)) {
      useTimeEvent = false;
      eventStart = new Date(dateVal);
    } else {
      continue; // 日付なしスキップ
    }

    try {
      // --- Description ---
      const description = buildDescription(displayValues[i], humanHeaderValues, map.description, config.sheetName);
      
      const location = map.location !== null ? String(rowRaw[map.location]) : "";
      const guests = map.attendees !== null ? String(rowRaw[map.attendees]) : "";

      let event = null;
      let isNew = false;
      let eventIdToSave = currentId;

      if (currentId) {
        try { event = calendarApp.getEventById(currentId); } catch(e) {}
      }

      // --- イベント作成/更新 ---
      if (event) {
        event.setTitle(title);
        event.setDescription(description);
        event.setLocation(location);
        
        if (useTimeEvent) {
          event.setTime(eventStart, eventEnd);
        } else {
          event.setAllDayDate(eventStart);
        }

        if (guests) {
          guests.split(',').forEach(email => {
            const e = email.trim();
            if (e) event.addGuest(e);
          });
        }
        updatedCount++;
      } else {
        const options = { description: description, location: location, guests: guests };
        if (useTimeEvent) {
          event = calendarApp.createEvent(title, eventStart, eventEnd, options);
        } else {
          event = calendarApp.createAllDayEvent(title, eventStart, options);
        }
        event.resetRemindersToDefault();
        eventIdToSave = event.getId();
        createdCount++;
        isNew = true;
      }

      // --- Attachments (強化版) ---
      // Title, Description, Attachments 列すべてからリンクを抽出
      const attachments = extractAttachments(rowRaw, richValues[i], Array.from(attachmentTargetCols));
      
      if (attachments.length > 0) {
        updateEventAttachments(config.calendarId, eventIdToSave, attachments);
      }

      // --- ID保存 ---
      if (isNew || eventIdToSave !== currentId) {
        outputIds[i][0] = eventIdToSave;
        
        if (map.eventLink !== null) {
          const apiEventId = eventIdToSave.replace('@google.com', '');
          try {
            const apiEvent = Calendar.Events.get(config.calendarId, apiEventId);
            const richLink = SpreadsheetApp.newRichTextValue()
              .setText("🔗カレンダー")
              .setLinkUrl(apiEvent.htmlLink)
              .build();
            outputLinks[i][0] = richLink;
          } catch (e) { /* ignore */ }
        }
        hasChanges = true;
      }

    } catch (e) {
      console.error(`[${config.sheetName}] Row ${i+3} Error: ${e.message}`);
    }
  }

  if (hasChanges) {
    sheet.getRange(3, map.eventId + 1, rawValues.length, 1).setValues(outputIds);
    if (map.eventLink !== null && outputLinks.length > 0) {
      sheet.getRange(3, map.eventLink + 1, rawValues.length, 1).setRichTextValues(outputLinks);
    }
  }

  console.log(`[${config.sheetName}] Sync Done. New:${createdCount}, Upd:${updatedCount}`);
  return { created: createdCount, updated: updatedCount };
}


// =================================================================
// 🛠 ヘルパー関数群
// =================================================================

function parseHeaderMapping(headerRow) {
  const map = {
    title: null, date: null, startDate: null, endDate: null, sync: null,
    eventId: null, eventLink: null, location: null, attendees: null,
    description: [], attachments: []
  };

  headerRow.forEach((cell, index) => {
    if (!cell) return;
    const key = String(cell).trim().toUpperCase();
    switch (key) {
      case 'TITLE': map.title = index; break;
      case 'DATE': map.date = index; break;
      case 'STARTDATE': map.startDate = index; break;
      case 'ENDDATE': map.endDate = index; break;
      case 'SYNC': map.sync = index; break;
      case 'EVENTID': map.eventId = index; break;
      case 'EVENTLINK': map.eventLink = index; break;
      case 'LOCATION': map.location = index; break;
      case 'ATTENDEES': map.attendees = index; break;
      case 'DESCRIPTION': map.description.push(index); break;
      case 'ATTACHMENTS': map.attachments.push(index); break;
    }
  });
  return map;
}

function validateMapping(map, sheetName) {
  if (map.title === null || map.eventId === null) {
    throw new Error(`シート[${sheetName}]: 必須ヘッダー(Title, EventId)が不足しています。`);
  }
}

function isValidDate(d) {
  return d instanceof Date && !isNaN(d.getTime());
}

function buildDescription(displayRow, humanHeaders, colIndexes, sheetName) {
  if (!colIndexes || colIndexes.length === 0) return `(From ${sheetName})`;
  let lines = [];
  colIndexes.forEach(idx => {
    const label = humanHeaders[idx] || `Col${idx + 1}`;
    const value = displayRow[idx];
    if (value && value !== '') lines.push(`【${label}】\n${value}`);
  });
  lines.push(`\n------------------\n(Source: ${sheetName})`);
  return lines.join('\n');
}

/**
 * 強化された添付ファイル抽出関数
 * getRuns() を使用して、セル内の一部分だけのリンクやスマートチップを検出します。
 */
function extractAttachments(rawRow, richRow, colIndexes) {
  const attachments = [];
  const processedUrls = new Set(); // 重複URL防止用

  colIndexes.forEach(idx => {
    if (idx < 0) return;

    const richCell = richRow[idx];
    const rawVal = rawRow[idx];

    // 1. テキスト値がそのままURLになっている場合 (非リンク化されているURL文字列対策)
    if (typeof rawVal === 'string' && rawVal.match(/^https?:\/\//)) {
      if (!processedUrls.has(rawVal)) {
        attachments.push({
          'fileUrl': rawVal,
          'title': '関連リンク',
          'mimeType': 'text/html'
        });
        processedUrls.add(rawVal);
      }
    }

    // 2. RichText解析 (ハイパーリンク、部分リンク、スマートチップ)
    if (richCell) {
      const runs = richCell.getRuns();
      runs.forEach(run => {
        const url = run.getLinkUrl();
        if (url && !processedUrls.has(url)) {
          // スマートチップ等の場合、テキスト自体がタイトルになることが多い
          let linkTitle = run.getText();
          if (!linkTitle || linkTitle === url) {
            linkTitle = '関連リンク';
          }

          attachments.push({
            'fileUrl': url,
            'title': linkTitle,
            'mimeType': 'text/html' // YouTube等もこれでOK
          });
          processedUrls.add(url);
        }
      });
    }
  });

  return attachments;
}

function updateEventAttachments(calendarId, eventId, attachments) {
  const apiEventId = eventId.replace('@google.com', '');
  try {
    Calendar.Events.patch(
      { attachments: attachments },
      calendarId,
      apiEventId,
      { supportsAttachments: true }
    );
  } catch (e) {
    console.warn(`Attachment update failed for ${apiEventId}: ${e.message}`);
  }
}

function checkAdvancedService() {
  try {
    Calendar.Events.list('primary', {maxResults: 1});
  } catch (e) {
    const msg = "【エラー】Google Calendar APIが無効です。\nGASエディタ左側の「サービス +」から「Google Calendar API」を追加してください。";
    if (typeof Browser !== 'undefined') Browser.msgBox(msg);
    throw new Error(msg);
  }
}