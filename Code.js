/**
 * 汎用カレンダー同期システム (Active Sheet Ver.)
 *
 * 【使い方】
 * 1. 同期したいシートを開いた状態で、メニュー「⚡ ポイ活管理」>「アクティブシートを同期」を実行します。
 * 2. 1行目に必須キーワード（Title, EventId）が含まれていない場合、処理は中断されます。
 *
 * 【1行目のキーワード (大文字小文字区別なし)】
 * - Title       : [必須] イベントタイトル
 * - EventId     : [必須] ID保存用 (空列でOK)
 * - Date        : [必須] 日付 (StartDate/EndDateがない場合に使用)
 * - StartDate   : [任意] 開始日時
 * - EndDate     : [任意] 終了日時
 * - Description : [任意] 詳細 (複数列可)
 * - Location    : [任意] 場所
 * - Attendees   : [任意] ゲスト
 * - Attachments : [任意] 添付ファイル
 * - Sync        : [任意] 同期フラグ (TRUEのみ同期)
 * - EventLink   : [任意] リンク書き戻し用
 */

// =================================================================
// ⚙️ 設定エリア (CONFIG)
// =================================================================

// デフォルトのカレンダーID (プロパティまたは'primary')
const DEFAULT_CALENDAR_ID = PropertiesService.getScriptProperties().getProperty("CALENDAR_ID");

// =================================================================
// 🚀 実行関数
// =================================================================

function syncActiveSheet() {
  checkAdvancedService();
  
  const sheet = SpreadsheetApp.getActiveSheet();
  const sheetName = sheet.getName();

  // 1. 同期対象シートかどうかの判定 (ヘッダーチェック)
  try {
    validateSheetHeader(sheet);
  } catch (e) {
    Browser.msgBox(`処理を中断しました:\\n${e.message}`);
    return;
  }

  // 2. 同期実行
  try {
    const result = processSheetSync(sheet, DEFAULT_CALENDAR_ID);
    
    const msg = (result.created || result.updated)
      ? `シート「${sheetName}」の同期完了\n新規: ${result.created}件, 更新: ${result.updated}件`
      : `シート「${sheetName}」に変更対象はありませんでした。`;
    
    Browser.msgBox(msg);

  } catch (e) {
    console.error(e.stack);
    Browser.msgBox(`エラーが発生しました:\\n${e.message}`);
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('⚡ カレンダーと同期')
    .addItem('現在開いているシートを同期', 'syncActiveSheet')
    .addToUi();
}

// =================================================================
// 🧠 コアロジック
// =================================================================

function processSheetSync(sheet, calendarId) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  // データ行がない場合は終了 (1=SysHeader, 2=HumanHeader, 3=Data)
  if (lastRow < 3) return { created: 0, updated: 0 };

  // カレンダー取得
  let calendarApp;
  try {
    calendarApp = CalendarApp.getCalendarById(calendarId);
    if (!calendarApp) throw new Error(`Calendar not found: ${calendarId}`);
  } catch (e) {
    throw new Error(`カレンダーの取得に失敗しました: ${e.message}`);
  }

  // 1. ヘッダー解析
  const sysHeaderValues = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const humanHeaderValues = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  
  const map = parseHeaderMapping(sysHeaderValues);
  if (map.title === null || map.eventId === null) return { created: 0, updated: 0 };

  // 2. データ取得
  const dataRange = sheet.getRange(3, 1, lastRow - 2, lastCol);
  const rawValues = dataRange.getValues();
  const displayValues = dataRange.getDisplayValues();
  const richValues = dataRange.getRichTextValues(); // これを使います

  // 書き戻し用配列の準備
  // ★修正箇所: rawValues ではなく richValues を使用して初期化
  const outputIds = rawValues.map(row => [row[map.eventId]]);
  const outputLinks = map.eventLink !== null ? richValues.map(row => [row[map.eventLink]]) : [];

  // 添付ファイルスキャン対象
  const attachmentTargetCols = new Set([
    ...map.attachments, 
    map.title,
    ...map.description
  ].filter(idx => idx !== null && idx !== undefined));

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
      continue;
    }

    try {
      // --- Description ---
      const description = buildDescription(displayValues[i], humanHeaderValues, map.description, sheet.getName());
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

      // --- Attachments ---
      const attachments = extractAttachments(rowRaw, richValues[i], Array.from(attachmentTargetCols));
      if (attachments.length > 0) {
        updateEventAttachments(calendarId, eventIdToSave, attachments);
      }

      // --- ID保存 ---
      if (isNew || eventIdToSave !== currentId) {
        outputIds[i][0] = eventIdToSave;
        
        if (map.eventLink !== null) {
          const apiEventId = eventIdToSave.replace('@google.com', '');
          try {
            const apiEvent = Calendar.Events.get(calendarId, apiEventId);
            const richLink = SpreadsheetApp.newRichTextValue()
              .setText("🔗カレンダー")
              .setLinkUrl(apiEvent.htmlLink)
              .build();
            outputLinks[i][0] = richLink; // ここでオブジェクトをセット
          } catch (e) { /* ignore */ }
        }
        hasChanges = true;
      }

    } catch (e) {
      console.error(`Row ${i+3} Error: ${e.message}`);
    }
  }

  // 3. 書き戻し
  if (hasChanges) {
    sheet.getRange(3, map.eventId + 1, rawValues.length, 1).setValues(outputIds);
    if (map.eventLink !== null && outputLinks.length > 0) {
      // outputLinksの中身がすべてRichTextValueオブジェクトになったので成功します
      sheet.getRange(3, map.eventLink + 1, rawValues.length, 1).setRichTextValues(outputLinks);
    }
  }

  return { created: createdCount, updated: updatedCount };
}


// =================================================================
// 🛠 ヘルパー関数群
// =================================================================

/**
 * 1行目のヘッダーを読み取り、同期可能なシートか検証する
 */
function validateSheetHeader(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) throw new Error("列が見つかりません。");

  const headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = parseHeaderMapping(headerRow);

  const missing = [];
  if (map.title === null) missing.push('Title');
  if (map.eventId === null) missing.push('EventId');
  
  if (missing.length > 0) {
    throw new Error(`このシートは同期用に設定されていません。\n1行目に以下の必須キーワードを入力してください: ${missing.join(', ')}`);
  }
}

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

function extractAttachments(rawRow, richRow, colIndexes) {
  const attachments = [];
  const processedUrls = new Set();

  colIndexes.forEach(idx => {
    if (idx < 0) return;
    const richCell = richRow[idx];
    const rawVal = rawRow[idx];

    // 直URL文字列
    if (typeof rawVal === 'string' && rawVal.match(/^https?:\/\//)) {
      if (!processedUrls.has(rawVal)) {
        attachments.push({ 'fileUrl': rawVal, 'title': '関連リンク', 'mimeType': 'text/html' });
        processedUrls.add(rawVal);
      }
    }

    // RichText解析 (ハイパーリンク、部分リンク、スマートチップ)
    if (richCell) {
      const runs = richCell.getRuns();
      runs.forEach(run => {
        const url = run.getLinkUrl();
        if (url && !processedUrls.has(url)) {
          let linkTitle = run.getText();
          if (!linkTitle || linkTitle === url) linkTitle = '関連リンク';
          
          attachments.push({ 'fileUrl': url, 'title': linkTitle, 'mimeType': 'text/html' });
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