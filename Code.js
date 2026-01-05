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

  let createdCount = 0;
  let updatedCount = 0;
  let hasChanges = false;

  for (let i = 0; i < rawValues.length; i++) {
    const rowRaw = rawValues[i];
    
    // --- データの抽出 ---
    const title = rowRaw[map.title];
    const currentId = rowRaw[map.eventId];
    
    // --- スキップ判定 ---
    // A. タイトル無し
    if (!title) continue;

    // B. Syncフラグ判定 (カラムがある場合のみ)
    if (map.sync !== null) {
      const syncVal = rowRaw[map.sync];
      if (syncVal !== true && String(syncVal).toUpperCase() !== 'TRUE') {
        continue;
      }
    }

    // --- 日時ロジックの決定 ---
    // StartDateとEndDateがあり、かつ値が入っている場合は「時間指定」
    // それ以外でDateが入っている場合は「終日」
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
      useTimeEvent = false; // 終日
      eventStart = new Date(dateVal);
    } else {
      // 日付情報なし → スキップ
      continue;
    }

    try {
      // --- Description生成 ---
      const description = buildDescription(displayValues[i], humanHeaderValues, map.description, config.sheetName);
      
      // --- Location & Guests ---
      const location = map.location !== null ? String(rowRaw[map.location]) : "";
      const guests = map.attendees !== null ? String(rowRaw[map.attendees]) : "";

      // --- イベント操作 ---
      let event = null;
      let isNew = false;
      let eventIdToSave = currentId;

      // 既存イベント取得
      if (currentId) {
        try { event = calendarApp.getEventById(currentId); } catch(e) {}
      }

      // 新規作成 or 更新
      if (event) {
        // === Update ===
        event.setTitle(title);
        event.setDescription(description);
        event.setLocation(location);
        
        if (useTimeEvent) {
          event.setTime(eventStart, eventEnd);
        } else {
          event.setAllDayDate(eventStart);
        }

        // ゲストの更新 (差分更新は複雑なため、追加のみ行う簡易実装)
        if (guests) {
          guests.split(',').forEach(email => {
            const e = email.trim();
            if (e) event.addGuest(e);
          });
        }
        
        updatedCount++;

      } else {
        // === Create ===
        const options = {
          description: description,
          location: location,
          guests: guests
        };

        if (useTimeEvent) {
          event = calendarApp.createEvent(title, eventStart, eventEnd, options);
        } else {
          event = calendarApp.createAllDayEvent(title, eventStart, options);
        }
        
        event.resetRemindersToDefault(); // 通知設定をカレンダーのデフォルトに
        eventIdToSave = event.getId();
        createdCount++;
        isNew = true;
      }

      // --- Attachments (Advanced API) ---
      if (map.attachments && map.attachments.length > 0) {
        const attachments = extractAttachments(rowRaw, richValues[i], map.attachments);
        if (attachments.length > 0) {
          updateEventAttachments(config.calendarId, eventIdToSave, attachments);
        }
      }

      // --- IDとリンクの保存 ---
      if (isNew || eventIdToSave !== currentId) {
        outputIds[i][0] = eventIdToSave;
        
        if (map.eventLink !== null) {
          const apiEventId = eventIdToSave.replace('@google.com', '');
          try {
            // イベント作成直後は反映に数msかかる場合があるためsleepしないが、取得エラー時はcatchする
            const apiEvent = Calendar.Events.get(config.calendarId, apiEventId);
            const officialUrl = apiEvent.htmlLink;
            
            const richLink = SpreadsheetApp.newRichTextValue()
              .setText("🔗カレンダー")
              .setLinkUrl(officialUrl)
              .build();
            outputLinks[i][0] = richLink;
          } catch (e) {
            console.warn(`Link fetch failed row ${i+3}: ${e.message}`);
          }
        }
        hasChanges = true;
      }

    } catch (e) {
      console.error(`[${config.sheetName}] Row ${i+3} Error: ${e.message}`);
    }
  }

  // 3. 書き戻し実行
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

/**
 * 1行目のキーワードを解析してカラムインデックス(0始まり)のマッピングを生成
 */
function parseHeaderMapping(headerRow) {
  const map = {
    title: null,
    date: null,
    startDate: null,
    endDate: null,
    sync: null,
    eventId: null,
    eventLink: null,
    location: null,
    attendees: null,
    description: [], // 配列
    attachments: []  // 配列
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

/**
 * 必須カラムが存在するかチェック
 */
function validateMapping(map, sheetName) {
  const missing = [];
  if (map.title === null) missing.push('Title');
  if (map.eventId === null) missing.push('EventId');
  // Date系はいずれかがあればOKだが、ここでは簡易チェック
  if (map.date === null && map.startDate === null) missing.push('Date or StartDate');

  if (missing.length > 0) {
    const msg = `シート[${sheetName}]の設定エラー: 1行目に以下の必須キーワードが見つかりません: ${missing.join(', ')}`;
    throw new Error(msg);
  }
}

/**
 * 日付オブジェクトとして有効かチェック
 */
function isValidDate(d) {
  if (d instanceof Date && !isNaN(d.getTime())) return true;
  return false;
}

/**
 * Descriptionのテキスト生成
 */
function buildDescription(displayRow, humanHeaders, colIndexes, sheetName) {
  if (!colIndexes || colIndexes.length === 0) return `(From ${sheetName})`;

  let lines = [];
  colIndexes.forEach(idx => {
    const label = humanHeaders[idx] || `Col${idx + 1}`;
    const value = displayRow[idx];
    if (value && value !== '') {
      lines.push(`【${label}】\n${value}`);
    }
  });
  lines.push(`\n------------------\n(Source: ${sheetName})`);
  return lines.join('\n');
}

/**
 * 添付ファイルの抽出
 */
function extractAttachments(rawRow, richRow, colIndexes) {
  const attachments = [];
  const processedUrls = new Set();

  colIndexes.forEach(idx => {
    const richCell = richRow[idx];
    const rawVal = rawRow[idx];
    
    // ハイパーリンク取得
    const linkUrl = richCell ? richCell.getLinkUrl() : null;
    if (linkUrl && !processedUrls.has(linkUrl)) {
      attachments.push({
        'fileUrl': linkUrl,
        'title': `Link: ${String(rawVal)}`,
        'mimeType': 'text/html'
      });
      processedUrls.add(linkUrl);
    }
    // テキストそのものがURLの場合
    if (typeof rawVal === 'string' && rawVal.match(/^https?:\/\//)) {
      if (!processedUrls.has(rawVal)) {
        attachments.push({
          'fileUrl': rawVal,
          'title': '参照リンク',
          'mimeType': 'text/html'
        });
        processedUrls.add(rawVal);
      }
    }
  });
  return attachments;
}

/**
 * イベントへ添付ファイルを追加 (Calendar API Advanced Service)
 */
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

/**
 * Calendar APIが有効かチェック
 */
function checkAdvancedService() {
  try {
    Calendar.Events.list('primary', {maxResults: 1});
  } catch (e) {
    const msg = "【エラー】Google Calendar APIが無効です。\nGASエディタ左側の「サービス +」から「Google Calendar API」を追加してください。";
    if (typeof Browser !== 'undefined') Browser.msgBox(msg);
    throw new Error(msg);
  }
}