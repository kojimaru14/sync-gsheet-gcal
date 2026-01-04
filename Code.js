/**
 * 汎用カレンダー同期システム (Boolean Sync Flag Ver.)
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
    calendarId: DEFAULT_CALENDAR_ID,
    
    // カラムマッピング設定 (A列=1, B列=2...)
    mapping: {
      title: 1,        // [必須] タイトル (A列)
      date: 11,        // [必須] 日付 (K列)
      
      // ★同期判定フラグの列 (指定があれば、この列がTRUEの行のみ同期)
      // 指定がない場合は、すべての行を同期します
      syncColumn: 16,  // P列 (Sync列: TRUE/FALSE)

      // Descriptionに含める列 (順不同)
      description: [2, 3, 4, 12, 13, 14], 
      
      // 添付ファイルとしてスキャンする列
      attachments: [1, 14, 15], 
      
      eventId: 17,     // イベントID保存列 (Q列) ※CSVの列ズレを考慮して調整してください
      eventLink: 18    // リンク書き込み列 (R列)
    }
  },
  {
    sheetName: '月次タスク',
    calendarId: DEFAULT_CALENDAR_ID,
    mapping: {
      title: 1,
      date: 5, // E列
      syncColumn: 9, // ← この設定を省略・削除すれば、全行が同期対象になります
      description: [2, 8],
      attachments: [1, 8],
      eventId: 10, // J列
      eventLink: 11 // K列
    }
  }
];


// =================================================================
// 🚀 実行関数
// =================================================================

function syncAllSheets() {
  checkAdvancedService();
  
  let totalCreated = 0;
  let totalUpdated = 0;

  SHEET_CONFIGS.forEach(config => {
    const result = processSheetSync(config);
    totalCreated += result.created;
    totalUpdated += result.updated;
  });

  const msg = (totalCreated || totalUpdated) 
    ? `全同期完了\n新規: ${totalCreated}件, 更新: ${totalUpdated}件`
    : "変更対象はありませんでした。";
  Browser.msgBox(msg);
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
  if (lastRow < 2) return { created: 0, updated: 0 };

  // カレンダー取得
  let calendarApp;
  try {
    calendarApp = CalendarApp.getCalendarById(config.calendarId);
    if (!calendarApp) throw new Error(`Calendar not found: ${config.calendarId}`);
  } catch (e) {
    console.error(e.message);
    return { created: 0, updated: 0 };
  }

  // データ取得範囲の計算
  const map = config.mapping;
  
  // 必要なカラムを全てリストアップ
  const allCols = [
    map.title, map.date, map.eventId, map.eventLink, map.syncColumn,
    ...(map.description || []), ...(map.attachments || [])
  ].filter(c => c !== undefined && c !== null); // undefinedを除去

  const maxCol = Math.max(...allCols);
  const dataRange = sheet.getRange(2, 1, lastRow - 1, maxCol);
  
  const rawValues = dataRange.getValues();
  const displayValues = dataRange.getDisplayValues();
  const richValues = dataRange.getRichTextValues();
  const headerRow = sheet.getRange(1, 1, 1, maxCol).getValues()[0];

  const outputIds = rawValues.map(row => [row[map.eventId - 1]]);
  const outputLinks = richValues.map(row => [row[map.eventLink - 1]]);
  
  let createdCount = 0;
  let updatedCount = 0;
  let hasChanges = false;

  for (let i = 0; i < rawValues.length; i++) {
    const rowRaw = rawValues[i];

    // 1. マッピング情報の取得
    const title = rowRaw[map.title - 1];
    const targetDate = rowRaw[map.date - 1];
    const currentId = rowRaw[map.eventId - 1];

    // 2. スキップ判定
    // (A) タイトルや日付がない場合はスキップ
    if (!title || !(targetDate instanceof Date)) continue;

    // (B) ★Syncフラグ判定 (カラム指定がある場合のみチェック)
    if (map.syncColumn) {
      const syncVal = rowRaw[map.syncColumn - 1];
      // チェックボックスのTRUE(boolean) または 文字列の"TRUE"以外はスキップ
      if (syncVal !== true && String(syncVal).toUpperCase() !== 'TRUE') {
        continue; 
      }
    }

    try {
      // 3. Description生成
      const description = buildDescription(displayValues[i], headerRow, map.description, config.sheetName);

      // 4. イベント操作
      let event = null;
      let isNew = false;
      let eventIdToSave = currentId;

      if (currentId) {
        try { event = calendarApp.getEventById(currentId); } catch(e) {}
      }

      if (event) {
        // Update
        event.setTitle(title);
        event.setAllDayDate(targetDate);
        event.setDescription(description);
        event.resetRemindersToDefault();
        updatedCount++;
      } else {
        // Create
        event = calendarApp.createAllDayEvent(title, targetDate, { description: description });
        event.resetRemindersToDefault();
        eventIdToSave = event.getId();
        createdCount++;
        isNew = true;
      }

      // 5. Attachments
      if (map.attachments && map.attachments.length > 0) {
        const attachments = extractAttachments(rowRaw, richValues[i], map.attachments);
        if (attachments.length > 0) {
          updateEventAttachments(config.calendarId, eventIdToSave, attachments);
        }
      }

      // 6. IDとリンクの保存 (新規 or ID変更時)
      if (isNew || eventIdToSave !== currentId) {
        outputIds[i][0] = eventIdToSave;
        
        // ★API経由で正規リンク取得
        const apiEventId = eventIdToSave.replace('@google.com', '');
        try {
          const apiEvent = Calendar.Events.get(config.calendarId, apiEventId);
          const officialUrl = apiEvent.htmlLink;
          
          const richLink = SpreadsheetApp.newRichTextValue()
            .setText("🔗カレンダー")
            .setLinkUrl(officialUrl)
            .build();
          outputLinks[i][0] = richLink;
        } catch (e) {
          console.warn(`Link fetch failed row ${i+2}: ${e.message}`);
        }
        
        hasChanges = true;
      }

    } catch (e) {
      console.error(`[${config.sheetName}] Row ${i+2} Error: ${e.message}`);
    }
  }

  // 7. 書き戻し
  if (hasChanges) {
    sheet.getRange(2, map.eventId, rawValues.length, 1).setValues(outputIds);
    sheet.getRange(2, map.eventLink, rawValues.length, 1).setRichTextValues(outputLinks);
  }

  console.log(`[${config.sheetName}] Sync Done. New:${createdCount}, Upd:${updatedCount}`);
  return { created: createdCount, updated: updatedCount };
}


// =================================================================
// 🛠 ヘルパー関数群
// =================================================================

function buildDescription(displayRow, headerRow, colIndexes, sheetName) {
  if (!colIndexes || colIndexes.length === 0) return `(From ${sheetName})`;

  let lines = [];
  colIndexes.forEach(colIdx => {
    const idx = colIdx - 1;
    if (idx < 0 || idx >= displayRow.length) return;
    const label = headerRow[idx] || `Col${colIdx}`;
    const value = displayRow[idx];
    if (value && value !== '') {
      lines.push(`【${label}】 ${value}`);
    }
  });
  lines.push(`\n(Spreadsheet: ${sheetName})`);
  return lines.join('\n');
}

function extractAttachments(rawRow, richRow, colIndexes) {
  const attachments = [];
  const processedUrls = new Set();

  colIndexes.forEach(colIdx => {
    const idx = colIdx - 1;
    if (idx < 0) return;

    const richCell = richRow[idx];
    const rawVal = rawRow[idx];
    
    // ハイパーリンク
    const linkUrl = richCell ? richCell.getLinkUrl() : null;
    if (linkUrl && !processedUrls.has(linkUrl)) {
      attachments.push({
        'fileUrl': linkUrl,
        'title': `[Link] ${rawVal}`,
        'mimeType': 'text/html'
      });
      processedUrls.add(linkUrl);
    }
    // 直URLテキスト
    if (typeof rawVal === 'string' && rawVal.match(/^https?:\/\//)) {
      if (!processedUrls.has(rawVal)) {
        attachments.push({
          'fileUrl': rawVal,
          'title': '[URL] 参照リンク',
          'mimeType': 'text/html'
        });
        processedUrls.add(rawVal);
      }
    }
  });
  return attachments;
}

function updateEventAttachments(calendarId, eventId, attachments) {
  const apiEventId = eventId.replace('@google.com', '');
  Calendar.Events.patch(
    { attachments: attachments },
    calendarId,
    apiEventId,
    { supportsAttachments: true }
  );
}

function checkAdvancedService() {
  try {
    Calendar.Events.list('primary', {maxResults: 1});
  } catch (e) {
    const msg = "【エラー】Google Calendar APIが無効です。\n「サービス +」からCalendar APIを追加してください。";
    Browser.msgBox(msg);
    throw new Error(msg);
  }
}