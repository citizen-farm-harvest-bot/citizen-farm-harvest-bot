/**
 * ============================================
 * 市民農園 収穫記録 Bot（Step 6 v3.5.14）
 * Helium thinkingLevel=LOW・thoughtパート除外・temperature出し分け・全HTTPエラーフォールバック・J列モデル名記録版
 * ============================================
 */

const CONFIG_SHEET  = '設定';
const USER_SHEET    = '利用者名簿';
const RECORD_SHEET  = '収穫記録';
const REQUEST_SHEET = '修正依頼';

/**
 * Webhookエントリーポイント
 */
function doPost(e) {
  try {
    processEvent(e);
  } catch (err) {
    console.error('processEventで未捕捉エラー:', err);
  }
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 実処理（認証なし）
 */
function processEvent(e) {
  if (!e || typeof e !== 'object') {
    console.log('processEvent: eがundefined（エディタからの直接実行の可能性）');
    return;
  }

  const cfg = getConfig();

  // ★v3.5.4 Webhook送信元検証（URLパラメータのkeyで認証）
  if (!cfg.authToken || !e.parameter || e.parameter.key !== cfg.authToken) {
    console.error('Webhook認証失敗（authToken未設定またはキー不一致）:', e.parameter);
    return;
  }
  if (!cfg.lineToken || !cfg.geminiKey) {
    console.error('設定不足: lineTokenまたはgeminiApiKey未設定');
    return;
  }
  if (!e.postData || !e.postData.contents) return;

  const body = JSON.parse(e.postData.contents);
  const events = body.events || [];
  if (events.length === 0) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ★v3.5.4 複数イベント対応（1件目以降も処理）
  for (const event of events) {
    if (!event || event.type !== 'message') continue;
    try {
      handleOneEvent(event, cfg, ss);
    } catch (err) {
      console.error('イベント処理エラー:', err);
    }
  }
}

// ★v3.5.4 1イベントごとの処理を切り出し
function handleOneEvent(event, cfg, ss) {
  const replyToken = event.replyToken;
  const userId = (event.source && event.source.userId) ? event.source.userId : '';
  if (!replyToken || !userId) return;

  // --- テキストメッセージ ---
  if (event.message.type === 'text') {
    const text = (event.message.text || '').trim();

    // ① 【修正依頼】を最優先
    if (isCorrectionRequest(text)) {
      clearPendingCorrection(userId);
      handleCorrectionRequest(text, userId, replyToken, cfg);
      return;
    }

    // 聞き返し待機中のチェック
    const pending = getPendingCorrection(userId);
    if (pending) {
      if (/キャンセル|やめ|中止/.test(text)) {
        clearPendingCorrection(userId);
        replyToLine(replyToken, '修正をキャンセルしました。', cfg.lineToken);
        return;
      }
      const pendingHarvest = parseHarvestText(text);
      if (!isCorrectionReply(text) && !pendingHarvest && !isSummaryQuery(text)) {
        handlePendingCorrectionReply(text, userId, replyToken, cfg, pending);
        return;
      }
      clearPendingCorrection(userId);
    }

    // ② 修正リプライ ← テキスト収穫記録より先に判定
    if (isCorrectionReply(text)) {
      const isJaNakuteOnly = /じゃなくて|ではなく/.test(text) &&
        !/に修正|に変更|にして|に修整|に訂正|修正$|修整$|訂正$/.test(text.trim());

      if (isJaNakuteOnly) {
        // ★v3.4.3 雑談誤爆防止：前半の品目が直近記録にある場合のみ修正リプライとして処理
        const parsed = parseCorrection(text);
        const lastRec = getLastRecord(userId);
        const hasMatch = parsed.oldCropName && (
          (lastRec && lastRec.items && lastRec.items.some(it =>
            it.item === parsed.oldCropName ||
            it.item.includes(parsed.oldCropName) ||
            parsed.oldCropName.includes(it.item)
          )) ||
          Boolean(findRecordByItem(userId, parsed.oldCropName))
        );
        if (hasMatch) {
          handleCorrectionReply(text, userId, replyToken, cfg);
          return;
        }
        // 該当品目がなければ雑談としてスルー
        return;
      }

      handleCorrectionReply(text, userId, replyToken, cfg);
      return;
    }

    // ★v3.5.4 「追加」キーワード判定
    const isAddRequest = /追加/.test(text);

    // ★v3.5.1 直前の記録との照合による自動修正判定（10分以内・日付未指定・同品目・数量違い・追加でない）
    const TEN_MIN = 10 * 60 * 1000;
    const lastRecord = getLastRecord(userId);
    const harvestInput = parseHarvestText(text);
    const isVeryRecent = lastRecord && (Date.now() - lastRecord.timestamp < TEN_MIN);
    if (!isAddRequest && harvestInput && !harvestInput.dateSpecified && isVeryRecent && lastRecord && lastRecord.items && lastRecord.items.length > 0) {
      const matchingItem = lastRecord.items.find(it =>
        it.item === harvestInput.cropName ||
        harvestInput.cropName.includes(it.item) ||
        it.item.includes(harvestInput.cropName)
      );
      if (matchingItem && matchingItem.quantity !== harvestInput.quantity) {
        handleCorrectionReply(
          `${harvestInput.cropName}${harvestInput.quantity}${harvestInput.unit || '個'}に修正`,
          userId, replyToken, cfg
        );
        return;
      }
    }

    // ③ テキストでの収穫記録（Step 4）
    if (harvestInput) {
      // ★v3.5.8 二重登録防止（claimEventOnceでロック内判定、失敗時はreleaseEventで解除）
      const eventId = event.webhookEventId || event.message.id;
      if (!claimEventOnce(eventId, replyToken, cfg.lineToken)) {
        console.log(`重複イベントをスキップ: ${eventId}`);
        return;
      }
      const success = handleTextHarvest(harvestInput, userId, replyToken, cfg);
      if (!success) {
        releaseEvent(eventId); // 失敗時はキャッシュ解除して再送を許可
      }
      return;
    }

    // ④ 区画番号登録（「2番です」「3区画」「区画5」など）
    const plotInput = parsePlotNumberInput(text);
    if (plotInput && !isSummaryQuery(text.replace(/区画/g, ''))) {
      showLoadingAnimation(userId, cfg.lineToken, 60);
      getOrRegisterUser(userId, cfg.lineToken);
      if (updateUserPlotNumber(userId, plotInput)) {
        replyToLine(replyToken, `区画番号を「${plotInput}区画」で登録しました！`, cfg.lineToken);
      } else {
        replyToLine(replyToken, '区画番号の登録ができませんでした。このLINEでお知らせください。', cfg.lineToken);
      }
      return;
    }

    // ⑤ 照会コマンド（区画成績／個人成績／今月／日付指定に対応）
    if (isSummaryQuery(text)) {
      showLoadingAnimation(userId, cfg.lineToken, 60);
      const userInfo = getOrRegisterUser(userId, cfg.lineToken);
      const isPersonal = /私の|自分の/.test(text);
      const isMonthly = /今月/.test(text);
      const queryDateInfo = parseQueryDate(text);
      const targetDate = queryDateInfo ? queryDateInfo.date : null;

      let summaryMsg;
      if (isPersonal || !userInfo.plotNumber) {
        summaryMsg = buildSeasonSummaryMessage(userId, userInfo, cfg.seasonStartDate, isMonthly, true, targetDate);
      } else {
        summaryMsg = buildPlotSummaryMessage(userInfo.plotNumber, userInfo.name, cfg.seasonStartDate, isMonthly, targetDate);
      }
      replyToLine(replyToken, summaryMsg, cfg.lineToken);
      return;
    }

    return;
  }

  // --- 画像メッセージ ---
  if (event.message.type !== 'image') return;

  const messageId = event.message.id;
  if (!messageId) return;

  // ★v3.4 ローディングアニメーション開始（写真処理中に「入力中…」を表示）
  showLoadingAnimation(userId, cfg.lineToken, 60);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    console.error('ロック取得失敗（画像処理）');
    replyToLine(replyToken, '混み合っています。少し時間をおいてもう一度送ってください。', cfg.lineToken);
    return;
  }

  try {
    const recordSheet = ss.getSheetByName(RECORD_SHEET);
    if (!recordSheet) throw new Error(`「${RECORD_SHEET}」シートが見つかりません`);
    ensureUnitHeader(recordSheet);

    if (isDuplicate(recordSheet, messageId)) {
      console.log(`重複messageIdをスキップ: ${messageId}`);
      return;
    }

    let imageBlob;
    try {
      imageBlob = fetchLineImage(messageId, cfg.lineToken);
    } catch (err) {
      console.error('画像取得失敗:', err);
      replyToLine(replyToken, '写真の読み込みに失敗しました。もう一度送ってみてください。', cfg.lineToken);
      return;
    }

    let result;
    try {
      const b64 = Utilities.base64Encode(imageBlob.getBytes());
      const mimeType = imageBlob.getContentType() || 'image/jpeg';
      result = analyzeWithGemini(b64, mimeType, cfg.geminiKey);
    } catch (err) {
      console.error('Gemini解析失敗:', err);
      replyToLine(replyToken, '写真がうまく読み取れませんでした。明るい場所で撮ってもう一度送ってください。', cfg.lineToken);
      return;
    }

    if (!result.isCrop || !result.items || result.items.length === 0) {
      console.log(`収穫物以外の画像のためスルー: messageId=${messageId}`);
      replyToLine(replyToken,
        '収穫物の写真ではないようです。収穫した野菜を並べて撮ってみてくださいね。', cfg.lineToken);
      return;
    }

    const userInfo = getOrRegisterUser(userId, cfg.lineToken);
    const now = new Date();
    const itemNames = result.items.map(c => c.item);

    const seasonTotals = calcAllItemSeasonTotals(recordSheet, userId, userInfo.plotNumber, itemNames, cfg.seasonStartDate);

    const rowsToAppend = result.items.map(crop => [
      now,
      messageId,
      userId,
      userInfo.plotNumber,
      userInfo.name,
      crop.item,
      crop.total,
      crop.gradeA,
      crop.gradeB,
      crop.note,
      crop.unit || '個'
    ]);

    const startRow = recordSheet.getLastRow() + 1;
    recordSheet.getRange(startRow, 1, rowsToAppend.length, 11).setValues(rowsToAppend);

    saveLastRecord(userId, startRow, result.items.map(c => ({
      item: c.item,
      quantity: c.total,
      unit: c.unit || '個'
    })));
    clearPendingCorrection(userId);

    const itemLines = result.items.map(crop => {
      const unit = crop.unit || '個';
      const totalWithCurrent = (seasonTotals[crop.item] || 0) + crop.total;
      return `・${crop.item}：${crop.total}${unit}（通算 ${totalWithCurrent}${unit}）`;
    }).join('\n');

    const greeting = buildUserGreeting(userInfo);
    const msg = `${greeting}、お疲れ様です！\n` +
      `以下の内容で記録しました。\n\n` +
      `${itemLines}\n\n` +
      `${result.overallComment}`;

    replyToLine(replyToken, msg.trim(), cfg.lineToken);

  } catch (err) {
    console.error('処理エラー:', err);
    try {
      replyToLine(replyToken, '記録中にエラーが起きました。このLINEでお知らせください。', cfg.lineToken);
    } catch (replyErr) {
      console.error('エラー返信も失敗:', replyErr);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * ★v3.3 収穫記録シートのK列（単位）ヘッダを自動整備
 */
function ensureUnitHeader(recordSheet) {
  try {
    if (recordSheet.getLastRow() < 1) return;
    const cell = recordSheet.getRange(1, 11);
    if (String(cell.getValue()).trim() === '') {
      cell.setValue('単位');
    }
  } catch (err) {
    console.warn('ensureUnitHeader失敗（続行します）:', err);
  }
}

// ============================================
// Step 4: テキスト収穫記録処理
// ============================================
function handleTextHarvest(harvestInput, userId, replyToken, cfg) {
  // ★v3.5.9 テキスト記録処理中も「入力中…」を表示
  showLoadingAnimation(userId, cfg.lineToken, 60);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    console.error('ロック取得失敗（テキスト記録）');
    replyToLine(replyToken, '混み合っています。少し時間をおいてもう一度送ってください。', cfg.lineToken);
    return false; // ★v3.5.9 記録前の失敗 → releaseEvent で解除
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const recordSheet = ss.getSheetByName(RECORD_SHEET);
    if (!recordSheet) throw new Error(`「${RECORD_SHEET}」シートが見つかりません`);
    ensureUnitHeader(recordSheet);

    const userInfo = getOrRegisterUser(userId, cfg.lineToken);
    const seasonTotals = calcAllItemSeasonTotals(recordSheet, userId, userInfo.plotNumber, [harvestInput.cropName], cfg.seasonStartDate);
    const totalWithCurrent = (seasonTotals[harvestInput.cropName] || 0) + harvestInput.quantity;

    const gradeA = harvestInput.grade === 'A' ? harvestInput.quantity : 0;
    const gradeB = harvestInput.grade === 'B' ? harvestInput.quantity : 0;

    const row = [
      harvestInput.date,
      '',
      userId,
      userInfo.plotNumber,
      userInfo.name,
      harvestInput.cropName,
      harvestInput.quantity,
      gradeA,
      gradeB,
      'テキスト入力',
      harvestInput.unit || '個'
    ];
    recordSheet.appendRow(row);

    const lastRow = recordSheet.getLastRow();
    // ★v3.5.10 saveLastRecord の失敗は記録成功として扱う（再送で二重記録を防ぐ）
    try {
      saveLastRecord(userId, lastRow, [{
        item: harvestInput.cropName,
        quantity: harvestInput.quantity,
        unit: harvestInput.unit || '個'
      }]);
    } catch (saveErr) {
      console.error('saveLastRecord失敗（記録は成功）:', saveErr);
    }

    // ★v3.5.9 appendRow・saveLastRecord 成功時点で true を返す。
    // replyToLine の失敗は記録の成否とは別なので、内側の try-catch で囲む。
    const dateStr = formatDateShort(harvestInput.date);
    const unit = harvestInput.unit || '個';
    const greeting = buildUserGreeting(userInfo);
    const msg = `${greeting}、お疲れ様です！
${dateStr}の内容で記録しました。

・${harvestInput.cropName}：${harvestInput.quantity}${unit}（通算 ${totalWithCurrent}${unit}）

テキストでの記録ありがとうございます！`;

    try {
      replyToLine(replyToken, msg, cfg.lineToken);
    } catch (replyErr) {
      console.error('返信失敗（記録は成功）:', replyErr);
    }

    return true; // ★v3.5.9 記録成功。再送で二重記録されないようキャッシュは残す。
  } catch (err) {
    console.error('handleTextHarvestエラー:', err);
    try {
      replyToLine(replyToken, '記録中にエラーが起きました。このLINEでお知らせください。', cfg.lineToken);
    } catch (replyErr) {
      console.error('エラー返信も失敗:', replyErr);
    }
    return false; // ★v3.5.9 記録失敗 → releaseEvent で解除して再送を許可
  } finally {
    lock.releaseLock();
  }
}

// ============================================
// Step 6: 【修正依頼】・区画番号登録
// ============================================

function isCorrectionRequest(text) {
  return /^[【\[]?\s*修正依頼\s*[】\]]?/.test(text.trim());
}

/**
 * ★v3.3 「2番です」「3区画です」「区画5」などの丁寧語・句点・空白ゆらぎに対応
 */
function parsePlotNumberInput(text) {
  const normalized = text.trim()
    .replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
    .replace(/\u3000/g, ' ')
    .replace(/[。．！!？?]+$/, '')
    .replace(/\s+/g, '')
    .trim();

  const patterns = [
    /^(\d+)番(?:です|だよ|だ|でした)?$/,
    /^(\d+)区画(?:です|だよ|だ|でした)?$/,
    /^区画(\d+)(?:番)?(?:です|だよ|だ|でした)?$/
  ];
  for (const p of patterns) {
    const m = normalized.match(p);
    if (m) return m[1];
  }
  return null;
}

function updateUserPlotNumber(userId, plotNumber) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let userSheet = ss.getSheetByName(USER_SHEET);
  if (!userSheet) return false;

  const lastRow = userSheet.getLastRow();
  if (lastRow < 2) return false;

  const data = userSheet.getRange(2, 1, lastRow - 1, 4).getValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === userId) {
      userSheet.getRange(i + 2, 2).setValue(plotNumber);
      return true;
    }
  }
  return false;
}

function parseCorrectionRequest(text) {
  const clean = text.replace(/^[【\[]?\s*修正依頼\s*[】\]]?\s*/, '').trim();

  let targetDate = '';
  const dateKeywords = ['先週', '昨日', '一昨日', '今週', '先月', '今月'];
  for (const kw of dateKeywords) {
    if (clean.includes(kw)) {
      targetDate = kw;
      break;
    }
  }
  if (!targetDate) {
    const dateMatch = clean.match(/(\d{4}年)?(\d{1,2}月\d{1,2}日)/);
    if (dateMatch) targetDate = dateMatch[0];
  }

  let targetItem = '';
  const noMatch = clean.match(/(.+?)(の|、)/);
  if (noMatch) targetItem = noMatch[1].trim();

  let changeFrom = '';
  let changeTo = '';
  const changeMatch = clean.match(/(\d+)(個|本|玉|株|束|袋|房|コ)\s*(だった|で|から).{0,5}(\d+)\s*/);
  if (changeMatch) {
    changeFrom = changeMatch[1] + changeMatch[2];
    changeTo = changeMatch[4] + changeMatch[2];
  }

  return {
    rawText: clean,
    targetDate: targetDate,
    targetItem: targetItem,
    changeFrom: changeFrom,
    changeTo: changeTo
  };
}

/**
 * ★v3.3 利用者向け文言を「ハーベスちゃん宛」に統一（管理人という表現を出さない）
 */
function handleCorrectionRequest(text, userId, replyToken, cfg) {
  console.log('handleCorrectionRequest start. text=', text);

  // ★v3.5.2 修正依頼処理中も「入力中…」を表示
  showLoadingAnimation(userId, cfg.lineToken, 60);

  let replySent = false;  // ★v3.5.4 tryの外で宣言（catchから参照可能に）

  try {
    const userInfo = getOrRegisterUser(userId, cfg.lineToken);
    const greeting = buildUserGreeting(userInfo);
    const parsed = parseCorrectionRequest(text);

    const replyMsg = `${greeting}\n修正依頼を受け付けました。\n\n「${parsed.rawText}」\n\n確認して、記録を直しておきますね。少しお待ちください。`;
    try {
      replyToLine(replyToken, replyMsg, cfg.lineToken);
      replySent = true;
    } catch (replyErr) {
      console.error('修正依頼返信失敗:', replyErr);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let requestSheet = ss.getSheetByName(REQUEST_SHEET);
    if (!requestSheet) {
      requestSheet = ss.insertSheet(REQUEST_SHEET);
      requestSheet.appendRow([
        '日時', '依頼者UserID', '依頼者区画', '依頼者氏名',
        '依頼内容（生テキスト）', '対象日付', '対象品目', '変更前', '変更後', 'ステータス', '備考'
      ]);
      requestSheet.getRange(1, 1, 1, 11).setFontWeight('bold');
    }

    requestSheet.appendRow([
      new Date(),
      userId,
      userInfo.plotNumber,
      userInfo.name,
      parsed.rawText,
      parsed.targetDate,
      parsed.targetItem,
      parsed.changeFrom,
      parsed.changeTo,
      '未対応',
      ''
    ]);
    console.log('修正依頼シートに記録完了');

    if (cfg.adminUserId) {
      const adminMsg = `【修正依頼が届きました】\n\n` +
        `依頼者：${userInfo.name}さん（${userInfo.plotNumber || '未設定'}区画）\n` +
        `内容：${parsed.rawText}\n\n` +
        `対象日付：${parsed.targetDate || '（未指定）'}\n` +
        `対象品目：${parsed.targetItem || '（未指定）'}\n` +
        `変更：${parsed.changeFrom || '?'} → ${parsed.changeTo || '?'}\n\n` +
        `スプレッドシート「修正依頼」シートを確認してください。`;

      pushToLine(cfg.adminUserId, adminMsg, cfg.lineToken);
      console.log('管理者へPush通知完了');
    } else {
      console.warn('adminUserId未設定のため、管理者通知をスキップ');
    }

  } catch (err) {
    console.error('handleCorrectionRequestエラー:', err);
    if (!replySent) {
      try {
        const userInfo = getOrRegisterUser(userId, cfg.lineToken);
        const greeting = buildUserGreeting(userInfo);
        replyToLine(replyToken,
          `${greeting}\n修正依頼の送信中にエラーが発生しました。\nこのLINEでお知らせください。`, cfg.lineToken);
      } catch (replyErr) {
        console.error('エラー返信も失敗:', replyErr);
      }
    } else {
      // 返信済みの場合はpushで管理者に通知
      if (cfg.adminUserId) {
        pushToLine(cfg.adminUserId, `修正依頼処理エラー: ${userId}\n${err.message}`, cfg.lineToken);
      }
    }
  }
}

function pushToLine(userId, text, token) {
  const url = 'https://api.line.me/v2/bot/message/push';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + token
    },
    payload: JSON.stringify({
      to: userId,
      messages: [{ type: 'text', text: text }]
    }),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() !== 200) {
    console.error(`LINE Push HTTP${res.getResponseCode()}: ${res.getContentText()}`);
  } else {
    console.log('LINE Push送信成功:', userId);
  }
}

// ============================================
// Step 5: 修正リプライ機能
// ============================================

function isCorrectionReply(text) {
  return /に修正|に変更|にして|に修整|に訂正|修正$|修整$|訂正$|じゃなくて|ではなく/.test(text.trim());
}

function parseCorrection(text) {
  console.log('parseCorrection input:', text);
  let cleanText = text.replace(/(?:に|へ|を)?(?:修正|修整|訂正)$|に修正|に変更|にして|に修整|に訂正/g, '').trim();
  cleanText = cleanText.replace(/[０-９]/g, function(ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
  });
  cleanText = cleanText.replace(/　/g, ' ').trim();
  console.log('parseCorrection cleaned:', cleanText);

  let oldCropName = null;
  let newCropName = null;
  let newQuantity = null;
  let newUnit = null;

  // ★v3.4.3 「じゃなくて」「ではなくて」「ではなく」に対応＆数量・語尾を除去
  const changeMatch = cleanText.match(/(.+?)(?:じゃなくて|ではなくて|ではなく)(.+)/);

  if (changeMatch) {
    oldCropName = changeMatch[1].replace(/[はのがを]\s*$/, '').trim() || null;
    let afterPart = changeMatch[2]
      .replace(/(?:です|でした|だった|だよ|だ|ですよ|ですね)[。．！!？?]*$/, '')
      .replace(/[。．！!？?]+$/, '')
      .trim();

    const numMatchAfter = afterPart.match(/(\d+)\s*(個|コ|株|本|玉|袋|房|束|kg|キロ|g|グラム)/i);
    if (numMatchAfter) {
      newQuantity = parseInt(numMatchAfter[1], 10);
      newUnit = numMatchAfter[2];
      const beforeNum = afterPart.substring(0, afterPart.indexOf(numMatchAfter[0])).trim();
      newCropName = beforeNum.replace(/[はの]\s*$/, '').trim() || null;
    } else {
      newCropName = afterPart.replace(/[はの]\s*$/, '').trim() || null;
    }
  } else {
    const numMatch = cleanText.match(/(\d+)\s*(個|コ|株|本|玉|袋|房|束|kg|キロ|g|グラム)/i);
    console.log('parseCorrection numMatch:', numMatch);

    if (numMatch) {
      newQuantity = parseInt(numMatch[1], 10);
      newUnit = numMatch[2];
      const numIndex = cleanText.indexOf(numMatch[0]);
      const beforeNum = cleanText.substring(0, numIndex).trim();
      console.log('parseCorrection beforeNum:', beforeNum);
      newCropName = beforeNum.replace(/[はの]\s*$/, '').trim();
      if (newCropName === '') newCropName = null;
    } else {
      const cropNumMatch = cleanText.match(/(.+?)(\d+)$/);
      if (cropNumMatch) {
        newCropName = cropNumMatch[1].replace(/[はの]\s*$/, '').trim();
        newQuantity = parseInt(cropNumMatch[2], 10);
        console.log('parseCorrection 品目+数値(単位なし):', newCropName, newQuantity);
      } else {
        const numOnlyMatch = cleanText.match(/^(\d+)$/);
        if (numOnlyMatch) {
          newQuantity = parseInt(numOnlyMatch[1], 10);
          console.log('parseCorrection 単位なし数値:', newQuantity);
        } else {
          newCropName = cleanText.replace(/[はの]\s*$/, '').trim();
          if (newCropName === '') newCropName = null;
        }
      }
    }
  }

  const result = { oldCropName, newCropName, newQuantity, newUnit };
  console.log('parseCorrection result:', JSON.stringify(result));
  return result;
}

function saveLastRecord(userId, startRow, items) {
  const props = PropertiesService.getScriptProperties();
  const key = 'lastRecords_' + userId;
  const now = new Date().getTime();
  const THREE_DAYS = 3 * 24 * 60 * 60 * 1000;

  let records = [];
  const existing = props.getProperty(key);
  if (existing) {
    try {
      records = JSON.parse(existing);
      if (!Array.isArray(records)) records = [];
    } catch (e) {
      records = [];
    }
  }

  records = records.filter(r => (now - r.timestamp) < THREE_DAYS && r.rowIndex !== startRow);

  records.unshift({
    rowIndex: startRow,
    items: items,
    timestamp: now
  });

  if (records.length > 20) records = records.slice(0, 20);

  props.setProperty(key, JSON.stringify(records));
  console.log('saveLastRecord: 保存件数=' + records.length);
}

// ★v3.5.5 修正時は既存レコードのタイムスタンプを更新せず、順序を維持
function touchLastRecord(userId, rowIndex, items) {
  const props = PropertiesService.getScriptProperties();
  const key = 'lastRecords_' + userId;
  const now = new Date().getTime();
  const THREE_DAYS = 3 * 24 * 60 * 60 * 1000;

  let records = [];
  const existing = props.getProperty(key);
  if (existing) {
    try {
      records = JSON.parse(existing);
      if (!Array.isArray(records)) records = [];
    } catch (e) {
      records = [];
    }
  }

  records = records.filter(r => (now - r.timestamp) < THREE_DAYS);

  const idx = records.findIndex(r => r.rowIndex === rowIndex);
  if (idx >= 0) {
    // 既存レコードの内容を更新（タイムスタンプは維持して順序を保つ）
    records[idx].items = items;
  } else {
    // 新規レコードとして追加
    records.unshift({ rowIndex: rowIndex, items: items, timestamp: now });
  }

  if (records.length > 20) records = records.slice(0, 20);

  props.setProperty(key, JSON.stringify(records));
  console.log('touchLastRecord: 保存件数=' + records.length);
}

function getLastRecord(userId) {
  const props = PropertiesService.getScriptProperties();
  const key = 'lastRecords_' + userId;
  const json = props.getProperty(key);
  if (!json) return null;

  try {
    const records = JSON.parse(json);
    if (!Array.isArray(records) || records.length === 0) return null;

    const now = new Date().getTime();
    const THREE_DAYS = 3 * 24 * 60 * 60 * 1000;

    const validRecords = records.filter(r => (now - r.timestamp) < THREE_DAYS);
    if (validRecords.length === 0) return null;

    const result = validRecords[0];
    console.log('getLastRecord: 最新記録 rowIndex=' + result.rowIndex);
    return result;
  } catch (e) {
    console.error('getLastRecord parse error:', e);
    return null;
  }
}

function findRecordByItem(userId, itemName) {
  const props = PropertiesService.getScriptProperties();
  const key = 'lastRecords_' + userId;
  const json = props.getProperty(key);
  if (!json) return null;

  try {
    const records = JSON.parse(json);
    if (!Array.isArray(records)) return null;

    const now = new Date().getTime();
    const THREE_DAYS = 3 * 24 * 60 * 60 * 1000;
    const validRecords = records.filter(r => (now - r.timestamp) < THREE_DAYS);

    for (const record of validRecords) {
      if (!record.items || !Array.isArray(record.items)) continue;
      const exactMatch = record.items.find(it => it.item === itemName);
      if (exactMatch) return { record: record, itemIndex: record.items.indexOf(exactMatch) };
    }

    for (const record of validRecords) {
      if (!record.items || !Array.isArray(record.items)) continue;
      const partialMatch = record.items.findIndex(it =>
        it.item.includes(itemName) || itemName.includes(it.item)
      );
      if (partialMatch >= 0) return { record: record, itemIndex: partialMatch };
    }

    return null;
  } catch (e) {
    console.error('findRecordByItem error:', e);
    return null;
  }
}

/**
 * ★v3.3 品目が見つからないとき、勝手に1品目目を書き換えない
 *   - 記録が1品目だけ → それとみなす
 *   - 記録が複数品目 → どれか聞き返す
 */
function resolveCorrectionTarget(lastRecord, correction, userId) {
  // ★v3.4.3 「AじゃなくてB」の変更前品目（A）が指定されていれば最優先で特定
  if (correction.oldCropName) {
    const exactOld = lastRecord.items.findIndex(it => it.item === correction.oldCropName);
    if (exactOld >= 0) return { needAsk: false, record: lastRecord, index: exactOld };

    const partialOld = lastRecord.items.findIndex(it =>
      it.item.includes(correction.oldCropName) ||
      correction.oldCropName.includes(it.item)
    );
    if (partialOld >= 0) return { needAsk: false, record: lastRecord, index: partialOld };

    const foundOld = findRecordByItem(userId, correction.oldCropName);
    if (foundOld) return { needAsk: false, record: foundOld.record, index: foundOld.itemIndex };
  }

  if (!correction.newCropName) {
    if (lastRecord.items.length > 1) {
      return { needAsk: true, record: lastRecord, index: -1 };
    }
    return { needAsk: false, record: lastRecord, index: 0 };
  }

  const exactIdx = lastRecord.items.findIndex(it => it.item === correction.newCropName);
  if (exactIdx >= 0) return { needAsk: false, record: lastRecord, index: exactIdx };

  const partialIdx = lastRecord.items.findIndex(it =>
    it.item.includes(correction.newCropName) ||
    correction.newCropName.includes(it.item)
  );
  if (partialIdx >= 0) return { needAsk: false, record: lastRecord, index: partialIdx };

  const found = findRecordByItem(userId, correction.newCropName);
  if (found) return { needAsk: false, record: found.record, index: found.itemIndex };

  // ここまで来たら「直したい品目」が記録に見つからない
  if (lastRecord.items.length === 1) {
    return { needAsk: false, record: lastRecord, index: 0 };
  }
  return { needAsk: true, record: lastRecord, index: -1 };
}

function buildItemListText(record) {
  return record.items.map(it => `・${it.item} ${it.quantity}${it.unit || '個'}`).join('\n');
}

function handleCorrectionReply(text, userId, replyToken, cfg) {
  console.log('handleCorrectionReply start. text=', text, 'userId=', userId);

  // ★v3.5.2 修正リプライ処理中も「入力中…」を表示
  showLoadingAnimation(userId, cfg.lineToken, 60);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    console.error('ロック取得失敗（修正リプライ）');
    replyToLine(replyToken, '混み合っています。少し時間をおいてもう一度送ってください。', cfg.lineToken);
    return;
  }

  try {
    const correction = parseCorrection(text);
    console.log('correction parsed:', JSON.stringify(correction));

    const lastRecord = getLastRecord(userId);
    const userInfo = getOrRegisterUser(userId, cfg.lineToken);
    const greeting = buildUserGreeting(userInfo);

    if (!lastRecord || !lastRecord.items || lastRecord.items.length === 0) {
      console.log('直前記録なし');
      replyToLine(replyToken,
        `${greeting}、修正できる直近3日以内の記録が見つかりません。\nまず写真またはテキストで記録を送ってください。`, cfg.lineToken);
      return;
    }

    const target = resolveCorrectionTarget(lastRecord, correction, userId);

    if (target.needAsk) {
      setPendingCorrection(userId, {
        rowIndex: lastRecord.rowIndex,
        correction: correction,
        timestamp: Date.now()
      });
      replyToLine(replyToken,
        `${greeting}、直前の記録に複数の品目があります。\nどの品目を修正しますか？品目名を送ってください。\n\n${buildItemListText(lastRecord)}`,
        cfg.lineToken);
      return;
    }

    const targetRecord = target.record;
    const targetIndex = target.index;
    const targetRow = targetRecord.rowIndex + targetIndex;
    const oldItem = targetRecord.items[targetIndex];
    if (!oldItem) {
      console.error('oldItemがnull');
      replyToLine(replyToken, `${greeting}、修正対象の記録が見つかりませんでした。`, cfg.lineToken);
      return;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const recordSheet = ss.getSheetByName(RECORD_SHEET);
    ensureUnitHeader(recordSheet);
    const rowRange = recordSheet.getRange(targetRow, 1, 1, 11);
    const rowValues = rowRange.getValues()[0];

    applyCorrectionToRow(rowValues, oldItem, correction);

    const finalCropName = stringify(rowValues[5]);
    const finalQuantity = parseNumber(rowValues[6]);
    const finalUnit = stringify(rowValues[10]) || oldItem.unit || '個';

    rowRange.setValues([rowValues]);

    const seasonTotals = calcAllItemSeasonTotals(recordSheet, userId, userInfo.plotNumber, [finalCropName], cfg.seasonStartDate);
    const totalWithCurrent = seasonTotals[finalCropName] || 0;

    const msg = `${greeting}、直前の記録を修正しました！\n\n` +
      `・${finalCropName}：${finalQuantity}${finalUnit}（通算 ${totalWithCurrent}${finalUnit}）\n\n` +
      `でカウントしました。\n\n` +
      `※別の収穫を追加したい場合は「キャベツ5個追加」のように「追加」をつけて送るか、10分経ってから送ってください。`;

    replyToLine(replyToken, msg, cfg.lineToken);

    targetRecord.items[targetIndex].item = finalCropName;
    targetRecord.items[targetIndex].quantity = finalQuantity;
    targetRecord.items[targetIndex].unit = finalUnit;
    touchLastRecord(userId, targetRecord.rowIndex, targetRecord.items);

  } catch (err) {
    console.error('handleCorrectionReplyエラー:', err);
    console.error('スタックトレース:', err.stack);
    try {
      const userInfo = getOrRegisterUser(userId, cfg.lineToken);
      const greeting = buildUserGreeting(userInfo);
      replyToLine(replyToken,
        `${greeting}、修正処理中にエラーが発生しました。\nこのLINEでお知らせください。\n\nエラー: ${err.message}`, cfg.lineToken);
    } catch (replyErr) {
      console.error('エラー返信も失敗:', replyErr);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * ★v3.3 行データへの修正適用を1か所にまとめた（A品/B品の比率維持つき）
 */
function applyCorrectionToRow(rowValues, oldItem, correction) {
  const finalCropName = correction.newCropName !== null ? correction.newCropName : oldItem.item;
  const finalUnit = correction.newUnit || oldItem.unit || '個';
  const finalQuantity = correction.newQuantity !== null ? correction.newQuantity : oldItem.quantity;

  if (correction.newCropName !== null) {
    rowValues[5] = correction.newCropName;
  }

  if (correction.newQuantity !== null) {
    const origGradeA = parseNumber(rowValues[7]);
    const origGradeB = parseNumber(rowValues[8]);
    const origTotal = origGradeA + origGradeB;

    rowValues[6] = correction.newQuantity;

    if (origTotal > 0 && origGradeA > 0 && origGradeB > 0) {
      const ratioA = origGradeA / origTotal;
      let newGradeA = Math.round(correction.newQuantity * ratioA);
      if (newGradeA > correction.newQuantity) newGradeA = correction.newQuantity;
      rowValues[7] = newGradeA;
      rowValues[8] = correction.newQuantity - newGradeA;
    } else if (origGradeA === 0 && origGradeB > 0) {
      rowValues[7] = 0;
      rowValues[8] = correction.newQuantity;
    } else {
      rowValues[7] = correction.newQuantity;
      rowValues[8] = 0;
    }
  }

  rowValues[10] = finalUnit;

  const originalMemo = stringify(rowValues[9]);
  const correctionNote = `修正: ${oldItem.item}${oldItem.quantity}${oldItem.unit || '個'}→${finalCropName}${finalQuantity}${finalUnit}`;
  rowValues[9] = originalMemo ? `${originalMemo} / ${correctionNote}` : correctionNote;
}

// ============================================
// 照会機能
// ============================================

/**
 * 照会テキストから日付を抽出（昨日・一昨日・今日・何月何日・M/D・YYYY/M/D）
 */
function parseQueryDate(text) {
  const normalized = text.replace(/[０-９]/g, ch =>
    String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)
  ).replace(/\u3000/g, ' ').replace(/追加/g, ' ');

  const now = new Date();
  const currentMonth = now.getMonth();

  if (normalized.includes('一昨日')) {
    return {
      date: new Date(now.getTime() - 2 * 24 * 60 * 60 * 1000),
      matchedText: '一昨日'
    };
  }
  if (normalized.includes('昨日')) {
    return {
      date: new Date(now.getTime() - 1 * 24 * 60 * 60 * 1000),
      matchedText: '昨日'
    };
  }
  if (normalized.includes('今日')) {
    return {
      date: new Date(now.getFullYear(), now.getMonth(), now.getDate()),
      matchedText: '今日'
    };
  }

  const ymdMatch = normalized.match(/(\d{4})[年\/\-](\d{1,2})[月\/\-](\d{1,2})日?/);
  if (ymdMatch) {
    return {
      date: new Date(parseInt(ymdMatch[1], 10), parseInt(ymdMatch[2], 10) - 1, parseInt(ymdMatch[3], 10)),
      matchedText: ymdMatch[0]
    };
  }

  const mdMatch = normalized.match(/(\d{1,2})月(\d{1,2})日/) || normalized.match(/(\d{1,2})\/(\d{1,2})/);
  if (mdMatch) {
    const inputMonth = parseInt(mdMatch[1], 10) - 1;
    const inputDay = parseInt(mdMatch[2], 10);
    if (inputMonth >= 0 && inputMonth <= 11 && inputDay >= 1 && inputDay <= 31) {
      let year = now.getFullYear();
      if (inputMonth > currentMonth) year -= 1;
      return {
        date: new Date(year, inputMonth, inputDay),
        matchedText: mdMatch[0]
      };
    }
  }

  return null;
}

/**
 * ★v3.3 「昨日収穫した分」など語尾のゆらぎも受け付け、雑談はスルー
 */
function isSummaryQuery(text) {
  const summaryWords = ['合計', '成績', '通算', '集計', 'いままで', '今まで', '私の', '自分の', '今月', '区画'];
  if (summaryWords.some(w => text.includes(w))) return true;

  const dateInfo = parseQueryDate(text);
  if (!dateInfo) return false;

  const normalized = text.replace(/[０-９]/g, ch =>
    String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)
  ).replace(/\u3000/g, ' ').replace(/追加/g, ' ');

  const rest = normalized
    .replace(dateInfo.matchedText, '')
    .replace(/^(?:の|分|は|に)/, '')
    .replace(/(?:の|分|記録|収穫|収穫分|収穫した分|とった分|採った分|確認|教えて|を教えて|ですか|です|かな|[。．！!？?\s])+$/g, '')
    .replace(/(?:収穫した|収穫|とった|採った)+$/g, '')
    .trim();

  return rest === '';
}

function getConfig() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG_SHEET);
  if (!sheet) throw new Error(`「${CONFIG_SHEET}」シートがありません`);

  const lastRow = Math.max(5, sheet.getLastRow());
  const vals = sheet.getRange(1, 1, lastRow, 2).getValues();
  const map = {};
  vals.forEach(r => { if (r[0]) map[r[0].toString().trim()] = r[1]; });

  let seasonStartDate = null;
  if (map['seasonStartDate']) {
    const d = new Date(map['seasonStartDate']);
    if (!isNaN(d.getTime())) seasonStartDate = d;
  }

  return {
    authToken: stringify(map['authToken']),
    lineToken: stringify(map['lineChannelToken'] || map['lineToken']),
    geminiKey: stringify(map['geminiApiKey'] || map['geminiKey']),
    seasonStartDate: seasonStartDate,
    adminUserId: stringify(map['adminUserId'])
  };
}

function getOrRegisterUser(userId, lineToken) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let userSheet = ss.getSheetByName(USER_SHEET);
  if (!userSheet) {
    userSheet = ss.insertSheet(USER_SHEET);
    userSheet.appendRow(['UserID', '区画番号', '氏名', 'LINE表示名']);
  }

  const lastRow = userSheet.getLastRow();
  if (lastRow >= 2) {
    const data = userSheet.getRange(2, 1, lastRow - 1, 4).getValues();
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] === userId) {
        const plot = stringify(data[i][1]);
        const name = stringify(data[i][2]) || stringify(data[i][3]) || '利用者';
        return { plotNumber: plot, name: name };
      }
    }
  }

  const displayName = fetchLineDisplayName(userId, lineToken);
  userSheet.appendRow([userId, '', '', displayName]);
  return { plotNumber: '', name: displayName };
}

function buildUserGreeting(userInfo) {
  const namePart = `${userInfo.name}さん`;
  return userInfo.plotNumber ? `${namePart}（${userInfo.plotNumber}区画）` : namePart;
}

function calcAllItemSeasonTotals(recordSheet, userId, plotNumber, itemNames, seasonStartDate) {
  const totals = {};
  itemNames.forEach(name => totals[name] = 0);

  const lastRow = recordSheet.getLastRow();
  if (lastRow < 2) return totals;

  const targetPlot = stringify(plotNumber);
  const usePlot = targetPlot !== '';

  const data = recordSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  for (let i = 0; i < data.length; i++) {
    const rowDate = new Date(data[i][0]);
    const rowUserId = data[i][2];
    const rowPlot = stringify(data[i][3]);
    const rowItem = stringify(data[i][5]);
    const rowTotal = parseNumber(data[i][6]);

    if (usePlot) {
      if (rowPlot !== targetPlot) continue;
    } else {
      if (rowUserId !== userId) continue;
    }

    if (seasonStartDate && rowDate < seasonStartDate) continue;
    if (totals.hasOwnProperty(rowItem)) {
      totals[rowItem] += rowTotal;
    }
  }
  return totals;
}

/**
 * ★v3.3 品目ごとの単位を拾う（K列。空なら「個」）
 */
function buildItemUnitMap(recordSheet) {
  const unitMap = {};
  const lastRow = recordSheet.getLastRow();
  if (lastRow < 2) return unitMap;

  const data = recordSheet.getRange(2, 1, lastRow - 1, 11).getValues();
  for (let i = 0; i < data.length; i++) {
    const item = stringify(data[i][5]);
    const unit = stringify(data[i][10]);
    if (item && unit) unitMap[item] = unit;
  }
  return unitMap;
}

function buildSummaryLines(itemTotals, unitMap) {
  return Object.keys(itemTotals)
    .map(item => `・${item}：${itemTotals[item]}${unitMap[item] || '個'}`)
    .join('\n');
}

/**
 * ★v3.3 合計行の単位。単位が混在しているのに「個」と書くと誤解を招くため、
 *   すべて同じ単位のときだけその単位を使い、混在時は「点」にする
 */
function buildTotalUnitLabel(itemTotals, unitMap) {
  const units = Object.keys(itemTotals).map(item => unitMap[item] || '個');
  const uniq = units.filter((u, i) => units.indexOf(u) === i);
  return uniq.length === 1 ? uniq[0] : '点';
}

function buildSeasonSummaryMessage(userId, userInfo, seasonStartDate, isMonthly, isPersonal, targetDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName(RECORD_SHEET);
  const greeting = buildUserGreeting(userInfo);
  const periodLabel = targetDate ? `${formatDateShort(targetDate)}の` : (isMonthly ? '今月の' : '今シーズンの');

  if (!recordSheet || recordSheet.getLastRow() < 2) {
    return `${greeting}、まだ収穫の記録がありません。\n収穫した野菜の写真を送ると自動で記録されます！`;
  }

  const unitMap = buildItemUnitMap(recordSheet);
  const lastRow = recordSheet.getLastRow();
  const data = recordSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const itemTotals = {};
  let grandTotal = 0;
  const now = new Date();

  for (let i = 0; i < data.length; i++) {
    const rowDate = new Date(data[i][0]);
    const rowUserId = data[i][2];
    const rowItem = stringify(data[i][5]);
    const rowTotal = parseNumber(data[i][6]);

    if (rowUserId !== userId) continue;

    if (targetDate) {
      if (rowDate.getFullYear() !== targetDate.getFullYear() ||
          rowDate.getMonth() !== targetDate.getMonth() ||
          rowDate.getDate() !== targetDate.getDate()) continue;
    } else {
      if (seasonStartDate && rowDate < seasonStartDate) continue;
      if (isMonthly && (rowDate.getFullYear() !== now.getFullYear() || rowDate.getMonth() !== now.getMonth())) continue;
    }

    itemTotals[rowItem] = (itemTotals[rowItem] || 0) + rowTotal;
    grandTotal += rowTotal;
  }

  const items = Object.keys(itemTotals);
  if (items.length === 0) {
    return `${greeting}、${periodLabel}記録はまだありません。\n野菜の写真を送ってみてくださいね！`;
  }

  const lines = buildSummaryLines(itemTotals, unitMap);
  const totalUnit = buildTotalUnitLabel(itemTotals, unitMap);
  return `${greeting}の${periodLabel}収穫成績です！\n\n${lines}\n\n合計 ${grandTotal}${totalUnit} 収穫しました。素晴らしいですね！`;
}

function buildPlotSummaryMessage(plotNumber, userName, seasonStartDate, isMonthly, targetDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName(RECORD_SHEET);
  const targetPlot = stringify(plotNumber);

  if (!targetPlot) {
    return `${userName}さん、区画番号が未設定のため区画の成績を表示できません。区画番号を送って登録してくださいね。`;
  }

  const greeting = `${userName}さん（${targetPlot}区画）`;
  const periodLabel = targetDate ? `${formatDateShort(targetDate)}の` : (isMonthly ? '今月の' : '今シーズンの');

  if (!recordSheet || recordSheet.getLastRow() < 2) {
    return `${greeting}、まだ収穫の記録がありません。`;
  }

  const unitMap = buildItemUnitMap(recordSheet);
  const lastRow = recordSheet.getLastRow();
  const data = recordSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const itemTotals = {};
  let grandTotal = 0;
  const now = new Date();

  for (let i = 0; i < data.length; i++) {
    const rowDate = new Date(data[i][0]);
    const rowPlot = stringify(data[i][3]);
    const rowItem = stringify(data[i][5]);
    const rowTotal = parseNumber(data[i][6]);

    if (rowPlot !== targetPlot) continue;

    if (targetDate) {
      if (rowDate.getFullYear() !== targetDate.getFullYear() ||
          rowDate.getMonth() !== targetDate.getMonth() ||
          rowDate.getDate() !== targetDate.getDate()) continue;
    } else {
      if (seasonStartDate && rowDate < seasonStartDate) continue;
      if (isMonthly && (rowDate.getFullYear() !== now.getFullYear() || rowDate.getMonth() !== now.getMonth())) continue;
    }

    itemTotals[rowItem] = (itemTotals[rowItem] || 0) + rowTotal;
    grandTotal += rowTotal;
  }

  const items = Object.keys(itemTotals);
  if (items.length === 0) {
    return `${greeting}の${periodLabel}記録はまだありません。`;
  }

  const lines = buildSummaryLines(itemTotals, unitMap);
  const totalUnit = buildTotalUnitLabel(itemTotals, unitMap);
  return `${greeting}の${periodLabel}収穫成績です！\n\n${lines}\n\n合計 ${grandTotal}${totalUnit} 収穫しました。素晴らしいですね！`;
}

function isDuplicate(sheet, messageId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const checkRows = Math.min(200, lastRow - 1);
  const startRow = lastRow - checkRows + 1;
  const vals = sheet.getRange(startRow, 2, checkRows, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (vals[i][0] === messageId) return true;
  }
  return false;
}

function fetchLineImage(messageId, token) {
  const url = `https://api-data.line.me/v2/bot/message/${messageId}/content`;
  const res = UrlFetchApp.fetch(url, {
    headers: { 'Authorization': 'Bearer ' + token },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error(`LINE画像API HTTP${res.getResponseCode()}: ${res.getContentText()}`);
  }
  return res.getBlob();
}

function fetchLineDisplayName(userId, token) {
  try {
    const url = `https://api.line.me/v2/bot/profile/${userId}`;
    const res = UrlFetchApp.fetch(url, {
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) {
      return JSON.parse(res.getContentText()).displayName || '利用者';
    }
  } catch (e) {
    console.warn('プロフィール取得失敗:', e);
  }
  return '利用者';
}

function analyzeWithGemini(base64Image, mimeType, apiKey, useFallback) {
  // ★v3.5.12 Heliumを優先、429/500/503でFlash-Liteに自動フォールバック
  // thinkingLevel: LOW で精度と速度のバランスを取る（MINIMALに変更可）
  const model = useFallback ? 'gemini-3.5-flash-lite' : 'gemini-helium';
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${apiKey}`;

  const prompt = `あなたは市民農園の収穫記録を支援する優しいAIです。
写真を見て、まず「収穫された野菜・果物（カゴ、コンテナ、テーブル、地面などの上に並んだ収穫物）」が写っているかを判定してください。

【重要ルール】
1. 畑に植わったままの植物、設備の故障（水道・柵など）、書類、風景、人物など「収穫済みの農作物以外」が写っている場合は、必ず isCrop を false にして items を空配列 [] にしてください。
2. 収穫済みの農作物が写っている場合は isCrop を true にし、写っているすべての品目を漏らさずリストアップして個数（または本数・玉・束・株）を数えてください。
   - 品目名は一般的なカタカナまたは漢字で統一（例：キャベツ、ニンジン、ダイコン、カブ、ブロッコリー、チンゲンサイ、小松菜、トマト、キュウリ）。
   - 付属の葉や茎は本体とまとめて1個（または1本・1玉など）としてカウントしてください。キャベツの外葉や大根の葉など、本体に付いているものは別品目にしないでください。
   - 葉物野菜（小松菜・ほうれん草・チンゲンサイ・水菜・ルッコラなど）のまとまりは「株」で数えてください。
   - 大根・ニンジンなど根菜は「本」、キャベツ・カブなどは「玉」で数えてください。
   - gradeA: 形が整い、色づきが良く、傷や曲がりが少ないもの
   - gradeB: 曲がり、小さな傷、色ムラ、不揃いなもの
3. 【色・品種の区別】色や品種が異なるものは必ず別品目として区別してカウントしてください。
   - 「ナス」と「白ナス」は別品目です
   - 赤いミニトマトは「ミニトマト赤」、黄色いミニトマトは「ミニトマト黄」と記録してください
   - 緑色のズッキーニは「ズッキーニ緑」、黄色いズッキーニは「ズッキーニ黄」と記録してください
   - 紫色のナスは「ナス」、白いナスは「白ナス」と記録してください
   - 白いカブは「カブ」、紫がかったカブ（あやめカブ）は「あやめカブ」と記録してください
   - 普通の緑の水菜は「水菜」、赤っぽい水菜（紅水菜）は「紅水菜」と記録してください
   - ピーマンは赤・緑を区別せず「ピーマン」と記録してください
   - 甘とうがらしは赤・緑を区別せず「甘とうがらし」と記録してください
4. 【大根の品種区別】大根は品種・形・色で区別してください。
   - 上部が緑で下部が白い大根は「青首大根」
   - 細くて真っ直ぐな形の大根は「練馬大根」
   - 下部がぼってりと太い大根は「三浦大根」
   - 丸くて大きい形の大根は「聖護院大根」
   - 皮が赤い大根は「赤大根」
   - それ以外の白い普通の大根は「大根」と記録してください
5. overallComment には、利用者さんが読んで嬉しくなるような、短く温かい一言コメント（30文字以内）を入れてください。

必ず以下のJSON形式のみで返してください。マークダウン記号は一切含めないでください。
{
  "isCrop": true,
  "items": [
    {"item": "白ナス", "total": 1, "unit": "本", "gradeA": 1, "gradeB": 0, "note": "白くて立派"},
    {"item": "ミニトマト黄", "total": 5, "unit": "個", "gradeA": 5, "gradeB": 0, "note": "黄色が鮮やか"}
  ],
  "overallComment": "色とりどりの立派なお野菜がたくさん採れましたね！"
}`;

  // モデルごとの推奨 generationConfig を出し分け
  // gemini-helium: temperatureは無視される（固定1.0）ので外す。thinkingLevelで速度調整。
  // gemini-3.5-flash-lite: temperature 0.1 で安定したJSON出力
  const generationConfig = useFallback
    ? {
        responseMimeType: 'application/json',
        temperature: 0.1
      }
    : {
        responseMimeType: 'application/json',
        thinkingConfig: { thinkingLevel: 'LOW' }
        // 速度最優先なら 'LOW' → 'MINIMAL' に変更可
      };

  const payload = {
    contents: [{
      parts: [
        { text: prompt },
        { inline_data: { mime_type: mimeType, data: base64Image } }
      ]
    }],
    generationConfig: generationConfig
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();

  // ★v3.5.14 Helium で 200 以外の全エラー時に Flash-Lite へ自動フォールバック
  // （将来の仕様変更や予期せぬエラーでも解析が止まらない）
  if (code !== 200 && !useFallback) {
    const errBody = res.getContentText().slice(0, 500);
    console.warn(`${model} HTTP${code} のため Flash-Lite にフォールバック: ${errBody}`);
    return analyzeWithGemini(base64Image, mimeType, apiKey, true);
  }

  if (code !== 200) {
    throw new Error(`Gemini API(${model}) HTTP${code}: ${res.getContentText()}`);
  }

  console.log(`Gemini解析成功: model=${model}`);

  const data = JSON.parse(res.getContentText());
  const candidate = data.candidates && data.candidates[0];
  const parts = candidate && candidate.content && candidate.content.parts;
  if (!Array.isArray(parts) || parts.length === 0) {
    throw new Error('Geminiレスポンス構造が不正: ' + JSON.stringify(data));
  }

  // ★思考パート(thought: true)を除外して回答テキストを安全に取得
  const answerPart = parts.find(p => !p.thought && typeof p.text === 'string') || parts[0];
  const text = answerPart && answerPart.text;
  if (!text) {
    throw new Error('Geminiレスポンスにテキストがありません: ' + JSON.stringify(data));
  }

  let parsed;
  try {
    parsed = JSON.parse(text);
  } catch (e) {
    const cleaned = text.replace(/```json?/g, '').replace(/```/g, '').trim();
    parsed = JSON.parse(cleaned);
  }

  const items = Array.isArray(parsed.items) ? parsed.items.map(it => ({
    item: stringify(it.item) || '野菜',
    total: parseNumber(it.total),
    unit: stringify(it.unit) || '個',
    gradeA: parseNumber(it.gradeA),
    gradeB: parseNumber(it.gradeB),
    note: stringify(it.note) ? `${stringify(it.note)} [${model}]` : `[${model}]`
  })).filter(it => it.total > 0) : [];

  return {
    isCrop: Boolean(parsed.isCrop) && items.length > 0,
    items: items,
    overallComment: stringify(parsed.overallComment) || 'いつも素敵な収穫ですね！'
  };
}

function claimEventOnce(eventId, replyToken, lineToken) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(5000)) {
      console.error('二重登録防止ロック取得失敗:', eventId);
      if (replyToken && lineToken) {
        try {
          replyToLine(replyToken, '混み合っています。少し時間をおいてもう一度送ってください。', lineToken);
        } catch (e) {
          console.error('混み合い返信失敗:', e);
        }
      }
      return false;
    }
    const cache = CacheService.getScriptCache();
    const key = 'evt_' + eventId;
    if (cache.get(key) !== null) {
      return false; // 既に処理済み
    }
    cache.put(key, '1', 21600); // 最大6時間
    return true; // 初回処理
  } finally {
    lock.releaseLock();
  }
}

function releaseEvent(eventId) {
  try {
    CacheService.getScriptCache().remove('evt_' + eventId);
    console.log('releaseEvent: キャッシュ解除 ' + eventId);
  } catch (e) {
    console.error('releaseEvent失敗:', e);
  }
}

function showLoadingAnimation(userId, token, loadingSeconds) {
  try {
    const url = 'https://api.line.me/v2/bot/chat/loading/start';
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': 'Bearer ' + token
      },
      payload: JSON.stringify({
        chatId: userId,
        loadingSeconds: loadingSeconds || 60
      }),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code !== 200 && code !== 202) {
      console.error(`loadingAnimation HTTP${code}: ${res.getContentText()}`);
    } else {
      console.log('loadingAnimation 開始成功:', userId);
    }
  } catch (err) {
    // 演出用APIなので失敗しても本処理を止めない
    console.warn('loadingAnimation 例外（続行します）:', err);
  }
}

function replyToLine(replyToken, text, token) {
  const url = 'https://api.line.me/v2/bot/message/reply';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + token
    },
    payload: JSON.stringify({
      replyToken: replyToken,
      messages: [{ type: 'text', text: text }]
    }),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() !== 200) {
    throw new Error(`LINE返信HTTP${res.getResponseCode()}: ${res.getContentText()}`);
  }
}

function parseHarvestText(text) {
  let cleanText = text.replace(/[０-９]/g, function(ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
  }).replace(/\u3000/g, ' ').replace(/追加/g, ' ');

  // 等級判定＆除去
  let grade = 'A';
  if (/[BＢ]品/i.test(cleanText)) {
    grade = 'B';
    cleanText = cleanText.replace(/[BＢ]品/gi, ' ');
  } else if (/[AＡ]品/i.test(cleanText)) {
    cleanText = cleanText.replace(/[AＡ]品/gi, ' ');
  }

  // 日付判定＆除去
  let date = new Date();
  const now = new Date();
  const currentMonth = now.getMonth();
  let dateParsed = false;

  if (cleanText.includes('一昨日')) {
    date = new Date(now.getTime() - 2 * 24 * 60 * 60 * 1000);
    cleanText = cleanText.replace(/一昨日/g, ' ');
    dateParsed = true;
  } else if (cleanText.includes('昨日')) {
    date = new Date(now.getTime() - 1 * 24 * 60 * 60 * 1000);
    cleanText = cleanText.replace(/昨日/g, ' ');
    dateParsed = true;
  }

  if (!dateParsed) {
    const ymdKanjiMatch = cleanText.match(/(\d{4})年(\d{1,2})月(\d{1,2})日/);
    const ymdSlashMatch = cleanText.match(/(\d{4})\/(\d{1,2})\/(\d{1,2})/);
    const ymdDashMatch = cleanText.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);

    if (ymdKanjiMatch) {
      date = new Date(parseInt(ymdKanjiMatch[1], 10), parseInt(ymdKanjiMatch[2], 10) - 1, parseInt(ymdKanjiMatch[3], 10));
      cleanText = cleanText.replace(ymdKanjiMatch[0], ' ');
      dateParsed = true;
    } else if (ymdSlashMatch) {
      date = new Date(parseInt(ymdSlashMatch[1], 10), parseInt(ymdSlashMatch[2], 10) - 1, parseInt(ymdSlashMatch[3], 10));
      cleanText = cleanText.replace(ymdSlashMatch[0], ' ');
      dateParsed = true;
    } else if (ymdDashMatch) {
      date = new Date(parseInt(ymdDashMatch[1], 10), parseInt(ymdDashMatch[2], 10) - 1, parseInt(ymdDashMatch[3], 10));
      cleanText = cleanText.replace(ymdDashMatch[0], ' ');
      dateParsed = true;
    }
  }

  if (!dateParsed) {
    const mdyMatch = cleanText.match(/(\d{1,2})\/(\d{1,2})/);
    const mdMatch = cleanText.match(/(\d{1,2})月(\d{1,2})日/);

    let inputMonth = -1;
    let inputDay = -1;

    if (mdyMatch) {
      inputMonth = parseInt(mdyMatch[1], 10) - 1;
      inputDay = parseInt(mdyMatch[2], 10);
      cleanText = cleanText.replace(mdyMatch[0], ' ');
    } else if (mdMatch) {
      inputMonth = parseInt(mdMatch[1], 10) - 1;
      inputDay = parseInt(mdMatch[2], 10);
      cleanText = cleanText.replace(mdMatch[0], ' ');
    }

    if (inputMonth >= 0) {
      let year = now.getFullYear();
      if (inputMonth > currentMonth) {
        year = year - 1;
      }
      date = new Date(year, inputMonth, inputDay);
      dateParsed = true;
    }
  }

  // 品目・個数・単位抽出
  const match = cleanText.match(/([ぁ-んァ-ンー々ヶ一-龥a-zA-Z]+)\s*(\d+)\s*(個|コ|株|本|玉|袋|房|束|kg|キロ|g|グラム)/i);
  if (!match) return null;

  let cropName = match[1].trim();
  const prefixes = ['今日', '先週', '今週', '先月', '今月', 'おはよう', 'こんにちは', 'こんばんは', '収穫'];
  for (const p of prefixes) {
    if (cropName.startsWith(p)) {
      cropName = cropName.slice(p.length).trim();
      if (cropName.startsWith('は') || cropName.startsWith('の')) {
        cropName = cropName.slice(1).trim();
      }
      break;
    }
  }
  cropName = cropName.replace(/([ァ-ンー一-龥])[はをがも]$/, '$1');

  if (!cropName) return null;

  return {
    cropName: cropName,
    quantity: parseInt(match[2], 10),
    unit: match[3],
    grade: grade,
    date: date,
    dateSpecified: dateParsed
  };
}

function formatDateShort(date) {
  const d = new Date(date);
  return (d.getMonth() + 1) + '/' + d.getDate();
}

function stringify(v) {
  return v ? v.toString().trim() : '';
}

function parseNumber(v) {
  if (v === null || v === undefined || v === '') return 0;
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}


// ============================================
// 修正リプライ聞き返し待機管理
// ============================================

function getPendingCorrection(userId) {
  const key = 'pendingCorrection_' + userId;
  const raw = PropertiesService.getScriptProperties().getProperty(key);
  if (!raw) return null;
  try {
    const data = JSON.parse(raw);
    if (Date.now() - data.timestamp > 300000) {
      PropertiesService.getScriptProperties().deleteProperty(key);
      return null;
    }
    return data;
  } catch (e) {
    PropertiesService.getScriptProperties().deleteProperty(key);
    return null;
  }
}

function setPendingCorrection(userId, data) {
  const key = 'pendingCorrection_' + userId;
  PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(data));
}

function clearPendingCorrection(userId) {
  const key = 'pendingCorrection_' + userId;
  PropertiesService.getScriptProperties().deleteProperty(key);
}

function handlePendingCorrectionReply(text, userId, replyToken, cfg, pending) {
  console.log('handlePendingCorrectionReply start. text=', text, 'pending=', JSON.stringify(pending));
  const userInfo = getOrRegisterUser(userId, cfg.lineToken);
  const greeting = buildUserGreeting(userInfo);

  const lastRecord = getLastRecord(userId);
  if (!lastRecord || !lastRecord.items || lastRecord.items.length === 0) {
    clearPendingCorrection(userId);
    replyToLine(replyToken,
      `${greeting}、修正できる直近3日以内の記録が見つかりません。\nまず写真またはテキストで記録を送ってください。`, cfg.lineToken);
    return;
  }

  const cropName = text.trim();
  let targetIndex = lastRecord.items.findIndex(it => it.item === cropName);
  if (targetIndex < 0) {
    targetIndex = lastRecord.items.findIndex(it =>
      it.item.includes(cropName) || cropName.includes(it.item)
    );
  }

  if (targetIndex < 0) {
    replyToLine(replyToken,
      `${greeting}、「${cropName}」に該当する品目が見つかりませんでした。\nもう一度品目名を送ってください。\n\n${buildItemListText(lastRecord)}`,
      cfg.lineToken);
    return;
  }

  clearPendingCorrection(userId);
  const correction = pending.correction;
  const targetRecord = lastRecord;
  const oldItem = targetRecord.items[targetIndex];

  if (!oldItem) {
    replyToLine(replyToken, `${greeting}、修正対象の記録が見つかりませんでした。`, cfg.lineToken);
    return;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    replyToLine(replyToken, '混み合っています。少し時間をおいてもう一度送ってください。', cfg.lineToken);
    return;
  }

  try {
    const targetRow = targetRecord.rowIndex + targetIndex;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const recordSheet = ss.getSheetByName(RECORD_SHEET);
    ensureUnitHeader(recordSheet);
    const rowRange = recordSheet.getRange(targetRow, 1, 1, 11);
    const rowValues = rowRange.getValues()[0];

    applyCorrectionToRow(rowValues, oldItem, correction);

    const finalCropName = stringify(rowValues[5]);
    const finalQuantity = parseNumber(rowValues[6]);
    const finalUnit = stringify(rowValues[10]) || oldItem.unit || '個';

    rowRange.setValues([rowValues]);

    const seasonTotals = calcAllItemSeasonTotals(recordSheet, userId, userInfo.plotNumber, [finalCropName], cfg.seasonStartDate);
    const totalWithCurrent = seasonTotals[finalCropName] || 0;

    const replyMsg = `${greeting}、修正しました！\n\n` +
      `・${finalCropName}：${finalQuantity}${finalUnit}（通算 ${totalWithCurrent}${finalUnit}）\n\n` +
      `でカウントしました。`;

    replyToLine(replyToken, replyMsg, cfg.lineToken);

    targetRecord.items[targetIndex].item = finalCropName;
    targetRecord.items[targetIndex].quantity = finalQuantity;
    targetRecord.items[targetIndex].unit = finalUnit;
    touchLastRecord(userId, targetRecord.rowIndex, targetRecord.items);

    console.log('handlePendingCorrectionReply success');
  } catch (err) {
    console.error('handlePendingCorrectionReplyエラー:', err);
    replyToLine(replyToken, `${greeting}、修正中にエラーが発生しました。`, cfg.lineToken);
  } finally {
    lock.releaseLock();
  }
}
