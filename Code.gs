/**
 * ============================================
 * 市民農園 収穫記録 Bot（複数品目・月別照会対応・完全版）
 * ============================================
 */

const CONFIG_SHEET = '設定';
const USER_SHEET   = '利用者名簿';
const RECORD_SHEET = '収穫記録';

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
 * 実処理
 */
function processEvent(e) {
  const authToken = e.parameter && e.parameter.authToken ? e.parameter.authToken : '';
  const cfg = getConfig();

  if (!cfg.authToken || cfg.authToken !== authToken) {
    console.error('認証失敗: authToken不一致');
    return;
  }
  if (!cfg.lineToken || !cfg.geminiKey) {
    console.error('設定不足: lineTokenまたはgeminiApiKey未設定');
    return;
  }
  if (!e.postData || !e.postData.contents) return;

  const body = JSON.parse(e.postData.contents);
  const event = body.events && body.events[0];
  if (!event || event.type !== 'message') return;

  const replyToken = event.replyToken;
  const userId = (event.source && event.source.userId) ? event.source.userId : '';
  if (!replyToken || !userId) return;

  // --- テキストメッセージ（「合計」「成績」「◯月」「◯年◯月」などの照会対応） ---
  if (event.message.type === 'text') {
    const text = (event.message.text || '').trim();

    // 「合計」「成績」
    if (/^(合計|成績|通算|集計|いままで|今まで)$/.test(text)) {
      const userInfo = getOrRegisterUser(userId, cfg.lineToken);
      const summaryMsg = buildSeasonSummaryMessage(userId, userInfo, cfg.seasonStartDate);
      replyToLine(replyToken, summaryMsg, cfg.lineToken);
      return;
    }

    // 「今月」「先月」「◯月」「◯年◯月」「令和◯年◯月」
    const simpleMonthMatch = text.match(/^(今月|先月|(\d{1,2})月)$/);
    const yearMonthMatch = text.match(/^((\d{4})年|(\d{2})年|(令和|R|r)(\d{1,2})年)(\d{1,2})月$/);

    if (simpleMonthMatch || yearMonthMatch) {
      const userInfo = getOrRegisterUser(userId, cfg.lineToken);
      let monthMsg;

      if (simpleMonthMatch) {
        monthMsg = buildMonthlySummaryMessage(userId, userInfo, simpleMonthMatch[1], null, null, simpleMonthMatch[2]);
      } else {
        const era = yearMonthMatch[4] ? 'reiwa' : null;
        const yearInput = yearMonthMatch[2] || yearMonthMatch[3] || yearMonthMatch[5];
        const monthInput = yearMonthMatch[6];
        monthMsg = buildMonthlySummaryMessage(userId, userInfo, null, yearInput, era, monthInput);
      }

      replyToLine(replyToken, monthMsg, cfg.lineToken);
      return;
    }

    // それ以外のテキストはスルーして人間が対応
    return;
  }

  // --- 画像メッセージ以外はスルー ---
  if (event.message.type !== 'image') return;

  const messageId = event.message.id;
  if (!messageId) return;

  // --- ロック取得（同時送信・再送対策） ---
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    console.error('ロック取得失敗');
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const recordSheet = ss.getSheetByName(RECORD_SHEET);
    if (!recordSheet) throw new Error(`「${RECORD_SHEET}」シートが見つかりません`);

    // 重複チェック（Webhook再送対策）
    if (isDuplicate(recordSheet, messageId)) {
      console.log(`重複messageIdをスキップ: ${messageId}`);
      return;
    }

    // 1. LINEから画像取得
    let imageBlob;
    try {
      imageBlob = fetchLineImage(messageId, cfg.lineToken);
    } catch (err) {
      console.error('画像取得失敗:', err);
      replyToLine(replyToken, '写真の読み込みに失敗しました。もう一度送ってみてください。', cfg.lineToken);
      return;
    }

    // 2. Gemini解析（複数品目対応・収穫物判定付き）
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

    // 3. 収穫物以外（水道漏れ・書類・風景など）は一言返信して終了
    if (!result.isCrop || !result.items || result.items.length === 0) {
      console.log(`収穫物以外の画像のためスルー: messageId=${messageId}`);
      replyToLine(replyToken,
        '収穫物の写真ではないようです。管理人へ直接ご連絡ください。', cfg.lineToken);
      return;
    }

    // 4. 利用者名簿から区画番号・氏名を取得（未登録なら自動仮登録）
    const userInfo = getOrRegisterUser(userId, cfg.lineToken);
    const now = new Date();

    // 5. 今回記録する品目名のリストを準備
    const itemNames = result.items.map(c => c.item);

    // 6. 書き込み前に既存データの今シーズン通算を1回のスキャンで計算
    const seasonTotals = calcAllItemSeasonTotals(recordSheet, userId, itemNames, cfg.seasonStartDate);

    // 7. 検出された全品目を「収穫記録」シートへ1行ずつ書き込み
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
      crop.note
    ]);

    const startRow = recordSheet.getLastRow() + 1;
    recordSheet.getRange(startRow, 1, rowsToAppend.length, 10).setValues(rowsToAppend);

    // 8. 返信メッセージ組み立て（既存通算 + 今回分）
    const itemLines = result.items.map(crop => {
      const unit = crop.unit || '個';
      const totalWithCurrent = (seasonTotals[crop.item] || 0) + crop.total;
      return `・${crop.item}：${crop.total}${unit}（通算 ${totalWithCurrent}${unit}）`;
    }).join('\n');

    // 9. お年寄り向けの優しい完了メッセージを作成して返信
    const greeting = buildUserGreeting(userInfo);
    const msg = `${greeting}、お疲れ様です！\n` +
      `以下の内容で記録しました。\n\n` +
      `${itemLines}\n\n` +
      `${result.overallComment}`;

    replyToLine(replyToken, msg.trim(), cfg.lineToken);

  } catch (err) {
    console.error('処理エラー:', err);
    try {
      replyToLine(replyToken, '記録中にエラーが起きました。管理人までお知らせください。', cfg.lineToken);
    } catch (replyErr) {
      console.error('エラー返信も失敗:', replyErr);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * 設定読み込み
 */
function getConfig() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG_SHEET);
  if (!sheet) throw new Error(`「${CONFIG_SHEET}」シートがありません`);

  const lastRow = Math.max(4, sheet.getLastRow());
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
    seasonStartDate: seasonStartDate
  };
}

/**
 * 利用者名簿の検索＆未登録時の自動仮登録
 */
function getOrRegisterUser(userId, lineToken) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let userSheet = ss.getSheetByName(USER_SHEET);
  if (!userSheet) {
    userSheet = ss.insertSheet(USER_SHEET);
    userSheet.appendRow(['UserID', '区画番号', '氏名', 'LINE表示名（自動メモ）']);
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

/**
 * 返信用の宛名組み立て
 */
function buildUserGreeting(userInfo) {
  const namePart = `${userInfo.name}さん`;
  return userInfo.plotNumber ? `${namePart}（${userInfo.plotNumber}区画）` : namePart;
}

/**
 * 全品目の今シーズン通算を1回のスキャンで計算（パフォーマンス改善版）
 */
function calcAllItemSeasonTotals(recordSheet, userId, itemNames, seasonStartDate) {
  const totals = {};
  itemNames.forEach(name => totals[name] = 0);

  const lastRow = recordSheet.getLastRow();
  if (lastRow < 2) return totals;

  const data = recordSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  for (let i = 0; i < data.length; i++) {
    const rowDate = new Date(data[i][0]);
    const rowUserId = data[i][2];
    const rowItem = stringify(data[i][5]);
    const rowTotal = parseNumber(data[i][6]);

    if (rowUserId !== userId) continue;
    if (seasonStartDate && rowDate < seasonStartDate) continue;
    if (totals.hasOwnProperty(rowItem)) {
      totals[rowItem] += rowTotal;
    }
  }
  return totals;
}

/**
 * 「合計」と送られたときの全品目通算メッセージ作成
 */
function buildSeasonSummaryMessage(userId, userInfo, seasonStartDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName(RECORD_SHEET);
  const greeting = buildUserGreeting(userInfo);

  if (!recordSheet || recordSheet.getLastRow() < 2) {
    return `${greeting}、まだ収穫の記録がありません。\n収穫した野菜の写真を送ると自動で記録されます！`;
  }

  const lastRow = recordSheet.getLastRow();
  const data = recordSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const itemTotals = {};
  let grandTotal = 0;

  for (let i = 0; i < data.length; i++) {
    const rowDate = new Date(data[i][0]);
    const rowUserId = data[i][2];
    const rowItem = stringify(data[i][5]);
    const rowTotal = parseNumber(data[i][6]);

    if (rowUserId !== userId) continue;
    if (seasonStartDate && rowDate < seasonStartDate) continue;

    itemTotals[rowItem] = (itemTotals[rowItem] || 0) + rowTotal;
    grandTotal += rowTotal;
  }

  const items = Object.keys(itemTotals);
  if (items.length === 0) {
    return `${greeting}、今シーズンの記録はまだありません。\n野菜の写真を送ってみてくださいね！`;
  }

  const lines = items.map(item => `・${item}：${itemTotals[item]}個`).join('\n');
  return `${greeting}の今シーズンの収穫成績です！\n\n${lines}\n\n合計 ${grandTotal}個 収穫しました。素晴らしいですね！`;
}

/**
 * 「◯月」「◯年◯月」「令和◯年◯月」と送られたときの月別収穫メッセージ作成
 */
function buildMonthlySummaryMessage(userId, userInfo, target, yearInput, era, monthNumStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName(RECORD_SHEET);
  const greeting = buildUserGreeting(userInfo);

  if (!recordSheet || recordSheet.getLastRow() < 2) {
    return `${greeting}、まだ収穫の記録がありません。`;
  }

  const now = new Date();
  let targetYear;
  let targetMonth;

  // --- 年月の算出 ---
  if (target === '今月') {
    targetYear = now.getFullYear();
    targetMonth = now.getMonth();
  } else if (target === '先月') {
    targetYear = now.getFullYear();
    targetMonth = now.getMonth() - 1;
    if (targetMonth < 0) {
      targetMonth = 11;
      targetYear -= 1;
    }
  } else {
    targetMonth = parseNumber(monthNumStr) - 1;
    if (isNaN(targetMonth) || targetMonth < 0 || targetMonth > 11) {
      return `${greeting}、月の指定が分かりませんでした。「12月」のように送ってください。`;
    }

    if (yearInput) {
      if (era === 'reiwa') {
        const reiwaYear = parseNumber(yearInput);
        if (reiwaYear < 1) {
          return `${greeting}、和暦の年の指定が分かりませんでした。`;
        }
        targetYear = 2018 + reiwaYear;
      } else if (yearInput.length === 4) {
        targetYear = parseNumber(yearInput);
      } else if (yearInput.length === 2) {
        const yy = parseNumber(yearInput);
        targetYear = yy >= 30 ? 1900 + yy : 2000 + yy;
      } else {
        targetYear = parseNumber(yearInput);
      }
    } else {
      targetYear = now.getFullYear();
      if (targetMonth > now.getMonth()) {
        targetYear -= 1;
      }
    }
  }

  // --- 集計 ---
  const data = recordSheet.getRange(2, 1, recordSheet.getLastRow() - 1, 7).getValues();
  const itemTotals = {};
  let grandTotal = 0;

  for (let i = 0; i < data.length; i++) {
    const rowDate = new Date(data[i][0]);
    const rowUserId = data[i][2];
    const rowItem = stringify(data[i][5]);
    const rowTotal = parseNumber(data[i][6]);

    if (rowUserId !== userId) continue;
    if (rowDate.getFullYear() !== targetYear || rowDate.getMonth() !== targetMonth) continue;

    itemTotals[rowItem] = (itemTotals[rowItem] || 0) + rowTotal;
    grandTotal += rowTotal;
  }

  const items = Object.keys(itemTotals);
  if (items.length === 0) {
    return `${greeting}、${targetYear}年${targetMonth + 1}月の収穫記録はありませんでした。`;
  }

  const lines = items.map(item => `・${item}：${itemTotals[item]}個`).join('\n');
  return `${greeting}の${targetMonth + 1}月の収穫記録です！\n\n${lines}\n\n合計 ${grandTotal}個 収穫しました。`;
}

/**
 * 重複messageIdチェック（直近200行）
 */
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

/**
 * LINE画像取得
 */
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

/**
 * LINE表示名取得
 */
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

/**
 * Gemini解析（gemini-3.5-flash-lite使用・複数品目対応）
 */
function analyzeWithGemini(base64Image, mimeType, apiKey) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${apiKey}`;

    const prompt = `あなたは市民農園の収穫記録を支援する優しいAIです。
写真を見て、まず「収穫された野菜・果物」が写っているかを判定してください。

【重要ルール】
1. 畑や株に植わったままの植物、設備の故障（水道・柵など）、書類、風景、人物など「収穫済みの農作物が写っていないもの」の場合は、必ず isCrop を false にして items を空配列 [] にしてください。収穫物はカゴ、コンテナ、テーブル、地面などの上に並んだ状態のものを対象とします。
2. 収穫済みの農作物が写っている場合は isCrop を true にし、写っているすべての品目を漏らさずリストアップして個数（または本数・玉・束・株）を数えてください。
   - 品目名は一般的なカタカナまたは漢字で統一（例：キャベツ、ニンジン、ダイコン、カブ、ブロッコリー、チンゲンサイ、小松菜、トマト、ミニトマト、キュウリ、ズッキーニ）。
   - 同じ野菜でも色やサイズが明確に異なる場合は別品目としてリストアップしてください。例：赤い大玉トマトと黄色いミニトマトは「トマト」と「ミニトマト（黄）」として別々にカウント。赤と黄のミニトマトが混ざっている場合は「ミニトマト（赤）」「ミニトマト（黄）」として分けてください。ズッキーニも緑と黄色が混ざっている場合は「ズッキーニ（緑）」「ズッキーニ（黄）」として分けてください。
   - 付属の葉や茎は本体とまとめて1個（または1本・1玉など）としてカウントしてください。キャベツの外葉や大根の葉など、本体に付いているものは別品目にしないでください。
   - 葉物野菜（小松菜・ほうれん草・チンゲンサイなど）のまとまりは「束」または「株」で数えてください。
   - gradeA: 形が整い、色づきが良く、傷や曲がりが少ないもの
   - gradeB: 曲がり、小さな傷、色ムラ、不揃いなもの
3. overallComment には、お年寄りの利用者さんが読んで嬉しくなるような、短く温かい一言コメント（30文字以内）を入れてください。

必ず以下のJSON形式のみで返してください。マークダウン記号は一切含めないでください。
{
  "isCrop": true,
  "items": [
    {"item": "トマト", "total": 5, "unit": "玉", "gradeA": 5, "gradeB": 0, "note": "赤く熟しています"},
    {"item": "ミニトマト（黄）", "total": 10, "unit": "個", "gradeA": 10, "gradeB": 0, "note": "黄色が鮮やか"},
    {"item": "ミニトマト（赤）", "total": 3, "unit": "個", "gradeA": 3, "gradeB": 0, "note": "小さくて甘そう"},
    {"item": "ズッキーニ（緑）", "total": 2, "unit": "本", "gradeA": 2, "gradeB": 0, "note": "形が整っています"},
    {"item": "ズッキーニ（黄）", "total": 1, "unit": "本", "gradeA": 1, "gradeB": 0, "note": "色がきれいです"}
  ],
  "overallComment": "色とりどりの立派なお野菜がたくさん採れましたね！"
}`;

  const payload = {
    contents: [{
      parts: [
        { text: prompt },
        { inline_data: { mime_type: mimeType, data: base64Image } }
      ]
    }],
    generationConfig: {
      response_mime_type: 'application/json',
      temperature: 0.1
    }
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() !== 200) {
    throw new Error(`Gemini API HTTP${res.getResponseCode()}: ${res.getContentText()}`);
  }

  const data = JSON.parse(res.getContentText());
  const candidate = data.candidates && data.candidates[0];
  if (!candidate || !candidate.content || !candidate.content.parts || !candidate.content.parts[0]) {
    throw new Error('Geminiレスポンス構造が不正: ' + JSON.stringify(data));
  }

  const text = candidate.content.parts[0].text;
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
    note: stringify(it.note)
  })).filter(it => it.total > 0) : [];

  return {
    isCrop: Boolean(parsed.isCrop) && items.length > 0,
    items: items,
    overallComment: stringify(parsed.overallComment) || 'いつも素敵な収穫ですね！'
  };
}

/**
 * LINE返信
 */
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

function stringify(v) {
  return v ? v.toString().trim() : '';
}

function parseNumber(v) {
  if (v === null || v === undefined || v === '') return 0;
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}
