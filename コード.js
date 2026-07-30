/**
 * 子供向け毎日問題配信・採点システム(共有チャット対応版)
 * ------------------------------------------------------
 * 前提:
 *  - 1つのスプレッドシートに、子供ごとのシートを用意する
 *    例: シート名「小5」「小2」（このスクリプト内のCONFIGで指定）
 *  - 各シートの列は、以下の順で並んでいること
 *    A:ID  B:配信日(YYYY-MM-DD)  C:科目  D:分野  E:問題文
 *    F:選択肢  G:答え  H:出題済み  I:回答  J:正誤  K:送信メッセージID
 *  - スクリプトプロパティに以下を設定しておく（[プロジェクトの設定]→[スクリプト プロパティ]）
 *      TELEGRAM_BOT_TOKEN : Botのトークン
 *
 * 【共有チャット版のポイント】
 *  - 姉弟が同じTelegramアカウント(同じchatId)でBotとやり取りする前提
 *  - 誰の問題への回答かは chatId では判別できないため、
 *    「どのメッセージへの返信(reply)か」で判定する
 *  - そのため子供は必ず「問題メッセージに対してreply」で回答する必要がある
 *    (通常のスワイプ返信 or 長押し→返信、で対応可能)
 *
 * 使い方:
 *  1) sendDailyQuiz を毎朝実行するトリガー（時間主導型）を設定する
 *  2) sendReminder を毎日18時に実行するトリガー（時間主導型）を設定する
 *     （未回答なら催促メッセージを送信する。催促メッセージも元の問題へのreplyとして送る）
 *  3) doPost をWebアプリとしてデプロイし、Telegram Botのwebhookに設定する
 *     ※ GASのWebアプリはTelegramへの応答時に302リダイレクトを返すため、
 *        他のBot(雨通知Bot・在庫検索Bot等)と同様にCloudflare Workerを
 *        中継させること。直接GASのURLをsetWebhookしても失敗する。
 */

const CONFIG = {
  // このスクリプトはスプレッドシートのコンテナバインド型なので、
  // spreadsheetIdの指定は不要（getActiveSpreadsheet()で自分自身を参照する）
  chatId: '8560722649', // ★1つだけ
  children: [
    { sheetName: '小5', label: 'はな' },
    { sheetName: '小2', label: 'ジョー' },
  ],
};

const COL = {
  ID: 1, DATE: 2, SUBJECT: 3, AREA: 4, QUESTION: 5,
  CHOICES: 6, ANSWER: 7, SENT: 8, REPLY: 9, RESULT: 10, MSGID: 11,
};

function getBotToken_() {
  return PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN');
}

function todayStr_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
}

/**
 * Telegramにメッセージを送信し、送信結果(message_id含む)を返す
 * replyToMsgIdを指定すると、そのメッセージへの返信として送信する
 */
function sendTelegramMessage_(chatId, text, replyToMsgId) {
  const token = getBotToken_();
  const url = `https://api.telegram.org/bot${token}/sendMessage`;
  const payload = { chat_id: chatId, text: text };
  if (replyToMsgId) payload.reply_to_message_id = replyToMsgId;

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const responseText = res.getContentText();
  Logger.log('Telegram response: ' + responseText); // ★デバッグ用ログ

  try {
    const json = JSON.parse(responseText);
    if (!json.ok) {
      Logger.log('Telegram API error: ' + JSON.stringify(json)); // ★エラー時の詳細
      return null;
    }
    return json.result;
  } catch (e) {
    Logger.log('Response parse error: ' + e); // ★パース失敗時
    return null;
  }
}

/**
 * 毎朝のトリガーで実行:今日の日付の問題を各子供分送信し、
 * 出題済みフラグと送信メッセージIDを記録する
 */
function sendDailyQuiz() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const today = todayStr_();

  CONFIG.children.forEach((child) => {
    const sheet = ss.getSheetByName(child.sheetName);
    if (!sheet) return;

    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const rowDate = formatCellDate_(row[COL.DATE - 1]);
      if (rowDate !== today) continue;
      if (row[COL.SENT - 1] === true || row[COL.SENT - 1] === 'TRUE') continue;

      const subject = row[COL.SUBJECT - 1];
      const question = row[COL.QUESTION - 1];
      const choices = row[COL.CHOICES - 1];

      let text = `【${child.label}の今日の問題:${subject}】\n${question}`;
      if (choices) text += `\n${choices}`;
      text += `\n\nこのメッセージに返信(reply)して答えてね!`;

      const result = sendTelegramMessage_(CONFIG.chatId, text);
      sheet.getRange(r + 1, COL.SENT).setValue(true);
      if (result && result.message_id) {
        sheet.getRange(r + 1, COL.MSGID).setValue(String(result.message_id));
      }
      break; // その日の問題は1件のみ
    }
  });
}

/**
 * 18時のトリガーで実行:今日出題したのにまだ回答していない子にリマインドを送る
 * 元の問題メッセージへのreplyとして送るので、催促メッセージ自体に返信しても正しく採点される
 */
function sendReminder() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const today = todayStr_();

  CONFIG.children.forEach((child) => {
    const sheet = ss.getSheetByName(child.sheetName);
    if (!sheet) return;

    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const rowDate = formatCellDate_(row[COL.DATE - 1]);
      if (rowDate !== today) continue;

      const sent = row[COL.SENT - 1];
      const reply = row[COL.REPLY - 1];
      if (!(sent === true || sent === 'TRUE')) continue; // そもそも未送信
      if (reply) continue; // 回答済み

      const question = row[COL.QUESTION - 1];
      const choices = row[COL.CHOICES - 1];
      const msgId = row[COL.MSGID - 1];

      let text = `【${child.label}、まだ答えてないよ!】\n${question}`;
      if (choices) text += `\n${choices}`;
      text += `\n\nこのメッセージに返信(reply)して答えてね!`;

      const result = sendTelegramMessage_(CONFIG.chatId, text, msgId || undefined);
      if (result && result.message_id) {
        const existing = msgId ? String(msgId) : '';
        const updated = existing ? `${existing},${result.message_id}` : String(result.message_id);
        sheet.getRange(r + 1, COL.MSGID).setValue(updated);
      }
      break;
    }
  });
}

function formatCellDate_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  return String(v);
}

/**
 * 手動実行用:今日の日付の問題のうち、既に回答済み(I列に値あり)の行を
 * 現在のisAnswerCorrect_ロジックで再判定し、J列(正誤)を更新する。
 * 「不正解」から「正解」に変わった行だけ、ポイント加算と通知を行う(二重加算防止)。
 */
function rescoreToday_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const today = todayStr_();
  const results = [];

  CONFIG.children.forEach((child) => {
    const sheet = ss.getSheetByName(child.sheetName);
    if (!sheet) return;

    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const rowDate = formatCellDate_(row[COL.DATE - 1]);
      if (rowDate !== today) continue;

      const reply = row[COL.REPLY - 1];
      if (!reply) continue; // 未回答の行はスキップ

      const correctAnswer = String(row[COL.ANSWER - 1]).trim();
      const isCorrect = isAnswerCorrect_(String(reply), correctAnswer);
      const oldResult = row[COL.RESULT - 1];
      const newResult = isCorrect ? '正解' : '不正解';

      sheet.getRange(r + 1, COL.RESULT).setValue(newResult);
      results.push(`${child.label}: ${oldResult || '(空)'} → ${newResult}`);

      // 「不正解」または未判定だったものが、再採点で「正解」に変わった分だけポイント加算
      if (isCorrect && oldResult !== '正解') {
        const msgIdRaw = String(row[COL.MSGID - 1] || '').split(',')[0];
        const newPoints = addPointAndNotify_(child, CONFIG.chatId, msgIdRaw || undefined);
        sendTelegramMessage_(CONFIG.chatId, `${child.label}、見直したら正解だったよ!ポイント追加しておくね。(累計${newPoints}ポイント)`, msgIdRaw || undefined);
      }
    }
  });

  writeDebugLog_('rescoreToday_ 実行結果: ' + (results.length ? results.join(' / ') : '対象行なし'));
  return results;
}

/**
 * rescoreToday_ は末尾が「_」のため実行プルダウンに表示されない。
 * こちらを選んで実行すれば中身が呼び出される。
 */
function runRescoreToday() {
  rescoreToday_();
}

/**
 * 指定した日付(YYYY-MM-DD)の問題を送信する。
 * 通常のsendDailyQuizは「今日」固定だが、これは任意の日付を指定できる。
 * 送信済み(H列TRUE)の行はスキップされる(二重送信防止)。
 */
function sendQuizForDate_(dateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  CONFIG.children.forEach((child) => {
    const sheet = ss.getSheetByName(child.sheetName);
    if (!sheet) return;

    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const rowDate = formatCellDate_(row[COL.DATE - 1]);
      if (rowDate !== dateStr) continue;
      if (row[COL.SENT - 1] === true || row[COL.SENT - 1] === 'TRUE') continue;

      const subject = row[COL.SUBJECT - 1];
      const question = row[COL.QUESTION - 1];
      const choices = row[COL.CHOICES - 1];

      let text = `【${child.label}の問題(${dateStr}分):${subject}】\n${question}`;
      if (choices) text += `\n${choices}`;
      text += `\n\nこのメッセージに返信(reply)して答えてね!`;

      const result = sendTelegramMessage_(CONFIG.chatId, text);
      sheet.getRange(r + 1, COL.SENT).setValue(true);
      if (result && result.message_id) {
        sheet.getRange(r + 1, COL.MSGID).setValue(String(result.message_id));
      }
      break;
    }
  });
}

/**
 * 手動実行用:昨日の日付の問題を送信する
 */
function sendYesterdayQuiz() {
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  const dateStr = Utilities.formatDate(yesterday, 'Asia/Tokyo', 'yyyy-MM-dd');
  sendQuizForDate_(dateStr);
}

/**
 * 手動実行用:現在の各子供のポイントをDebugシートに書き出す
 */
function checkPoints() {
  const lines = CONFIG.children.map((c) => `${c.label}(${c.sheetName}): ${getPoints_(c.sheetName)}ポイント`);
  writeDebugLog_('現在のポイント: ' + lines.join(' / '));
}

/**
 * 手動実行用:ポイントを指定の数値に強制的に補正する。
 * 使い方:下のsheetNameとpointsを書き換えてから実行する。
 */
function fixPoints() {
  const sheetName = '小2'; // ★補正したい子のシート名に書き換える('小5' or '小2')
  const points = 2;        // ★正しいポイント数に書き換える
  setPoints_(sheetName, points);
  writeDebugLog_(`ポイント補正: ${sheetName} を ${points} に設定しました`);
}

/**
 * デバッグ用:実行ログビューアが不安定な時のために、スプレッドシートの
 * 「Debug」シートに直接ログを書き込む。無ければ自動作成する。
 */
function writeDebugLog_(text) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Debug');
  if (!sheet) {
    sheet = ss.insertSheet('Debug');
    sheet.appendRow(['時刻', '内容']);
  }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  sheet.appendRow([now, text]);
}

/**
 * Telegramからの返信(回答)を受け取り、採点してフィードバックする
 * 「どのメッセージへのreplyか」で、どちらの子の問題かを判定する
 * Cloudflare Worker経由でこのWebアプリのURLにPOSTされてくる想定
 */
function doPost(e) {
  try {
    const update = JSON.parse(e.postData.contents);
    const message = update.message;
    if (!message || !message.text) return ContentService.createTextOutput('ok');

    const chatId = String(message.chat.id);
    writeDebugLog_('受信chatId: ' + chatId + ' / CONFIG.chatId: ' + CONFIG.chatId + ' / text: ' + message.text);
    if (chatId !== String(CONFIG.chatId)) return ContentService.createTextOutput('ok');

    const replyText = message.text.trim();

    // reply(返信)でなければ、どちらの問題かわからないので案内だけ返す
    if (!message.reply_to_message) {
      sendTelegramMessage_(chatId, '問題のメッセージに「返信(reply)」する形で答えてね!');
      return ContentService.createTextOutput('ok');
    }
    const repliedMsgId = String(message.reply_to_message.message_id);

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    for (const child of CONFIG.children) {
      const sheet = ss.getSheetByName(child.sheetName);
      if (!sheet) continue;

      const data = sheet.getDataRange().getValues();
      for (let r = 1; r < data.length; r++) {
        const row = data[r];
        if (!String(row[COL.MSGID - 1]).split(',').includes(repliedMsgId)) continue;
        if (row[COL.REPLY - 1]) continue; // 既に回答済み

        const correctAnswer = String(row[COL.ANSWER - 1]).trim();
        const isCorrect = isAnswerCorrect_(replyText, correctAnswer);

        sheet.getRange(r + 1, COL.REPLY).setValue(replyText);
        sheet.getRange(r + 1, COL.RESULT).setValue(isCorrect ? '正解' : '不正解');

        const feedback = isCorrect
          ? `${child.label}、正解!すごいね!`
          : `${child.label}、おしい!正解は「${correctAnswer}」だったよ。`;

        if (isCorrect) {
          const newPoints = addPointAndNotify_(child, chatId, repliedMsgId);
          sendTelegramMessage_(chatId, `${feedback}(累計${newPoints}ポイント)`, repliedMsgId);
        } else {
          sendTelegramMessage_(chatId, feedback, repliedMsgId);
        }

        return ContentService.createTextOutput('ok');
      }
    }

    return ContentService.createTextOutput('ok');
  } catch (err) {
    return ContentService.createTextOutput('error: ' + err);
  }
}

function getPoints_(sheetName) {
  const props = PropertiesService.getScriptProperties();
  const key = `POINTS_${sheetName}`;
  return Number(props.getProperty(key) || '0');
}

function setPoints_(sheetName, points) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(`POINTS_${sheetName}`, String(points));
}

/**
 * 正解ポイントを加算し、10ポイントごとに星1つ、星3つごとにコングラッチュレーション通知を送る
 */
function addPointAndNotify_(child, chatId, replyToMsgId) {
  const oldPoints = getPoints_(child.sheetName);
  const newPoints = oldPoints + 1;
  setPoints_(child.sheetName, newPoints);

  const oldStars = Math.floor(oldPoints / 10);
  const newStars = Math.floor(newPoints / 10);

  if (newStars > oldStars) {
    sendTelegramMessage_(chatId, `⭐ ${child.label}、10問正解達成!星をひとつゲット!(現在の星:${newStars}個)`, replyToMsgId);
    if (newStars % 3 === 0) {
      sendTelegramMessage_(chatId, `🎉🎉🎉 ${child.label}、コングラッチュレーション!星が3つ貯まったよ!すごい!🎉🎉🎉`, replyToMsgId);
    }
  }

  return newPoints;
}

function normalize_(s) {
  let str = String(s).trim();

  // 全角英数字→半角
  str = str.replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
  // カタカナ→ひらがな
  str = str.replace(/[ァ-ヶ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0x60));
  // 空白・記号除去
  str = str.replace(/[!!?? 　\s]/g, '');
  // 丸数字(選択肢ラベル)除去
  str = str.replace(/①|②|③|④/g, '');
  // 時刻表記のゆれ吸収(例:「10時」と「１０じ」を同一視)
  str = str.replace(/時|じ/g, '');
  str = str.replace(/分|ふん|ぷん/g, '');
  // 英字は小文字に統一
  str = str.toLowerCase();

  return str;
}

/**
 * 文字列の編集距離(レーベンシュタイン距離)を計算する
 */
function levenshtein_(a, b) {
  const dp = [];
  for (let i = 0; i <= a.length; i++) {
    dp.push(new Array(b.length + 1).fill(0));
    dp[i][0] = i;
  }
  for (let j = 0; j <= b.length; j++) dp[0][j] = j;

  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(
        dp[i - 1][j] + 1,
        dp[i][j - 1] + 1,
        dp[i - 1][j - 1] + cost
      );
    }
  }
  return dp[a.length][b.length];
}

/**
 * 2つの文字列に共通する最長の連続部分文字列の長さを返す
 */
function longestCommonSubstringLen_(a, b) {
  let max = 0;
  for (let i = 0; i < a.length; i++) {
    for (let j = 0; j < b.length; j++) {
      let k = 0;
      while (i + k < a.length && j + k < b.length && a[i + k] === b[j + k]) k++;
      if (k > max) max = k;
    }
  }
  return max;
}

/**
 * 選択式問題(①②③④ラベル付き)で、回答が番号のみの場合に
 * その番号(1〜4の文字列)を抽出する。番号でなければnullを返す
 */
function extractLabelNumber_(text) {
  const t = String(text).trim().replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
  const circled = t.match(/[①②③④]/);
  if (circled) return String('①②③④'.indexOf(circled[0]) + 1);
  const plain = t.match(/^[1-4]$/);
  if (plain) return plain[0];
  return null;
}

/**
 * 正誤判定本体。以下の順で判定する:
 *  1) 選択式問題で、回答が正解の番号のみの場合 → 正解
 *  2) 正規化後に完全一致 → 正解
 *  3) 編集距離が正解文字列の長さの25%以内(誤字レベル)→ 正解
 *  4) 説明問題で、正解文の6割以上が回答との共通部分文字列になっている → 正解
 */
function isAnswerCorrect_(reply, correct) {
  // 1) 選択式:番号だけの回答を許容
  const correctLabelMatch = String(correct).trim().match(/^([①②③④])/);
  if (correctLabelMatch) {
    const correctNum = String('①②③④'.indexOf(correctLabelMatch[1]) + 1);
    const replyNum = extractLabelNumber_(reply);
    if (replyNum && replyNum === correctNum) return true;
  }

  const nReply = normalize_(reply);
  const nCorrect = normalize_(correct);
  if (!nReply || !nCorrect) return false;

  // 2) 完全一致
  if (nReply === nCorrect) return true;

  // 3) 誤字許容(編集距離)
  const dist = levenshtein_(nReply, nCorrect);
  if (dist <= Math.ceil(nCorrect.length * 0.25)) return true;

  // 4) 説明問題:6割以上が共通部分文字列
  if (nCorrect.length >= 4) {
    const commonLen = longestCommonSubstringLen_(nReply, nCorrect);
    if (commonLen >= Math.ceil(nCorrect.length * 0.6)) return true;
  }

  return false;
}
// Git練習用の変更