/**
 * email_classifier.gs
 * 「要処理」ラベルの未読メールを取得し、Claude APIで分類・要約してスプレッドシートに記録する
 */

// ===== 定数 =====
var LABEL_UNREAD      = '要処理';
var LABEL_DONE        = '処理済み';
var LOG_SHEET_NAME    = 'メールログ';
var ERR_SHEET_NAME    = 'エラーログ';
var CLAUDE_MODEL      = 'claude-haiku-4-5';
var CLAUDE_API_URL    = 'https://api.anthropic.com/v1/messages';
var ANTHROPIC_VERSION = '2023-06-01';

// ===== メイン処理 =====

/**
 * 「要処理」ラベルの未読メールを取得し、分類・ログ記録・Slack通知を行う
 * 5分ごとのトリガーから呼び出される
 */
function classifyEmails() {
  var props = PropertiesService.getScriptProperties();
  var claudeApiKey   = props.getProperty('CLAUDE_API_KEY');
  var slackWebhookUrl = props.getProperty('SLACK_WEBHOOK_URL');

  // APIキーが設定されていない場合はエラーログを記録して終了
  if (!claudeApiKey) {
    logError_('CLAUDE_API_KEY が設定されていません。スクリプトプロパティを確認してください。', '');
    return;
  }

  // 「要処理」ラベルを取得
  var unreadLabel = GmailApp.getUserLabelByName(LABEL_UNREAD);
  if (!unreadLabel) {
    logError_('「' + LABEL_UNREAD + '」ラベルが存在しません。Gmail で作成してください。', '');
    return;
  }

  // 「処理済み」ラベルを取得または作成
  var doneLabel = GmailApp.getUserLabelByName(LABEL_DONE);
  if (!doneLabel) {
    doneLabel = GmailApp.createLabel(LABEL_DONE);
  }

  // ラベルに紐づくスレッドを取得（未読のみ）
  var threads = unreadLabel.getThreads();
  if (threads.length === 0) {
    Logger.log('処理対象のメールはありません。');
    return;
  }

  for (var i = 0; i < threads.length; i++) {
    var thread = threads[i];
    var messages = thread.getMessages();

    for (var j = 0; j < messages.length; j++) {
      var message = messages[j];

      // 既読メールはスキップ
      if (!message.isUnread()) continue;

      var receivedAt   = message.getDate();
      var sender       = message.getFrom();
      var subject      = message.getSubject();
      var bodyText     = message.getPlainBody();

      try {
        // Claude API で分類と要約を取得
        var result = classifyWithClaude_(bodyText, claudeApiKey);

        // メールログシートに記録
        logToSheet_(LOG_SHEET_NAME, [
          Utilities.formatDate(receivedAt, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'),
          sender,
          subject,
          result.classification,
          result.summary
        ]);

        // Slack に通知
        if (slackWebhookUrl) {
          sendSlackNotification_(slackWebhookUrl, subject, result.classification, result.summary);
        }

        // メッセージを既読にする
        message.markRead();
      } catch (e) {
        // エラーをログシートに記録し、次のメールへ
        logError_(e.message, subject);
        continue;
      }
    }

    // スレッドから「要処理」ラベルを外し「処理済み」ラベルを付与
    thread.removeLabel(unreadLabel);
    thread.addLabel(doneLabel);
  }

  Logger.log('メール分類処理が完了しました。処理件数: ' + threads.length + ' スレッド');
}

// ===== Claude API 呼び出し =====

/**
 * メール本文を Claude Haiku API に送信して分類と要約を返す
 * @param {string} body - メール本文
 * @param {string} apiKey - Claude API キー
 * @returns {{classification: string, summary: string}}
 */
function classifyWithClaude_(body, apiKey) {
  // 本文が長すぎる場合は先頭 3000 文字に切り詰める（トークン節約）
  var truncatedBody = body.length > 3000 ? body.substring(0, 3000) + '…（以下省略）' : body;

  var prompt = [
    'あなたはメール分類アシスタントです。以下のメール本文を読み、次の2点を回答してください。',
    '',
    '1. 分類: 「クレーム」「質問」「注文」「その他」のいずれか1つ（日本語で）',
    '2. 要約: 本文を50文字以内で要約（日本語で）',
    '',
    '回答は必ず以下のJSON形式のみで出力してください（説明文は不要）:',
    '{"classification": "分類結果", "summary": "要約文"}',
    '',
    '--- メール本文 ---',
    truncatedBody
  ].join('\n');

  var payload = {
    model: CLAUDE_MODEL,
    max_tokens: 256,
    messages: [
      { role: 'user', content: prompt }
    ]
  };

  var options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': ANTHROPIC_VERSION
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch(CLAUDE_API_URL, options);
  var statusCode = response.getResponseCode();
  var responseText = response.getContentText();

  if (statusCode !== 200) {
    throw new Error('Claude API エラー (HTTP ' + statusCode + '): ' + responseText);
  }

  var responseJson = JSON.parse(responseText);

  // レスポンスからテキストブロックを取得
  var contentBlocks = responseJson.content;
  if (!contentBlocks || contentBlocks.length === 0) {
    throw new Error('Claude API のレスポンスにコンテンツが含まれていません。');
  }

  var textContent = '';
  for (var i = 0; i < contentBlocks.length; i++) {
    if (contentBlocks[i].type === 'text') {
      textContent = contentBlocks[i].text;
      break;
    }
  }

  // JSON レスポンスを解析して分類と要約を抽出
  try {
    // レスポンスに余分な文字が含まれる場合に備えてJSONのみ抽出
    var jsonMatch = textContent.match(/\{[\s\S]*\}/);
    if (!jsonMatch) {
      throw new Error('JSON が見つかりません: ' + textContent);
    }
    var parsed = JSON.parse(jsonMatch[0]);
    return {
      classification: parsed.classification || 'その他',
      summary: parsed.summary || '（要約なし）'
    };
  } catch (e) {
    throw new Error('Claude API のレスポンス解析に失敗しました: ' + textContent);
  }
}

// ===== Slack 通知 =====

/**
 * Slack Incoming Webhook にメール分類結果を通知する
 * @param {string} webhookUrl - Slack Webhook URL
 * @param {string} subject - メール件名
 * @param {string} classification - 分類結果
 * @param {string} summary - 要約
 */
function sendSlackNotification_(webhookUrl, subject, classification, summary) {
  var text = [
    '📧 *新着メール分類通知*',
    '*件名:* ' + subject,
    '*分類:* ' + classification,
    '*要約:* ' + summary
  ].join('\n');

  var payload = { text: text };

  var options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch(webhookUrl, options);
  if (response.getResponseCode() !== 200) {
    throw new Error('Slack Webhook エラー (HTTP ' + response.getResponseCode() + '): ' + response.getContentText());
  }
}

// ===== ログ記録 =====

/**
 * 指定シートに1行追記する。シートが存在しない場合は作成してヘッダーを追加する
 * @param {string} sheetName - シート名
 * @param {Array} values - 書き込む値の配列
 */
function logToSheet_(sheetName, values) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    // ヘッダー行を追加
    if (sheetName === LOG_SHEET_NAME) {
      sheet.appendRow(['受信日時', '送信者', '件名', '分類', '要約']);
      sheet.getRange(1, 1, 1, 5).setFontWeight('bold');
    } else if (sheetName === ERR_SHEET_NAME) {
      sheet.appendRow(['発生日時', '件名', 'エラー内容']);
      sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
    }
  }

  sheet.appendRow(values);
}

/**
 * エラー内容を「エラーログ」シートに記録する
 * @param {string} errorMessage - エラーメッセージ
 * @param {string} subject - 対象メールの件名
 */
function logError_(errorMessage, subject) {
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  logToSheet_(ERR_SHEET_NAME, [timestamp, subject, errorMessage]);
  Logger.log('[ERROR] ' + errorMessage + ' (件名: ' + subject + ')');
}

// ===== トリガー設定 =====

/**
 * 5分ごとに classifyEmails を実行するトリガーを登録する
 * GASエディタで一度だけ手動実行してください
 */
function createFiveMinuteTrigger() {
  // 同名トリガーが重複登録されないよう、既存のものを削除する
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'classifyEmails') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // 5分ごとのタイムベーストリガーを新規登録
  ScriptApp.newTrigger('classifyEmails')
    .timeBased()
    .everyMinutes(5)
    .create();

  Logger.log('5分ごとのトリガーを登録しました。');
}
