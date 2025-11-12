/**
 * タイムトラッキング AI フィードバックシステム
 * 毎日8:00に前日の業務実績をAIで評価し、メールでフィードバックします
 */

// ===== 設定 =====
const CONFIG = {
  SHEET_NAMES: {
    SUMMARY: '集計',
    USERS: 'ユーザー管理',
    TYPES: '種別',
    CUSTOMERS: '顧客'
  },
  // Gemini APIキー (スクリプトプロパティから取得)
  API_KEY_PROPERTY: 'GEMINI_API_KEY',
  // 管理者のユーザーID (スクリプトプロパティから取得)
  ADMIN_ID_PROPERTY: 'ADMIN_USER_ID',
  // メール送信時刻
  SEND_TIME_HOUR: 8
};

/**
 * メイン処理: 前日の業務実績を評価してメール送信
 */
function sendDailyFeedback() {
  try {
    Logger.log('=== フィードバック処理開始 ===');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const yesterday = getYesterday();

    // 各シートのデータを取得
    const summaryData = getSummaryData(ss, yesterday);
    const usersData = getUsersData(ss);
    const typesData = getTypesData(ss);
    const customersData = getCustomersData(ss);

    if (summaryData.length === 0) {
      Logger.log('前日のデータがありません');
      return;
    }

    // ユーザーごとにデータを集約
    const userSummaries = aggregateByUser(summaryData, usersData, typesData, customersData);

    // 管理者IDを取得
    const adminUserId = PropertiesService.getScriptProperties().getProperty(CONFIG.ADMIN_ID_PROPERTY);

    // 各ユーザーにフィードバックを送信
    for (const userId in userSummaries) {
      const userData = userSummaries[userId];
      const isAdmin = (userId === adminUserId);

      if (isAdmin) {
        // 管理者には全体のサマリーも送信
        sendAdminFeedback(userData, userSummaries, yesterday);
      } else {
        // 一般ユーザーには個人のフィードバックのみ
        sendUserFeedback(userData, yesterday);
      }
    }

    Logger.log('=== フィードバック処理完了 ===');
  } catch (error) {
    Logger.log('エラー: ' + error.toString());
    // エラー通知を管理者に送信することも可能
  }
}

/**
 * 前日の日付を取得
 */
function getYesterday() {
  const today = new Date();
  const yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 1);
  yesterday.setHours(0, 0, 0, 0);
  return yesterday;
}

/**
 * 集計シートから前日のデータを取得
 */
function getSummaryData(ss, targetDate) {
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SUMMARY);
  if (!sheet) {
    throw new Error('集計シートが見つかりません');
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);

  // ヘッダーのインデックスを取得
  const colIndex = {
    id: headers.indexOf('ID'),
    date: headers.indexOf('年月日'),
    name: headers.indexOf('氏名'),
    type: headers.indexOf('種別'),
    customer: headers.indexOf('顧客'),
    content: headers.indexOf('業務内容'),
    goal: headers.indexOf('目標'),
    startTime: headers.indexOf('開始時間'),
    impression: headers.indexOf('所感'),
    endTime: headers.indexOf('終了時間'),
    duration: headers.indexOf('所要時間'),
    completed: headers.indexOf('完了')
  };

  // 前日のデータをフィルタリング
  const targetDateStr = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const filteredData = rows.filter(row => {
    if (!row[colIndex.date]) return false;
    const rowDate = new Date(row[colIndex.date]);
    const rowDateStr = Utilities.formatDate(rowDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    return rowDateStr === targetDateStr;
  }).map(row => ({
    id: row[colIndex.id],
    date: row[colIndex.date],
    userId: row[colIndex.name], // ユーザーID
    typeId: row[colIndex.type], // 種別ID
    customerId: row[colIndex.customer], // 顧客ID
    content: row[colIndex.content],
    goal: row[colIndex.goal],
    startTime: row[colIndex.startTime],
    impression: row[colIndex.impression],
    endTime: row[colIndex.endTime],
    duration: row[colIndex.duration],
    completed: row[colIndex.completed]
  }));

  return filteredData;
}

/**
 * ユーザー管理シートからデータを取得
 */
function getUsersData(ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.USERS);
  if (!sheet) {
    throw new Error('ユーザー管理シートが見つかりません');
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);

  const colIndex = {
    id: headers.indexOf('ID'),
    name: headers.indexOf('氏名'),
    email: headers.indexOf('メールアドレス')
  };

  const usersMap = {};
  rows.forEach(row => {
    if (row[colIndex.id]) {
      usersMap[row[colIndex.id]] = {
        id: row[colIndex.id],
        name: row[colIndex.name],
        email: row[colIndex.email]
      };
    }
  });

  return usersMap;
}

/**
 * 種別シートからデータを取得
 */
function getTypesData(ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TYPES);
  if (!sheet) {
    throw new Error('種別シートが見つかりません');
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);

  const colIndex = {
    id: headers.indexOf('ID'),
    type: headers.indexOf('種別')
  };

  const typesMap = {};
  rows.forEach(row => {
    if (row[colIndex.id]) {
      typesMap[row[colIndex.id]] = row[colIndex.type];
    }
  });

  return typesMap;
}

/**
 * 顧客シートからデータを取得
 */
function getCustomersData(ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.CUSTOMERS);
  if (!sheet) {
    throw new Error('顧客シートが見つかりません');
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);

  const colIndex = {
    id: headers.indexOf('ID'),
    name: headers.indexOf('顧客名')
  };

  const customersMap = {};
  rows.forEach(row => {
    if (row[colIndex.id]) {
      customersMap[row[colIndex.id]] = row[colIndex.name];
    }
  });

  return customersMap;
}

/**
 * ユーザーごとにデータを集約
 */
function aggregateByUser(summaryData, usersData, typesData, customersData) {
  const userSummaries = {};

  summaryData.forEach(record => {
    const userId = record.userId;

    if (!userSummaries[userId]) {
      const userInfo = usersData[userId] || { id: userId, name: userId, email: '' };
      userSummaries[userId] = {
        user: userInfo,
        tasks: [],
        totalDuration: 0,
        taskCount: 0
      };
    }

    // タスク情報を追加
    const task = {
      content: record.content,
      goal: record.goal,
      type: typesData[record.typeId] || record.typeId,
      customer: customersData[record.customerId] || record.customerId,
      duration: parseDuration(record.duration),
      impression: record.impression,
      completed: record.completed
    };

    userSummaries[userId].tasks.push(task);
    userSummaries[userId].totalDuration += task.duration;
    userSummaries[userId].taskCount += 1;
  });

  return userSummaries;
}

/**
 * 所要時間を分単位に変換
 */
function parseDuration(duration) {
  if (typeof duration === 'number') {
    // 数値の場合、時間として扱う (例: 1.5 = 90分)
    return duration * 60;
  } else if (typeof duration === 'string') {
    // 文字列の場合、パース試行 (例: "1:30" = 90分)
    const parts = duration.split(':');
    if (parts.length === 2) {
      return parseInt(parts[0]) * 60 + parseInt(parts[1]);
    }
  } else if (duration instanceof Date) {
    // 時刻形式の場合
    return duration.getHours() * 60 + duration.getMinutes();
  }
  return 0;
}

/**
 * 一般ユーザーにフィードバックを送信
 */
function sendUserFeedback(userData, targetDate) {
  const email = userData.user.email;
  if (!email) {
    Logger.log(`ユーザー ${userData.user.name} のメールアドレスが設定されていません`);
    return;
  }

  // AIでフィードバックを生成
  const feedback = generateUserFeedback(userData, targetDate);

  // メール送信
  const subject = `【業務フィードバック】${Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy年MM月dd日')}の実績`;

  MailApp.sendEmail({
    to: email,
    subject: subject,
    body: feedback,
    name: 'タイムトラッキングシステム'
  });

  Logger.log(`フィードバック送信完了: ${userData.user.name} (${email})`);
}

/**
 * 管理者にフィードバックを送信
 */
function sendAdminFeedback(adminData, allUserSummaries, targetDate) {
  const email = adminData.user.email;
  if (!email) {
    Logger.log(`管理者 ${adminData.user.name} のメールアドレスが設定されていません`);
    return;
  }

  // AIでフィードバックを生成
  const feedback = generateAdminFeedback(adminData, allUserSummaries, targetDate);

  // メール送信
  const subject = `【管理者向け】${Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy年MM月dd日')}の全体フィードバック`;

  MailApp.sendEmail({
    to: email,
    subject: subject,
    body: feedback,
    name: 'タイムトラッキングシステム'
  });

  Logger.log(`管理者フィードバック送信完了: ${adminData.user.name} (${email})`);
}

/**
 * AIでユーザーフィードバックを生成
 */
function generateUserFeedback(userData, targetDate) {
  const apiKey = PropertiesService.getScriptProperties().getProperty(CONFIG.API_KEY_PROPERTY);
  if (!apiKey) {
    return generateFallbackUserFeedback(userData, targetDate);
  }

  // 最も時間がかかったタスクを特定
  const longestTask = userData.tasks.reduce((max, task) =>
    task.duration > max.duration ? task : max, userData.tasks[0]);

  // プロンプト作成
  const prompt = `
あなたは業務実績を評価するAIアシスタントです。以下のユーザーの業務実績に対して、ポジティブで建設的なフィードバックを日本語で作成してください。

【ユーザー情報】
氏名: ${userData.user.name}
日付: ${Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy年MM月dd日')}

【業務実績サマリー】
- 総稼働時間: ${Math.floor(userData.totalDuration / 60)}時間${userData.totalDuration % 60}分
- タスク数: ${userData.taskCount}件
- 最も時間をかけた業務: ${longestTask.content} (${Math.floor(longestTask.duration / 60)}時間${longestTask.duration % 60}分)

【各タスクの詳細】
${userData.tasks.map((task, index) => `
${index + 1}. ${task.content}
   種別: ${task.type}
   顧客: ${task.customer}
   目標: ${task.goal || 'なし'}
   所要時間: ${Math.floor(task.duration / 60)}時間${task.duration % 60}分
   所感: ${task.impression || 'なし'}
   完了: ${task.completed ? '✓' : '未完了'}
`).join('\n')}

【フィードバックの方針】
1. 稼働時間について労いの言葉を伝える
2. タスク数や取り組みの多様性を評価する
3. 最も時間がかかった案件について、その重要性を認識する
4. 目標に対する所感から、成長や気づきを見出す
5. 基本的に褒める内容にする
6. 具体的で実用的なアドバイスを含める
7. 明るく前向きなトーンで終える

上記を踏まえて、400-600文字程度でフィードバックメールの本文を作成してください。
`;

  try {
    const response = callGeminiAPI(apiKey, prompt);
    return response;
  } catch (error) {
    Logger.log('AI API呼び出しエラー: ' + error.toString());
    return generateFallbackUserFeedback(userData, targetDate);
  }
}

/**
 * AIで管理者フィードバックを生成
 */
function generateAdminFeedback(adminData, allUserSummaries, targetDate) {
  const apiKey = PropertiesService.getScriptProperties().getProperty(CONFIG.API_KEY_PROPERTY);
  if (!apiKey) {
    return generateFallbackAdminFeedback(adminData, allUserSummaries, targetDate);
  }

  // 全体統計を計算
  let totalDuration = 0;
  let totalTasks = 0;
  const userStats = [];

  for (const userId in allUserSummaries) {
    const userData = allUserSummaries[userId];
    totalDuration += userData.totalDuration;
    totalTasks += userData.taskCount;

    const longestTask = userData.tasks.reduce((max, task) =>
      task.duration > max.duration ? task : max, userData.tasks[0]);

    userStats.push({
      name: userData.user.name,
      duration: userData.totalDuration,
      taskCount: userData.taskCount,
      longestTask: longestTask
    });
  }

  // プロンプト作成
  const prompt = `
あなたは業務実績を評価するAIアシスタントです。管理者向けに、チーム全体の業務実績サマリーとフィードバックを日本語で作成してください。

【全体サマリー】
日付: ${Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy年MM月dd日')}
総稼働時間: ${Math.floor(totalDuration / 60)}時間${totalDuration % 60}分
総タスク数: ${totalTasks}件
メンバー数: ${userStats.length}名

【個人別サマリー】
${userStats.map((stat, index) => `
${index + 1}. ${stat.name}
   稼働時間: ${Math.floor(stat.duration / 60)}時間${stat.duration % 60}分
   タスク数: ${stat.taskCount}件
   最長タスク: ${stat.longestTask.content} (${Math.floor(stat.longestTask.duration / 60)}時間${stat.longestTask.duration % 60}分)
`).join('\n')}

【管理者へのフィードバック方針】
1. チーム全体の稼働状況を評価する
2. 個々のメンバーの貢献を認識する
3. バランスの良い業務分担かどうかコメントする
4. 特に時間がかかっている業務に注目する
5. チーム全体の強みと改善ポイントを指摘する
6. 前向きで建設的なトーンで締めくくる

上記を踏まえて、600-800文字程度でフィードバックメールの本文を作成してください。
`;

  try {
    const response = callGeminiAPI(apiKey, prompt);
    return response;
  } catch (error) {
    Logger.log('AI API呼び出しエラー: ' + error.toString());
    return generateFallbackAdminFeedback(adminData, allUserSummaries, targetDate);
  }
}

/**
 * Gemini APIを呼び出す
 */
function callGeminiAPI(apiKey, prompt) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-pro:generateContent?key=${apiKey}`;

  const payload = {
    contents: [{
      parts: [{
        text: prompt
      }]
    }],
    generationConfig: {
      temperature: 0.7,
      topK: 40,
      topP: 0.95,
      maxOutputTokens: 1024
    }
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  const json = JSON.parse(response.getContentText());

  if (json.candidates && json.candidates.length > 0) {
    return json.candidates[0].content.parts[0].text;
  } else {
    throw new Error('API応答が不正です');
  }
}

/**
 * フォールバック: AIが使えない場合のユーザーフィードバック
 */
function generateFallbackUserFeedback(userData, targetDate) {
  const longestTask = userData.tasks.reduce((max, task) =>
    task.duration > max.duration ? task : max, userData.tasks[0]);

  const dateStr = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy年MM月dd日');
  const hours = Math.floor(userData.totalDuration / 60);
  const minutes = userData.totalDuration % 60;

  let feedback = `${userData.user.name} 様\n\n`;
  feedback += `${dateStr}の業務、お疲れ様でした!\n\n`;
  feedback += `【実績サマリー】\n`;
  feedback += `稼働時間: ${hours}時間${minutes}分\n`;
  feedback += `タスク数: ${userData.taskCount}件\n\n`;
  feedback += `${hours}時間以上の稼働、本当にお疲れ様でした。${userData.taskCount}件のタスクをこなされ、充実した1日だったことが伝わってきます。\n\n`;
  feedback += `特に「${longestTask.content}」に ${Math.floor(longestTask.duration / 60)}時間${longestTask.duration % 60}分を費やされたとのこと、この業務への真摯な取り組みが素晴らしいですね。\n\n`;

  if (longestTask.impression) {
    feedback += `所感として「${longestTask.impression}」とのことですが、業務を通じて得られた気づきや学びは今後の成長につながります。\n\n`;
  }

  feedback += `引き続き、無理のないペースで頑張ってください。応援しています!\n\n`;
  feedback += `---\n`;
  feedback += `タイムトラッキングシステム`;

  return feedback;
}

/**
 * フォールバック: AIが使えない場合の管理者フィードバック
 */
function generateFallbackAdminFeedback(adminData, allUserSummaries, targetDate) {
  let totalDuration = 0;
  let totalTasks = 0;
  const userStats = [];

  for (const userId in allUserSummaries) {
    const userData = allUserSummaries[userId];
    totalDuration += userData.totalDuration;
    totalTasks += userData.taskCount;
    userStats.push({
      name: userData.user.name,
      duration: userData.totalDuration,
      taskCount: userData.taskCount
    });
  }

  const dateStr = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy年MM月dd日');
  const hours = Math.floor(totalDuration / 60);
  const minutes = totalDuration % 60;

  let feedback = `${adminData.user.name} 様\n\n`;
  feedback += `${dateStr}のチーム全体の業務実績をご報告いたします。\n\n`;
  feedback += `【全体サマリー】\n`;
  feedback += `総稼働時間: ${hours}時間${minutes}分\n`;
  feedback += `総タスク数: ${totalTasks}件\n`;
  feedback += `メンバー数: ${userStats.length}名\n\n`;
  feedback += `【個人別実績】\n`;

  userStats.forEach((stat, index) => {
    const h = Math.floor(stat.duration / 60);
    const m = stat.duration % 60;
    feedback += `${index + 1}. ${stat.name}: ${h}時間${m}分 (${stat.taskCount}件)\n`;
  });

  feedback += `\nチーム全体で${hours}時間以上の稼働、素晴らしい成果です。各メンバーが積極的に業務に取り組んでいることが分かります。\n\n`;
  feedback += `引き続き、チーム全体のバランスを見ながら、効率的な業務遂行をサポートしてください。\n\n`;
  feedback += `---\n`;
  feedback += `タイムトラッキングシステム`;

  return feedback;
}

/**
 * トリガーを設定する関数 (初回セットアップ時に手動実行)
 */
function setupDailyTrigger() {
  // 既存のトリガーを削除
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'sendDailyFeedback') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // 毎日8:00に実行するトリガーを作成
  ScriptApp.newTrigger('sendDailyFeedback')
    .timeBased()
    .atHour(CONFIG.SEND_TIME_HOUR)
    .everyDays(1)
    .create();

  Logger.log('トリガー設定完了: 毎日8:00に実行されます');
}

/**
 * トリガーを削除する関数
 */
function deleteDailyTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'sendDailyFeedback') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  Logger.log('トリガー削除完了');
}

/**
 * テスト実行用: 手動でフィードバックを送信
 */
function testSendFeedback() {
  Logger.log('=== テスト実行 ===');
  sendDailyFeedback();
}
