// スプレッドシートの初期設定
// スプレッドシートIDはスクリプトプロパティ「SPREADSHEET_ID」で管理
// （未設定の場合は、このGASが紐づいているスプレッドシートを使う）
function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  const ss = (id && id.trim()) ? SpreadsheetApp.openById(id.trim()) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("スクリプトプロパティ SPREADSHEET_ID が設定されていません。");
  ensureSheets_(ss);
  return ss;
}
const SHEET_USERS = "users";
const SHEET_EVENTS = "events";
const SHEET_TODOS = "todos";
const SHEET_PARTICIPANTS = "event_participants"; 

// サーバー（GAS）のバージョン（更新したら上げる）
const GAS_VERSION = "2.1.1";
const GAS_UPDATED = "2026-12-19";

// 必要なシートが無ければ見出し付きで自動作成する
const SHEET_HEADERS = {
  users:              ["email", "nickname", "sns", "password", "isAdmin", "isFirstLogin"],
  events:             ["id", "title", "description", "sns_link", "email", "created_at"],
  todos:              ["id", "email", "task", "status", "created_at"],
  event_participants: ["event_id", "email", "nickname", "sns"]
};
function ensureSheets_(ss) {
  Object.keys(SHEET_HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(SHEET_HEADERS[name]);
      sh.setFrozenRows(1);
    }
  });
}

// CORS対応の共通JSONレスポンス出力関数
function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// GETリクエスト（掲示板イベント一覧および参加者情報の取得）
function doGet(e) {
  const action = e.parameter.action;

  try {
    if (action === "getVersion") {
      return jsonResponse({ success: true, version: GAS_VERSION, updated: GAS_UPDATED, models: GEMINI_ALLOWED_MODELS });
    }
    const sheet = getSpreadsheet_();
    if (action === "getEvents") {
      // イベント一覧の取得
      const eventRows = sheet.getSheetByName(SHEET_EVENTS).getDataRange().getValues();
      const eventHeaders = eventRows.shift();
      const events = eventRows.map(row => {
        let obj = {};
        eventHeaders.forEach((h, i) => obj[h] = row[i]);
        return obj;
      });

      // 参加者一覧の取得
      let participants = [];
      const partSheet = sheet.getSheetByName(SHEET_PARTICIPANTS);
      if (partSheet && partSheet.getLastRow() > 0) {
        const partRows = partSheet.getDataRange().getValues();
        const partHeaders = partRows.shift();
        participants = partRows.map(row => {
          let obj = {};
          partHeaders.forEach((h, i) => obj[h] = row[i]);
          return obj;
        });
      }

      // イベントデータに参加者オブジェクトリストを紐付ける（ニックネームとSNS）
      const mergedEvents = events.map(evt => {
        const list = participants.filter(p => p.eventId === evt.id).map(p => {
          return { nickname: p.nickname, sns: p.sns || "" };
        });
        const emails = participants.filter(p => p.eventId === evt.id).map(p => p.email);
        evt.participants = list; // 構造化データとしてフロントに渡す
        evt.participantEmails = emails; 
        return evt;
      });

      return jsonResponse({ success: true, data: mergedEvents });
    }
    return jsonResponse({ success: false, message: "Invalid action" });
  } catch (err) {
    return jsonResponse({ success: false, message: err.toString() });
  }
}

// POSTリクエスト（各制御アクションの振り分け）
function doPost(e) {
  try {
    const postData = JSON.parse(e.postData.contents);
    const action = postData.action;
    const sheet = getSpreadsheet_();

    switch(action) {
      case "register": return handleRegister(sheet, postData);
      case "login": return handleLogin(sheet, postData);
      case "changePassword": return handleChangePassword(sheet, postData);
      case "resetPassword": return handleResetPassword(sheet, postData);
      case "uploadScreenshot": return handleUploadScreenshot(sheet, postData);
      case "getTodos": return handleGetTodos(sheet, postData);
      case "addManualTodo": return handleAddManualTodo(sheet, postData);
      case "updateTodo": return handleUpdateTodo(sheet, postData);
      case "deleteTodo": return handleDeleteTodo(sheet, postData);
      case "addEvent": return handleAddEvent(sheet, postData);
      case "updateEvent": return handleUpdateEvent(sheet, postData);       
      case "deleteEvent": return handleDeleteEvent(sheet, postData);
      case "joinEvent": return handleJoinEvent(sheet, postData);             // SNSを保存できるように拡張
      case "cancelEvent": return handleCancelEvent(sheet, postData);         
      case "parseVoiceTask": return handleParseVoiceTask(sheet, postData);
      default: return jsonResponse({ success: false, message: "Unknown action" });
    }
  } catch (err) {
    return jsonResponse({ success: false, message: err.toString() });
  }
}

// 1. 会員登録処理
function handleRegister(sheet, data) {
  const userSheet = sheet.getSheetByName(SHEET_USERS);
  const rows = userSheet.getDataRange().getValues();
  const email = data.email.trim();
  
  for(let i=1; i<rows.length; i++) {
    if(rows[i][0] === email) return jsonResponse({ success: false, message: "このメールアドレスは既に登録されています。" });
  }
  
  const tempPassword = Math.random().toString(36).slice(-8);
  userSheet.appendRow([email, data.nickname, data.sns || "", tempPassword, false, true]);
  
  GmailApp.sendEmail(
    email, 
    "【コミュニティ】仮パスワード発行のお知らせ", 
    `会員登録ありがとうございます。\n\n仮パスワード: ${tempPassword}\n\n初回ログイン後にパスワードの変更をお願いいたします。`
  );
  
  return jsonResponse({ success: true, message: "仮パスワードをメール送信しました。" });
}

// 2. ログイン認証処理
function handleLogin(sheet, data) {
  const userSheet = sheet.getSheetByName(SHEET_USERS);
  const rows = userSheet.getDataRange().getValues();
  const email = data.email.trim();
  const password = data.password;
  
  for(let i=1; i<rows.length; i++) {
    if(rows[i][0] === email && String(rows[i][3]) === String(password)) {
      return jsonResponse({ 
        success: true, 
        user: { email: rows[i][0], nickname: rows[i][1], sns: rows[i][2], isAdmin: rows[i][4], isFirstLogin: rows[i][5] } 
      });
    }
  }
  return jsonResponse({ success: false, message: "メールアドレスまたはパスワードが違います。" });
}

// 3. パスワード変更処理（現在のパスワードを確認してから変更）
function handleChangePassword(sheet, data) {
  const userSheet = sheet.getSheetByName(SHEET_USERS);
  const rows = userSheet.getDataRange().getValues();
  const email = String(data.email || "").trim();
  const currentPassword = String(data.currentPassword || "");
  const newPassword = String(data.newPassword || "");

  if (!email) return jsonResponse({ success: false, message: "メールアドレスを入力してください。" });
  if (!currentPassword) return jsonResponse({ success: false, message: "現在のパスワードを入力してください。" });
  if (newPassword.length < 6) return jsonResponse({ success: false, message: "新しいパスワードは6文字以上にしてください。" });
  if (newPassword === currentPassword) return jsonResponse({ success: false, message: "現在と同じパスワードには変更できません。" });

  for(let i=1; i<rows.length; i++) {
    if(rows[i][0] === email) {
      if (String(rows[i][3]) !== currentPassword) {
        return jsonResponse({ success: false, message: "メールアドレスまたは現在のパスワードが違います。" });
      }
      userSheet.getRange(i+1, 4).setValue(newPassword);
      userSheet.getRange(i+1, 6).setValue(false);
      return jsonResponse({ success: true, message: "パスワードを変更しました。" });
    }
  }
  // 登録有無が分からないよう同じ文言を返す
  return jsonResponse({ success: false, message: "メールアドレスまたは現在のパスワードが違います。" });
}

// 4. パスワード再発行
function handleResetPassword(sheet, data) {
  const userSheet = sheet.getSheetByName(SHEET_USERS);
  const rows = userSheet.getDataRange().getValues();
  const email = data.email.trim();
  
  for(let i=1; i<rows.length; i++) {
    if(rows[i][0] === email) {
      const tempPassword = Math.random().toString(36).slice(-8);
      userSheet.getRange(i+1, 4).setValue(tempPassword);
      userSheet.getRange(i+1, 6).setValue(true);
      
      GmailApp.sendEmail(
        email, 
        "【音声＊画像入力TODOリスト】仮パスワード再発行のお知らせ", 
        `新しい仮パスワードを発行しました。\n\n仮パスワード: ${tempPassword}\n\nログイン後にパスワードの変更をお願いいたします。`
      );
      return jsonResponse({ success: true, message: "新しい仮パスワードをメール送信しました。" });
    }
  }
  return jsonResponse({ success: false, message: "登録されていないメールアドレスです。" });
}

// 5. ToDoリスト取得処理
function handleGetTodos(sheet, data) {
  const todoSheet = sheet.getSheetByName(SHEET_TODOS);
  const rows = todoSheet.getDataRange().getValues();
  const headers = rows.shift() || [];
  const myTodos = rows
    .filter(row => row[1] === data.email)
    .map(row => {
      let obj = {};
      headers.forEach((h, i) => obj[h] = row[i]);
      return obj;
    });
  return jsonResponse({ success: true, data: myTodos });
}

// 手動タスク追加処理
function handleAddManualTodo(sheet, data) {
  const todoSheet = sheet.getSheetByName(SHEET_TODOS);
  const newId = Utilities.getUuid();
  todoSheet.appendRow([newId, data.email, data.task, "open", new Date()]);
  return jsonResponse({ success: true });
}

// タスク内容・状態の修正処理
function handleUpdateTodo(sheet, data) {
  const todoSheet = sheet.getSheetByName(SHEET_TODOS);
  const rows = todoSheet.getDataRange().getValues();
  
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.id && rows[i][1] === data.email) {
      if (data.task !== undefined) todoSheet.getRange(i + 1, 3).setValue(data.task);
      if (data.status !== undefined) todoSheet.getRange(i + 1, 4).setValue(data.status);
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, message: "タスクが見つからないか、権限がありません。" });
}

// タスク削除処理
function handleDeleteTodo(sheet, data) {
  const todoSheet = sheet.getSheetByName(SHEET_TODOS);
  const rows = todoSheet.getDataRange().getValues();
  
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.id && rows[i][1] === data.email) {
      todoSheet.deleteRow(i + 1);
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, message: "タスクが見つからないか、権限がありません。" });
}

// 6. スクショ画像解析タスク抽出処理
function handleUploadScreenshot(sheet, data) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!apiKey) return jsonResponse({ success: false, message: "Gemini API Key が未設定です。" });

  const matches = data.image.match(/^data:(image\/.+);base64,(.*)$/);
  if (!matches) return jsonResponse({ success: false, message: "無効な画像データです。" });
  const mimeType = matches[1];
  const base64Data = matches[2];

  const payload = {
    contents: [{
      parts: [
        { text: "この画像（ToDoやスケジュールのスクショ）からタスク項目のみを抽出してください。余計な解説文は一切省き、タスクを1行に1つずつ箇条書き記号なしのテキストのみで出力してください。もしタスクが見つからない場合は、見つからない旨ではなく空文字を出力してください。" },
        { inlineData: { mimeType: mimeType, data: base64Data } }
      ]
    }]
  };

  const ai = callGemini_(apiKey, payload, data.model);
  if (!ai.ok) return jsonResponse({ success: false, message: "APIエラー: " + ai.message });

  try {
    const tasks = ai.text.split("\n").map(t => t.trim()).filter(t => t.length > 0);

    if (tasks.length === 0) return jsonResponse({ success: false, message: "画像からタスクを検出できませんでした。", usedModel: ai.usedModel, fallback: ai.fallback });

    const todoSheet = sheet.getSheetByName(SHEET_TODOS);
    tasks.forEach(task => {
      todoSheet.appendRow([Utilities.getUuid(), data.email, task, "open", new Date()]);
    });
    return jsonResponse({ success: true, tasks: tasks, usedModel: ai.usedModel, fallback: ai.fallback });
  } catch(e) {
    return jsonResponse({ success: false, message: "解析エラー詳細: " + e.toString(), detail: String(ai.text).slice(0, 200) });
  }
}

// 7. 音声入力テキストの自動要約＆ToDo直接登録
function handleParseVoiceTask(sheet, data) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!apiKey) return jsonResponse({ success: false, message: "Gemini API Key が未設定です。" });

  const voiceText = data.text;
  const prompt = `以下の文章はユーザーが音声入力したタスクに関するメモ（独り言）です。
ここから「具体的なタスク名（短く簡潔に）」と「詳細（日付や補足事項等）」を抽出してください。
出力は必ず以下のフォーマットのJSONオブジェクトのみ（バッククォーツ等の装飾は不要）で返却してください。
{"title": "抽出したタスク名", "description": "抽出した詳細（無ければ空文字）"}

文章：${voiceText}`;

  const ai = callGemini_(apiKey, {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { responseMimeType: "application/json" }
  }, data.model);
  if (!ai.ok) return jsonResponse({ success: false, message: "APIエラー: " + ai.message });

  try {
    let textResult = ai.text;
    textResult = textResult.replace(/```json/g, "").replace(/```/g, "").trim();
    const parsed = JSON.parse(textResult);

    const todoSheet = sheet.getSheetByName(SHEET_TODOS);
    const combinedTask = `${parsed.title} (詳細: ${parsed.description || 'なし'})`;
    todoSheet.appendRow([Utilities.getUuid(), data.email, combinedTask, "open", new Date()]);

    return jsonResponse({ success: true, title: parsed.title, description: parsed.description, usedModel: ai.usedModel, fallback: ai.fallback });
  } catch(e) {
    return jsonResponse({ success: false, message: "音声要約・登録に失敗しました。詳細: " + e.toString(), detail: String(ai.text).slice(0, 200) });
  }
}

// 8. イベント掲示板 新規追加投稿
function handleAddEvent(sheet, data) {
  const eventSheet = sheet.getSheetByName(SHEET_EVENTS);
  eventSheet.appendRow([Utilities.getUuid(), data.title, data.description, data.sns_link || "", data.email, new Date()]);
  return jsonResponse({ success: true });
}

// イベント内容の修正
function handleUpdateEvent(sheet, data) {
  const eventSheet = sheet.getSheetByName(SHEET_EVENTS);
  const rows = eventSheet.getDataRange().getValues();
  
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.id && rows[i][4] === data.email) {
      if (data.title !== undefined) eventSheet.getRange(i + 1, 2).setValue(data.title);
      if (data.description !== undefined) eventSheet.getRange(i + 1, 3).setValue(data.description);
      if (data.sns_link !== undefined) eventSheet.getRange(i + 1, 4).setValue(data.sns_link);
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, message: "投稿が見つからないか、編集権限がありません。" });
}

// 9. イベント掲示板 削除
function handleDeleteEvent(sheet, data) {
  const eventSheet = sheet.getSheetByName(SHEET_EVENTS);
  const userSheet = sheet.getSheetByName(SHEET_USERS);
  const rows = eventSheet.getDataRange().getValues();
  
  const userRows = userSheet.getDataRange().getValues();
  let isAdmin = false;
  for(let i=1; i<userRows.length; i++) {
    if(userRows[i][0] === data.email && userRows[i][4] === true) { isAdmin = true; break; }
  }

  for(let i=1; i<rows.length; i++) {
    if(rows[i][0] === data.id) {
      if(rows[i][4] === data.email || isAdmin) {
        eventSheet.deleteRow(i + 1);
        
        // 該当イベントの参加者レコードも全削除
        const partSheet = sheet.getSheetByName(SHEET_PARTICIPANTS);
        if (partSheet.getLastRow() > 1) {
          const partRows = partSheet.getDataRange().getValues();
          for (let j = partRows.length - 1; j >= 1; j--) {
            if (partRows[j][0] === data.id) partSheet.deleteRow(j + 1);
          }
        }
        return jsonResponse({ success: true });
      } else {
        return jsonResponse({ success: false, message: "削除権限がありません。" });
      }
    }
  }
  return jsonResponse({ success: false, message: "対象のイベントが見つかりません。" });
}

// イベントへの参加登録（ユーザー情報のSNSも同時に記録するよう拡張）
function handleJoinEvent(sheet, data) {
  const partSheet = sheet.getSheetByName(SHEET_PARTICIPANTS);
  const rows = partSheet.getDataRange().getValues();
  
  // 重複チェック
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.id && rows[i][1] === data.email) {
      return jsonResponse({ success: false, message: "既にこのイベントに参加登録しています。" });
    }
  }
  
  // A: eventId, B: email, C: nickname, D: sns を追加
  partSheet.appendRow([data.id, data.email, data.nickname, data.sns || ""]);
  return jsonResponse({ success: true });
}

// イベントの参加キャンセル
function handleCancelEvent(sheet, data) {
  const partSheet = sheet.getSheetByName(SHEET_PARTICIPANTS);
  const rows = partSheet.getDataRange().getValues();
  
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.id && rows[i][1] === data.email) {
      partSheet.deleteRow(i + 1);
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, message: "参加登録が見つかりませんでした。" });
}

// ===================================================================
// 10. Gemini モデル選択＆自動フォールバック
// ===================================================================

// 画面の選択肢と同じID（これ以外は自動モード扱い）
const GEMINI_ALLOWED_MODELS = [
  "gemini-4-hydrogen",
  "gemini-4-neon",
  "gemini-4-carbon",
  "gemini-3.8-flash",
  "gemini-3.5-flash"
];

// 自動モード（汎用の最新）の試行順
const GEMINI_AUTO_CHAIN = [
  "gemini-4-hydrogen",
  "gemini-3.8-flash",
  "gemini-3.5-flash"
];

/**
 * Gemini API 呼び出し（モデル選択＋使えない時は自動切替）
 * 戻り値: { ok, text, usedModel, fallback, message }
 */
function callGemini_(apiKey, payload, requestedModel) {
  const requested = GEMINI_ALLOWED_MODELS.indexOf(requestedModel) !== -1 ? requestedModel : "auto";
  const candidates = [];
  if (requested !== "auto") candidates.push(requested);
  GEMINI_AUTO_CHAIN.forEach(m => { if (candidates.indexOf(m) === -1) candidates.push(m); });

  let lastMessage = "不明なエラー";

  for (let i = 0; i < candidates.length; i++) {
    const model = candidates[i];
    const url = "https://generativelanguage.googleapis.com/v1beta/models/" + model + ":generateContent";
    const body = adjustPayloadForModel_(payload, model);

    for (let attempt = 0; attempt < 2; attempt++) {
      let res;
      try {
        res = UrlFetchApp.fetch(url, {
          method: "post",
          contentType: "application/json",
          headers: { "x-goog-api-key": apiKey },
          payload: JSON.stringify(body),
          muteHttpExceptions: true
        });
      } catch (err) {
        lastMessage = model + ": 通信エラー " + err;
        break;
      }

      const code = res.getResponseCode();
      const text = res.getContentText();

      if (code === 200) {
        try {
          const json = JSON.parse(text);
          const parts = (json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts) || [];
          const out = parts.filter(p => p.text && !p.thought).map(p => p.text).join("").trim();
          // 空文字（タスクなし）も正常な応答として返す
          return { ok: true, text: out, usedModel: model, fallback: requested !== "auto" && model !== requested };
        } catch (err) {
          lastMessage = model + ": 応答の解析に失敗";
        }
        break; // 解析失敗は次のモデルへ
      }

      try { lastMessage = model + ": " + (JSON.parse(text).error.message || ("HTTP " + code)); }
      catch (err) { lastMessage = model + ": HTTP " + code; }
      console.warn("[Gemini] " + lastMessage);

      if (code === 401) return { ok: false, message: lastMessage }; // APIキー不正
      if ((code === 429 || code >= 500) && attempt === 0) {
        Utilities.sleep(1500); // 混雑時は同じモデルで1回だけ再試行
        continue;
      }
      break; // 404（モデルなし）・403 などは次のモデルへ
    }
  }
  return { ok: false, message: lastMessage };
}

/** Gemini 4系向けにリクエストを調整 */
function adjustPayloadForModel_(payload, model) {
  const body = JSON.parse(JSON.stringify(payload));
  if (model.indexOf("gemini-4") === 0) {
    const gc = body.generationConfig || {};
    delete gc.temperature; delete gc.topP; delete gc.topK; // Gemini 4 では無視される
    const tc = gc.thinkingConfig || {};
    delete tc.thinkingBudget;
    if (!tc.thinkingLevel) tc.thinkingLevel = "low"; // タスク抽出は軽い処理なので高速化
    gc.thinkingConfig = tc;
    body.generationConfig = gc;
  }
  return body;
}

/**
 * 動作確認用：GASエディタでこの関数を選んで「実行」
 * 各モデルが使えるかをログに表示します
 */
function testGeminiModels() {
  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!apiKey) { console.log("スクリプトプロパティ GEMINI_API_KEY がありません"); return; }
  GEMINI_ALLOWED_MODELS.forEach(m => {
    const r = callGemini_(apiKey, { contents: [{ parts: [{ text: "OKとだけ返して" }] }] }, m);
    console.log(m + " → " + (r.ok ? (r.fallback ? "使えない（" + r.usedModel + "に切替）" : "OK") : "NG: " + r.message));
  });
}
