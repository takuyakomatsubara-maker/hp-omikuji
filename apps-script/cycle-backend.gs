// 生理周期記録アプリ用のバックエンド (Google Apps Script)
//
// セットアップ手順は ../CYCLE_SETUP.md を参照してください。
// 1. Google スプレッドシートを新規作成
// 2. Apps Scriptを開く(スプレッドシートの「拡張機能」から、または
//    script.google.com で単体プロジェクトとして作ってもよい。後者の場合は
//    下のSPREADSHEET_IDにスプレッドシートのIDを設定すること)
// 3. このファイルの内容を貼り付ける
// 4. WRITE_TOKEN / READ_TOKEN を自分だけのランダムな文字列に書き換える
//    (このリポジトリは公開なので、ここには実際の値を書かないこと)
// 5. setupSheets を一度実行して権限を許可し、シートを作成する
// 6. デプロイ > 新しいデプロイ > ウェブアプリ
//    - 実行するユーザー: 自分
//    - アクセスできるユーザー: 全員
// 7. 発行されたURLを控えておく(フロント側の設定で使う)

// ここに書く7日/7日/28日という数字は「スプレッドシートの列」とは関係ない、
// このファイル内のテスト関数だけで使う値なので調整不要。
// 画面表示に使う周期の日数設定は、フロント側のJSファイル先頭にまとめる(次の段階で作成)。
const CONFIG = {
  WRITE_TOKEN: "REPLACE_WITH_YOUR_OWN_WRITE_TOKEN", // 記録の追加・更新・削除ができるトークン
  READ_TOKEN: "REPLACE_WITH_YOUR_OWN_READ_TOKEN", // 閲覧しかできないトークン
  // スプレッドシートの「拡張機能 > Apps Script」から開いた場合は空文字のままでよい。
  // script.google.com で単体のプロジェクトとして作った場合は、
  // スプレッドシートのURL(.../d/【ここ】/edit)に含まれるIDをここに入れる。
  SPREADSHEET_ID: "",
};

// シートの定義。1箇所にまとめておくことで、列を増やしたくなったときもここだけ直せばよい。
const SHEETS = {
  cycles: {
    name: "cycles",
    columns: ["id", "withdrawal_start", "note"],
    dateColumn: "withdrawal_start",
  },
  bleeding: {
    name: "bleeding",
    columns: ["id", "date", "note"],
    dateColumn: "date",
  },
  logs: {
    name: "logs",
    columns: ["id", "date", "mood", "condition", "note"],
    dateColumn: "date",
  },
};

const DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/;

function doGet(e) {
  const token = String((e.parameter && e.parameter.token) || "").trim();
  const role = tokenRole(token);
  if (!role) {
    return jsonOutput({ error: "unauthorized" });
  }

  const result = { role: role };
  Object.keys(SHEETS).forEach(function (key) {
    result[key] = readAll(key);
  });
  return jsonOutput(result);
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOutput({ error: "invalid_body" });
  }

  const token = String(body.token || "").trim();
  const role = tokenRole(token);
  if (role !== "write") {
    // 閲覧専用トークンでの書き込みも、トークンが無い/間違っている場合と
    // 同じ扱いで拒否する。
    return jsonOutput({ error: "unauthorized" });
  }

  const sheetKey = body.sheet;
  if (!SHEETS[sheetKey]) {
    return jsonOutput({ error: "invalid_sheet" });
  }

  try {
    if (body.action === "add") {
      const id = addRow(sheetKey, body.data || {});
      return jsonOutput({ ok: true, id: id });
    } else if (body.action === "update") {
      updateRow(sheetKey, body.id, body.data || {});
      return jsonOutput({ ok: true });
    } else if (body.action === "delete") {
      deleteRow(sheetKey, body.id);
      return jsonOutput({ ok: true });
    } else {
      return jsonOutput({ error: "invalid_action" });
    }
  } catch (err) {
    return jsonOutput({ error: String(err.message || err) });
  }
}

function tokenRole(token) {
  if (!token) return null;
  if (token === CONFIG.WRITE_TOKEN) return "write";
  if (token === CONFIG.READ_TOKEN) return "read";
  return null;
}

// ---- シート操作 ----

// SPREADSHEET_IDが設定されていればそれをIDで開く(単体プロジェクトの場合)。
// 空文字なら、このスクリプトが紐づいているスプレッドシートを使う
// (「拡張機能 > Apps Script」から開いた場合)。
function getSpreadsheet() {
  if (CONFIG.SPREADSHEET_ID) {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet(key) {
  const def = SHEETS[key];
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(def.name);
  if (!sheet) {
    sheet = ss.insertSheet(def.name);
    sheet.appendRow(def.columns);
    // 日付の列は「文字列」として固定する(自動でDate型に変換されると
    // タイムゾーンのズレで日付が1日ずれることがあるため)。
    const dateColIndex = def.columns.indexOf(def.dateColumn) + 1;
    sheet.getRange(1, dateColIndex, sheet.getMaxRows(), 1).setNumberFormat("@");
  }
  return sheet;
}

function readAll(key) {
  const def = SHEETS[key];
  const sheet = getSheet(key);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, def.columns.length).getValues();
  return values
    .filter(function (row) {
      return row[0] !== "" && row[0] !== null;
    })
    .map(function (row) {
      const obj = {};
      def.columns.forEach(function (col, i) {
        obj[col] = cellToValue(row[i]);
      });
      return obj;
    });
}

// 列を「文字列」に固定していても、シート上で直接手入力した場合などは
// Date型になってしまうことがあるための保険。
function cellToValue(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return v;
}

function addRow(key, data) {
  const def = SHEETS[key];
  validateData(key, data, false);
  const id = Utilities.getUuid();
  const sheet = getSheet(key);
  const row = def.columns.map(function (col) {
    if (col === "id") return id;
    const v = data[col];
    return v === undefined || v === null ? "" : v;
  });
  sheet.appendRow(row);
  return id;
}

function updateRow(key, id, data) {
  if (!id) throw new Error("id_required");
  const def = SHEETS[key];
  validateData(key, data, true);
  const sheet = getSheet(key);
  const rowNum = findRowNumById(sheet, id);
  if (!rowNum) throw new Error("not_found");

  def.columns.forEach(function (col, colIdx) {
    if (col === "id") return;
    if (data[col] !== undefined) {
      sheet.getRange(rowNum, colIdx + 1).setValue(data[col]);
    }
  });
}

function deleteRow(key, id) {
  if (!id) throw new Error("id_required");
  const sheet = getSheet(key);
  const rowNum = findRowNumById(sheet, id);
  if (!rowNum) throw new Error("not_found");
  sheet.deleteRow(rowNum);
}

function findRowNumById(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      return i + 2;
    }
  }
  return null;
}

// ---- 入力チェック ----

function validateData(key, data, isUpdate) {
  if (key === "cycles") {
    if (!isUpdate || data.withdrawal_start !== undefined) {
      requireDate(data.withdrawal_start, "withdrawal_start");
    }
  } else if (key === "bleeding") {
    if (!isUpdate || data.date !== undefined) {
      requireDate(data.date, "date");
    }
  } else if (key === "logs") {
    if (!isUpdate || data.date !== undefined) {
      requireDate(data.date, "date");
    }
    if (!isUpdate || data.mood !== undefined) {
      requireRating(data.mood, "mood");
    }
    if (!isUpdate || data.condition !== undefined) {
      requireRating(data.condition, "condition");
    }
  }
}

function requireDate(v, fieldName) {
  if (typeof v !== "string" || !DATE_PATTERN.test(v)) {
    throw new Error("invalid_" + fieldName);
  }
}

function requireRating(v, fieldName) {
  if (typeof v !== "number" || !Number.isInteger(v) || v < 1 || v > 5) {
    throw new Error("invalid_" + fieldName);
  }
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}

// ---- 動作確認用のテスト関数 ----
// Apps Scriptエディタで各関数を選んで「実行」ボタンを押し、
// 「実行ログ」に表示される内容を確認する。
// (初回実行時は権限の許可を求められるので許可する)

// 最初に一度だけ実行する。3つのシート(cycles / bleeding / logs)を作成する。
function setupSheets() {
  Object.keys(SHEETS).forEach(function (key) {
    getSheet(key);
  });
  Logger.log("シートの準備ができました: cycles / bleeding / logs");
}

// doGet の動作確認。WRITE_TOKENを書き換えた後に実行すること。
function testDoGet() {
  const fakeEvent = { parameter: { token: CONFIG.WRITE_TOKEN } };
  const output = doGet(fakeEvent);
  Logger.log(output.getContent());
}

// 休薬開始の記録を1件追加するテスト。実行後、スプレッドシートの
// cyclesシートに行が増えていることを確認する。
function testAddCycle() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        token: CONFIG.WRITE_TOKEN,
        action: "add",
        sheet: "cycles",
        data: { withdrawal_start: "2024-06-01", note: "テスト" },
      }),
    },
  };
  const output = doPost(fakeEvent);
  Logger.log(output.getContent());
}

// 会った日の記録を1件追加するテスト。
function testAddLog() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        token: CONFIG.WRITE_TOKEN,
        action: "add",
        sheet: "logs",
        data: { date: "2024-06-10", mood: 4, condition: 3, note: "テスト" },
      }),
    },
  };
  const output = doPost(fakeEvent);
  Logger.log(output.getContent());
}

// 出血観測の記録を1件追加するテスト。
function testAddBleeding() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        token: CONFIG.WRITE_TOKEN,
        action: "add",
        sheet: "bleeding",
        data: { date: "2024-06-02", note: "テスト" },
      }),
    },
  };
  const output = doPost(fakeEvent);
  Logger.log(output.getContent());
}

// 上のテストで追加した行を消すためのテスト。
// 実行ログに出たidを下のTEST_IDに貼り付けてから実行する。
function testDeleteById() {
  const TEST_ID = "ここに消したい行のidを貼り付ける";
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        token: CONFIG.WRITE_TOKEN,
        action: "delete",
        sheet: "cycles", // 消したいシート名に変更する (cycles / bleeding / logs)
        id: TEST_ID,
      }),
    },
  };
  const output = doPost(fakeEvent);
  Logger.log(output.getContent());
}

// 閲覧専用トークンで書き込みが拒否されることを確認するテスト。
// "unauthorized" が返れば正常。
function testReadOnlyTokenCannotWrite() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        token: CONFIG.READ_TOKEN,
        action: "add",
        sheet: "cycles",
        data: { withdrawal_start: "2024-06-01" },
      }),
    },
  };
  const output = doPost(fakeEvent);
  Logger.log(output.getContent());
}
