/**
 * 逆転点数計算機(GitHub Pages) → 麻雀成績管理表「入力シート」への転記用。
 *
 * 既存の code.gs はそのままで、この内容を新しいファイル(例: webInput.gs)として
 * Apps Script プロジェクトに追加する。
 *
 * デプロイ手順:
 *   1. Apps Script エディタ右上の「デプロイ」→「新しいデプロイ」
 *   2. 種類の選択(歯車)→「ウェブアプリ」
 *   3. 次のユーザーとして実行: 自分
 *      アクセスできるユーザー: 全員
 *   4. デプロイ → 表示された /exec で終わる URL を index.html の SHEET_ENDPOINT に貼る
 *
 * 注意: 書き込むのは「入力シート」の C6:D9(氏名・ポイント/素点)だけ。
 *       役満・流局トビ欄と F11 の更新チェックには触らない。
 */

const WEB_INPUT_SHEET = "入力シート";
const WEB_INPUT_RANGE = "C6:D9";
// index.html 側の SHEET_TOKEN と同じ文字列にする。
const WEB_INPUT_TOKEN = "mj-8f3a2c71";

function doGet() {
  return webInputJson({ ok: true, message: "麻雀成績管理表 入力エンドポイント" });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");

    if (body.token !== WEB_INPUT_TOKEN) {
      return webInputJson({ ok: false, error: "トークンが一致しません" });
    }

    const players = body.players || [];
    if (players.length !== 4) {
      return webInputJson({ ok: false, error: "4人分のデータが必要です" });
    }

    const rows = players.map(function (p) {
      const score = Number(p.score);
      if (!isFinite(score)) throw new Error("点数が数値ではありません");
      return [String(p.name || "").trim(), score];
    });

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) {
      return webInputJson({ ok: false, error: "処理中です。少し待って再送信してください" });
    }
    try {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(WEB_INPUT_SHEET);
      if (!sheet) return webInputJson({ ok: false, error: "入力シートが見つかりません" });
      sheet.getRange(WEB_INPUT_RANGE).setValues(rows);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }

    return webInputJson({ ok: true, written: rows.length });
  } catch (err) {
    return webInputJson({ ok: false, error: String(err) });
  }
}

function webInputJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
