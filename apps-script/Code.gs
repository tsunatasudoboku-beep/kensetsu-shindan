/**
 * 建設業 離職率・高齢化率診断 — データ受信用 Google Apps Script
 *
 * 【設定手順】
 * 1. https://sheets.new で新しいスプレッドシートを作成（名前例：「診断データ収集」）
 * 2. メニュー「拡張機能」→「Apps Script」を開く
 * 3. このファイルの内容をすべて貼り付けて保存
 * 4. 右上「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *    - 次のユーザーとして実行：自分
 *    - アクセスできるユーザー：全員
 * 5. 表示された「ウェブアプリのURL」をコピーして、
 *    index.html の GAS_URL = "" に貼り付ける
 */

// 送信があるたびに通知メールを受け取りたい場合はアドレスを設定（不要なら "" のまま）
const NOTIFY_EMAIL = "tsuna.tasu.doboku@gmail.com";

const SHEET_NAME = "診断データ";

const HEADERS = [
  "受信日時", "会社名", "メールアドレス",
  "期首社員数", "離職者数", "離職率(%)", "離職率判定",
  "現在社員数", "55歳以上", "高齢化率(%)", "高齢化判定",
  "29歳以下", "若手率(%)", "UserAgent"
];

function doPost(e) {
  try {
    const p = e.parameter;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(HEADERS);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#0f5c8c").setFontColor("#ffffff");
      sheet.setFrozenRows(1);
    }

    sheet.appendRow([
      new Date(), p.company || "", p.email || "",
      p.startCount || "", p.leavers || "", p.turnoverRate || "", p.turnoverVerdict || "",
      p.totalCount || "", p.seniorCount || "", p.agingRate || "", p.agingVerdict || "",
      p.youngCount || "", p.youngRate || "", p.userAgent || ""
    ]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: "【診断ツール】新しい回答：" + (p.company || "会社名未入力"),
        body:
          "診断ツールに新しい回答がありました。\n\n" +
          "会社名: " + (p.company || "") + "\n" +
          "メール: " + (p.email || "") + "\n" +
          "離職率: " + (p.turnoverRate || "") + "%（" + (p.turnoverVerdict || "") + "）\n" +
          "高齢化率: " + (p.agingRate || "") + "%（" + (p.agingVerdict || "") + "）\n\n" +
          "スプレッドシート:\n" + ss.getUrl()
      });
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// 動作確認用（ウェブアプリURLをブラウザで開くと表示される）
function doGet() {
  return ContentService.createTextOutput("診断データ受信サービスは稼働中です。");
}
