const KEY = "iris-0000";   // ← ★ここの iris-0000 を好きな合言葉に変える（半角英数字）
const SHEET_ID = "";        // （空でOK）スプレッドシートの「拡張機能」から開いていない場合だけ、シートURLの /d/ と /edit の間の文字を入れる
const WRITE_SHEET = "データ"; // 声で記録した数字を書き込むシート名
const TTS_KEY = "";         // ← ★自動で声を返すための Google Cloud の APIキー（設定方法はイリスの「困った時は…」）
const TTS_VOICE = "ja-JP-Neural2-B"; // イリスの声（女性）。男性にするなら ja-JP-Neural2-C

/**
 * イリス ⇔ Googleスプレッドシート 連携スクリプト
 *
 * 使い方（5分）
 *  1. 連携したいスプレッドシートを開く →「拡張機能」→「Apps Script」
 *  2. 最初から入っている文字を全部消して、このファイルの中身を貼り付け
 *  3. 1行目の KEY を好きな合言葉に変える（イリスの設定画面にも同じ言葉を入れます）
 *  4. 右上「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *       次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 *  5. 出てきた「ウェブアプリのURL（…/exec）」をイリスの「設定・連携」に貼り付けて「接続テスト」
 *
 * 読めるシートの形（どちらでもOK・複数シートも全部読みます。名前が _ で始まるシートは読みません）
 *  A) 縦に並べる形   … 1行目：日付 | 項目 | 数値 | 単位
 *                        例）2026/12/01 | 売上 | 12000 | 円
 *  B) 横に並べる形   … 1行目：日付 | 売上(円) | 問い合わせ(件) | LP閲覧(回) …
 *                        例）2026/12/01 | 12000 | 3 | 54
 *     （かっこの中は単位。なくても大丈夫です）
 *
 * イリスに声で記録した数字は「データ」シート（A の形）に1行ずつ追加されます。
 */


function doGet(e) {
  const p = (e && e.parameter) || {};
  if (KEY && p.key !== KEY) return out_({ ok: false, error: "合言葉（キー）が違います" });
  try {
    if (p.a === "add") return out_(add_(p));
    if (p.a === "tts") return out_(tts_(p.text));
    const items = readAll_();
    if (p.a === "ping") {
      const cats = {};
      items.forEach(function (r) { cats[r.category] = 1; });
      return out_({ ok: true, count: items.length, categories: Object.keys(cats), name: book_().getName(), tts: !!TTS_KEY });
    }
    return out_({ ok: true, items: items, tts: !!TTS_KEY });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function add_(p) {
  const ss = book_();
  let sh = ss.getSheetByName(WRITE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(WRITE_SHEET);
    sh.appendRow(["日付", "項目", "数値", "単位", "出どころ"]);
  }
  const v = Number(p.value);
  if (!p.category || isNaN(v)) return { ok: false, error: "項目か数値がありません" };
  const d = p.date ? new Date(p.date.replace(/-/g, "/")) : new Date();
  sh.appendRow([d, p.category, v, p.unit || "", p.src || "イリス"]);
  sh.getRange(sh.getLastRow(), 1).setNumberFormat("yyyy/mm/dd");
  return { ok: true };
}

function readAll_() {
  const tz = Session.getScriptTimeZone() || "Asia/Tokyo";
  const out = [];
  book_().getSheets().forEach(function (sh) {
    if (/^_/.test(sh.getName()) || sh.getLastRow() < 2) return;
    const v = sh.getDataRange().getValues();
    const head = v[0].map(function (h) { return String(h).trim(); });
    const isLong = /項目|カテゴリ|category/i.test(head[1] || "");
    for (let i = 1; i < v.length; i++) {
      const date = toDate_(v[i][0], tz);
      if (!date) continue;
      if (isLong) {
        const cat = String(v[i][1] || "").trim();
        const num = toNum_(v[i][2]);
        if (cat && num !== null) out.push({ date: date, category: cat, value: num, unit: String(v[i][3] || ""), src: "シート" });
      } else {
        for (let c = 1; c < head.length; c++) {
          if (!head[c]) continue;
          const num = toNum_(v[i][c]);
          if (num === null) continue;
          const m = head[c].match(/^(.+?)\s*[（(](.+?)[)）]\s*$/);
          out.push({ date: date, category: m ? m[1] : head[c], value: num, unit: m ? m[2] : "", src: "シート" });
        }
      }
    }
  });
  return out;
}

function toDate_(x, tz) {
  if (x instanceof Date && !isNaN(x)) return Utilities.formatDate(x, tz, "yyyy-MM-dd");
  const m = String(x).match(/(\d{4})[\/\-.年](\d{1,2})[\/\-.月](\d{1,2})/);
  return m ? m[1] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[3]).slice(-2) : null;
}
function toNum_(x) {
  if (x === "" || x === null) return null;
  const n = typeof x === "number" ? x : Number(String(x).replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? null : n;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function book_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
}

// 答えの文章を音声ファイル（MP3）にする：同じ文章は6時間覚えておき、2回目からすぐ返す
function tts_(text) {
  if (!TTS_KEY) return { ok: false, error: "TTS_KEY が未設定です" };
  text = String(text || "").slice(0, 600);
  if (!text) return { ok: false, error: "文章がありません" };
  const cache = CacheService.getScriptCache();
  const id = "tts_" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, TTS_VOICE + text, Utilities.Charset.UTF_8));
  const hit = cache.get(id);
  if (hit) return { ok: true, audio: hit, cached: true };
  const res = UrlFetchApp.fetch("https://texttospeech.googleapis.com/v1/text:synthesize?key=" + encodeURIComponent(TTS_KEY), {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ input: { text: text }, voice: { languageCode: "ja-JP", name: TTS_VOICE }, audioConfig: { audioEncoding: "MP3", speakingRate: 1.1 } })
  });
  const j = JSON.parse(res.getContentText() || "{}");
  if (!j.audioContent) return { ok: false, error: (j.error && j.error.message) || "音声を作れませんでした" };
  if (j.audioContent.length < 100000) cache.put(id, j.audioContent, 21600);
  return { ok: true, audio: j.audioContent };
}
