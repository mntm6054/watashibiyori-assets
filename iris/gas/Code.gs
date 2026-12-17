/**
 * イリス ⇔ Googleスプレッドシート 連携スクリプト
 *
 * ファイルは2つ：
 *   ・設定.gs … 合言葉・キーなど「自分の値」（一度入れたら、更新のときも触らない）
 *   ・Code.gs … このファイル。イリスの更新のときは、ここだけ全部貼り替える
 *
 * 使い方（5分）
 *  1. 連携したいスプレッドシートを開く →「拡張機能」→「Apps Script」
 *  2. 最初から入っている文字を全部消して、このファイルの中身を貼り付け
 *  3. 左の「ファイル」の＋ →「スクリプト」→ 名前「設定」で作り、設定.gs の中身を貼って KEY などを入れる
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
 *
 * SNSの数字（設定.gs の SNS_SHEETS）… 別のスプレッドシートの「実績」「日次」タブを読みます
 *   実績：1行目に 投稿日時 | 本文 | 表示 | いいね | コメント（列の順番は自由・名前で探します）
 *   日次：1行目に 日付 | フォロワー数
 */
// 設定.gs に無い項目は初期値で動く
const VERSION_ = "20.3";
function cfg_(name, def) {
  const c = {
    KEY: typeof KEY !== "undefined" ? KEY : undefined,
    SHEET_ID: typeof SHEET_ID !== "undefined" ? SHEET_ID : undefined,
    WRITE_SHEET: typeof WRITE_SHEET !== "undefined" ? WRITE_SHEET : undefined,
    TTS_KEY: typeof TTS_KEY !== "undefined" ? TTS_KEY : undefined,
    TTS_VOICE: typeof TTS_VOICE !== "undefined" ? TTS_VOICE : undefined,
    SNS_SHEETS: typeof SNS_SHEETS !== "undefined" ? SNS_SHEETS : undefined
  };
  return c[name] === undefined ? def : c[name];
}


function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!cfg_("KEY", "")) return out_({ ok: false, error: "設定.gs（合言葉 KEY）がありません。Apps Script に「設定」ファイルを作ってください" });
  if (p.key !== cfg_("KEY", "")) return out_({ ok: false, error: "合言葉（キー）が違います" });
  try {
    if (p.a === "add") return out_(add_(p));
    if (p.a === "tts") return out_(tts_(p.text));
    const items = readAll_();
    const sns = readSns_();
    const all = items.concat(sns.items);
    const tts = !!cfg_("TTS_KEY", "");
    if (p.a === "ping") {
      const cats = {};
      all.forEach(function (r) { cats[r.category] = 1; });
      return out_({ ok: true, count: all.length, categories: Object.keys(cats), name: book_().getName(), tts: tts, sns: sns.errors, v: VERSION_ });
    }
    return out_({ ok: true, items: all, posts: sns.posts, tts: tts, sns: sns.errors });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function add_(p) {
  const ss = book_();
  const WS = cfg_("WRITE_SHEET", "データ");
  let sh = ss.getSheetByName(WS);
  if (!sh) {
    sh = ss.insertSheet(WS);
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
  const tz = book_().getSpreadsheetTimeZone() || Session.getScriptTimeZone() || "Asia/Tokyo";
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
  if (x === "" || x == null) return null;
  const n = typeof x === "number" ? x : Number(String(x).replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? null : n;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function book_() {
  const id = cfg_("SHEET_ID", "");
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}

// 答えの文章を音声ファイル（MP3）にする：同じ文章は6時間覚えておき、2回目からすぐ返す
function tts_(text) {
  const tk = cfg_("TTS_KEY", ""), tv = cfg_("TTS_VOICE", "ja-JP-Neural2-B");
  if (!tk) return { ok: false, error: "TTS_KEY が未設定です" };
  text = String(text || "").slice(0, 600);
  if (!text) return { ok: false, error: "文章がありません" };
  const cache = CacheService.getScriptCache();
  const id = "tts_" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, tv + text, Utilities.Charset.UTF_8));
  const hit = cache.get(id);
  if (hit) return { ok: true, audio: hit, cached: true };
  const res = UrlFetchApp.fetch("https://texttospeech.googleapis.com/v1/text:synthesize?key=" + encodeURIComponent(tk), {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ input: { text: text }, voice: { languageCode: "ja-JP", name: tv }, audioConfig: { audioEncoding: "MP3", speakingRate: 1.1 } })
  });
  const j = JSON.parse(res.getContentText() || "{}");
  if (!j.audioContent) return { ok: false, error: (j.error && j.error.message) || "音声を作れませんでした" };
  if (j.audioContent.length < 100000) cache.put(id, j.audioContent, 21600);
  return { ok: true, audio: j.audioContent };
}

// SNSの数字を読む（なぎ_数字記録 など）：投稿ごとの表示・いいね・コメントと、日ごとのフォロワー数
function readSns_() {
  const list = cfg_("SNS_SHEETS", []);
  const res = { items: [], posts: [], errors: [] };
  list.forEach(function (s) {
    try {
      const ss = SpreadsheetApp.openById(s.id), nm = s.name;
      const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || "Asia/Tokyo"; // シートの時間帯で日付・時刻を読む
      const col = function (head, re) { for (let i = 0; i < head.length; i++) if (re.test(String(head[i]))) return i; return -1; };
      const jt = ss.getSheetByName("実績");
      if (jt && jt.getLastRow() > 1) {
        const rg = jt.getDataRange(), v = rg.getValues(), dv = rg.getDisplayValues(), h = v[0];
        const cD = col(h, /^投稿日時|^日時|^日付/), cB = col(h, /^本文/), cV = col(h, /^表示$/), cL = col(h, /^いいね$/), cC = col(h, /^コメント$/), cN = col(h, /管理番号/);
        for (let i = 1; i < v.length; i++) {
          const shown = String(dv[i][cD] || ""), date = toDate_(shown, tz) || toDate_(v[i][cD], tz); // シートに見えている日時をそのまま使う（時間帯のずれを防ぐ）
          if (!date) continue;
          const time = (shown.match(/(\d{1,2}:\d{2})/) || [])[1] || "";
          const views = toNum_(v[i][cV]), likes = toNum_(v[i][cL]), cm = toNum_(v[i][cC]);
          res.items.push({ date: date, category: nm + "の投稿数", value: 1, unit: "本", src: nm });
          if (views !== null) res.items.push({ date: date, category: nm + "の表示", value: views, unit: "回", src: nm });
          if (likes !== null) res.items.push({ date: date, category: nm + "のいいね", value: likes, unit: "件", src: nm });
          if (cm !== null) res.items.push({ date: date, category: nm + "のコメント", value: cm, unit: "件", src: nm });
          res.posts.push({ acct: nm, date: date, time: time, no: cN >= 0 ? String(v[i][cN]) : "", head: String(v[i][cB] || "").split(/\n/)[0].slice(0, 60), views: views, likes: likes, comments: cm });
        }
      }
      const dt = ss.getSheetByName("日次");
      if (dt && dt.getLastRow() > 1) {
        const rg = dt.getDataRange(), v = rg.getValues(), dv = rg.getDisplayValues(), h = v[0], cD = col(h, /^日付/), cF = col(h, /フォロワー/);
        for (let i = 1; i < v.length; i++) {
          const date = toDate_(String(dv[i][cD] || ""), tz) || toDate_(v[i][cD], tz), f = toNum_(v[i][cF]);
          if (date && f !== null) res.items.push({ date: date, category: nm + "のフォロワー", value: f, unit: "人", src: nm, last: true });
        }
      }
    } catch (e) { res.errors.push(s.name + "：" + String(e)); }
  });
  return res;
}
