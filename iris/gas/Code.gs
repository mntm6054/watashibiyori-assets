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
const VERSION_ = "27";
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
    if (p.a === "draft") return out_(draft_(p));
    if (p.a === "fixslots") return out_(fixSlots_());
    if (p.a === "edit") return out_(edit_(p));
    if (p.a === "restate") return out_(restate_(p));
    if (p.a === "cmts") return out_(cmts_(p));
    if (p.a === "creply") return out_(creply_(p));
    if (p.a === "board") return out_(board_(p));
    if (p.a === "settype") return out_(settype_(p));
    if (p.a === "srcs") return out_(srcs_());
    if (p.a === "skip") return out_(skip_(p.src));
    if (p.a === "upload") return out_(upload_(p));
    if (p.a === "buzzlog") return out_(buzzlog_(p));
    if (p.a === "buzz") return out_(buzz_(p));
    if (p.a === "recent") return out_(recent_());
    if (p.a === "memo") return out_(memo_(p));
    if (p.a === "buzzlist") return out_(buzzlist_());
    const items = readAll_();
    const sns = readSns_();
    const all = items.concat(sns.items);
    const tts = !!cfg_("TTS_KEY", "");
    if (p.a === "ping") {
      const cats = {};
      all.forEach(function (r) { cats[r.category] = 1; });
      return out_({ ok: true, count: all.length, categories: Object.keys(cats), name: book_().getName(), tts: tts, sns: sns.errors, v: VERSION_, drafts: draftCount_(), memos: memos_(), goals: goals_(), stock: stock_() });
    }
    return out_({ ok: true, items: all, posts: sns.posts, tts: tts, sns: sns.errors, drafts: draftCount_(), memos: memos_(), goals: goals_(), stock: stock_(), v: VERSION_ });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

// 長い本文はPOSTで受け取る（中身はGETと同じ）
function doPost(e) { return doGet(e); }

/* ---------- バズ元リライトの自動記入（SNS_SHEETS の posts＝投稿管理シートID） ----------
 * 列：A 管理番号 / B 予定日時 / C 本文 / D ツリー / E トピックタグ / F 状態 / G 投稿ID / H 投稿URL / I メモ
 * 状態は「下書き」で入れる → 投稿管理の仕組みが20時の承認メールに載せる。承認されるまで投稿されない */
const SLOTS_ = ["07:30", "12:15", "21:00", "22:30"];
const AUTO_TAG_ = "自動リライト";
function postSheet_(acct) {
  const list = cfg_("SNS_SHEETS", []);
  const s = list.filter(function (x) { return x.posts && (!acct || x.name === acct); })[0];
  if (!s) throw new Error("設定.gs の SNS_SHEETS に posts（投稿管理シートのID）がありません");
  const ss = SpreadsheetApp.openById(s.posts);
  return { sh: ss.getSheetByName("シート1") || ss.getSheets()[0], tz: ss.getSpreadsheetTimeZone() || "Asia/Tokyo", name: s.name };
}
function draft_(p) {
  const text = String(p.text || "").trim();
  if (!text) return { ok: false, error: "本文がありません" };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = postSheet_(p.acct), sh = t.sh, n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 9).getValues() : [];
    const head = text.split(/\n/)[0];
    if (v.some(function (r) { return String(r[2]).split(/\n/)[0] === head; })) return { ok: false, error: "同じ書き出しの投稿があります", dup: true };
    const taken = takenSlots_(v, t.tz, -1);
    const at = freeSlot_(taken, t.tz, Number(p.from || 2), p.slot);
    if (!at) return { ok: false, error: "3週間先まで空き枠がありません" };
    let max = 0;
    v.forEach(function (r) { const m = String(r[0]).match(/^R(\d+)$/); if (m) max = Math.max(max, Number(m[1])); });
    const no = "R" + ("0" + (max + 1)).slice(-2);
    const memo = [AUTO_TAG_, p.type ? "型：" + p.type : "", p.src ? "元：" + p.src : "", p.note || ""].filter(String).join("／");
    sh.appendRow([no, "", text, p.tree || "", "", "下書き", "", "", memo]);
    sh.getRange(sh.getLastRow(), 2).setNumberFormat("@").setValue(at); // 既存の行と同じ「2026-12-20 07:30」の文字で入れる
    return { ok: true, no: no, at: at };
  } finally { lock.releaseLock(); }
}
// 予定日時のセル（日付でも「2026-12-20 07:30」の文字でも）を「yyyy-MM-dd HH:mm」にそろえる
function slotKey_(x, tz) {
  if (x instanceof Date) return Utilities.formatDate(x, tz, "yyyy-MM-dd HH:mm");
  const m = String(x || "").trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})[ T]+(\d{1,2}):(\d{2})/);
  if (!m) return "";
  const z = function (n) { return ("0" + n).slice(-2); };
  return m[1] + "-" + z(m[2]) + "-" + z(m[3]) + " " + z(m[4]) + ":" + m[5];
}
function takenSlots_(v, tz, skipIndex) {
  const taken = {};
  v.forEach(function (r, i) { if (i === skipIndex || /エラー|時間切れ/.test(r[5])) return; const k = slotKey_(r[1], tz); if (k) taken[k] = 1; });
  return taken;
}
function freeSlot_(taken, tz, from, slot) {
  for (let d = from; d <= 21; d++) {
    const ymd = Utilities.formatDate(new Date(Date.now() + d * 864e5), tz, "yyyy-MM-dd");
    for (let i = 0; i < SLOTS_.length; i++) {
      const key = ymd + " " + SLOTS_[i];
      if ((!slot || slot === SLOTS_[i]) && !taken[key]) return key;
    }
  }
  return null;
}
// 自動リライト案（下書き・承認待ち）が他の投稿と同じ時刻なら、空き枠へ移す
function fixSlots_() {
  const t = postSheet_(), sh = t.sh, n = sh.getLastRow();
  if (n < 2) return { ok: true, moved: [] };
  const v = sh.getRange(2, 1, n - 1, 9).getValues(), moved = [], count = {};
  v.forEach(function (r) { if (/エラー|時間切れ/.test(r[5])) return; const k = slotKey_(r[1], t.tz); if (k) count[k] = (count[k] || 0) + 1; });
  v.forEach(function (r, i) {
    const k = slotKey_(r[1], t.tz);
    if (!(String(r[8]).indexOf(AUTO_TAG_) === 0 && /下書き|承認待ち/.test(r[5]) && (count[k] > 1 || !k))) return;
    const taken = takenSlots_(v, t.tz, i), at = freeSlot_(taken, t.tz, 2);
    if (!at) return;
    count[k]--; v[i][1] = at;
    sh.getRange(i + 2, 2).setNumberFormat("@").setValue(at);
    moved.push({ no: r[0], from: k, to: at });
  });
  return { ok: true, moved: moved };
}
// 自動リライト案（下書き・承認待ちのR番号だけ）の本文・ツリー・予定日時を直す。人が書いた行と承認済みの行には触らない
// 型の札だけを付ける：メモに「型：」がまだ無い行に「型：〇〇」を書き足す（本文・日時・状態は一切さわらない）
function settype_(p) {
  const ty = String(p.type || "").trim().replace(/[／\/]/g, "・").slice(0, 20);
  if (!ty) return { ok: false, error: "型が空です" };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = postSheet_(p.acct), sh = t.sh, n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 9).getValues() : [];
    const i = v.findIndex(function (r) { return String(r[0]) === String(p.no || ""); });
    if (i < 0) return { ok: false, error: "その番号はありません" };
    const memo = String(v[i][8] || "");
    if (/型：/.test(memo)) return { ok: true, no: v[i][0], skipped: "もう型があります" };
    sh.getRange(i + 2, 9).setValue((memo ? memo + "／" : "") + "型：" + ty);
    return { ok: true, no: v[i][0], type: ty };
  } finally { lock.releaseLock(); }
}

function edit_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = postSheet_(p.acct), sh = t.sh, n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 9).getValues() : [];
    const i = v.findIndex(function (r) { return String(r[0]) === String(p.no || ""); });
    if (i < 0) return { ok: false, error: "その番号はありません" };
    const r = v[i];
    // owner_ok=1：ヌナが「変えて」と言った時だけ。人が書いた行・承認済みの行も直せる（投稿済み・投稿中は直せない）
    const owner = String(p.owner_ok || "") === "1";
    if (owner ? /投稿済|投稿中/.test(r[5]) : (String(r[8]).indexOf(AUTO_TAG_) !== 0 || !/下書き|承認待ち/.test(r[5])))
      return { ok: false, error: owner ? "投稿済み・投稿中の行は直せません" : "自動リライト案の下書き・承認待ちだけ直せます（ヌナのOKがあれば owner_ok=1）" };
    const out = { ok: true, no: r[0] };
    if (p.at) {
      const k = slotKey_(p.at, t.tz);
      if (!k) return { ok: false, error: "予定日時の形が違います（例 2026-12-18 22:30）" };
      if (takenSlots_(v, t.tz, i)[k]) return { ok: false, error: "その時刻は埋まっています" };
      if (new Date(k.replace(" ", "T") + ":00+09:00").getTime() < Date.now() + 3 * 3600e3) return { ok: false, error: "3時間より先の時刻にしてください" };
      sh.getRange(i + 2, 2).setNumberFormat("@").setValue(k); out.at = k;
    }
    if (p.text) {
      const head = String(p.text).split(/\n/)[0];
      if (v.some(function (x, j) { return j !== i && String(x[2]).split(/\n/)[0] === head; })) return { ok: false, error: "同じ書き出しの投稿があります", dup: true };
      sh.getRange(i + 2, 3).setValue(p.text); out.text = true;
    }
    if (p.tree != null && p.tree !== "") sh.getRange(i + 2, 4).setValue(p.tree === "-" ? "" : p.tree);
    if (p.note || owner) sh.getRange(i + 2, 9).setValue(String(r[8]) + "／" + (owner ? "ヌナOKでイリスが修正" + Utilities.formatDate(new Date(), t.tz, "M/d HH:mm") + (p.note ? "：" : "") : "") + (p.note || ""));
    return out;
  } finally { lock.releaseLock(); }
}
// 時間切れの行を、新しい時刻で「承認」に戻す（ヌナが任せた時だけ：owner_ok=1）
function restate_(p) {
  if (String(p.owner_ok || "") !== "1") return { ok: false, error: "ヌナのOKがある時だけ（owner_ok=1）" };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = postSheet_(p.acct), sh = t.sh, n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 9).getValues() : [];
    const i = v.findIndex(function (r) { return String(r[0]) === String(p.no || ""); });
    if (i < 0) return { ok: false, error: "その番号はありません" };
    if (String(v[i][5]) !== "時間切れ") return { ok: false, error: "時間切れの行だけ戻せます（今は「" + v[i][5] + "」）" };
    const k = slotKey_(p.at || "", t.tz);
    if (!k) return { ok: false, error: "予定日時の形が違います（例 2026-12-28 07:30）" };
    if (takenSlots_(v, t.tz, i)[k]) return { ok: false, error: "その時刻は埋まっています" };
    if (new Date(k.replace(" ", "T") + ":00+09:00").getTime() < Date.now() + 3 * 3600e3) return { ok: false, error: "3時間より先の時刻にしてください" };
    sh.getRange(i + 2, 2).setNumberFormat("@").setValue(k);
    sh.getRange(i + 2, 6).setValue("承認");
    sh.getRange(i + 2, 9).setValue(String(v[i][8]) + "／時間切れから入れ直し" + Utilities.formatDate(new Date(), t.tz, "M/d"));
    return { ok: true, no: v[i][0], at: k };
  } finally { lock.releaseLock(); }
}

// コメント返信：なぎ_数字記録の「コメント」タブ（A投稿日時 B管理番号 Cコメント日時 Dコメント本文 E返信したか FコメントID G返信文）
function cmtSheet_(acct) {
  const s = cfg_("SNS_SHEETS", []).filter(function (x) { return x.id && (!acct || x.name === acct); })[0];
  if (!s) throw new Error("設定.gs の SNS_SHEETS に id（数字記録シートのID）がありません");
  const sh = SpreadsheetApp.openById(s.id).getSheetByName("コメント");
  if (!sh) throw new Error("数字記録シートに「コメント」タブがありません");
  return { sh: sh, s: s };
}
// まだ返していないコメント（返信文も空）の一覧。投稿の本文も付ける
function cmts_(p) {
  const c = cmtSheet_(p.acct), n = c.sh.getLastRow();
  if (n < 2) return { ok: true, items: [] };
  const v = c.sh.getRange(2, 1, n - 1, 7).getDisplayValues();
  const texts = {};
  if (c.s.posts) try {
    const t = postSheet_(c.s.name), pn = t.sh.getLastRow();
    if (pn > 1) t.sh.getRange(2, 1, pn - 1, 3).getValues().forEach(function (r) { texts[String(r[0]).trim()] = String(r[2]); });
  } catch (e) {}
  const items = [];
  v.forEach(function (r, i) {
    if (r[4] || r[6] || !r[5]) return;
    items.push({ row: i + 2, no: r[1], at: r[2], text: r[3], post: texts[String(r[1]).trim()] || "" });
  });
  return { ok: true, items: items.slice(0, 20), left: Math.max(0, items.length - 20) };
}
// 返信文を入れる（なぎ_投稿管理のスクリプトが1時間おきに返信する）。text=- は「返さない」
function creply_(p) {
  const text = String(p.text || "").trim();
  if (!text) return { ok: false, error: "返信文がありません" };
  if (text.length > 300) return { ok: false, error: "返信は300文字まで" };
  if (/https?:\/\//.test(text)) return { ok: false, error: "リンクは入れられません" };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const c = cmtSheet_(p.acct), row = Number(p.row || 0);
    if (row < 2 || row > c.sh.getLastRow()) return { ok: false, error: "その行はありません" };
    const r = c.sh.getRange(row, 1, 1, 7).getDisplayValues()[0];
    if (r[4] || r[6]) return { ok: true, row: row, skipped: "もう返信済み・返信文あり" };
    if (text === "-") { c.sh.getRange(row, 5).setValue("返さない"); return { ok: true, row: row, none: true }; }
    c.sh.getRange(row, 7).setValue(text);
    return { ok: true, row: row };
  } finally { lock.releaseLock(); }
}
// 取り込み済みのバズ元（ファイルID）一覧：同じスクショを二度書かないため
function srcs_() {
  const t = postSheet_(), n = t.sh.getLastRow(), out = {};
  if (n > 1) t.sh.getRange(2, 9, n - 1, 1).getValues().forEach(function (r) {
    const m = String(r[0]).match(/元：([^／]+)/); if (m) out[m[1]] = 1;
  });
  String(PropertiesService.getScriptProperties().getProperty("BUZZ_SKIP") || "").split(",").forEach(function (id) { if (id) out[id] = 1; });
  return { ok: true, srcs: Object.keys(out) };
}
// バズ元フォルダ（SNS_SHEETS の buzz）の、まだ取り込んでいない画像を渡す（1回5枚まで）
function buzz_(p) {
  const s = cfg_("SNS_SHEETS", []).filter(function (x) { return x.buzz; })[0];
  if (!s) return { ok: false, error: "設定.gs の SNS_SHEETS に buzz（バズ元フォルダのID）がありません" };
  const done = {}; srcs_().srcs.forEach(function (id) { done[id] = 1; });
  const skip = {}; String(p.skip || "").split(",").forEach(function (id) { if (id) skip[id] = 1; });
  const it = DriveApp.getFolderById(s.buzz).getFiles(), list = [];
  while (it.hasNext()) {
    const f = it.next();
    if (!/^image\//.test(f.getMimeType()) || done[f.getId()] || skip[f.getId()] || /接続テスト/.test(f.getName())) continue;
    list.push(f);
  }
  list.sort(function (a, b) { return a.getDateCreated() - b.getDateCreated(); });
  return { ok: true, left: list.length, files: list.slice(0, Number(p.max || 5)).map(function (f) {
    return { id: f.getId(), name: f.getName(), mime: f.getMimeType(), created: f.getDateCreated(), b64: Utilities.base64Encode(f.getBlob().getBytes()) };
  }) };
}
// イリスから届いたバズ投稿の写メを「バズ元」フォルダへ保存
function upload_(p) {
  const s = cfg_("SNS_SHEETS", []).filter(function (x) { return x.buzz; })[0];
  if (!s) return { ok: false, error: "設定.gs の SNS_SHEETS に buzz（バズ元フォルダのID）がありません" };
  if (!p.b64) return { ok: false, error: "画像がありません" };
  const stamp = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd_HHmmss");
  const f = DriveApp.getFolderById(s.buzz).createFile(Utilities.newBlob(Utilities.base64Decode(p.b64), p.mime || "image/jpeg", "イリス_" + stamp + "_" + (p.name || "buzz.jpg")));
  return { ok: true, id: f.getId() };
}
// 写メから読み取った中身を、投稿管理シートの「バズ元」タブに1行で記録（同じファイルは上書き）
const BUZZ_HEAD_ = ["記録日時", "投稿日時", "アカウント名", "投稿文", "いいね", "表示", "コメント", "型", "リライト案", "メモ", "ファイルID"];
function buzzlog_(p) {
  if (!p.src) return { ok: false, error: "src（ファイルID）がありません" };
  const ss = postSheet_(p.acct).sh.getParent();
  let sh = ss.getSheetByName("バズ元");
  if (!sh) { sh = ss.insertSheet("バズ元"); sh.appendRow(BUZZ_HEAD_); sh.setFrozenRows(1); sh.getRange(1, 1, 1, BUZZ_HEAD_.length).setFontWeight("bold"); }
  const num = function (x) { const n = toNum_(String(x == null ? "" : x).replace(/[,，]/g, "").replace(/([\d.]+)\s*万/, function (_, a) { return String(Number(a) * 10000); })); return n === null ? "" : n; };
  const row = [new Date(), p.posted || "", p.account || "", p.text || "", num(p.likes), num(p.views), num(p.comments), p.type || "", p.drafts || "", p.note || "", p.src];
  const n = sh.getLastRow(), ids = n > 1 ? sh.getRange(2, 11, n - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  const i = ids.indexOf(p.src);
  if (i >= 0) { // 空の項目は前の値を残す
    const cur = sh.getRange(i + 2, 1, 1, row.length).getValues()[0];
    sh.getRange(i + 2, 1, 1, row.length).setValues([row.map(function (v, k) { return k > 0 && v === "" ? cur[k] : v; })]);
  } else sh.appendRow(row);
  return { ok: true, row: i >= 0 ? i + 2 : sh.getLastRow() };
}
/* ---------- イリスのメモ（コメント回り案・週の振り返り）：投稿管理ブックの「イリスのメモ」タブ ---------- */
const MEMO_HEAD_ = ["日時", "種類", "内容"];
function memoSheet_(make) {
  const ss = postSheet_().sh.getParent();
  let sh = ss.getSheetByName("イリスのメモ");
  if (!sh && make) { sh = ss.insertSheet("イリスのメモ"); sh.appendRow(MEMO_HEAD_); sh.setFrozenRows(1); sh.getRange(1, 1, 1, 3).setFontWeight("bold"); }
  return sh;
}
function memo_(p) {
  const kind = String(p.kind || "").trim(), text = String(p.text || "").trim();
  if (!/^(コメント回り|週の振り返り|振り返り|ヨンへ|ラブルへ|ヌナへの提案|ヌナの決定)$/.test(kind)) return { ok: false, error: "種類は「コメント回り」「週の振り返り」「振り返り」「ヨンへ」「ラブルへ」「ヌナへの提案」「ヌナの決定」" };
  if (!text) return { ok: false, error: "内容が空です" };
  const sh = memoSheet_(true);
  sh.appendRow([new Date(), kind, text.slice(0, 4000)]);
  return { ok: true, row: sh.getLastRow() };
}
// 種類ごとの最新1件（コメント回りは36時間以内だけ）
function memos_() {
  try {
    const sh = memoSheet_(false); if (!sh || sh.getLastRow() < 2) return {};
    const n = sh.getLastRow(), v = sh.getRange(Math.max(2, n - 60), 1, Math.min(61, n - 1), 3).getValues(), out = {};
    for (let i = v.length - 1; i >= 0; i--) {
      const k = v[i][1] === "コメント回り" ? "cmt" : v[i][1] === "週の振り返り" ? "week" : v[i][1] === "振り返り" ? "day" : v[i][1] === "ヌナへの提案" ? "ask" : "";
      if (!k || out[k] || !(v[i][0] instanceof Date)) continue;
      if (k === "cmt" && Date.now() - v[i][0].getTime() > 36 * 3600e3) continue;
      out[k] = { at: v[i][0].getTime(), text: String(v[i][2]) };
    }
    return out;
  } catch (e) { return {}; }
}
// ヨンとラブルの連絡板：直近の書き込み（新しい順・最大40件）。days で日数をしぼる（既定7日）
function board_(p) {
  const sh = memoSheet_(false); if (!sh || sh.getLastRow() < 2) return { ok: true, items: [] };
  const days = Math.min(30, Number(p.days || 7)), from = Date.now() - days * 864e5, n = sh.getLastRow();
  const v = sh.getRange(Math.max(2, n - 300), 1, Math.min(301, n - 1), 3).getValues(), out = [];
  for (let i = v.length - 1; i >= 0 && out.length < 40; i--) {
    if (!/^(ヨンへ|ラブルへ|ヌナへの提案|ヌナの決定)$/.test(String(v[i][1]))) continue;
    if (!(v[i][0] instanceof Date) || v[i][0].getTime() < from) continue;
    out.push({ at: Utilities.formatDate(v[i][0], "Asia/Tokyo", "yyyy-MM-dd HH:mm"), kind: v[i][1], text: String(v[i][2]) });
  }
  return { ok: true, items: out };
}
// フォロワーの目標（設定.gs の SNS_SHEETS に goals:[30,100,…] があればそれ）
function goals_() {
  const o = {};
  cfg_("SNS_SHEETS", []).forEach(function (s) { o[s.name] = (s.goals && s.goals.length ? s.goals : [30, 100, 300, 1000]).map(Number); });
  return o;
}
// バズ元タブの一覧（コメント回りの行き先選び用）
function buzzlist_() {
  const sh = postSheet_().sh.getParent().getSheetByName("バズ元");
  if (!sh || sh.getLastRow() < 2) return { ok: true, rows: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, BUZZ_HEAD_.length).getDisplayValues();
  return { ok: true, rows: v.map(function (r) { return { logged: r[0], posted: r[1], account: r[2], head: String(r[3]).split(/\n/)[0].slice(0, 60), likes: r[4], views: r[5], comments: r[6], type: r[7], note: r[9], src: r[10] }; }) };
}

// 使わなかったバズ元（2万未満など）を覚えて、次から渡さない
function skip_(id) {
  if (!id) return { ok: false, error: "src がありません" };
  const pr = PropertiesService.getScriptProperties(), cur = String(pr.getProperty("BUZZ_SKIP") || "").split(",").filter(String);
  if (cur.indexOf(id) < 0) cur.push(id);
  pr.setProperty("BUZZ_SKIP", cur.slice(-300).join(","));
  return { ok: true };
}
// 直近の投稿（書き出しのかぶり確認用）
function recent_() {
  const t = postSheet_(), n = t.sh.getLastRow();
  if (n < 2) return { ok: true, rows: [] };
  // 最後の60行＋行の位置にかかわらず「7日前〜これから」の予定の行（古い番号を後の日に入れた場合も漏らさない）
  const all = t.sh.getRange(2, 1, n - 1, 9).getValues(), from = Utilities.formatDate(new Date(Date.now() - 7 * 864e5), t.tz, "yyyy-MM-dd");
  const rows = all.filter(function (r, i) { return i >= all.length - 60 || slotKey_(r[1], t.tz) >= from; });
  return { ok: true, rows: rows.map(function (r) { return { no: r[0], at: slotKey_(r[1], t.tz) || r[1], st: r[5], text: r[2], memo: r[8] }; }) };
}
// 承認待ちの自動リライト案の本数（朝の報告で読み上げる）
// 写メの状況：送った枚数・使えた枚数・使わなかった枚数・これから読む枚数と、何日何時の投稿文まであるか
function stock_() {
  try {
    const s = cfg_("SNS_SHEETS", []).filter(function (x) { return x.buzz && x.posts; })[0];
    if (!s) return null;
    const t = postSheet_(), n = t.sh.getLastRow(), used = {}, now = Utilities.formatDate(new Date(), t.tz, "yyyy-MM-dd HH:mm");
    let until = "", drafts = 0;
    if (n > 1) t.sh.getRange(2, 2, n - 1, 8).getValues().forEach(function (r) {
      const m = String(r[7]).match(/元：([^／]+)/); if (m) used[m[1]] = 1;
      const at = slotKey_(r[0], t.tz), st = String(r[4]);
      if (!at || at < now || /投稿済|時間切れ|エラー|投稿中/.test(st)) return;
      if (at > until) until = at;
      if (/下書き|承認待ち/.test(st)) drafts++;
    });
    const skip = {}; String(PropertiesService.getScriptProperties().getProperty("BUZZ_SKIP") || "").split(",").forEach(function (id) { if (id) skip[id] = 1; });
    const it = DriveApp.getFolderById(s.buzz).getFiles(); let sent = 0, ok = 0, ng = 0;
    while (it.hasNext()) {
      const f = it.next();
      if (!/^image\//.test(f.getMimeType()) || /接続テスト/.test(f.getName())) continue;
      sent++; const id = f.getId();
      if (used[id]) ok++; else if (skip[id]) ng++;
    }
    return { sent: sent, used: ok, skipped: ng, waiting: sent - ok - ng, until: until, drafts: drafts };
  } catch (e) { return null; }
}

function draftCount_() {
  try {
    const t = postSheet_(), n = t.sh.getLastRow();
    if (n < 2) return 0;
    return t.sh.getRange(2, 6, n - 1, 4).getValues().filter(function (r) { return /下書き|承認待ち/.test(r[0]) && String(r[3]).indexOf(AUTO_TAG_) === 0; }).length;
  } catch (e) { return null; }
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
      // 投稿管理シートのメモ「型：〇〇」を管理番号でひもづける（型ごとの伸びを見るため）
      const types = {};
      if (s.posts) try {
        const ps = SpreadsheetApp.openById(s.posts), psh = ps.getSheetByName("シート1") || ps.getSheets()[0], pn = psh.getLastRow();
        if (pn > 1) psh.getRange(2, 1, pn - 1, 9).getValues().forEach(function (r) { const m = String(r[8]).match(/型：([^／\/]+)/); if (m) types[String(r[0]).trim()] = m[1].trim(); });
      } catch (e) { res.errors.push(nm + "の投稿管理：" + e); }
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
          const no = cN >= 0 ? String(v[i][cN]).trim() : "";
          res.posts.push({ acct: nm, date: date, time: time, no: no, type: types[no] || "", head: String(v[i][cB] || "").split(/\n/)[0].slice(0, 60), views: views, likes: likes, comments: cm });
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

// 自動リライトを使い始める時に1回だけ実行（ドライブとシートの許可を出す）。ログに「OK」が出れば準備完了
function jidou_kyoka() {
  const s = cfg_("SNS_SHEETS", []).filter(function (x) { return x.posts && x.buzz; })[0];
  if (!s) { Logger.log("設定の SNS_SHEETS に posts と buzz を入れてください"); return; }
  const folder = DriveApp.getFolderById(s.buzz), f = folder.getName(), t = postSheet_(s.name);
  folder.createFile("接続テスト.txt", "イリスの許可の確認用（自動で消えます）").setTrashed(true); // 写メを保存する許可も出す
  Logger.log("OK：フォルダ「" + f + "」と投稿管理シート（" + t.sh.getLastRow() + "行）を読めました");
}
