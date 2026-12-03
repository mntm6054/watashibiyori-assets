/**
 * なぎ｜承認メール ＆ 承認画面（星乃のIRISと同じ形）
 *
 * 置き場所：ラブルが作ったスプレッドシート「なぎ_投稿管理」の Apps Script
 * 役割：承認メールを送る → リンク先の画面で本文・ツリーを直して「承認する」/「スキップ」
 *       → シートの「状態」を 承認 / 保留 にする
 * 投稿と数字の記録はラブルがする（このスクリプトは投稿しない。Threadsの合鍵も不要）
 *
 * シートの列（ラブルの形）：
 *   A 管理番号 / B 予定日時 / C 本文 / D ツリー / E トピックタグ / F 状態 / G 投稿ID / H 投稿URL / I メモ
 */

const TZ = 'Asia/Tokyo';
const COL = { KEY: 1, AT: 2, TEXT: 3, TREE: 4, TAG: 5, ST: 6, ID: 7, URL: 8, MEMO: 9 };
const NCOL = 9;
const MAIL_AHEAD_H = 36;              // 何時間先までの投稿を承認メールに入れるか
const WAITING = ['下書き', '承認待ち']; // 承認画面に出す状態

/* ========== 最初に1回だけ実行 ========== */
function setup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid().replace(/-/g, ''));
  // このスクリプトのトリガーだけ作り直す（星乃・占いの仕組みには影響しない）
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('mailPending').timeBased().everyHours(1).create();
  Logger.log('設定OK。次は「デプロイ」→「新しいデプロイ」→ ウェブアプリ');
}

/* ========== 承認メール（1時間おき） ========== */
function mailPending() {
  const url = webUrl_();
  if (!url) { Logger.log('WEBAPP_URL が未設定です'); return; }
  const p = PropertiesService.getScriptProperties();
  const mailed = JSON.parse(p.getProperty('MAILED') || '{}');
  const now = Date.now();
  const sh = sheet_();
  const list = rows_().filter(r =>
    WAITING.indexOf(r.st) >= 0 && r.at && r.at.getTime() > now &&
    r.at.getTime() - now < MAIL_AHEAD_H * 3600e3 && !mailed[r.key + '|' + r.at.getTime()]);
  if (!list.length) return;

  const stamp = Utilities.formatDate(new Date(), TZ, 'M/d H:mm');
  const subject = '【なぎ・承認待ち】投稿案が' + list.length + '本あります。（' + stamp + '）';
  const body = '【なぎ・承認待ち】投稿案が' + list.length + '本あります。\n'
    + url + '?a=posts&k=' + p.getProperty('SECRET');
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, body);

  list.forEach(r => {
    mailed[r.key + '|' + r.at.getTime()] = 1;
    if (r.st === '下書き') sh.getRange(r.row, COL.ST).setValue('承認待ち');
  });
  p.setProperty('MAILED', JSON.stringify(mailed));
}

/* ========== 承認画面 ========== */
function doGet(e) {
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if ((e.parameter.k || '') !== secret) return HtmlService.createHtmlOutput('リンクが正しくありません');

  const now = Date.now();
  const list = rows_().filter(r => WAITING.indexOf(r.st) >= 0 && r.at && r.at.getTime() > now)
    .sort((a, b) => a.at - b.at);

  let cards = '';
  list.forEach(r => {
    const id = esc_(r.key);
    cards += '<div class="card" id="c_' + id + '">'
      + '<div class="head">' + fmt_(r.at) + '｜ ' + id + '</div>'
      + '<div class="sub">投稿先：nagi.kounenki</div>'
      + (r.memo.indexOf('⚠') >= 0 ? '<div class="warn">' + esc_(r.memo) + '</div>' : '')
      + '<textarea id="t_' + id + '" class="box">' + esc_(r.text) + '</textarea>'
      + '<div class="label">ツリー（自分の投稿へのコメント。空なら出しません）</div>'
      + '<textarea id="r_' + id + '" class="box tree">' + esc_(r.tree) + '</textarea>'
      + '<div class="btns">'
      + '<button class="ok" onclick="go(\'' + id + '\',\'ok\')">承認する</button>'
      + '<button class="skip" onclick="go(\'' + id + '\',\'skip\')">スキップ</button>'
      + '</div></div>';
  });
  if (!list.length) cards = '<div class="card"><div class="head">承認待ちの投稿はありません</div></div>';

  const html = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1">'
    + '<style>'
    + 'body{margin:0;background:#f5efe6;font-family:-apple-system,"Hiragino Sans","Noto Sans JP",sans-serif;color:#33354a}'
    + '.wrap{max-width:560px;margin:auto;padding:20px 16px 40px}'
    + 'h1{font-size:22px;margin:8px 4px 16px}'
    + '.card{background:#fff;border:1px solid #eadfd2;border-radius:18px;padding:16px;margin-bottom:16px}'
    + '.head{font-weight:700;font-size:15px;line-height:1.6}'
    + '.sub{color:#8a8578;font-size:13px;margin:4px 0 10px}'
    + '.warn{color:#b3261e;font-size:13px;margin:0 0 10px}'
    + '.label{color:#8a8578;font-size:13px;margin:12px 0 6px}'
    + '.box{width:100%;box-sizing:border-box;border:1px solid #e6dccf;border-radius:12px;padding:10px 12px;'
    + 'font-size:16px;line-height:1.75;color:#33354a;min-height:180px;resize:vertical;font-family:inherit}'
    + '.tree{min-height:110px}'
    + '.btns{display:flex;gap:12px;margin-top:14px}'
    + 'button{flex:1;border-radius:999px;padding:14px 0;font-size:16px;font-weight:700}'
    + '.ok{background:#2f3350;color:#fff;border:0}'
    + '.skip{background:#fff;color:#2a7de1;border:1px solid #e6dccf}'
    + '.done{font-weight:700;color:#2f6b3f;padding:8px 0}'
    + '</style></head><body><div class="wrap">'
    + '<h1>投稿の承認（' + list.length + '件）</h1>' + cards
    + '</div><script>'
    + 'function go(id,op){var c=document.getElementById("c_"+id);'
    + 'var t=document.getElementById("t_"+id).value,r=document.getElementById("r_"+id).value;'
    + 'c.querySelectorAll("button").forEach(function(b){b.disabled=true});'
    + 'google.script.run.withSuccessHandler(function(m){c.innerHTML="<div class=done>"+m+"</div>"})'
    + '.withFailureHandler(function(e){alert("エラー："+e.message);c.querySelectorAll("button").forEach(function(b){b.disabled=false})})'
    + '.decide(id,op,t,r,' + JSON.stringify(secret) + ')}'
    + '</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('なぎ｜投稿の承認')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 承認画面のボタンから呼ばれる
function decide(key, op, text, tree, s) {
  if (s !== PropertiesService.getScriptProperties().getProperty('SECRET')) throw new Error('リンクが正しくありません');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const r = rows_().filter(x => x.key === key)[0];
    if (!r) throw new Error(key + ' が見つかりません');
    if (WAITING.indexOf(r.st) < 0) return key + '：すでに「' + r.st + '」になっています';

    if (op === 'skip') {
      sh.getRange(r.row, COL.ST).setValue('保留');
      return key + '：スキップしました（投稿しません）';
    }
    const newText = String(text || '').replace(/\r\n/g, '\n').trim();
    const newTree = String(tree || '').replace(/\r\n/g, '\n').trim();
    if (!newText) throw new Error('本文が空です');
    if (newText.length > 500 || newTree.length > 500) throw new Error('1投稿は500文字までです');
    const changed = newText !== r.text.trim() || newTree !== r.tree.trim();
    if (changed) {
      sh.getRange(r.row, COL.TEXT, 1, 2).setValues([[newText, newTree]]);
      if (r.memo.indexOf('オーナー修正あり') < 0) {
        sh.getRange(r.row, COL.MEMO).setValue((r.memo ? r.memo + ' ' : '') + 'オーナー修正あり');
      }
    }
    sh.getRange(r.row, COL.ST).setValue('承認');
    return key + '：承認しました。' + fmt_(r.at) + 'に投稿されます' + (changed ? '（修正を保存しました）' : '');
  } finally {
    lock.releaseLock();
  }
}

/* ========== 小物 ========== */
function sheet_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName('シート1') || ss.getSheets()[0];
}
function webUrl_() {
  return PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl();
}
function fmt_(d) { return Utilities.formatDate(d, TZ, 'M/d(E) HH:mm'); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

function toDate_(v) {
  if (v instanceof Date) return v;
  const s = String(v).trim();
  const fmts = ['yyyy-MM-dd HH:mm', 'yyyy/MM/dd HH:mm', 'yyyy-MM-dd H:mm', 'yyyy/MM/dd H:mm', 'yyyy-MM-dd HH:mm:ss', 'yyyy/MM/dd HH:mm:ss'];
  for (let i = 0; i < fmts.length; i++) {
    try { const d = Utilities.parseDate(s, TZ, fmts[i]); if (d && !isNaN(d)) return d; } catch (e) { /* 次の形を試す */ }
  }
  return null;
}

function rows_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, NCOL).getValues().map((v, i) => ({
    row: i + 2,
    key: String(v[0]).trim(),
    at: toDate_(v[1]),
    text: String(v[2]),
    tree: String(v[3]),
    st: String(v[5]).trim(),
    memo: String(v[8]).trim(),
  })).filter(r => r.key && r.text);
}
