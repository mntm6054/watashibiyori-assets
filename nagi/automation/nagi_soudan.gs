/**
 * なぎ｜文字相談（フォーム → ヨンが下書き → ヌナが承認 → メールで返信）すべて0円
 *
 * 置き場所：スプレッドシート「なぎ_相談」の Apps Script（拡張機能 → Apps Script）
 * 流れ：
 *   1. 相談フォームに送信 → 「相談」シートに記録、受付メールを自動で返す（文面は固定）
 *   2. ヨンが1日2回、「下書き待ち」を読んで、下書きを Drive の「なぎ_相談_下書き」フォルダに置く
 *   3. このスクリプトが1時間おきに下書きを取り込み → ヌナに承認メール
 *   4. ヌナが承認画面で「送る」→ なぎ用アドレスから相手にメールが届く
 * 身バレ防止：なぎ用アドレス（NAGI_FROM）がGmailの「送信元」に登録されていないと、相手には一通も送らない
 * 星乃・占い・なぎ_投稿管理の仕組みには一切さわらない（このスクリプトのトリガーだけを扱う）
 */

const TZ = 'Asia/Tokyo';
const DRAFT_FOLDER_ID = '1D7cTvbu2kSCvZKDP2NV2S28He-R-y-AU'; // なぎ_相談_下書き
const SHEET = '相談';
const HEAD = ['ID', '受付日時', 'メール', 'ニックネーム', '区分', '相談内容', '状態', '至急', '下書き', '送信文', '送信日時', 'メモ', '読んだ理由', 'なりたい姿', '紹介'];
const C = { ID: 1, AT: 2, MAIL: 3, NAME: 4, KIND: 5, BODY: 6, ST: 7, URG: 8, DRAFT: 9, SENT: 10, SENTAT: 11, MEMO: 12, WHY: 13, GOAL: 14, SHARE: 15 };
const NCOL = HEAD.length;
const EARLY_DAYS = 7;     // 発売記念：最初の相談から7日間
const NOTE_LIMIT = 20;    // 先着20名
const REMIND_H = 24;      // 24時間返していなければ再通知
const URGENT_WORDS = ['消えたい', '死にたい', '死のう', '自殺', 'いなくなりたい', '生きていたくない', '殴られ', '暴力', '首を'];

/* ========== 最初に1回だけ実行 ========== */
function setup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid().replace(/-/g, ''));
  // 合言葉（あとでスクリプトプロパティから自由に変えられる）
  if (!p.getProperty('PASS_EARLY')) p.setProperty('PASS_EARLY', 'しずかな夜');   // 12/20までの購入者（7日間何度でも）
  if (!p.getProperty('PASS_NORMAL')) p.setProperty('PASS_NORMAL', 'ひとこと');    // 12/21以降の購入者（1回）
  if (!p.getProperty('PASS_MONITOR')) p.setProperty('PASS_MONITOR', 'なぎの伴走'); // モニター伴走
  if (!p.getProperty('NAGI_FROM')) p.setProperty('NAGI_FROM', '');                // なぎ用Gmail（後で入れる）

  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) sh = ss.insertSheet(SHEET);
  sh.getRange(1, 1, 1, NCOL).setValues([HEAD]).setFontWeight('bold');
  sh.setFrozenRows(1);

  let form;
  const fid = p.getProperty('FORM_ID');
  if (fid) { form = FormApp.openById(fid); } else { form = makeForm_(); p.setProperty('FORM_ID', form.getId()); }

  // このスクリプトのトリガーだけ作り直す
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onSubmit').forForm(form).onFormSubmit().create();
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();

  Logger.log('設定OK');
  Logger.log('相談フォーム（noteに貼るURL）：' + form.getPublishedUrl());
  Logger.log('なぎ用アドレスが送信元に登録済みか：' + aliasOk_());
}

function makeForm_() {
  const f = FormApp.create('なぎ｜文字相談フォーム');
  f.setDescription('noteをお読みいただき、ありがとうございます。\n'
    + 'ご相談には、なぎが一つずつ目を通して、メールでお返事します（通常24時間以内）。\n'
    + 'お返事は「なぎ」の名前で届きます。迷惑メールフォルダもご確認ください。');
  f.setCollectEmail(false);
  f.setLimitOneResponsePerUser(false);
  f.setAllowResponseEdits(false);
  f.setShowLinkToRespondAgain(true);
  f.setConfirmationMessage('受け付けました。お返事はメールでお届けします。\n'
    + '今すぐつらいときは、こころの健康相談統一ダイヤル 0570-064-556、命の危険を感じるときは119番へ。');
  f.addTextItem().setTitle('お返事を受け取るメールアドレス').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
  f.addTextItem().setTitle('ニックネーム（本名でなくて大丈夫です）').setRequired(true);
  f.addTextItem().setTitle('合言葉（noteの特典ページに書いてあります）').setRequired(true);
  f.addParagraphTextItem().setTitle('ご相談内容').setRequired(true);
  // 購入直後アンケート（資料タスク66：理由となりたい姿を本人の言葉で。任意）
  f.addCheckboxItem().setTitle('このnoteを読もうと思った理由（任意・いくつでも）').setRequired(false).setChoiceValues([
    '黙り込んでしまう自分を変えたかった',
    '夫に当たりたくなかった',
    '自分を責めるのをやめたかった',
    '夫と普通に話せるようになりたかった',
    '更年期のことを、誰かに分かってほしかった'
  ]).showOtherOption(true);
  f.addParagraphTextItem().setTitle('これから、どうなりたいですか（任意・一言で大丈夫です）').setRequired(false);
  f.addMultipleChoiceItem().setTitle('いただいた声の紹介について（任意）').setRequired(false).setChoiceValues([
    'お名前を出さずに、紹介してもいいです',
    '紹介はしないでください'
  ]);
  f.addCheckboxItem().setTitle('確認').setRequired(true).setChoiceValues([
    'お返事は、なぎが読んで送ります。下書きにAIの補助を使うことがあります',
    '病気の診断や治療についてのご相談には、お答えできません',
    '命に関わる緊急のときは、119番や公的な相談窓口を使います'
  ]);
  return f;
}

/* ========== フォーム送信時 ========== */
function onSubmit(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = {};
    e.response.getItemResponses().forEach(r => { a[r.getItem().getTitle()] = r.getResponse(); });
    const mail = String(a['お返事を受け取るメールアドレス'] || '').trim().toLowerCase();
    const name = String(a['ニックネーム（本名でなくて大丈夫です）'] || '').trim();
    const pass = String(a['合言葉（noteの特典ページに書いてあります）'] || '').trim();
    const body = String(a['ご相談内容'] || '').trim();
    const why = [].concat(a['このnoteを読もうと思った理由（任意・いくつでも）'] || []).join('／');
    const goal = String(a['これから、どうなりたいですか（任意・一言で大丈夫です）'] || '').trim();
    const share = String(a['いただいた声の紹介について（任意）'] || '').trim();

    const p = PropertiesService.getScriptProperties();
    let kind = '合言葉ちがい';
    if (pass === p.getProperty('PASS_EARLY')) kind = '発売記念';
    else if (pass === p.getProperty('PASS_NORMAL')) kind = '通常';
    else if (pass === p.getProperty('PASS_MONITOR')) kind = 'モニター';

    const urgent = URGENT_WORDS.some(w => body.indexOf(w) >= 0);
    const memo = checkRight_(mail, kind);
    const sh = sheet_();
    const id = 'C' + ('0000' + (sh.getLastRow())).slice(-4);
    const now = new Date();
    const st = kind === '合言葉ちがい' ? '確認' : '下書き待ち';
    sh.appendRow([id, now, mail, name, kind, body, st, urgent ? '至急' : '', '', '', '', memo, why, goal, share]);

    if (kind !== '合言葉ちがい') sendReceipt_(mail, name);
    if (urgent || st === '確認' || memo) {
      const subj = (urgent ? '【至急】' : '【確認】') + 'なぎの相談 ' + id + '（' + name + 'さん）';
      const msg = (urgent ? '命に関わる言葉が含まれています。受付メールで相談窓口は案内済みです。できるだけ早く目を通してください。\n\n' : '')
        + '区分：' + kind + (memo ? '\nメモ：' + memo : '') + '\n\n' + body
        + '\n\n承認画面：' + approveUrl_();
      MailApp.sendEmail(owner_(), subj, msg);
    }
  } finally {
    lock.releaseLock();
  }
}

// 先着20名・7日間・1回の確認（ここでは止めずに、メモに残してヌナが判断）
function checkRight_(mail, kind) {
  if (kind === 'モニター' || kind === '合言葉ちがい') return '';
  const rows = rows_();
  const noteMails = {};
  rows.forEach(r => { if (r.kind === '発売記念' || r.kind === '通常') noteMails[r.mail] = 1; });
  const mine = rows.filter(r => r.mail === mail && (r.kind === '発売記念' || r.kind === '通常'));
  if (!mine.length && Object.keys(noteMails).length >= NOTE_LIMIT) return '⚠ 先着' + NOTE_LIMIT + '名を超えています';
  if (kind === '通常' && mine.some(r => r.st === '送信済')) return '⚠ 通常（1回）の方の2回目です';
  if (kind === '発売記念' && mine.length) {
    const first = mine.map(r => r.at).sort((x, y) => x - y)[0];
    if (Date.now() - first.getTime() > EARLY_DAYS * 864e5) return '⚠ 最初の相談から' + EARLY_DAYS + '日を過ぎています';
  }
  return '';
}

function sendReceipt_(mail, name) {
  if (!aliasOk_()) return; // なぎ用アドレスが無いときは送らない（身バレ防止）
  const body = name + 'さん\n\n'
    + 'ご相談、受け取りました。なぎです。\n'
    + '一つずつ目を通して、このアドレスあてにお返事します（通常24時間以内）。\n\n'
    + '今すぐつらいときは、ひとりで抱えずに、こちらも使ってください。\n'
    + '・こころの健康相談統一ダイヤル 0570-064-556（受付時間は地域によって違います）\n'
    + '・命の危険を感じるときは、119番へ\n\n'
    + '※このメールには返信できません。続きのご相談は、相談フォームからどうぞ。\n'
    + formUrl_() + '\n\nなぎ';
  GmailApp.sendEmail(mail, 'ご相談を受け取りました｜なぎ', body, sendOpt_());
}

/* ========== 1時間おき：下書きの取り込み → 承認メール ／ 返していない相談の再通知 ========== */
function hourly() {
  importDrafts_();
  remind_();
}

function importDrafts_() {
  const folder = DriveApp.getFolderById(DRAFT_FOLDER_ID);
  const it = folder.getFiles();
  const sh = sheet_();
  let n = 0;
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf('draft_') !== 0) continue;
    let d;
    try { d = JSON.parse(f.getBlob().getDataAsString('UTF-8')); } catch (err) { continue; }
    const ids = [].concat(d.ids || []);
    const text = String(d.draft || '').trim();
    if (!ids.length || !text) { f.setTrashed(true); continue; }
    const rows = rows_();
    const main = rows.filter(r => r.id === ids[0])[0];
    if (main && main.st === '下書き待ち') {
      sh.getRange(main.row, C.DRAFT).setValue(text);
      sh.getRange(main.row, C.ST).setValue('承認待ち');
      ids.slice(1).forEach(id => {
        const r = rows.filter(x => x.id === id)[0];
        if (r && r.st === '下書き待ち') {
          sh.getRange(r.row, C.ST).setValue('まとめ');
          sh.getRange(r.row, C.MEMO).setValue((r.memo ? r.memo + ' ' : '') + ids[0] + 'でまとめて返信');
        }
      });
      if (d.note) sh.getRange(main.row, C.MEMO).setValue((main.memo ? main.memo + ' ' : '') + 'ヨン：' + d.note);
      n++;
    }
    f.setTrashed(true);
  }
  if (n) {
    MailApp.sendEmail(owner_(), '【なぎ・相談】返信の承認待ちが' + n + '件あります',
      '【なぎ・相談】返信の承認待ちが' + n + '件あります。\n' + approveUrl_());
  }
}

function remind_() {
  const p = PropertiesService.getScriptProperties();
  const done = JSON.parse(p.getProperty('REMINDED') || '{}');
  const today = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
  const late = rows_().filter(r => ['下書き待ち', '承認待ち', '確認'].indexOf(r.st) >= 0 &&
    r.at && Date.now() - r.at.getTime() > REMIND_H * 3600e3 && done[r.id] !== today);
  if (!late.length) return;
  MailApp.sendEmail(owner_(), '【なぎ・相談】24時間以上お返事していない相談が' + late.length + '件あります',
    late.map(r => r.id + '｜' + r.name + 'さん｜' + r.st).join('\n') + '\n\n承認画面：' + approveUrl_()
    + '\n（「下書き待ち」が残っているときは、ヨンに「相談の下書き作って」と声をかけてください）');
  late.forEach(r => { done[r.id] = today; });
  p.setProperty('REMINDED', JSON.stringify(done));
}

/* ========== 承認画面 ========== */
function doGet(e) {
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if ((e.parameter.k || '') !== secret) return HtmlService.createHtmlOutput('リンクが正しくありません');
  const all = rows_();
  const list = all.filter(r => r.st === '承認待ち' || r.st === '確認').sort((a, b) => a.at - b.at);
  const okAlias = aliasOk_();

  let cards = okAlias ? '' : '<div class="card warn">なぎ用アドレスが送信元に登録されていないため、送信できません（身バレ防止）。手順書の「なぎ用アドレス」を確認してください。</div>';
  list.forEach(r => {
    const id = esc_(r.id);
    const past = all.filter(x => x.mail === r.mail && x.st === '送信済').length;
    const merged = all.filter(x => x.st === 'まとめ' && x.memo.indexOf(r.id + 'でまとめて') >= 0);
    cards += '<div class="card" id="c_' + id + '">'
      + '<div class="head">' + (r.urg ? '<span class="red">【至急】</span>' : '') + id + '｜' + esc_(r.name) + 'さん｜' + esc_(r.kind) + '</div>'
      + '<div class="sub">' + fmt_(r.at) + ' 受付・これまでの返信 ' + past + '回</div>'
      + (r.memo ? '<div class="warnline">' + esc_(r.memo) + '</div>' : '')
      + '<div class="label">ご相談</div><div class="q">' + esc_(r.body).replace(/\n/g, '<br>') + '</div>'
      + merged.map(m => '<div class="label">' + esc_(m.id) + '（まとめて返信）</div><div class="q">' + esc_(m.body).replace(/\n/g, '<br>') + '</div>').join('')
      + '<div class="label">お返事（直してから送れます）</div>'
      + '<textarea id="t_' + id + '" class="box">' + esc_(r.draft) + '</textarea>'
      + '<div class="btns">'
      + (okAlias ? '<button class="ok" onclick="go(\'' + id + '\',\'send\')">送る</button>' : '')
      + '<button class="skip" onclick="go(\'' + id + '\',\'hold\')">保留</button>'
      + '</div></div>';
  });
  if (!list.length) cards += '<div class="card"><div class="head">承認待ちの相談はありません</div></div>';

  const html = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1">'
    + '<style>'
    + 'body{margin:0;background:#f5efe6;font-family:-apple-system,"Hiragino Sans","Noto Sans JP",sans-serif;color:#33354a}'
    + '.wrap{max-width:560px;margin:auto;padding:20px 16px 40px}h1{font-size:22px;margin:8px 4px 16px}'
    + '.card{background:#fff;border:1px solid #eadfd2;border-radius:18px;padding:16px;margin-bottom:16px}'
    + '.warn{color:#b3261e;font-weight:700}.red{color:#b3261e}.warnline{color:#b3261e;font-size:13px;margin:0 0 8px}'
    + '.head{font-weight:700;font-size:15px;line-height:1.6}.sub{color:#8a8578;font-size:13px;margin:4px 0 10px}'
    + '.label{color:#8a8578;font-size:13px;margin:12px 0 6px}'
    + '.q{background:#faf6f0;border-radius:12px;padding:10px 12px;font-size:15px;line-height:1.75}'
    + '.box{width:100%;box-sizing:border-box;border:1px solid #e6dccf;border-radius:12px;padding:10px 12px;'
    + 'font-size:16px;line-height:1.75;color:#33354a;min-height:260px;resize:vertical;font-family:inherit}'
    + '.btns{display:flex;gap:12px;margin-top:14px}button{flex:1;border-radius:999px;padding:14px 0;font-size:16px;font-weight:700}'
    + '.ok{background:#2f3350;color:#fff;border:0}.skip{background:#fff;color:#2a7de1;border:1px solid #e6dccf}'
    + '.done{font-weight:700;color:#2f6b3f;padding:8px 0}'
    + '</style></head><body><div class="wrap"><h1>相談の返信（' + list.length + '件）</h1>' + cards
    + '</div><script>'
    + 'function go(id,op){var c=document.getElementById("c_"+id);var t=document.getElementById("t_"+id).value;'
    + 'if(op==="send"&&!confirm("この内容で送りますか？"))return;'
    + 'c.querySelectorAll("button").forEach(function(b){b.disabled=true});'
    + 'google.script.run.withSuccessHandler(function(m){c.innerHTML="<div class=done>"+m+"</div>"})'
    + '.withFailureHandler(function(e){alert("エラー："+e.message);c.querySelectorAll("button").forEach(function(b){b.disabled=false})})'
    + '.decide(id,op,t,' + JSON.stringify(secret) + ')}'
    + '</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('なぎ｜相談の返信')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function decide(id, op, text, s) {
  if (s !== PropertiesService.getScriptProperties().getProperty('SECRET')) throw new Error('リンクが正しくありません');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const all = rows_();
    const r = all.filter(x => x.id === id)[0];
    if (!r) throw new Error(id + ' が見つかりません');
    if (r.st !== '承認待ち' && r.st !== '確認') return id + '：すでに「' + r.st + '」になっています';
    if (op === 'hold') {
      sh.getRange(r.row, C.ST).setValue('保留');
      return id + '：保留にしました（送っていません）';
    }
    if (!aliasOk_()) throw new Error('なぎ用アドレスが未設定のため送れません');
    const t = String(text || '').replace(/\r\n/g, '\n').trim();
    if (!t) throw new Error('お返事が空です');
    const body = t + '\n\n――\n続きのご相談は、こちらのフォームからどうぞ（このメールへの返信は届きません）。\n' + formUrl_();
    GmailApp.sendEmail(r.mail, 'なぎからのお返事', body, sendOpt_());
    const now = new Date();
    sh.getRange(r.row, C.SENT, 1, 2).setValues([[t, now]]);
    sh.getRange(r.row, C.ST).setValue('送信済');
    if (t !== r.draft.trim()) sh.getRange(r.row, C.MEMO).setValue((r.memo ? r.memo + ' ' : '') + 'オーナー修正あり');
    all.filter(x => x.st === 'まとめ' && x.memo.indexOf(id + 'でまとめて') >= 0)
      .forEach(x => sh.getRange(x.row, C.ST).setValue('送信済'));
    return id + '：' + r.name + 'さんに送りました';
  } finally {
    lock.releaseLock();
  }
}

/* ========== 確認用（手で実行） ========== */
function checkAlias() {
  Logger.log('送信元に登録されているアドレス：' + GmailApp.getAliases().join(', '));
  Logger.log('NAGI_FROM：' + PropertiesService.getScriptProperties().getProperty('NAGI_FROM'));
  Logger.log('送れる状態か：' + aliasOk_());
  Logger.log('承認画面：' + approveUrl_());
  Logger.log('相談フォーム：' + formUrl_());
}

/* ========== 小物 ========== */
function sheet_() { return SpreadsheetApp.getActive().getSheetByName(SHEET); }
function owner_() { return Session.getEffectiveUser().getEmail(); }
function nagiFrom_() { return String(PropertiesService.getScriptProperties().getProperty('NAGI_FROM') || '').trim(); }
function aliasOk_() {
  const a = nagiFrom_();
  return !!a && GmailApp.getAliases().map(x => x.toLowerCase()).indexOf(a.toLowerCase()) >= 0;
}
function sendOpt_() { const a = nagiFrom_(); return { from: a, name: 'なぎ', replyTo: a }; }
function webUrl_() {
  return PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl();
}
function approveUrl_() { return webUrl_() + '?k=' + PropertiesService.getScriptProperties().getProperty('SECRET'); }
function formUrl_() {
  const fid = PropertiesService.getScriptProperties().getProperty('FORM_ID');
  return fid ? FormApp.openById(fid).getPublishedUrl() : '';
}
function fmt_(d) { return Utilities.formatDate(d, TZ, 'M/d(E) HH:mm'); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

function rows_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, NCOL).getValues().map((v, i) => ({
    row: i + 2,
    id: String(v[0]).trim(),
    at: v[1] instanceof Date ? v[1] : null,
    mail: String(v[2]).trim().toLowerCase(),
    name: String(v[3]).trim(),
    kind: String(v[4]).trim(),
    body: String(v[5]),
    st: String(v[6]).trim(),
    urg: String(v[7]).trim(),
    draft: String(v[8]),
    memo: String(v[11]).trim(),
  })).filter(r => r.id);
}
