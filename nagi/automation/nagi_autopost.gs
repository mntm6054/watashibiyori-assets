/**
 * なぎ｜承認 → 全自動投稿 → 数字の記録（星乃と同じ形・2026-12-05 版）
 *
 * 置き場所：スプレッドシート「なぎ_投稿管理」の Apps Script（nagi_approval.gs と入れ替える）
 *
 * ヌナがすること：承認画面でまとめて「承認」を押すだけ（確認カードなし）
 * この仕組みがすること：
 *   - 毎日20時：これから8日分の承認待ちを1通のメールで知らせる（まとめて承認できる）
 *   - 6時間以内に出る予定なのに承認されていない投稿があれば【至急】で知らせる
 *   - 5分おき：「承認」の投稿を予定時刻に自動投稿（ツリー・トピックも自動）
 *   - 失敗したら10分後に1回だけやり直し。それでもだめなら本文つきで【至急・出ていません】メール
 *   - 二重投稿防止：投稿の前に、なぎの直近の投稿に同じ書き出しが無いか毎回確かめる
 *   - 毎晩23:45：今日の投稿結果メール（予定◯本／出た◯本／出なかった番号）
 *   - 3時間おき：なぎ_数字記録（実績・日次・コメント）を更新
 *   - 毎週月曜4時：合鍵（トークン）を自動で延長
 *
 * 安全のしくみ
 *   - 投稿の前に、合鍵のアカウントが nagi_koinokoyomi か毎回確かめる（星乃から誤投稿しない）
 *   - 予定から2時間を過ぎたものは出さない（時間切れ）
 *   - 合鍵はスクリプトプロパティにだけ置く。エラー文からは消してから記録する
 *   - 星乃・占いのシートやスクリプトには一切触らない（このスクリプトのトリガーだけ扱う）
 *
 * シートの列（今の なぎ_投稿管理 のまま）：
 *   A 管理番号 / B 予定日時 / C 本文 / D ツリー / E トピックタグ / F 状態 / G 投稿ID / H 投稿URL / I メモ
 * 状態：下書き → 承認待ち → 承認 → 投稿中 → 投稿済（ほかに 保留／エラー／時間切れ）
 */

const TZ = 'Asia/Tokyo';
const COL = { KEY: 1, AT: 2, TEXT: 3, TREE: 4, TAG: 5, ST: 6, ID: 7, URL: 8, MEMO: 9 };
const NCOL = 9;
const DEFAULT_TAG = '恋愛';  // トピックタグの列が空なら、このトピックを付ける
const API = 'https://graph.threads.net/v1.0';
const EXPECT_USER = 'nagi_koinokoyomi';  // このアカウント以外では投稿しない
const STATS_BOOK_ID = '1m6RYxveY36ljEcPGgMgwEWDKMjQTjzlWTlMqTFnD8Fk'; // なぎ_数字記録
const WAITING = ['下書き', '承認待ち'];
const MAIL_DAYS = 8;      // 毎日20時のメールに入れる日数
const URGENT_H = 6;       // 何時間前になっても未承認なら【至急】で知らせるか
const LATE_MIN = 120;     // 予定から何分過ぎたら出さないか
const RETRY_MIN = 10;     // 失敗から何分後にやり直すか

/* ========== ① 最初に1回だけ実行 ========== */
function setup() {
  const p = props_();
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid().replace(/-/g, ''));
  if (!p.getProperty('THREADS_TOKEN')) p.setProperty('THREADS_TOKEN', 'ここにトークンを貼る');
  sheet_().getRange('G:G').setNumberFormat('@'); // 投稿IDは桁が多いので文字で持つ
  makeTriggers_(false);
  Logger.log('設定OK。次は THREADS_TOKEN を貼って testConnection を実行');
}

/* ========== ② 接続テスト ========== */
function testConnection() {
  const me = call_('get', API + '/me?fields=id,username', null);
  const ok = me.username === EXPECT_USER;
  Logger.log(ok ? 'OK：@' + me.username + ' につながっています'
    : 'NG：@' + me.username + ' につながっています。' + EXPECT_USER + ' の合鍵に作り直してください');
  return ok;
}

/* ========== ③ 自動投稿を始める（ラブルの投稿を止めてから） ========== */
function startPosting() {
  if (!testConnection()) throw new Error('なぎの合鍵ではないので始めません');
  makeTriggers_(true);
  collectInsights();
  Logger.log('自動投稿を始めました。承認した投稿は予定時刻に出ます');
}
// 止めたいとき（投稿だけ止まる。承認メールと数字は続く）
function stopPosting() { makeTriggers_(false); Logger.log('自動投稿を止めました'); }

function makeTriggers_(posting) {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t)); // このスクリプトの分だけ
  ScriptApp.newTrigger('mailDaily').timeBased().everyDays(1).atHour(20).nearMinute(0).create();
  ScriptApp.newTrigger('mailUrgent').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('dailyReport').timeBased().everyDays(1).atHour(23).nearMinute(45).create();
  if (posting) {
    ScriptApp.newTrigger('postDue').timeBased().everyMinutes(5).create();
    ScriptApp.newTrigger('collectInsights').timeBased().everyHours(3).create();
    ScriptApp.newTrigger('sendReplies').timeBased().everyHours(1).create();
    ScriptApp.newTrigger('refreshToken').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(4).create();
  }
}

/* ========== 承認メール（毎日20時・まとめて1通） ========== */
function mailDaily() {
  const now = Date.now();
  const list = rows_().filter(r => WAITING.indexOf(r.st) >= 0 && r.at && r.at.getTime() > now &&
    r.at.getTime() - now < MAIL_DAYS * 864e5).sort((a, b) => a.at - b.at);
  if (!list.length) return;
  const sh = sheet_();
  list.forEach(r => { if (r.st === '下書き') sh.getRange(r.row, COL.ST).setValue('承認待ち'); });
  MailApp.sendEmail(owner_(), '【なぎ・承認待ち】投稿案が' + list.length + '本あります（' + fmt_(list[0].at) + '〜' + fmt_(list[list.length - 1].at) + '）',
    '【なぎ・承認待ち】投稿案が' + list.length + '本あります。\n画面の一番上の「まとめて承認」で全部承認できます。\n\n' + approveUrl_());
}

/* ========== 【至急】6時間以内に出る予定なのに未承認 ========== */
function mailUrgent() {
  const p = props_();
  const sent = JSON.parse(p.getProperty('URGENT_SENT') || '{}');
  const now = Date.now();
  const list = rows_().filter(r => WAITING.indexOf(r.st) >= 0 && r.at && r.at.getTime() > now &&
    r.at.getTime() - now < URGENT_H * 3600e3 && !sent[r.key + '|' + r.at.getTime()]);
  if (!list.length) return;
  MailApp.sendEmail(owner_(), '【なぎ・至急承認】' + list.length + '本が' + URGENT_H + '時間以内に出る予定です',
    list.map(r => fmt_(r.at) + '　' + r.key).join('\n') + '\n\n承認しないと投稿されません。\n' + approveUrl_());
  list.forEach(r => { sent[r.key + '|' + r.at.getTime()] = 1; });
  p.setProperty('URGENT_SENT', JSON.stringify(sent));
}

/* ========== 承認画面 ========== */
function doGet(e) {
  const secret = props_().getProperty('SECRET');
  if ((e.parameter.k || '') !== secret) return HtmlService.createHtmlOutput('リンクが正しくありません');
  const now = Date.now();
  const list = rows_().filter(r => WAITING.indexOf(r.st) >= 0 && r.at && r.at.getTime() > now)
    .sort((a, b) => a.at - b.at);

  let cards = '';
  list.forEach(r => {
    const id = esc_(r.key);
    cards += '<div class="card" id="c_' + id + '" data-id="' + id + '">'
      + '<div class="head">' + fmt_(r.at) + '｜ ' + id + '</div>'
      + '<div class="sub">投稿先：nagi_koinokoyomi' + (r.tag ? '　トピック：' + esc_(r.tag) : '') + '</div>'
      + (r.memo.indexOf('⚠') >= 0 ? '<div class="warn">' + esc_(r.memo) + '</div>' : '')
      + '<textarea id="t_' + id + '" class="box">' + esc_(r.text) + '</textarea>'
      + '<div class="label">ツリー（自分の投稿へのコメント。空なら出しません）</div>'
      + '<textarea id="r_' + id + '" class="box tree">' + esc_(r.tree) + '</textarea>'
      + '<div class="btns">'
      + '<button class="ok" onclick="go(\'' + id + '\',\'ok\')">承認する</button>'
      + '<button class="skip" onclick="go(\'' + id + '\',\'skip\')">スキップ</button>'
      + '</div></div>';
  });
  const top = list.length
    ? '<div class="card"><div class="sub">読んで、直したいところだけ直してから押してください。スキップしたいものは先に「スキップ」を。</div>'
      + '<button class="ok all" id="all" onclick="all_()">表示中の' + list.length + '本を、まとめて承認する</button></div>'
    : '<div class="card"><div class="head">承認待ちの投稿はありません</div></div>';

  const html = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1">'
    + '<style>'
    + 'body{margin:0;background:#f5efe6;font-family:-apple-system,"Hiragino Sans","Noto Sans JP",sans-serif;color:#33354a}'
    + '.wrap{max-width:560px;margin:auto;padding:20px 16px 40px}'
    + 'h1{font-size:22px;margin:8px 4px 16px}'
    + '.card{background:#fff;border:1px solid #eadfd2;border-radius:18px;padding:16px;margin-bottom:16px}'
    + '.head{font-weight:700;font-size:15px;line-height:1.6}'
    + '.sub{color:#8a8578;font-size:13px;margin:4px 0 10px;line-height:1.6}'
    + '.warn{color:#b3261e;font-size:13px;margin:0 0 10px}'
    + '.label{color:#8a8578;font-size:13px;margin:12px 0 6px}'
    + '.box{width:100%;box-sizing:border-box;border:1px solid #e6dccf;border-radius:12px;padding:10px 12px;'
    + 'font-size:16px;line-height:1.75;color:#33354a;min-height:180px;resize:vertical;font-family:inherit}'
    + '.tree{min-height:110px}'
    + '.btns{display:flex;gap:12px;margin-top:14px}'
    + 'button{flex:1;border-radius:999px;padding:14px 0;font-size:16px;font-weight:700}'
    + '.ok{background:#2f3350;color:#fff;border:0}'
    + '.all{width:100%}'
    + '.skip{background:#fff;color:#2a7de1;border:1px solid #e6dccf}'
    + '.done{font-weight:700;color:#2f6b3f;padding:8px 0}'
    + '</style></head><body><div class="wrap">'
    + '<h1>投稿の承認（' + list.length + '件）</h1>' + top + cards
    + '</div><script>'
    + 'var S=' + JSON.stringify(secret) + ';'
    + 'function go(id,op){var c=document.getElementById("c_"+id);'
    + 'var t=document.getElementById("t_"+id).value,r=document.getElementById("r_"+id).value;'
    + 'c.querySelectorAll("button").forEach(function(b){b.disabled=true});'
    + 'google.script.run.withSuccessHandler(function(m){c.innerHTML="<div class=done>"+m+"</div>"})'
    + '.withFailureHandler(function(e){alert("エラー："+e.message);c.querySelectorAll("button").forEach(function(b){b.disabled=false})})'
    + '.decide(id,op,t,r,S)}'
    + 'function all_(){var items=[];document.querySelectorAll(".card[data-id]").forEach(function(c){'
    + 'var id=c.getAttribute("data-id"),t=document.getElementById("t_"+id);if(!t)return;'
    + 'items.push({id:id,text:t.value,tree:document.getElementById("r_"+id).value})});'
    + 'if(!items.length)return;var b=document.getElementById("all");b.disabled=true;b.textContent="処理中…";'
    + 'google.script.run.withSuccessHandler(function(m){b.textContent=m;'
    + 'document.querySelectorAll(".card[data-id]").forEach(function(c){if(document.getElementById("t_"+c.getAttribute("data-id")))c.innerHTML="<div class=done>承認しました</div>"})})'
    + '.withFailureHandler(function(e){alert("エラー："+e.message);b.disabled=false;b.textContent="まとめて承認する"})'
    + '.decideAll(items,S)}'
    + '</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('なぎ｜投稿の承認')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 1本ずつ（承認画面のボタン）
function decide(key, op, text, tree, s) {
  if (s !== props_().getProperty('SECRET')) throw new Error('リンクが正しくありません');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return decideOne_(key, op, text, tree); } finally { lock.releaseLock(); }
}

// まとめて承認（承認画面の一番上のボタン）
function decideAll(items, s) {
  if (s !== props_().getProperty('SECRET')) throw new Error('リンクが正しくありません');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let n = 0;
    const ng = [];
    (items || []).forEach(it => {
      try { if (decideOne_(it.id, 'ok', it.text, it.tree).indexOf('承認しました') >= 0) n++; }
      catch (err) { ng.push(it.id + '（' + err.message + '）'); }
    });
    return n + '本を承認しました。予定時刻に自動で投稿されます' + (ng.length ? '／承認できなかった：' + ng.join('、') : '');
  } finally { lock.releaseLock(); }
}

function decideOne_(key, op, text, tree) {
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
    if (r.memo.indexOf('オーナー修正あり') < 0) sh.getRange(r.row, COL.MEMO).setValue((r.memo ? r.memo + ' ' : '') + 'オーナー修正あり');
  }
  sh.getRange(r.row, COL.ST).setValue('承認');
  return key + '：承認しました。' + fmt_(r.at) + 'に投稿されます' + (changed ? '（修正を保存しました）' : '');
}

/* ========== 予約投稿（5分おき） ========== */
function postDue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const sh = sheet_();
    const p = props_();
    const retry = JSON.parse(p.getProperty('RETRY') || '{}');
    const now = Date.now();
    const due = rows_().filter(r => r.at && r.at.getTime() <= now &&
      (r.st === '承認' || r.st === '投稿中') && !(retry[r.key] && retry[r.key] > now));
    if (!due.length) return;

    const me = call_('get', API + '/me?fields=username', null);
    if (me.username !== EXPECT_USER) {
      urgent_('【なぎ】投稿を止めました（アカウント違い）', '合鍵のアカウントが @' + me.username + ' でした。' + EXPECT_USER + ' の合鍵に作り直してください。', due);
      return;
    }
    const recent = recentPosts_();

    due.forEach(r => {
      // 二重投稿の確認：同じ書き出しの投稿がもう出ていれば、記録だけして終わり
      const dup = findSame_(recent, r.text);
      if (dup) {
        sh.getRange(r.row, COL.ST, 1, 3).setValues([['投稿済', String(dup.id), dup.permalink || '']]);
        sh.getRange(r.row, COL.MEMO).setValue(addMemo_(r.memo, '同じ投稿が既にあったため記録のみ'));
        delete retry[r.key];
        return;
      }
      if (now - r.at.getTime() > LATE_MIN * 60e3) {
        sh.getRange(r.row, COL.ST).setValue('時間切れ');
        urgent_('【なぎ・至急・出ていません】' + r.key + '（予定 ' + fmt_(r.at) + '）', '予定から2時間を過ぎたので、自動では出しませんでした。出すならアプリから手で投稿してください。', [r]);
        delete retry[r.key];
        return;
      }
      sh.getRange(r.row, COL.ST).setValue('投稿中');
      SpreadsheetApp.flush();
      try {
        const res = publish_(r.text, null, r.tag, r.img);
        let memo = res.memo;
        if (r.tree) {
          Utilities.sleep(5000);
          try { publish_(r.tree, res.id, ''); }
          catch (err) {
            memo += ' ツリー失敗';
            urgent_('【なぎ】ツリーだけ出ませんでした：' + r.key, '本文は出ています。ツリーを手で返信として出してください。\n' + err.message, [{ key: r.key, at: r.at, text: r.tree, tree: '' }]);
          }
        }
        let url = '';
        try { url = call_('get', API + '/' + res.id + '?fields=permalink', null).permalink || ''; } catch (e) { /* URLは後で数字の記録が埋める */ }
        sh.getRange(r.row, COL.ST, 1, 3).setValues([['投稿済', String(res.id), url]]);
        if (memo.trim()) sh.getRange(r.row, COL.MEMO).setValue(addMemo_(r.memo, memo.trim()));
        delete retry[r.key]; delete retry[r.key + '_tried'];
      } catch (err) {
        if (!retry[r.key + '_tried']) {
          retry[r.key] = Date.now() + RETRY_MIN * 60e3;
          retry[r.key + '_tried'] = 1;
          sh.getRange(r.row, COL.ST).setValue('承認');
          sh.getRange(r.row, COL.MEMO).setValue(addMemo_(r.memo, 'やり直し予定（' + err.message.slice(0, 80) + '）'));
        } else {
          sh.getRange(r.row, COL.ST).setValue('エラー');
          sh.getRange(r.row, COL.MEMO).setValue(addMemo_(r.memo, 'エラー：' + err.message.slice(0, 120)));
          urgent_('【なぎ・至急・出ていません】' + r.key + '（予定 ' + fmt_(r.at) + '）', 'やり直しても出ませんでした。アプリから手で投稿してください。\n' + err.message, [r]);
        }
      }
    });
    p.setProperty('RETRY', JSON.stringify(retry));
  } finally {
    lock.releaseLock();
  }
}

/* ========== 毎晩23:45 今日の投稿結果 ========== */
function dailyReport() {
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd');
  const list = rows_().filter(r => r.at && Utilities.formatDate(r.at, TZ, 'yyyy/MM/dd') === today);
  if (!list.length) { MailApp.sendEmail(owner_(), '【なぎ】今日の投稿結果：予定0本', '今日の予定はありませんでした。'); return; }
  const ok = list.filter(r => r.st === '投稿済');
  const hand = list.filter(r => r.st === '保留' && r.memo.indexOf('手動') >= 0);
  const skip = list.filter(r => r.st === '保留' && hand.indexOf(r) < 0);
  const ng = list.filter(r => ok.indexOf(r) < 0 && hand.indexOf(r) < 0 && skip.indexOf(r) < 0);
  const subject = '【なぎ】今日の投稿結果：予定' + list.length + '本／自動で出た' + ok.length + '本' + (ng.length ? '／出ていない' + ng.length + '本' : '');
  const body = ['予定 ' + list.length + '本', '自動で出た ' + ok.length + '本', '手動 ' + hand.length + '本', 'スキップ ' + skip.length + '本',
    '出ていない ' + ng.length + '本' + (ng.length ? '：' + ng.map(r => r.key + '（' + r.st + '）').join('、') : '')].join('\n');
  MailApp.sendEmail(owner_(), subject, body);
}

/* ========== 数字の記録（3時間おき）：なぎ_数字記録 ========== */
// 実績：投稿ID 投稿日時 曜日 時刻 本文 表示 いいね コメント リポスト 引用 シェア 24時間後の表示 24時間後のいいね 24時間後のコメント 管理番号 URL 最終更新
const SN = 17;
function collectInsights() {
  try {
    const me = call_('get', API + '/me?fields=username', null);
    if (me.username !== EXPECT_USER) throw new Error('合鍵のアカウントが @' + me.username + ' です');
    const book = SpreadsheetApp.openById(STATS_BOOK_ID);
    const sh = book.getSheetByName('実績');
    const n = sh.getLastRow() - 1;
    const rows = n > 0 ? sh.getRange(2, 1, n, SN).getValues() : [];
    const idx = {};
    rows.forEach((v, i) => { idx[String(v[0])] = i; });
    const keyById = {};
    rows_().forEach(r => { if (r.id) keyById[r.id] = r.key; });

    const posts = call_('get', API + '/me/threads?fields=id,text,timestamp,permalink,is_reply&limit=100', null).data || [];
    const now = Date.now();
    const stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    let todayCount = 0;
    const comments = [];

    posts.forEach(p => {
      if (p.is_reply) return;
      const at = toDate_(p.timestamp);
      if (!at) return;
      if (Utilities.formatDate(at, TZ, 'yyyy-MM-dd') === today) todayCount++;
      const age = now - at.getTime();
      const known = idx[p.id] !== undefined;
      if (known && age > 30 * 864e5) return;
      const m = metrics_(p.id);
      const row = known ? rows[idx[p.id]] : new Array(SN).fill('');
      row[0] = String(p.id);
      row[1] = Utilities.formatDate(at, TZ, 'yyyy-MM-dd HH:mm');
      row[2] = Utilities.formatDate(at, TZ, 'E');
      row[3] = Utilities.formatDate(at, TZ, 'HH:mm');
      row[4] = p.text || '';
      row[5] = m.views; row[6] = m.likes; row[7] = m.replies; row[8] = m.reposts; row[9] = m.quotes; row[10] = m.shares;
      if (row[11] === '' && age >= 24 * 3600e3) { row[11] = m.views; row[12] = m.likes; row[13] = m.replies; }
      row[14] = keyById[p.id] || row[14] || '（手動）';
      row[15] = p.permalink || row[15] || '';
      row[16] = stamp;
      if (!known) { idx[p.id] = rows.length; rows.push(row); }
      if (m.replies > 0 && age < 7 * 864e5) comments.push({ id: p.id, at: row[1], key: row[14] });
    });
    rows.sort((a, b) => String(b[1]).localeCompare(String(a[1])));
    sh.getRange(2, 1, Math.max(n, 1), SN).clearContent();
    if (rows.length) {
      sh.getRange(2, 1, rows.length, 1).setNumberFormat('@');
      sh.getRange(2, 1, rows.length, SN).setValues(rows);
    }
    recordDaily_(book, today, todayCount);
    recordComments_(book, comments);
    fillUrls_(posts);
    props_().deleteProperty('LAST_STATS_ERR');
  } catch (err) {
    const p = props_();
    if (p.getProperty('LAST_STATS_ERR') !== err.message) {
      p.setProperty('LAST_STATS_ERR', err.message);
      MailApp.sendEmail(owner_(), '【なぎ】数字の取得に失敗', clean_(err.message));
    }
  }
}

function metrics_(id) {
  const out = { views: 0, likes: 0, replies: 0, reposts: 0, quotes: 0, shares: 0 };
  const res = call_('get', API + '/' + id + '/insights?metric=views,likes,replies,reposts,quotes,shares', null);
  (res.data || []).forEach(d => {
    const v = d.total_value ? d.total_value.value : (d.values && d.values.length ? d.values[d.values.length - 1].value : 0);
    if (d.name in out) out[d.name] = Number(v) || 0;
  });
  return out;
}

// 日次：日付 フォロワー数 前日比 その日の投稿数
function recordDaily_(book, today, todayCount) {
  const res = call_('get', API + '/me/threads_insights?metric=followers_count', null);
  const d = (res.data || [])[0] || {};
  const followers = d.total_value ? d.total_value.value : (d.values && d.values.length ? d.values[0].value : '');
  const sh = book.getSheetByName('日次');
  const last = sh.getLastRow();
  const dateOf = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v);
  const lastVals = last > 1 ? sh.getRange(last, 1, 1, 4).getValues()[0] : null;
  if (lastVals && dateOf(lastVals[0]) === today) {
    const prev = last > 2 ? sh.getRange(last - 1, 2).getValue() : '';
    sh.getRange(last, 2, 1, 3).setValues([[followers, prev === '' ? '' : followers - prev, todayCount]]);
  } else {
    const prev = lastVals ? lastVals[1] : '';
    sh.appendRow([today, followers, prev === '' ? '' : followers - prev, todayCount]);
  }
}

// コメント：投稿日時 管理番号 コメント日時 コメント本文 返信したか（相手の名前は記録しない）
function recordComments_(book, list) {
  if (!list.length) return;
  const sh = book.getSheetByName('コメント');
  const n = sh.getLastRow() - 1;
  const have = {};
  if (n > 0) sh.getRange(2, 1, n, 4).getValues().forEach(v => { have[v[0] + '|' + v[2] + '|' + v[3]] = 1; });
  const add = [];
  list.forEach(p => {
    let data = [];
    try { data = call_('get', API + '/' + p.id + '/replies?fields=id,text,timestamp,username,has_replies', null).data || []; } catch (e) { return; }
    data.forEach(c => {
      if (c.username === EXPECT_USER) return;
      const at = toDate_(c.timestamp);
      const atS = at ? Utilities.formatDate(at, TZ, 'yyyy-MM-dd HH:mm') : '';
      const k = p.at + '|' + atS + '|' + (c.text || '');
      if (have[k]) return;
      have[k] = 1;
      add.push([p.at, p.key, atS, c.text || '', c.has_replies ? '返信あり' : '', String(c.id), '']);
    });
  });
  if (add.length) {
    if (sh.getRange(1, 6).getValue() === '') sh.getRange(1, 6, 1, 2).setValues([['コメントID', '返信文']]);
    sh.getRange(sh.getLastRow() + 1, 1, add.length, 7).setValues(add);
  }
}

/* ========== コメントへの自動返信（1時間おき） ========== */
// コメントタブのG列（返信文）に文があり、E列（返信したか）が空の行だけ、そのコメントに返信する
// 返信文はヨン（1日3回の自動作業）がイリス経由で入れる。ヌナの承認なしで返す（12/22 ヌナが決定）
const REPLY_MAX = 10; // 1回に返す上限
function sendReplies() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const sh = SpreadsheetApp.openById(STATS_BOOK_ID).getSheetByName('コメント');
    const n = sh.getLastRow() - 1;
    if (n < 1) return;
    const v = sh.getRange(2, 1, n, 7).getValues();
    const todo = [];
    v.forEach((r, i) => { if (!r[4] && r[5] && String(r[6]).trim()) todo.push(i); });
    if (!todo.length) return;
    const me = call_('get', API + '/me?fields=username', null);
    if (me.username !== EXPECT_USER) throw new Error('合鍵のアカウントが @' + me.username + ' です');
    const ng = [];
    todo.slice(0, REPLY_MAX).forEach(i => {
      const row = i + 2;
      sh.getRange(row, 5).setValue('返信中');
      SpreadsheetApp.flush();
      try {
        publish_(String(v[i][6]).trim(), String(v[i][5]), '');
        sh.getRange(row, 5).setValue('返信あり（自動）');
      } catch (err) {
        sh.getRange(row, 5).setValue('返信エラー');
        ng.push(v[i][1] + '：' + String(v[i][3]).slice(0, 30) + '（' + clean_(err.message).slice(0, 120) + '）');
      }
      Utilities.sleep(2000);
    });
    if (ng.length) MailApp.sendEmail(owner_(), '【なぎ】コメントの自動返信ができませんでした（' + ng.length + '件）', ng.join('\n') + '\n\nなぎ_数字記録の「コメント」タブで、E列を空に戻すともう一度返信します。');
  } catch (err) {
    MailApp.sendEmail(owner_(), '【なぎ】コメントの自動返信を止めました', clean_(err.message));
  } finally { lock.releaseLock(); }
}

// 投稿管理に投稿URLが空の行があれば埋める
function fillUrls_(posts) {
  const byId = {};
  posts.forEach(p => { byId[String(p.id)] = p.permalink || ''; });
  const sh = sheet_();
  rows_().forEach(r => { if (r.id && !r.url && byId[r.id]) sh.getRange(r.row, COL.URL).setValue(byId[r.id]); });
}

/* ========== 合鍵の延長（毎週月曜4時） ========== */
function refreshToken() {
  const r = call_('get', 'https://graph.threads.net/refresh_access_token?grant_type=th_refresh_token', null);
  if (r.access_token) props_().setProperty('THREADS_TOKEN', r.access_token);
}

/* ========== Threads API ========== */
// メモに「画像:https://…」があれば、その画像つきで投稿する
function imgOf_(memo) {
  const m = memo.match(/画像:(https?:\/\/[^\s／]+)/g);
  return m ? m[m.length - 1].slice(3) : '';
}

function publish_(text, replyTo, tag, img) {
  const base = img ? { media_type: 'IMAGE', image_url: img, text: text } : { media_type: 'TEXT', text: text };
  if (replyTo) base.reply_to_id = replyTo;
  let memo = '';
  let c;
  try {
    c = call_('post', API + '/me/threads', tag ? Object.assign({ topic_tag: tag }, base) : base);
  } catch (err) {
    if (!tag) throw err;
    c = call_('post', API + '/me/threads', base); // トピックでつまずいたときはトピックなしで出す
    memo = 'トピックなしで投稿';
  }
  Utilities.sleep(img ? 15000 : 3000);
  const p = call_('post', API + '/me/threads_publish', { creation_id: c.id });
  return { id: String(p.id), memo: memo };
}

function recentPosts_() {
  try { return call_('get', API + '/me/threads?fields=id,text,timestamp,permalink&limit=25', null).data || []; }
  catch (e) { return []; }
}
function findSame_(recent, text) {
  const head = firstLine_(text);
  if (!head) return null;
  const since = Date.now() - 3 * 864e5;
  return recent.filter(p => {
    const at = toDate_(p.timestamp);
    return at && at.getTime() > since && firstLine_(p.text || '') === head;
  })[0] || null;
}
function firstLine_(s) { return String(s).replace(/\r/g, '').trim().split('\n')[0].trim(); }

function call_(method, url, payload) {
  const token = props_().getProperty('THREADS_TOKEN');
  if (!token || token.indexOf('ここに') === 0) throw new Error('合鍵が未設定です（プロジェクトの設定 → スクリプト プロパティ → THREADS_TOKEN）');
  const opt = { method: method, muteHttpExceptions: true };
  let u = url;
  if (method === 'post') opt.payload = Object.assign({ access_token: token }, payload);
  else u += (u.indexOf('?') < 0 ? '?' : '&') + 'access_token=' + encodeURIComponent(token);
  let res;
  try { res = UrlFetchApp.fetch(u, opt); } catch (err) { throw new Error(clean_(err.message)); }
  const code = res.getResponseCode();
  const body = res.getContentText();
  if (code >= 300) throw new Error('HTTP ' + code + ' ' + clean_(body).slice(0, 300));
  return JSON.parse(body);
}

/* ========== 小物 ========== */
function props_() { return PropertiesService.getScriptProperties(); }
function sheet_() { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName('シート1') || ss.getSheets()[0]; }
function owner_() { return Session.getEffectiveUser().getEmail(); }
function webUrl_() { return props_().getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl(); }
function approveUrl_() { return webUrl_() + '?a=posts&k=' + props_().getProperty('SECRET'); }
function fmt_(d) { return Utilities.formatDate(d, TZ, 'M/d(E) HH:mm'); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function clean_(s) { return String(s).replace(/access_token=[^&\s"]+/g, 'access_token=***').replace(/THAA[\w-]+/g, '***'); }
function addMemo_(memo, add) { return memo ? memo + ' ' + add : add; }

// 至急メール：本文とツリーをそのまま貼る（アプリで手投稿できる形）
function urgent_(subject, why, list) {
  const body = why + '\n\n' + list.map(r => '■ ' + r.key + '（予定 ' + fmt_(r.at) + '）\n' + r.text
    + (r.tree ? '\n\n――ツリー（返信として出す）――\n' + r.tree : '')).join('\n\n');
  MailApp.sendEmail(owner_(), subject, body);
}

function toDate_(v) {
  if (v instanceof Date) return v;
  const s = String(v).trim();
  if (!s) return null;
  if (/T\d\d:\d\d/.test(s)) { // APIの時刻 2026-12-05T12:00:00+0000
    const d = new Date(s.replace(/([+-]\d\d)(\d\d)$/, '$1:$2'));
    return isNaN(d) ? null : d;
  }
  const fmts = ['yyyy-MM-dd HH:mm', 'yyyy/MM/dd HH:mm', 'yyyy-MM-dd H:mm', 'yyyy/MM/dd H:mm', 'yyyy-MM-dd HH:mm:ss', 'yyyy/MM/dd HH:mm:ss'];
  for (let i = 0; i < fmts.length; i++) {
    try { const d = Utilities.parseDate(s, TZ, fmts[i]); if (d && !isNaN(d)) return d; } catch (e) { /* 次の形 */ }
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
    tree: String(v[3]).trim(),
    tag: String(v[4]).trim() || DEFAULT_TAG,
    img: imgOf_(String(v[8])),
    st: String(v[5]).trim(),
    id: String(v[6]).trim(),
    url: String(v[7]).trim(),
    memo: String(v[8]).trim(),
  })).filter(r => r.key && r.text);
}
