/**
 * なぎ｜Threads 承認 → 予約投稿（Google Apps Script）
 *
 * 流れ：シート「投稿」に予定日時と本文がある
 *   → 36時間前までに「承認待ち」メールが届く
 *   → メールのボタンから承認
 *   → 予定時刻に自動投稿（5分おきに確認）
 *
 * 状態：下書き → 承認待ち → 承認 → 投稿済
 *       （保留／エラー／時間切れ もある）
 *
 * 安全のしくみ
 *   - 投稿する前に、トークンのアカウント名が nagi.kounenki か毎回確かめる（星乃から誤投稿しない）
 *   - 予定から2時間以上過ぎた承認は投稿しない（時間切れ）
 *   - トークンはスクリプトプロパティにだけ置く。エラー文からトークンを消してから記録する
 *
 * 数字：別のスプレッドシート「なぎ_数字記録」の「実績」（投稿ごと）と「日次」（フォロワー数）に3時間おきに自動で記録
 *
 * セットアップ手順は nagi/automation/セットアップ手順.md
 */

const SHEET = '投稿';
const HEAD = ['キー', '予定日時', '本文', 'ツリー（2投稿目）', 'トピックタグ', '状態', '投稿ID', 'メモ'];
const COL = { KEY: 1, AT: 2, TEXT: 3, TREE: 4, TAG: 5, ST: 6, ID: 7, MEMO: 8 };
const API = 'https://graph.threads.net/v1.0';
const TZ = 'Asia/Tokyo';
const EXPECT_USER = 'nagi.kounenki'; // このアカウント以外では投稿しない
const LATE_MIN = 120;    // 予定から何分過ぎたら投稿をあきらめるか
const MAIL_AHEAD_H = 36; // 何時間前から承認メールを出すか

/* ========== メニュー ========== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('なぎ投稿')
    .addItem('① 初期設定（最初に1回）', 'setup')
    .addItem('② 接続テスト', 'testConnection')
    .addItem('③ 承認メールを今すぐ送る', 'mailPending')
    .addItem('予定時刻を過ぎた承認済みを今すぐ投稿', 'postDue')
    .addItem('数字（表示・いいね・コメント）を今すぐ集める', 'collectInsights')
    .addToUi();
}

/* ========== 初期設定 ========== */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET, 0);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(COL.TEXT, 420);
    sh.setColumnWidth(COL.TREE, 320);
    sh.getRange('B:B').setNumberFormat('yyyy/MM/dd HH:mm');
    sh.getRange('C:D').setWrap(true);
    sh.getRange('A:H').setVerticalAlignment('top');
  }
  sh.getRange('G:G').setNumberFormat('@'); // 投稿IDは桁が多いので文字として持つ
  seedPosts_(sh);
  const statsUrl = statsBook_().getUrl();
  Logger.log('数字記録用のスプレッドシート：' + statsUrl);

  const p = props_();
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid().replace(/-/g, ''));
  if (!p.getProperty('THREADS_TOKEN')) p.setProperty('THREADS_TOKEN', 'ここにトークンを貼る');

  // このスクリプトのトリガーだけを作り直す（占いのスクリプトには影響しない）
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('postDue').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('mailPending').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('collectInsights').timeBased().everyHours(3).create();
  ScriptApp.newTrigger('refreshToken').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(4).create();

  toast_('初期設定が終わりました。数字は別のスプレッドシート「なぎ_数字記録」に入ります（URLは実行ログ）');
}

/* ========== 接続テスト ========== */
function testConnection() {
  const me = call_('get', API + '/me?fields=id,username', null);
  const ok = me.username === EXPECT_USER;
  const msg = ok
    ? 'OK：@' + me.username + ' につながっています'
    : 'NG：@' + me.username + ' につながっています。' + EXPECT_USER + ' のトークンに差し替えてください';
  Logger.log(msg);
  toast_(msg);
  return msg;
}

/* ========== 承認メール ========== */
function mailPending() {
  const sh = sheet_();
  const now = Date.now();
  const list = rows_(sh).filter(r =>
    r.st === '下書き' && r.at && r.at.getTime() > now && r.at.getTime() - now < MAIL_AHEAD_H * 3600e3);
  if (!list.length) return;

  const url = webUrl_();
  if (!url) {
    notify_('【なぎ】承認メールが送れません', 'ウェブアプリのデプロイがまだです。セットアップ手順の⑥をしてください。');
    return;
  }
  const s = props_().getProperty('SECRET');
  const link = keys => url + '?k=' + encodeURIComponent(keys.join(',')) + '&s=' + s;

  let html = '<p>なぎの投稿 ' + list.length + '件が承認待ちです。ボタンを押すと確認画面が開きます。</p>';
  html += '<p><a href="' + link(list.map(r => r.key)) + '" style="' + BTN_ + '">まとめて確認・承認する</a></p><hr>';
  list.forEach(r => {
    html += '<p><b>' + fmt_(r.at) + '</b>　' + esc_(r.key) + '</p>';
    if (r.memo) html += '<p style="color:#b00">⚠ ' + esc_(r.memo) + '</p>';
    html += '<div style="white-space:pre-wrap;border-left:3px solid #9bb59b;padding-left:8px">' + esc_(r.text) + '</div>';
    if (r.tree) html += '<div style="white-space:pre-wrap;border-left:3px solid #ccc;padding-left:8px;margin-top:6px;color:#555">（ツリー）\n' + esc_(r.tree) + '</div>';
    html += '<p><a href="' + link([r.key]) + '">この投稿だけ確認・承認する</a></p><hr>';
  });
  html += '<p style="color:#777">文章を直したいときは、シートの本文を書き換えてから承認してください。</p>';

  MailApp.sendEmail({ to: owner_(), subject: '【なぎ】承認待ち ' + list.length + '件（最初は ' + fmt_(list[0].at) + '）', htmlBody: html });
  list.forEach(r => sh.getRange(r.row, COL.ST).setValue('承認待ち'));
}

/* ========== 承認画面（メールのリンク先） ========== */
function doGet(e) {
  const s = e.parameter.s || '';
  if (s !== props_().getProperty('SECRET')) return HtmlService.createHtmlOutput('リンクが正しくありません');
  const keys = String(e.parameter.k || '').split(',').filter(String);
  const map = {};
  rows_(sheet_()).forEach(r => map[r.key] = r);

  let h = '<meta name="viewport" content="width=device-width,initial-scale=1">';
  h += '<div style="font-family:sans-serif;max-width:560px;margin:auto;padding:12px">';
  h += '<h3>なぎ｜投稿の承認</h3>';
  keys.forEach(k => {
    const r = map[k];
    if (!r) return;
    h += '<p><b>' + fmt_(r.at) + '</b>　' + esc_(k) + '　<span style="color:#777">（今：' + esc_(r.st) + '）</span></p>';
    if (r.memo) h += '<p style="color:#b00">⚠ ' + esc_(r.memo) + '</p>';
    h += '<div style="white-space:pre-wrap;background:#f6f8f4;padding:8px">' + esc_(r.text) + (r.tree ? '\n\n――ツリー――\n' + esc_(r.tree) : '') + '</div>';
  });
  h += '<p><button onclick="go(\'ok\')" style="' + BTN_ + '">承認する（予定時刻に投稿）</button></p>';
  h += '<p><button onclick="go(\'hold\')" style="' + BTN_.replace('#6b8f71', '#999') + '">保留にする（投稿しない）</button></p>';
  h += '<p id="msg" style="font-weight:bold"></p></div>';
  h += '<script>function go(op){document.getElementById("msg").textContent="処理中…";'
    + 'google.script.run.withSuccessHandler(m=>document.getElementById("msg").textContent=m)'
    + '.withFailureHandler(e=>document.getElementById("msg").textContent="エラー："+e.message)'
    + '.decide(op,' + JSON.stringify(keys) + ',' + JSON.stringify(s) + ');}</script>';
  return HtmlService.createHtmlOutput(h).setTitle('なぎ｜投稿の承認');
}

// 承認画面のボタンから呼ばれる（リンクを開いただけでは承認されない）
function decide(op, keys, s) {
  if (s !== props_().getProperty('SECRET')) throw new Error('リンクが正しくありません');
  const sh = sheet_();
  const done = [];
  rows_(sh).forEach(r => {
    if (keys.indexOf(r.key) < 0) return;
    if (['投稿済', '投稿中'].indexOf(r.st) >= 0) return;
    if (op === 'ok') {
      sh.getRange(r.row, COL.ST).setValue('承認');
      done.push(fmt_(r.at));
    } else {
      sh.getRange(r.row, COL.ST).setValue('保留');
      done.push(r.key);
    }
  });
  if (!done.length) return '対象がありませんでした（投稿済みの可能性があります）';
  return op === 'ok' ? '承認しました。予定時刻に投稿されます：' + done.join('、') : '保留にしました：' + done.join('、');
}

/* ========== 予約投稿（5分おき） ========== */
function postDue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const sh = sheet_();
    const now = Date.now();
    const due = rows_(sh).filter(r => r.st === '承認' && r.at && r.at.getTime() <= now);
    if (!due.length) return;

    const me = call_('get', API + '/me?fields=username', null);
    if (me.username !== EXPECT_USER) {
      notify_('【なぎ】投稿を止めました', 'トークンのアカウントが @' + me.username + ' でした。' + EXPECT_USER + ' のトークンに差し替えてください。');
      return;
    }

    due.forEach(r => {
      if (now - r.at.getTime() > LATE_MIN * 60e3) {
        sh.getRange(r.row, COL.ST).setValue('時間切れ');
        notify_('【なぎ】時間切れで投稿しませんでした', r.key + '（予定 ' + fmt_(r.at) + '）。投稿したいときは予定日時を直して、状態を「下書き」に戻してください。');
        return;
      }
      sh.getRange(r.row, COL.ST).setValue('投稿中');
      SpreadsheetApp.flush();
      try {
        const res = publish_(r.text, null, r.tag);
        let memo = res.memo;
        if (r.tree) {
          Utilities.sleep(5000);
          try { publish_(r.tree, res.id, ''); } catch (err) { memo += ' ツリー失敗：' + err.message; notify_('【なぎ】ツリーだけ失敗', r.key + '\n' + err.message); }
        }
        sh.getRange(r.row, COL.ST, 1, 3).setValues([['投稿済', res.id, (r.memo ? r.memo + ' ' : '') + memo.trim()]]);
      } catch (err) {
        sh.getRange(r.row, COL.ST).setValue('エラー');
        sh.getRange(r.row, COL.MEMO).setValue(err.message);
        notify_('【なぎ】投稿エラー', r.key + '（予定 ' + fmt_(r.at) + '）\n' + err.message + '\n\n直したら状態を「承認」に戻すと、2時間以内なら再投稿されます。');
      }
    });
  } finally {
    lock.releaseLock();
  }
}

/* ========== 数字を集める（3時間おき） ==========
 * 投稿管理とは別のスプレッドシート「なぎ_数字記録」（初回に自動で作る）に書く
 *   タブ「実績」：投稿ごとの 投稿日時・本文・表示・いいね・コメント など（手で出した投稿も含む）
 *   タブ「日次」：1日1行のフォロワー数
 * 投稿から30日を過ぎたものは数字の更新を止める（最後の値が残る）
 */
const STATS = '実績';
const STATS_HEAD = ['投稿ID', '投稿日時', '曜日', '時刻', '本文', '表示', 'いいね', 'コメント', 'リポスト', '引用', 'シェア',
  'いいね率%', 'コメント率%', '24h前後の表示', '24h前後のいいね', '24h前後のコメント', '予約キー', 'URL', '最終更新'];
const DAILY = '日次';
const DAILY_HEAD = ['日付', 'フォロワー数', '前日比', 'その日の投稿数', '記録日時'];

function collectInsights() {
  try {
    const me = call_('get', API + '/me?fields=username', null);
    if (me.username !== EXPECT_USER) throw new Error('トークンのアカウントが @' + me.username + ' です（' + EXPECT_USER + ' ではない）');

    const sh = statsSheet_();
    const n = sh.getLastRow() - 1;
    const rows = n > 0 ? sh.getRange(2, 1, n, STATS_HEAD.length).getValues() : [];
    const idx = {};
    rows.forEach((v, i) => idx[String(v[0])] = i);

    const keyById = {};
    rows_(sheet_()).forEach(r => { if (r.id) keyById[r.id] = r.key; });

    const posts = call_('get', API + '/me/threads?fields=id,text,timestamp,permalink,is_reply&limit=100', null).data || [];
    const now = Date.now();
    const stamp = Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm');
    const today = Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd');
    let todayCount = 0;

    posts.forEach(p => {
      if (p.is_reply) return; // ツリーの2投稿目は親の行にまとめない（親だけ記録）
      const at = new Date(String(p.timestamp).replace(/([+-]\d\d)(\d\d)$/, '$1:$2'));
      if (Utilities.formatDate(at, TZ, 'yyyy/MM/dd') === today) todayCount++;
      const age = now - at.getTime();
      const known = idx[p.id] !== undefined;
      if (known && age > 30 * 864e5) return;

      const m = metrics_(p.id);
      const row = known ? rows[idx[p.id]] : new Array(STATS_HEAD.length).fill('');
      const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 : '';
      row[0] = String(p.id);
      row[1] = at;
      row[2] = Utilities.formatDate(at, TZ, 'E');
      row[3] = Utilities.formatDate(at, TZ, 'HH:mm');
      row[4] = p.text || '';
      row[5] = m.views; row[6] = m.likes; row[7] = m.replies; row[8] = m.reposts; row[9] = m.quotes; row[10] = m.shares;
      row[11] = pct(m.likes, m.views);
      row[12] = pct(m.replies, m.views);
      if (row[13] === '' && age >= 24 * 3600e3) { row[13] = m.views; row[14] = m.likes; row[15] = m.replies; }
      row[16] = keyById[p.id] || row[16] || '（手動）';
      row[17] = p.permalink || '';
      row[18] = stamp;
      if (!known) { idx[p.id] = rows.length; rows.push(row); }
    });

    rows.sort((a, b) => (b[1] instanceof Date ? b[1].getTime() : 0) - (a[1] instanceof Date ? a[1].getTime() : 0));
    if (n > 0) sh.getRange(2, 1, n, STATS_HEAD.length).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, STATS_HEAD.length).setValues(rows);

    recordDaily_(today, todayCount, stamp);
    props_().deleteProperty('LAST_STATS_ERR');
  } catch (err) {
    const p = props_();
    if (p.getProperty('LAST_STATS_ERR') !== err.message) { // 同じエラーで何度もメールしない
      p.setProperty('LAST_STATS_ERR', err.message);
      notify_('【なぎ】数字の取得に失敗', err.message + '\n\n権限 threads_manage_insights があるトークンか確認してください。');
    }
    throw err;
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

function recordDaily_(today, todayCount, stamp) {
  const res = call_('get', API + '/me/threads_insights?metric=followers_count', null);
  const d = (res.data || [])[0] || {};
  const followers = d.total_value ? d.total_value.value : (d.values && d.values.length ? d.values[0].value : '');
  const sh = dailySheet_();
  const last = sh.getLastRow();
  const lastVals = last > 1 ? sh.getRange(last, 1, 1, DAILY_HEAD.length).getValues()[0] : null;
  const lastDate = lastVals ? (lastVals[0] instanceof Date ? Utilities.formatDate(lastVals[0], TZ, 'yyyy/MM/dd') : String(lastVals[0])) : '';
  if (lastDate === today) {
    const prev = last > 2 ? sh.getRange(last - 1, 2).getValue() : '';
    sh.getRange(last, 2, 1, 4).setValues([[followers, prev === '' ? '' : followers - prev, todayCount, stamp]]);
  } else {
    const prev = lastVals ? lastVals[1] : '';
    sh.appendRow([today, followers, prev === '' ? '' : followers - prev, todayCount, stamp]);
  }
}

function statsSheet_() {
  const sh = makeSheet_(STATS, STATS_HEAD);
  sh.getRange('A:A').setNumberFormat('@');
  sh.getRange('B:B').setNumberFormat('yyyy/MM/dd HH:mm');
  sh.setColumnWidth(5, 360);
  return sh;
}
function dailySheet_() { return makeSheet_(DAILY, DAILY_HEAD); }
// 数字記録用の別スプレッドシート（なければ作ってIDを覚える）
function statsBook_() {
  const p = props_();
  const id = p.getProperty('STATS_BOOK_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* 消されていたら作り直す */ }
  }
  const book = SpreadsheetApp.create('なぎ_数字記録');
  book.setSpreadsheetTimeZone(TZ);
  p.setProperty('STATS_BOOK_ID', book.getId());
  const first = book.getSheets()[0];
  first.setName(STATS);
  first.getRange(1, 1, 1, STATS_HEAD.length).setValues([STATS_HEAD]).setFontWeight('bold');
  first.setFrozenRows(1);
  makeSheet_(DAILY, DAILY_HEAD, book);
  notify_('【なぎ】数字記録用のスプレッドシートを作りました', book.getUrl());
  return book;
}
function makeSheet_(name, head, book) {
  const ss = book || statsBook_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ========== トークンの延長（毎週月曜4時） ========== */
function refreshToken() {
  const r = call_('get', 'https://graph.threads.net/refresh_access_token?grant_type=th_refresh_token', null);
  if (r.access_token) props_().setProperty('THREADS_TOKEN', r.access_token);
}

/* ========== Threads API ========== */
function publish_(text, replyTo, tag) {
  const base = { media_type: 'TEXT', text: text };
  if (replyTo) base.reply_to_id = replyTo;
  let memo = '';
  let c;
  try {
    c = call_('post', API + '/me/threads', tag ? Object.assign({ topic_tag: tag }, base) : base);
  } catch (err) {
    if (!tag) throw err;
    c = call_('post', API + '/me/threads', base); // タグでつまずいたときはタグなしで出す
    memo = 'タグなしで投稿（' + err.message.slice(0, 80) + '）';
  }
  Utilities.sleep(3000);
  const p = call_('post', API + '/me/threads_publish', { creation_id: c.id });
  return { id: p.id, memo: memo };
}

function call_(method, url, payload) {
  const token = props_().getProperty('THREADS_TOKEN');
  if (!token || token.indexOf('ここに') === 0) throw new Error('トークンが未設定です（プロジェクトの設定 → スクリプト プロパティ → THREADS_TOKEN）');
  const opt = { method: method, muteHttpExceptions: true };
  let u = url;
  if (method === 'post') {
    opt.payload = Object.assign({ access_token: token }, payload);
  } else {
    u += (u.indexOf('?') < 0 ? '?' : '&') + 'access_token=' + encodeURIComponent(token);
  }
  let res;
  try {
    res = UrlFetchApp.fetch(u, opt);
  } catch (err) {
    throw new Error(clean_(err.message)); // 通信エラーの文にURL（トークン入り）が出るので消す
  }
  const code = res.getResponseCode();
  const body = res.getContentText();
  if (code >= 300) throw new Error('HTTP ' + code + ' ' + clean_(body).slice(0, 300));
  return JSON.parse(body);
}

/* ========== 最初の10本（2026-12-03〜07） ========== */
function seedPosts_(sh) {
  if (sh.getLastRow() > 1) return; // すでに入っていれば何もしない
  const d = (s) => Utilities.parseDate(s, TZ, 'yyyy/MM/dd HH:mm');
  const T = '更年期';
  const W = '出典の記事を自分の目で確認してから承認';
  const P = [
    ['N02', '2026/12/03 21:00', '夫に当たりたくなくて黙ってたら、\n「なんで怒ってるの？」って聞かれた。\n\n怒ってないよ。\n怒らないように、黙ってたんだよ。\n\n……って言えたら、苦労しない。', '', ''],
    ['N10', '2026/12/03 22:30', '夜中に目が覚めて、昼間の自分を責めてしまう人へ。\n\n「なんであんな態度とったんだろう」は、朝まで持ち越さなくていい。\nスマホのメモに1行だけ書いて閉じる。\n「今日は黙ってやり過ごした。それで十分。」\n\n責めなくていいよ。今日もちゃんと、がんばってた。\n\n眠れない日が2週間以上続いたり、気分の落ち込みで昼間がつらいときは、婦人科や内科、心療内科で一度相談してみてね。', '', ''],
    ['N03', '2026/12/04 21:00', '夫の咀嚼音だけ、なぜか音量MAXで聞こえる機能が搭載された。\nこんな機能、頼んでない。\n\n音が気になるのは、性格が悪くなったからじゃなくて、\nそれだけ疲れてるサインなのかも。', '', ''],
    ['N06', '2026/12/04 22:30', '夫にイライラするのは、愛が冷めたから、とは限らない。\n\nこの時期は、心や体のゆらぎのサインとして、気を許した身近な人へのイライラが出やすいんだって。\nカウンセラーの方の解説でそう読んで、少し救われた。\n\nあなたの性格が変わったんじゃない。\n体がいっぱいいっぱいなだけかもしれない。\n\nイライラや落ち込みで毎日がつらいなら、婦人科で一度相談してみてね。', '', W + '（テレ東プラス・All About）'],
    ['N01', '2026/12/05 21:00', '夫に頼んだゴミ出し、帰ったらされてなかった。\n怒る気力もなくて、喧嘩する元気もなくて、黙って自分で出した。\nそういう夜が、何回もある。\n\n黙ってやるあなたは、冷たいんじゃない。\n怒ったら止まらなくなりそうで、黙ってた。\nそれは、あなたが優しいからだよ。\n\n同じ夜、ある人いる？', '', ''],
    ['N08', '2026/12/05 22:30', 'LINEで頼んだのに、既読のまま流れる問題。\n責めずに届きやすくする頼み方、2つだけ置いておくね👇', '① 1通に頼みごとは1つだけ\n② 「〇時までに」を書く\n\nそれでも流れる日はある。\nそれは、あなたのせいじゃない。\n黙って自分でやる夜が、1回でも減りますように。', ''],
    ['N04', '2026/12/06 21:00', 'イライラの出方って、人によって違う気がする。\n\n・爆発型：言っちゃって、あとで後悔する\n・ダンマリ型：言わずに飲み込んで、ひとりで削れる\n・その両方：黙って、溜まって、たまに爆発する\n\n私はずっとダンマリ型だった。\nどれも悪くない。どれも、しんどい。\n\nあなたはどれに近い？', '', ''],
    ['N07', '2026/12/06 22:30', '「なんでやってくれないの？」\nって、言っちゃった夜の話。\n\nそれくらい、ずっと一人でやってきたんだよね。\n言っちゃったあなたは、悪くない👇', '私の場合、この言い方だと、頼んだ中身より\n「責められた」気持ちの方が先に伝わってしまってた。\nで、こじれて、また私が黙る。\n\n元気が残ってる日だけでいいから、こう言ってみてる。\n「明日の朝のゴミ、出しておいてくれる？助かる」\n\nいつ・何を・ひと言のお礼。できない日は、できなくていい。', ''],
    ['N05', '2026/12/07 21:00', '「この人には、何をどう言えば分かってもらえるんだろう」\nずっと、そればっかり考えてた。\n\n仕事でくたくたで帰ったら、朝お願いしたことがそのままだった。\n怒る気力もない。喧嘩する元気もない。\nだから黙って、自分でやる。\n\n伝え方がわからないのは、あなたの努力が足りないからじゃない。\n同じこと考えてる人、いる？', '', ''],
    ['N09', '2026/12/07 22:30', 'すれ違いに先に気づくのは、たいてい妻の方みたい。\n\n更年期の症状がある女性とその夫を対象にした調査（Forbes JAPANの記事で紹介）では、更年期の理解不足ですれ違いを感じたことがある人は、女性で約半数、男性では約4人に1人だったそう。\n\n先に気づけるのは、あなたがちゃんと家族を見てるから。\n黙ってきたのも、家族を守るためだったよね。\n\n夫は、まだ気づいてないだけかもしれない。\n責めずに届ける方法、これから少しずつ書いていくね。', '', W + '（Forbes JAPANの数字と対象）'],
  ];
  const now = Date.now();
  const values = P.map(x => {
    const at = d(x[1]);
    const st = at.getTime() > now ? '下書き' : '時間切れ';
    return [x[0], at, x[2], x[3], T, st, '', x[4]];
  });
  sh.getRange(2, 1, values.length, HEAD.length).setValues(values);
}

/* ========== 小物 ========== */
const BTN_ = 'display:inline-block;background:#6b8f71;color:#fff;padding:10px 16px;border-radius:6px;text-decoration:none;border:0;font-size:16px';

function props_() { return PropertiesService.getScriptProperties(); }
function sheet_() { return SpreadsheetApp.getActive().getSheetByName(SHEET); }
function owner_() { return Session.getEffectiveUser().getEmail(); }
function webUrl_() { return props_().getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl(); }
function fmt_(dt) { return Utilities.formatDate(dt, TZ, 'M/d(E) HH:mm'); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function clean_(s) { return String(s).replace(/access_token=[^&\s"]+/g, 'access_token=***'); }
function notify_(subject, body) { MailApp.sendEmail(owner_(), subject, body); }
function toast_(msg) { try { SpreadsheetApp.getActive().toast(msg, 'なぎ投稿', 10); } catch (e) { Logger.log(msg); } }

function rows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD.length).getValues().map((v, i) => ({
    row: i + 2,
    key: String(v[0]),
    at: v[1] instanceof Date ? v[1] : null,
    text: String(v[2]),
    tree: String(v[3]).trim(),
    tag: String(v[4]).trim(),
    id: String(v[6]).trim(),
    st: String(v[5]).trim(),
    memo: String(v[7]).trim(),
  })).filter(r => r.key && r.text);
}
