// ★イリスの設定（自分の値）… ここは一度入れたら、イリスを更新するときも触りません
const KEY = "iris-0000";         // 合言葉（イリスの「設定・連携」にも同じ言葉を入れる）
const SHEET_ID = "";             // 空でOK（スプレッドシートの「拡張機能」から開いていない時だけ、シートURLの /d/ と /edit の間）
const WRITE_SHEET = "データ";     // 声で記録した数字を書き込むシート名
const TTS_KEY = "";              // 自動で声を返すための Google Cloud の APIキー（設定方法はイリスの「困った時は…」）
const TTS_VOICE = "ja-JP-Neural2-B"; // イリスの声（女性）。男性にするなら ja-JP-Neural2-C

// SNSの数字を読むシート（なくてもOK）。name は話しかけるときの呼び名、id はシートURLの /d/ と /edit の間
const SNS_SHEETS = [
  // { name: "なぎ", id: "数字記録シートのID", posts: "投稿管理シートのID", buzz: "バズ元フォルダのID" },  // posts・buzz は自動リライトを使う時だけ
];
