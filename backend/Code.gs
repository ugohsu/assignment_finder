/**
 * ==== 設定(教員がここを書き換える) ====
 * 配属データを管理しているスプレッドシートのURLとシート名。
 * シートの列構成: [メールアドレス, 氏名, 配属ゼミ名]
 */
const SHEET_URL = 'https://docs.google.com/spreadsheets/d/xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx/edit';
const SHEET_NAME = '配属データ';

// 確認コードの有効期限(秒)
const CODE_TTL_SECONDS = 5 * 60;
// 同一メールアドレスへのコード再送信を禁止する間隔(秒)
const RESEND_INTERVAL_SECONDS = 60;
// コード確認の最大失敗回数
const MAX_VERIFY_ATTEMPTS = 5;

/**
 * このプロジェクトはGitHub Pages(等の静的ページ)から JSONP 経由で呼ばれる、
 * 公開JSON APIとして動作する。人がブラウザで直接開くことは想定しないため、
 * デプロイ設定は「実行ユーザー:自分」「アクセスできるユーザー:全員」でよい。
 *
 * 呼び出し例:
 *   GET {exec URL}?action=sendCode&email=...&callback=cb
 *   GET {exec URL}?action=verifyCode&email=...&code=...&callback=cb
 */
function doGet(e) {
  const action = e.parameter.action;
  let result;

  if (action === 'sendCode') {
    result = sendCode_(e.parameter.email);
  } else if (action === 'verifyCode') {
    result = verifyCode_(e.parameter.email, e.parameter.code);
  } else {
    result = { ok: false, message: 'invalid action' };
  }

  const json = JSON.stringify(result);
  const callback = e.parameter.callback;

  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  return SpreadsheetApp.openByUrl(SHEET_URL).getSheetByName(SHEET_NAME);
}

function findRowByEmail_(email) {
  const values = getSheet_().getDataRange().getValues();
  const normalized = String(email).trim().toLowerCase();
  for (let i = 1; i < values.length; i++) {
    const rowEmail = String(values[i][0]).trim().toLowerCase();
    if (rowEmail === normalized) {
      return { name: values[i][1], team: values[i][2] };
    }
  }
  return null;
}

function sendCode_(email) {
  email = String(email || '').trim();
  if (!email) {
    return { ok: false, message: 'メールアドレスを入力してください。' };
  }

  const record = findRowByEmail_(email);
  if (!record) {
    return { ok: false, message: 'このメールアドレスは登録されていません。教員にお問い合わせください。' };
  }

  const cache = CacheService.getScriptCache();
  const key = email.toLowerCase();
  const throttleKey = 'throttle_' + key;
  if (cache.get(throttleKey)) {
    return { ok: false, message: '確認コードを送信済みです。しばらく待ってから再度お試しください。' };
  }

  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put('code_' + key, code, CODE_TTL_SECONDS);
  cache.put('attempts_' + key, '0', CODE_TTL_SECONDS);
  cache.put(throttleKey, '1', RESEND_INTERVAL_SECONDS);

  MailApp.sendEmail({
    to: email,
    subject: '【配属確認】確認コードのお知らせ',
    body: '配属確認アプリの確認コードは以下の通りです。\n\n' + code +
      '\n\nこのコードは' + Math.floor(CODE_TTL_SECONDS / 60) + '分間有効です。\n' +
      '心当たりのない場合は、このメールを破棄してください。'
  });

  return { ok: true, message: '確認コードを送信しました。メールをご確認ください。' };
}

function verifyCode_(email, code) {
  email = String(email || '').trim();
  code = String(code || '').trim();
  const key = email.toLowerCase();

  const cache = CacheService.getScriptCache();
  const codeKey = 'code_' + key;
  const attemptsKey = 'attempts_' + key;

  const correctCode = cache.get(codeKey);
  if (!correctCode) {
    return { ok: false, message: 'コードの有効期限が切れました。最初からやり直してください。' };
  }

  const attempts = Number(cache.get(attemptsKey) || '0');
  if (attempts >= MAX_VERIFY_ATTEMPTS) {
    cache.remove(codeKey);
    return { ok: false, message: '試行回数の上限に達しました。最初からやり直してください。' };
  }

  if (code !== correctCode) {
    cache.put(attemptsKey, String(attempts + 1), CODE_TTL_SECONDS);
    return { ok: false, message: 'コードが正しくありません。再度ご確認ください。' };
  }

  const record = findRowByEmail_(email);
  cache.remove(codeKey);
  cache.remove(attemptsKey);

  if (!record) {
    return { ok: false, message: 'このメールアドレスは登録されていません。教員にお問い合わせください。' };
  }

  return { ok: true, name: record.name, team: record.team };
}
