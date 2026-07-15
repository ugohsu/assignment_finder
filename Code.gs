/**
 * ==== 設定(教員がここを書き換える) ====
 * 配属データを管理しているスプレッドシートのURLとシート名。
 * シートの列構成: [メールアドレス, 氏名, 配属ゼミ名]
 */
const SHEET_URL = 'https://docs.google.com/spreadsheets/d/xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx/edit';
const SHEET_NAME = '配属データ';

/**
 * 内部API用デプロイ(実行ユーザー:自分)のURLと、それを叩くための共有シークレット。
 * 「内部API用」デプロイを先に作成し、発行されたURLをここに書き込んでから
 * 「公開用」デプロイを作成し直す(README参照)。
 * INTERNAL_SECRET は十分に長いランダム文字列にすること。
 */
const INTERNAL_API_URL = 'https://script.google.com/macros/s/xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx/exec';
const INTERNAL_SECRET = 'CHANGE_ME_TO_A_LONG_RANDOM_STRING';

function doGet(e) {
  if (e.parameter.mode === 'lookup') {
    return handleLookup_(e);
  }
  const template = HtmlService.createTemplateFromFile('Index');
  template.sheetUrl = SHEET_URL;
  return template.evaluate()
    .setTitle('配属確認')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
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

/**
 * 内部API用ハンドラ。「内部API用」デプロイ経由でのみ呼ばれる想定。
 * (公開用デプロイに直接このパラメータを付けてアクセスされても、
 *  実行ユーザーがアクセスしているユーザー本人になるためシートを開けず、
 *  下のtry/catchで一般的なエラーメッセージに丸められる)
 */
function handleLookup_(e) {
  const output = ContentService.createTextOutput().setMimeType(ContentService.MimeType.JSON);

  if (e.parameter.token !== INTERNAL_SECRET) {
    output.setContent(JSON.stringify({ ok: false, message: 'forbidden' }));
    return output;
  }

  const email = String(e.parameter.email || '').trim();
  if (!email) {
    output.setContent(JSON.stringify({ ok: false, message: 'メールアドレスが指定されていません。' }));
    return output;
  }

  try {
    const record = findRowByEmail_(email);
    if (!record) {
      output.setContent(JSON.stringify({ ok: false, message: 'このメールアドレスは登録されていません。教員にお問い合わせください。' }));
      return output;
    }
    output.setContent(JSON.stringify({ ok: true, name: record.name, team: record.team }));
    return output;
  } catch (err) {
    output.setContent(JSON.stringify({ ok: false, message: '内部エラーが発生しました。時間をおいて再度お試しください。' }));
    return output;
  }
}

/**
 * クライアント(google.script.run)から呼ばれる。
 * 「公開用」デプロイ(実行ユーザー:アクセスしているユーザー)で実行されるため、
 * Session.getActiveUser() は教員と別組織のユーザーでも確実にメールアドレスを返す。
 */
function checkAssignment() {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    return { ok: false, message: 'Googleアカウントのメールアドレスを取得できませんでした。ログイン状態をご確認のうえ、再度お試しください。' };
  }

  const url = INTERNAL_API_URL
    + '?mode=lookup'
    + '&token=' + encodeURIComponent(INTERNAL_SECRET)
    + '&email=' + encodeURIComponent(email);

  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });

  let result;
  try {
    result = JSON.parse(response.getContentText());
  } catch (err) {
    return { ok: false, message: '内部エラーが発生しました。時間をおいて再度お試しください。' };
  }
  return result;
}
