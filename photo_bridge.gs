/**
 * SheetDoc CMS セル内写真ブリッジ
 *
 * シートのセルに挿入した写真を検知して Google ドライブに保存し、
 * その画像URLを隣の列に自動で書きます。
 * サイト側は今までどおり公開CSVを読むだけです（写真の列＝URLの列）。
 *
 * 使い方（設置は最初に1回だけ）:
 *   1. 対象のスプレッドシートで「拡張機能 → Apps Script」を開く
 *   2. このコードを貼り付けて保存
 *   3. 関数 setup を実行して許可する（自動実行の登録と初回変換）
 *
 * 以後は、シートに写真を入れるだけで数分以内にURLが書かれます。
 * 写真を差し替えた場合も、新しいURLに書き換わります。
 */

// 写真が入る列（A=1, B=2, ...）。URLはその右隣の列に書きます。
const PHOTO_COLUMN = 2; // B列
// 保存先フォルダ名（ドライブに自動で作られます）
const FOLDER_NAME = 'SheetDoc写真';

function setup() {
  // 既存の自動実行を消してから登録し直す（二重登録防止）
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('convertPhotos').timeBased().everyMinutes(5).create();
  convertPhotos();
}

function convertPhotos() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const props = PropertiesService.getDocumentProperties();
  const folder = getOrCreateFolder_();
  const photos = sheet.getRange(2, PHOTO_COLUMN, lastRow - 1, 1).getValues();
  const urls = sheet.getRange(2, PHOTO_COLUMN + 1, lastRow - 1, 1).getValues();
  let changed = false;

  photos.forEach((row, i) => {
    const cell = row[0];
    const r = i + 2;
    if (cell && typeof cell === 'object' && cell.getContentUrl) {
      const src = cell.getContentUrl();
      // 前回と同じ写真なら何もしない
      if (props.getProperty('photo_' + r) === src && urls[i][0]) return;
      try {
        const blob = UrlFetchApp.fetch(src).getBlob();
        const file = folder.createFile(blob.setName('photo_' + r + '_' + Date.now()));
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        urls[i][0] = 'https://drive.google.com/uc?export=view&id=' + file.getId();
        props.setProperty('photo_' + r, src);
        changed = true;
      } catch (e) {
        // 取得できない写真はそのまま（次回また試す）
      }
    }
  });

  if (changed) {
    sheet.getRange(2, PHOTO_COLUMN + 1, lastRow - 1, 1).setValues(urls);
  }
}

function getOrCreateFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
