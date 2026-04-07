/**
 * KimFoods 発注書スプレッドシート自動生成 — Google Apps Script
 *
 * デプロイ: ウェブアプリ → doPost で受け付け
 * フロント (index.html) から POST リクエストを受け取り、
 * 発注先ごとに独立した Google スプレッドシートを生成して URL を返す。
 */

// ════════════════════════════════════════
// エントリーポイント
// ════════════════════════════════════════

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action || '';

    if (action === 'ping') {
      return jsonResponse({ status: 'ok', message: 'pong' });
    }

    if (action === 'create') {
      var url = createOrderSheet(body);
      return jsonResponse({ status: 'ok', url: url });
    }

    return jsonResponse({ status: 'error', message: '不明なアクション: ' + action });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  }
}

function doGet(e) {
  var action = (e.parameter && e.parameter.action) || '';
  if (action === 'ping') {
    return jsonResponse({ status: 'ok', message: 'pong' });
  }
  return jsonResponse({ status: 'ok', message: 'KimFoods Order Sheet API' });
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ════════════════════════════════════════
// スプレッドシート生成メイン
// ════════════════════════════════════════

function createOrderSheet(body) {
  var myInfo   = body.myInfo;
  var client   = body.client;
  var products = body.products || [];
  var freight  = body.freight;

  // ── 新規スプレッドシート作成 ──
  var title = '発注書_' + client.company + '_' + formatDate(new Date());
  var ss = SpreadsheetApp.create(title);
  var sheet = ss.getActiveSheet();
  sheet.setName('発注書');

  // ── 列幅設定 ──
  sheet.setColumnWidth(1, 40);   // A: No
  sheet.setColumnWidth(2, 180);  // B: 品名
  sheet.setColumnWidth(3, 70);   // C: 量目
  sheet.setColumnWidth(4, 80);   // D: 単価
  sheet.setColumnWidth(5, 60);   // E: 数量
  sheet.setColumnWidth(6, 100);  // F: 小計

  // ── ヘッダー部 ──
  var row = 1;

  // タイトル
  sheet.getRange(row, 1, 1, 6).merge();
  sheet.getRange(row, 1).setValue('発 注 書')
    .setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  row++;

  // 空行
  row++;

  // 発注番号・発注日
  sheet.getRange(row, 1, 1, 3).merge();
  sheet.getRange(row, 1).setValue('発注番号: ' + generateOrderNumber());
  sheet.getRange(row, 4, 1, 3).merge();
  sheet.getRange(row, 4).setValue('発注日:')
    .setHorizontalAlignment('right');
  row++;

  // 発注日入力セル（黄色）
  sheet.getRange(row, 4, 1, 3).merge();
  setInputCell(sheet.getRange(row, 4), '');
  row++;

  // 空行
  row++;

  // 宛先: キムフーズ情報
  sheet.getRange(row, 1).setValue(myInfo.company + ' 御中')
    .setFontSize(12).setFontWeight('bold');
  row++;
  sheet.getRange(row, 1).setValue(myInfo.rep + ' 様');
  row++;
  sheet.getRange(row, 1).setValue(myInfo.address);
  if (myInfo.fax) {
    row++;
    sheet.getRange(row, 1).setValue('FAX: ' + myInfo.fax);
  }
  if (myInfo.tel) {
    row++;
    sheet.getRange(row, 1).setValue('TEL: ' + myInfo.tel);
  }
  row++;

  // 空行
  row++;

  // 発注元情報
  sheet.getRange(row, 4, 1, 3).merge();
  sheet.getRange(row, 4).setValue(client.company)
    .setFontWeight('bold').setHorizontalAlignment('right');
  row++;
  if (client.contact) {
    sheet.getRange(row, 4, 1, 3).merge();
    sheet.getRange(row, 4).setValue(client.contact + ' 様')
      .setHorizontalAlignment('right');
    row++;
  }
  if (client.fax) {
    sheet.getRange(row, 4, 1, 3).merge();
    sheet.getRange(row, 4).setValue('FAX: ' + client.fax)
      .setHorizontalAlignment('right');
    row++;
  }

  // 空行
  row++;

  // ── 商品テーブル ──
  var tableStartRow = row;

  // ヘッダー行
  var headers = ['No', '品名', '量目', '単価（税別）', '数量', '小計'];
  sheet.getRange(row, 1, 1, 6).setValues([headers])
    .setFontWeight('bold')
    .setBackground('#E8E8E8')
    .setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true);
  row++;

  // 商品行
  var firstProductRow = row;
  for (var i = 0; i < products.length; i++) {
    var p = products[i];
    sheet.getRange(row, 1).setValue(i + 1).setHorizontalAlignment('center');
    sheet.getRange(row, 2).setValue(p.name);
    sheet.getRange(row, 3).setValue(p.weight).setHorizontalAlignment('center');
    sheet.getRange(row, 4).setValue(p.price).setNumberFormat('#,##0')
      .setHorizontalAlignment('right');

    // 数量セル（入力可・黄色）
    setInputCell(sheet.getRange(row, 5), '');
    sheet.getRange(row, 5).setHorizontalAlignment('center');

    // 小計 = 単価 × 数量（数式）
    sheet.getRange(row, 6).setFormula('=IF(E' + row + '="","",D' + row + '*E' + row + ')')
      .setNumberFormat('#,##0').setHorizontalAlignment('right');

    // 罫線
    sheet.getRange(row, 1, 1, 6).setBorder(true, true, true, true, true, true);
    row++;
  }
  var lastProductRow = row - 1;

  // 空行
  row++;

  // ── 合計部 ──
  var summaryStartRow = row;

  // 8% 対象商品の小計
  var tax8Products = [];
  var tax10Products = [];
  for (var i = 0; i < products.length; i++) {
    var pRow = firstProductRow + i;
    if (products[i].tax === 8) {
      tax8Products.push('F' + pRow);
    } else {
      tax10Products.push('F' + pRow);
    }
  }

  // 小計（税別）
  sheet.getRange(row, 1, 1, 4).merge();
  sheet.getRange(row, 1).setValue('小計（税別）')
    .setHorizontalAlignment('right').setFontWeight('bold');
  sheet.getRange(row, 5, 1, 2).merge();

  var allProductCells = [];
  for (var i = firstProductRow; i <= lastProductRow; i++) {
    allProductCells.push('F' + i);
  }
  var subtotalFormula = allProductCells.length > 0
    ? '=SUMPRODUCT((' + allProductCells.join('+') + ')*1)'
    : '=0';
  // SUM形式で
  sheet.getRange(row, 5).setFormula('=SUM(F' + firstProductRow + ':F' + lastProductRow + ')')
    .setNumberFormat('#,##0').setHorizontalAlignment('right');
  sheet.getRange(row, 1, 1, 6).setBorder(true, true, true, true, false, false);
  row++;

  // 消費税 8% 行
  if (tax8Products.length > 0) {
    sheet.getRange(row, 1, 1, 4).merge();
    sheet.getRange(row, 1).setValue('消費税（8%）')
      .setHorizontalAlignment('right');
    sheet.getRange(row, 5, 1, 2).merge();
    var tax8Formula = '=ROUNDDOWN((' + tax8Products.join('+') + ')*0.08,0)';
    sheet.getRange(row, 5).setFormula(tax8Formula)
      .setNumberFormat('#,##0').setHorizontalAlignment('right');
    sheet.getRange(row, 1, 1, 6).setBorder(true, true, true, true, false, false);
    row++;
  }

  // 消費税 10% 行
  if (tax10Products.length > 0) {
    sheet.getRange(row, 1, 1, 4).merge();
    sheet.getRange(row, 1).setValue('消費税（10%）')
      .setHorizontalAlignment('right');
    sheet.getRange(row, 5, 1, 2).merge();
    var tax10Formula = '=ROUNDDOWN((' + tax10Products.join('+') + ')*0.10,0)';
    sheet.getRange(row, 5).setFormula(tax10Formula)
      .setNumberFormat('#,##0').setHorizontalAlignment('right');
    sheet.getRange(row, 1, 1, 6).setBorder(true, true, true, true, false, false);
    row++;
  }

  // 運賃行
  var freightRow = null;
  if (freight && freight.price > 0) {
    sheet.getRange(row, 1, 1, 4).merge();
    sheet.getRange(row, 1).setValue('運賃（税別） — ' + (freight.area || ''))
      .setHorizontalAlignment('right');
    sheet.getRange(row, 5, 1, 2).merge();
    sheet.getRange(row, 5).setValue(freight.price)
      .setNumberFormat('#,##0').setHorizontalAlignment('right');
    sheet.getRange(row, 1, 1, 6).setBorder(true, true, true, true, false, false);
    freightRow = row;
    row++;

    // 運賃消費税
    sheet.getRange(row, 1, 1, 4).merge();
    sheet.getRange(row, 1).setValue('運賃消費税（' + freight.tax + '%）')
      .setHorizontalAlignment('right');
    sheet.getRange(row, 5, 1, 2).merge();
    sheet.getRange(row, 5).setFormula('=ROUNDDOWN(E' + freightRow + '*' + (freight.tax / 100) + ',0)')
      .setNumberFormat('#,##0').setHorizontalAlignment('right');
    sheet.getRange(row, 1, 1, 6).setBorder(true, true, true, true, false, false);
    row++;
  }

  // 合計行
  sheet.getRange(row, 1, 1, 4).merge();
  sheet.getRange(row, 1).setValue('合　計')
    .setHorizontalAlignment('right').setFontWeight('bold').setFontSize(13);
  sheet.getRange(row, 5, 1, 2).merge();
  sheet.getRange(row, 5).setFormula('=SUM(E' + summaryStartRow + ':E' + (row - 1) + ')')
    .setNumberFormat('#,##0').setHorizontalAlignment('right')
    .setFontWeight('bold').setFontSize(13);
  sheet.getRange(row, 1, 1, 6).setBorder(true, true, true, true, false, false)
    .setBackground('#FFF9C4');
  row++;

  // 空行
  row++;
  row++;

  // ── 納品希望日・備考 ──
  sheet.getRange(row, 1).setValue('納品希望日:').setFontWeight('bold');
  sheet.getRange(row, 2, 1, 5).merge();
  setInputCell(sheet.getRange(row, 2), '');
  row++;
  row++;

  sheet.getRange(row, 1).setValue('備考:').setFontWeight('bold');
  sheet.getRange(row, 2, 1, 5).merge();
  setInputCell(sheet.getRange(row, 2), '');
  row++;

  // ── 保護設定 ──
  applyProtection(sheet, firstProductRow, lastProductRow, row);

  // ── 印刷設定 ──
  setupPrintSettings(sheet);

  // ── 共有設定（リンクを知っている人が編集可能）──
  var file = DriveApp.getFileById(ss.getId());
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);

  // 生成先フォルダに移動（任意: KimFoods発注書フォルダ）
  moveToFolder(file);

  return ss.getUrl();
}

// ════════════════════════════════════════
// ヘルパー関数
// ════════════════════════════════════════

/**
 * 入力可能セルのスタイル設定（黄色背景）
 */
function setInputCell(range, value) {
  range.setValue(value)
    .setBackground('#FFFDE7')
    .setBorder(true, true, true, true, false, false,
      '#F5C842', SpreadsheetApp.BorderStyle.SOLID);
}

/**
 * 発注番号の自動生成（年月日-連番）
 */
function generateOrderNumber() {
  var now = new Date();
  var y = now.getFullYear();
  var m = ('0' + (now.getMonth() + 1)).slice(-2);
  var d = ('0' + now.getDate()).slice(-2);
  var h = ('0' + now.getHours()).slice(-2);
  var min = ('0' + now.getMinutes()).slice(-2);
  return 'ORD-' + y + m + d + '-' + h + min;
}

/**
 * 日付フォーマット
 */
function formatDate(date) {
  var y = date.getFullYear();
  var m = ('0' + (date.getMonth() + 1)).slice(-2);
  var d = ('0' + date.getDate()).slice(-2);
  return y + m + d;
}

/**
 * シート保護: 数量入力セル・発注日・納品希望日・備考以外をロック
 */
function applyProtection(sheet, firstProductRow, lastProductRow, lastRow) {
  var protection = sheet.protect().setDescription('発注書保護');

  // 入力可能範囲を設定
  var unprotected = [];

  // 数量セル（E列の商品行）
  unprotected.push(sheet.getRange(firstProductRow, 5, lastProductRow - firstProductRow + 1, 1));

  // 発注日、納品希望日、備考のセルを探して解除
  var data = sheet.getDataRange().getValues();
  for (var r = 0; r < data.length; r++) {
    for (var c = 0; c < data[r].length; c++) {
      var cellVal = String(data[r][c]);
      if (cellVal === '発注日:') {
        // 発注日入力セルは次の行の D-F
        unprotected.push(sheet.getRange(r + 2, 4, 1, 3));
      }
      if (cellVal === '納品希望日:') {
        unprotected.push(sheet.getRange(r + 1, 2, 1, 5));
      }
      if (cellVal === '備考:') {
        unprotected.push(sheet.getRange(r + 1, 2, 1, 5));
      }
    }
  }

  protection.setUnprotectedRanges(unprotected);

  // 警告のみ（Googleアカウント不要でも編集可能にするため）
  protection.setWarningOnly(true);
}

/**
 * A4縦・印刷設定
 */
function setupPrintSettings(sheet) {
  // フリーズなし、グリッド非表示
  sheet.setHiddenGridlines(true);

  // ページ設定はスプレッドシートUIで手動調整が必要な項目もあるが、
  // 基本的なマージン設定
  // Note: GASではページ設定の細かい制御に制限あり
}

/**
 * KimFoods発注書フォルダに移動
 */
function moveToFolder(file) {
  var folderName = 'KimFoods_発注書';
  var folders = DriveApp.getFoldersByName(folderName);
  var folder;
  if (folders.hasNext()) {
    folder = folders.next();
  } else {
    folder = DriveApp.createFolder(folderName);
  }
  file.moveTo(folder);
}
