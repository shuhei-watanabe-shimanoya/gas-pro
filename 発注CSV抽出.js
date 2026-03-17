function createCSVandGenerateHTMLLinkExcludeEmptyVer2() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getActiveSheet();
  var range = sheet.getDataRange();
  var values = range.getValues();
  var csvData = "";

  // 新ヘッダー（A～J列まで）
  var newHeader = [
    "発注日","ブランド名","商品名 / カラー","品番","JANコード",
    "定価","卸価格","数量","注文金額","備考"
  ].join(",");
  csvData += newHeader + "\r\n";

  for (var i = 1; i < values.length; i++) { // 1行目はヘッダーなのでスキップ
    var row = values[i];
    if (row[7] !== '') { // 「数量」=列H（インデックス7）が空でない場合のみ
      // 発注日をyy/MM/dd形式に変換
      var orderDate = row[0];
      if (orderDate instanceof Date) {
        orderDate = Utilities.formatDate(orderDate, Session.getScriptTimeZone(), "yy/MM/dd");
      }

      var csvRow = [
        orderDate,    // 発注日 (A)
        row[1],       // ブランド名 (B)
        row[2],       // 商品名 / カラー (C)
        row[3],       // 品番 (D)
        row[4],       // JANコード (E)
        row[5],       // 定価 (F)
        row[6],       // 卸価格 (G)
        row[7],       // 数量 (H)
        row[8],       // 注文金額 (I)
        row[9]        // 備考 (J)
      ].join(",");
      csvData += csvRow + "\r\n";
    }
  }

  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yy.MM.dd");
  var fileName = today + "_アケボノクラウン_パイロット_発注書.csv";

  var csvBlob = Utilities.newBlob("", MimeType.CSV, fileName)
    .setDataFromString(csvData, "MS932");

  var file = DriveApp.createFile(csvBlob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  var downloadUrl = file.getDownloadUrl();
  var htmlLink = '<a href="' + downloadUrl + '" target="_blank">CSVファイルをダウンロード</a>';

  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(htmlLink), 'CSVダウンロードリンク');
}
