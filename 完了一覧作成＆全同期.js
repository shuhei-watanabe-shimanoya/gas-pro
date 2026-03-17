function syncAllCompletedRowsAndCreateList_Custom() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = ss.getSheetByName("注残"); // 必要に応じてシート名を変更
  if (!mainSheet) {
    SpreadsheetApp.getUi().alert("「注残」シートが見つかりません。");
    return;
  }

  // ①「注残」シートから「完了」商品だけを抽出（K列=11列目が「完了」）
  const data = mainSheet.getDataRange().getValues();
  const headers = data[0];
  const completedRows = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][10] === "完了") { // K列=インデックス10
      completedRows.push(data[i]);
    }
  }

  // ② 一覧シートを作成
  const today = Utilities.formatDate(new Date(), "Asia/Tokyo", "MMdd");
  const completedSheetName = `${today}_完了商品一覧`;
  let completedSheet = ss.getSheetByName(completedSheetName);
  if (completedSheet) ss.deleteSheet(completedSheet);
  completedSheet = ss.insertSheet(completedSheetName);
  completedSheet.appendRow(headers);
  completedRows.forEach(row => completedSheet.appendRow(row));

  // ③ 全シート同期: A(0), E(4), H(7)で特定、K(10)を「完了」に
  const completedItems = completedRows.map(row => ({
    orderDate: String(row[0]),
    jan: String(row[4]),
    quantity: String(row[7])
  }));

  const sheets = ss.getSheets();
  sheets.forEach(sh => {
    if (sh.getName() === completedSheetName) return;
    const sheetData = sh.getDataRange().getValues();
    for (let i = 1; i < sheetData.length; i++) {
      completedItems.forEach(item => {
        if (
          String(sheetData[i][0]) === item.orderDate &&
          String(sheetData[i][4]) === item.jan &&
          String(sheetData[i][7]) === item.quantity
        ) {
          if (sheetData[i][10] !== "完了") {
            sh.getRange(i + 1, 11).setValue("完了"); // K列=11列目
          }
        }
      });
    }
  });

  SpreadsheetApp.getUi().alert("完了商品の抽出・一覧作成・全シート同期が完了しました。");
}
