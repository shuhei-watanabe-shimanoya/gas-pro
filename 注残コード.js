function createPendingOrdersSheet1() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets();
  const targetSheetName = "注残";

  // 「注残」シートをクリアまたは新規作成
  let targetSheet = spreadsheet.getSheetByName(targetSheetName);
  if (!targetSheet) {
    targetSheet = spreadsheet.insertSheet(targetSheetName);
  } else {
    targetSheet.clear();
  }

  // ヘッダーを設定
  const headers = [
    "発注日", "ブランド名", "商品名 / カラー", "品番", "JANコード",
    "定価", "卸価格", "数量", "注文金額", "備考",
    "入荷完了", "最低ロット", "入荷時期", "注残合計数", "廃盤情報"
  ];
  targetSheet.appendRow(headers);

  // 重複チェック用セット
  const uniqueKeys = new Set();
  const outRows = [];

  // 各シートをチェック
  sheets.forEach(sheet => {
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return;
    const headersRow = values[0];

    // 必須列チェック
    if (!headersRow.includes("発注日") || !headersRow.includes("JANコード") ||
        !headersRow.includes("入荷完了") || !headersRow.includes("数量") || !headersRow.includes("品番")) {
      return;
    }

    // インデックス
    const col = {
      発注日: headersRow.indexOf("発注日"),
      ブランド名: headersRow.indexOf("ブランド名"),
      商品名カラー: headersRow.indexOf("商品名 / カラー"),
      品番: headersRow.indexOf("品番"),
      JANコード: headersRow.indexOf("JANコード"),
      定価: headersRow.indexOf("定価"),
      卸価格: headersRow.indexOf("卸価格"),
      数量: headersRow.indexOf("数量"),
      注文金額: headersRow.indexOf("注文金額"),
      備考: headersRow.indexOf("備考"),
      入荷完了: headersRow.indexOf("入荷完了"),
      最低ロット: headersRow.indexOf("最低ロット"),
      入荷時期: headersRow.indexOf("入荷時期"),
      注残合計数: headersRow.indexOf("注残合計数"),
      廃盤情報: headersRow.indexOf("廃盤情報"),
    };

    // データ抽出
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      let 発注日 = row[col.発注日];
      const JANコード = String(row[col.JANコード]).trim();
      const 数量 = String(row[col.数量]).trim();
      const 品番 = String(row[col.品番]).trim();
      const 入荷完了 = String(row[col.入荷完了]).trim();

      // === 発注日を「YYYY/MM/DD」形式に変換 ===
      if (発注日 instanceof Date) {
        // Date型の場合
        発注日 = Utilities.formatDate(発注日, "Asia/Tokyo", "yyyy/MM/dd");
      } else if (typeof 発注日 === "string" && 発注日.match(/^\w{3} /)) {
        // "Fri Jul 25 2025 ..." の場合もDateへパース
        const d = new Date(発注日);
        if (!isNaN(d)) 発注日 = Utilities.formatDate(d, "Asia/Tokyo", "yyyy/MM/dd");
      }

      // 必須値・条件チェック
      if (発注日 && JANコード && 入荷完了 === "未" && 数量 !== "") {
        const uniqueKey = `${発注日}_${JANコード}_${数量}_${品番}`;
        if (!uniqueKeys.has(uniqueKey)) {
          uniqueKeys.add(uniqueKey);
          outRows.push([
            発注日,
            row[col.ブランド名],
            row[col.商品名カラー],
            品番,
            JANコード,
            row[col.定価],
            row[col.卸価格],
            数量,
            row[col.注文金額],
            row[col.備考],
            入荷完了,
            row[col.最低ロット],
            row[col.入荷時期],
            row[col.注残合計数],
            row[col.廃盤情報]
          ]);
        }
      }
    }
  });

  // まとめて書き込み
  if (outRows.length > 0) {
    targetSheet.getRange(2, 1, outRows.length, headers.length).setValues(outRows);

    // 入荷完了（K列, 11列目）に「未・完了」バリデーション
    const lastRow = targetSheet.getLastRow();
    if (lastRow > 1) {
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(["未", "完了"], true)
        .setAllowInvalid(false)
        .build();
      targetSheet.getRange(2, 11, lastRow - 1, 1).setDataValidation(rule);
    }
  }

  // 条件付き書式：O列が「価格改定必要」なら A:O の行をオレンジ塗り
      const cfRules = targetSheet.getConditionalFormatRules();
      if (targetSheet.getLastRow() > 1) {
        const highlightRange = targetSheet.getRange(2, 1, targetSheet.getLastRow() - 1, 15); // A2:O(lastRow)
        const cfRule = SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=$O2="価格改定必要"')
          .setRanges([highlightRange])
          .setBackground("#FFD966") // オレンジ系
          .build();
        cfRules.push(cfRule);
        targetSheet.setConditionalFormatRules(cfRules);
      }

  SpreadsheetApp.flush();



  const ui = SpreadsheetApp.getUi();
  ui.alert("注残シートに転記完了しました！");


}
