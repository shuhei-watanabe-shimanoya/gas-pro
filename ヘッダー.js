
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("カスタムメニュー")
    .addItem("注残を更新", "createPendingOrdersSheet1")
    .addItem("完了一覧作成＆全同期", "syncAllCompletedRowsAndCreateList_Custom")
    .addItem("発注", "createCSVandGenerateHTMLLinkExcludeEmptyVer2")
    .addToUi();
}



 