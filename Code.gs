function onOpen() {
  showSidebar();
}

function showSidebar() {
  var html = HtmlService.createHtmlOutputFromFile("form")
    .setTitle("日報入力")
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function saveData(data) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("シート1");
  var lastRow = sheet.getLastRow();

  var inputDate = Utilities.formatDate(new Date(data.date), "Asia/Tokyo", "yyyy/MM/dd");

  if (lastRow >= 2) {
    var dates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

    for (var i = 0; i < dates.length; i++) {
      var sheetDate = Utilities.formatDate(new Date(dates[i][0]), "Asia/Tokyo", "yyyy/MM/dd");

      if (sheetDate == inputDate) {
        sheet.getRange(i + 2, 1, 1, 6).setValues([[
          inputDate,
          data.start,
          data.end,
          data.place,
          data.work,
          data.next
        ]]);
        showCompleteDialog();
        return;
      }
    }
  }

  sheet.appendRow([
    inputDate,
    data.start,
    data.end,
    data.place,
    data.work,
    data.next
  ]);

  showCompleteDialog();
}

function showCompleteDialog() {
  var html = HtmlService.createHtmlOutput(
    "<h3>日報を登録します。今日もお疲れ様でした!</h3>" +"<h3>ひろまさ</h3>"+
    "<button onclick='google.script.host.close()'>閉じる</button>"
  )
  .setWidth(400)
  .setHeight(150);

  SpreadsheetApp.getUi().showModalDialog(html, "登録完了");
}