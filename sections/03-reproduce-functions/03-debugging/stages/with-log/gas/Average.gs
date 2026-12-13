function calcAverage() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('テスト');
  const lastRow = sheet.getLastRow();
  let total = 0;
  let people = 0;
  for (let i = 2; i <= lastRow; i++) {
    const score = sheet.getRange(i, 2).getValue();
    if (score !== '') {
      total = total + score;
    }
    people = people + 1;
    console.log(i, total, people);
  }
  sheet.getRange('D2').setValue(total / people);
}
