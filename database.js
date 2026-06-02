

const sheet_ID="your sheet_id";
function getSheet() {
  return SpreadsheetApp.openById(sheet_ID).getSheetByName("data");
 
}
