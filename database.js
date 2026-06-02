

const sheet_ID="15-8rdTCXK0YJznKc3TF_vqCHOS9tBRzdKdRUbYLHzLs";
function getSheet() {
  return SpreadsheetApp.openById(sheet_ID).getSheetByName("data");
 
}
