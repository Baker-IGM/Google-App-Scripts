const k_STEPS_SHEET = 'Steps';
const k_VARS_SHEET = 'Script Vars';


//#region Helper Functions
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu('IMS Tools');
  menu.addItem('Authorize Script', 'authorizeScript');
  menu.addToUi();
}

function authorizeScript() {
  updateProgress(1);

  return;
}

function updateProgress(index, value = true) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const dataSheet = ss.getSheetByName(k_STEPS_SHEET);

    const checkBoxRange = dataSheet.getRange(index, 5);

    checkBoxRange.setValue(true);
}

function getFolderLocation() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const sheetId = ss.getId();

  const folders = DriveApp.getFileById(sheetId).getParents();

  const rootFolderId = folders.next().getId();

  var variablesSheet = ss.getSheetByName(k_VARS_SHEET);

  variablesSheet.getRange(2, 2).setValue(rootFolderId);

  updateProgress(2);
}

function getIdFromUrl(url) { return url.match(/[-\w]{25,}/); }
//#endregion

function getLastStepStatus(lastStepIndex) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets();

    const stepsSheet = ss.getSheetByName(k_STEPS_SHEET);

    const rowIndex = (lastStepIndex + 1) * 2;

    const stepsDataRange = stepsSheet.getRange(rowIndex, 5);

    const status = stepsDataRange.getValue();

    //Logger.log(status);
    return status;
}
