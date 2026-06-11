const k_EMAIL = "Copy of Emailer"
const k_JOHNATHAN = "Johnathan"
const k_PEDRO = "Pedro"
const k_DAVID = "David"

function onOpen() {
    const ui = SpreadsheetApp.getUi();
    const menu = ui.createMenu('8Bit Tools');
    menu.addItem('Authorize Script', 'authorizeScript');
    menu.addItem('Johnathan Emal Next', 'sendNextJohnathanEmail');
    menu.addItem('Pedro Emal Next', 'sendNextPedroEmail');
    menu.addItem('David Emal Next', 'sendNexDavidEmail');
    menu.addToUi();
}

function authorizeScript() {
    updateProgress(1);

    return;
}

async function sendNextJohnathanEmail() {
    sendNextEmailFor(k_JOHNATHAN);
}

async function sendNextPedroEmail() {
    sendNextEmailFor(k_PEDRO);
}

async function sendNexDavidEmail() {
    sendNextEmailFor(k_DAVID);
}

function sendNextEmailFor(reviewer) {
    let nextStudent = getNextStudentInfo(reviewer);

    if (nextStudent.email.includes("@")) {
        //Logger.log(nextEmail);

        callNext(nextStudent, reviewer);

        markEmailSent(reviewer, nextStudent);
    }
    else {
        const ui = SpreadsheetApp.getUi();
        ui.alert("No more students in " + reviewer + "'s list");
    }
}

async function callNext(studentInfo, reviewer) {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const emailSheet = ss.getSheetByName(k_EMAIL);
    const emailName = emailSheet.getRange(5, 2).getValue();
    const subject = emailSheet.getRange(3, 2).getValue();

    const body = emailSheet.getRange(4, 2).getValue();
    // HTMLBody will overide Body if possible

    let currentEmailBody = body;

    currentEmailBody = currentEmailBody.replaceAll("REVIEWER", reviewer);

    currentEmailBody = currentEmailBody.replaceAll("NAME", studentInfo.name);

    const options = { name: emailName, noReply: true, htmlBody: currentEmailBody };

    //
    //  Send Email
    //
    MailApp.sendEmail(studentInfo.email, subject, currentEmailBody, options);
}

function getNextStudentInfo(sheetName) {
    const info = { name: "", email: "", rowIndex: 0 };

    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const emailSheet = ss.getSheetByName(sheetName);
    const emails = emailSheet.getRange(2, 2, emailSheet.getLastRow(), 6).getValues();

    for (let i = 0; i < emails.length; ++i) {
        if (!emails[i][3] && emails[i][4] != "" && !emails[i][5]) {
            info.rowIndex = i + 2;
            info.name = emails[i][0];
            info.email = emails[i][4]
            return info;
        }
    }

    return info;
}

function markEmailSent(sheetName, studentInfo) {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const emailSheet = ss.getSheetByName(sheetName);

    emailSheet.getRange(studentInfo.rowIndex, 7).setValue(true);
}






