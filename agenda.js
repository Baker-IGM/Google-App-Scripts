async function sendAgendaEmail() {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const dataSheet = ss.getSheetByName('Data');

    let toList = dataSheet.getRange(1, 2, 1, dataSheet.getLastColumn()).getValues();
    toList = RemoveEmptyEmails(toList);

    let ccList = dataSheet.getRange(2, 2, 1, dataSheet.getLastColumn()).getValues();
    ccList = RemoveEmptyEmails(ccList);

    let bccList = dataSheet.getRange(3, 2, 1, dataSheet.getLastColumn()).getValues();
    bccList = RemoveEmptyEmails(bccList);

    const emailName = dataSheet.getRange(8, 2).getValue();

    const subject = dataSheet.getRange(4, 2).getValue();

    let body = dataSheet.getRange(5, 2).getValue();
    // HTMLBody will overide Body if possible

    const agendaLink = dataSheet.getRange(6, 2).getValue();
    body = body.replaceAll('AGENDA', agendaLink);

    const zoomLink = dataSheet.getRange(6, 2).getValue();
    body = body.replaceAll('ZOOM', zoomLink);

    let options = { name: emailName, noReply: true, cc: ccList, bcc: bccList, htmlBody: body };

    MailApp.sendEmail(toList, subject, body, options)
}

function RemoveEmptyEmails(emailList) {
    let newList = "";

    for (let i = 0; i < emailList.length; ++i) {
        if (emailList[0][i] !== "") {
            if (newList === "") {
                newList = emailList[0][i];
            }
            else {
                newList = newList.concat(newList, ", ", emailList[0][i]);
            }
        }
    }

    return newList;
}