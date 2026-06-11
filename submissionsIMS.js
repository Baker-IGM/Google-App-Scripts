const k_TOOLS_SHEET = 'Automation Steps';
const k_VARS_SHEET = 'Script Vars';
const k_GEN_SHEET = 'Submission Data';
const k_EXHIBIT = 'Exhibit';
const k_PRESENTATION = 'Presentation';
const k_EMAIL = 'Emailer';


//#region Helper Fuctions

function onOpen() {
    const ui = SpreadsheetApp.getUi();
    const menu = ui.createMenu('IMS Tools');
    menu.addItem('Authorize Script', 'authorizeScript');
    menu.addItem('Send Emails', 'sendEmails');
    menu.addToUi();
}

function authorizeScript() {
    updateProgress(1);

    return;
}

function updateProgress(index) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const dataSheet = ss.getSheetByName(k_TOOLS_SHEET);

    const checkBoxRange = dataSheet.getRange(index * 2, 4);

    checkBoxRange.setValue(true);
}

function getFolderLocation() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sheetId = ss.getId();

    const folders = DriveApp.getFileById(sheetId).getParents();

    const rootFolderId = folders.next().getId();

    //Logger.log(rootFolderId);

    var variablesSheet = ss.getSheetByName(k_VARS_SHEET);

    variablesSheet.getRange(2, 2).setValue(rootFolderId);

    updateProgress(2);
}

function getIdFromUrl(url) { return url.match(/[-\w]{25,}/); }
//#endregion

// #region Submission Process Functions

function generateSubmissionRows() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    //
    //  Get all the tiles from the data sheet
    //
    const dataSheet = ss.getSheets()[0];
    const submissionCount = dataSheet.getLastRow() - 1;

    const submissions = dataSheet.getRange(2, 25, submissionCount, 2).getValues();

    for (let i = 0; i < submissionCount; ++i) {
        if (submissions[i][0].includes("Exhibit")) {
            submissions[i][0] = k_EXHIBIT;
        }
        else {
            submissions[i][0] = k_PRESENTATION;
        }
    }
    //console.log(submissionTitles);

    //
    //  Add any new submissions
    //
    const genSheet = ss.getSheetByName(k_GEN_SHEET);
    const startGenCount = genSheet.getLastRow() - 1;

    //  Assumes data sheet has all submission data
    if (submissionCount > startGenCount) {
        genSheet.getRange(2, 1, submissionCount, 2).setValues(submissions);
    }

    updateProgress(3);
}

function generateSubmissionsFolder() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const variablesSheet = ss.getSheetByName(k_VARS_SHEET);
    const rootFolderID = variablesSheet.getRange(2, 2).getValue();
    const destFolderID = variablesSheet.getRange(5, 2).getValue();

    if (!destFolderID) {
        const rootFolder = DriveApp.getFolderById(rootFolderID);

        const destFolder = rootFolder.createFolder("Submissions");

        variablesSheet.getRange(5, 2).setValue(destFolder.getId());
    }

    updateProgress(4);
}

function generateSubmissionDocs() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const variablesSheet = ss.getSheetByName(k_VARS_SHEET);
    const destFolderID = variablesSheet.getRange(5, 2).getValue();
    if (!destFolderID) {
        console.error("Submissions Folder Not Created");
    }
    const destFolder = DriveApp.getFolderById(destFolderID);

    const presDocTempURL = variablesSheet.getRange(3, 2).getValue();
    const presDocTemplateID = getIdFromUrl(presDocTempURL);
    const presDocTemplateFile = DriveApp.getFileById(presDocTemplateID);

    const exDocTempURL = variablesSheet.getRange(4, 2).getValue();
    const exDocTemplateID = getIdFromUrl(exDocTempURL);
    const exDocTemplateFile = DriveApp.getFileById(exDocTemplateID);

    const genSheet = ss.getSheetByName(k_GEN_SHEET);
    const submissionCount = genSheet.getLastRow() - 1;
    const submissions = genSheet.getRange(2, 1, submissionCount, 3).getValues();
    let subName;
    let subType;
    let docURL;

    const dataSheet = ss.getSheets()[0];
    const submissionDataCount = dataSheet.getLastRow() - 1;
    const submissionsData = dataSheet.getRange(2, 19, submissionDataCount, 21).getValues();

    for (let i = 0; i < submissionCount; ++i) {
        subName = submissions[i][1];
        subType = submissions[i][0];

        if (!submissions[i][2]) {
            let copy;

            //
            //  Create a copy of the correct type of doc
            //
            if (subType === k_PRESENTATION) {
                copy = presDocTemplateFile.makeCopy(subName, destFolder);
            }
            else {
                copy = exDocTemplateFile.makeCopy(subName, destFolder);
            }

            //Once we have the copy, we then open it using the DocumentApp
            const doc = DocumentApp.openById(copy.getId());
            const body = doc.getBody();

            //
            //  Add in data
            //
            //  Same Data
            //
            //  Title
            body.replaceText('{{TITLE}}', subName);
            //  PE_Name
            body.replaceText('{{PE_NAME}}', submissionsData[i][0]);
            //  PE_Email
            body.replaceText('{{PE_EMAIL}}', submissionsData[i][1]);
            //  PE_title
            body.replaceText('{{PE_TITLE}}', submissionsData[i][2]);
            //  PE_Dept
            body.replaceText('{{PE_DEPT}}', submissionsData[i][3]);
            //  PE_Rit
            body.replaceText('{{PE_RIT}}', submissionsData[i][4]);
            //  Sec_Exhib
            body.replaceText('{{SEC_EXHIB}}', submissionsData[i][5]);       //  List
            //  Session_type
            body.replaceText('{{SESSION_TYPE}}', submissionsData[i][6]);
            //  Session_Website
            const webLink = submissionsData[i][9];

            if (webLink.toString().length > 1) {
                const text = body.findText('{{SESSION_WEBSITE}}');
                const textStartIndex = text.getStartOffset();
                const textEndIndex = text.getEndOffsetInclusive();
                text.getElement().asText().setLinkUrl(textStartIndex, textEndIndex, webLink);
            }



            body.replaceText('{{SESSION_WEBSITE}}', webLink) //  Link
            //  Session_image
            const imageLink = submissionsData[i][14];

            if (imageLink.toString().length > 1) {
                const text = body.findText('{{SESSION_IMAGE}}');
                const textStartIndex = text.getStartOffset();
                const textEndIndex = text.getEndOffsetInclusive();
                text.getElement().asText().setLinkUrl(textStartIndex, textEndIndex, imageLink);
            }


            body.replaceText('{{SESSION_IMAGE}}', imageLink);   //  Link
            //  Session_desc
            body.replaceText('{{SESSION_DESC}}', submissionsData[i][8]);
            //  RIT_affil
            body.replaceText('{{RIT_AFFIL}}', submissionsData[i][15]);
            //  Add_Info
            body.replaceText('{{ADD_INFO}}', submissionsData[i][20]);



            if (subType === k_PRESENTATION) {
                //
                //  Pres Only
                //
                //  Targ_aud
                body.replaceText('{{TARG_AUD}}', submissionsData[i][16]);
                //  Session_outline
                body.replaceText('{{SESSION_OUTLINE}}', submissionsData[i][17]);
            }
            else {
                //
                //  Exhibit Only
                //
                //  Proj_status
                body.replaceText('{{PROJ_STATUS}}', submissionsData[i][18]);
                //  Proj_setup
                body.replaceText('{{PROJ_SETUP}}', submissionsData[i][19]);
            }

            doc.saveAndClose();

            docURL = doc.getUrl();

            genSheet.getRange(i + 2, 3).setValue(docURL);
        }
    }

    updateProgress(5);
}

function generateSubmissionForm() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const variablesSheet = ss.getSheetByName(k_VARS_SHEET);

    const destFolderID = variablesSheet.getRange(2, 2).getValue();
    if (!destFolderID) {
        console.error("Submissions Folder Not Created");
    }
    const destFolder = DriveApp.getFolderById(destFolderID);

    const formTempURL = variablesSheet.getRange(6, 2).getValue();
    const formTemplateID = getIdFromUrl(formTempURL);
    const formTemplateFile = DriveApp.getFileById(formTemplateID);
    const genFormID = variablesSheet.getRange(7, 2).getValue();

    // Check if there was already a Form generated
    if (genFormID) {
        return;
    }

    const genSheet = ss.getSheetByName(k_GEN_SHEET);
    const submissionCount = genSheet.getLastRow() - 1;
    const submissions = genSheet.getRange(2, 1, submissionCount, 3).getValues();

    //
    //  Make a new copy of the form
    // 
    const formFile = formTemplateFile.makeCopy('IMS Submission Survey', destFolder);
    const form = FormApp.openById(formFile.getId());

    form.setTitle('IMS Submission Form');

    EditFormData(form, submissions);

    //
    //  Send responses to this sheet
    //
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

    //
    //  Publish Form
    //
    form.setPublished(true);

    variablesSheet.getRange(7, 2).setValue(form.getId());

    updateProgress(6);
}

function EditFormData(form, submissions) {
    //
    //  Get All Items of the Form
    //
    let formItems = form.getItems();

    // Gets the type for each item and logs them to the console.
    //const types = formItems.map((item) => item.getType().name());
    //console.log(types);

    const subTitleTemp = formItems[0].asSectionHeaderItem();
    const subQ1 = formItems[1].asScaleItem();
    const subQ2 = formItems[2].asParagraphTextItem();
    const subQ3 = formItems[3].asParagraphTextItem();

    const presSectionItem = form.addPageBreakItem();
    presSectionItem.setTitle('Presentations');
    const exSectionItem = form.addPageBreakItem();
    exSectionItem.setTitle('Exhibits');

    for (let i = 0; i < submissions.length; ++i) {
        const subName = submissions[i][1];
        const subDocID = submissions[i][2];
        const subType = submissions[i][0];

        let index;
        if (subType == k_PRESENTATION) {
            index = presSectionItem.getIndex();
        }
        else {
            index = exSectionItem.getIndex();
        }

        const newTitleItem = subTitleTemp.duplicate();
        newTitleItem.setTitle(subName);
        newTitleItem.setHelpText(subDocID);

        const newQ1 = subQ1.duplicate();

        const newQ2 = subQ2.duplicate();

        const newQ3 = subQ3.duplicate();

        form.moveItem(newQ3.getIndex(), index + 1);
        form.moveItem(newQ2.getIndex(), index + 1);
        form.moveItem(newQ1.getIndex(), index + 1);
        form.moveItem(newTitleItem.getIndex(), index + 1);
    }

    //
    //  Delete Original Template Items
    //
    form.deleteItem(0);
    form.deleteItem(0);
    form.deleteItem(0);
    form.deleteItem(0);
}
//#endregion


//#region Email Functions

async function sendEmails() {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const emailSheet = ss.getSheetByName(k_EMAIL);
    const ccList = emailSheet.getRange(1, 2).getValue();
    const bccList = emailSheet.getRange(2, 2).getValue();
    const emailName = emailSheet.getRange(5, 2).getValue();
    const subject = emailSheet.getRange(3, 2).getValue();
    const formLink = emailSheet.getRange(7, 2).getValue();
    const body = emailSheet.getRange(4, 2).getValue();
    // HTMLBody will overide Body if possible


    const genSheet = ss.getSheetByName(k_GEN_SHEET);
    const genData = genSheet.getRange(2, 2, genSheet.getLastRow() - 1, 5).getValues();

    for (const i = 0; i < genData.length; ++i) {
        //
        //  Only send email for approved submissions
        //
        if (genData[i][3]) {
            let currentEmailBody = body;

            const toEmail = genData[i][4];

            const subType = genData[i][0];
            currentEmailBody = currentEmailBody.replaceAll("TYPE", subType);

            const subName = genData[i][1];
            currentEmailBody = currentEmailBody.replaceAll('TITTLE', subName);

            currentEmailBody = currentEmailBody.replaceAll('FORM', formLink);

            //
            //  Send Email
            //
            const options = { name: emailName, noReply: true, cc: ccList, bcc: bccList, htmlBody: currentEmailBody };

            MailApp.sendEmail(toEmail, subject, currentEmailBody, options);
        }
    }
}
//#endregion
