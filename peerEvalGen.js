

async function generateOneMoreEval() {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const evalSheet = ss.getSheetByName('Generated Eval IDs');

    const nextIndex = evalSheet.getLastRow() - 1;

    await generateEvalFolder(nextIndex);

    await generateGroupFolders();

    await generatePeerEvalForms();

    await sendClassDataToResultSheets();

    await generateFormsLinkDoc();
}

//  Has logic to check if eval has already been setup
async function generatePeerEvalForms() {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const studentSheet = ss.getSheetByName('Students');
    const studentCount = studentSheet.getLastRow() - 1;
    let studentData = studentSheet.getRange(2, 2, studentCount, 3).getValues();
    let studentNames = {};

    const teamSheet = ss.getSheetByName('Teams');
    let teamCount = teamSheet.getLastRow() - 1;
    const teamData = teamSheet.getRange(2, 1, teamCount, 2).getValues();

    const evalSheet = ss.getSheetByName('Generated Eval IDs');
    const evalCount = evalSheet.getLastRow() - 1;
    const evalResponseIds = evalSheet.getRange(2, 3, evalCount).getValues();

    const groupSheet = ss.getSheetByName('Group Folder IDs');
    const groupFolderIds = groupSheet.getRange(2, 2, teamCount, evalCount).getValues();

    const formSheet = ss.getSheetByName('Team Forms');

    const variablesSheet = ss.getSheetByName('Script Variables');
    const formTemplateID = variablesSheet.getRange(1, 2).getValue();

    //
    //  Build Team Memeber List
    //
    for (let m = 0; m < studentCount; ++m) {
        const studentName = studentData[m][0] + " " + studentData[m][1];

        const teamName = studentData[m][2];

        if (Object.hasOwn(studentNames, teamName)) {
            studentNames[teamName].push(studentName);
        }
        else {
            studentNames[teamName] = [studentName];
        }
    }

    //evalCount = 1;
    //teamCount = 2;
    for (let i = 0; i < evalCount; ++i) {
        //  Check if the link is already set
        const formResultsSheet = SpreadsheetApp.openById(evalResponseIds[i][0]);

        for (let t = 0; t < teamCount; ++t) {
            //  Check if the link is already set
            if (formSheet.getRange(t + 2, i + 2).getValue()) {
                //Logger.log("skip");
                continue;
            }

            const teamName = teamData[t][0];
            const memberNames = studentNames[teamName];

            //Logger.log(teamName);
            //Logger.log(memberNames);
            //continue;

            //Names the form according to the response sheet name (e.g. "{TeamName}: Milestone 2 Peer Evals")
            const groupFolder = DriveApp.getFolderById(groupFolderIds[t][i]);
            const formFile = DriveApp.getFileById(formTemplateID).makeCopy(teamName + ' Evals', groupFolder);
            const form = FormApp.openById(formFile.getId());

            form.setTitle(teamName + " - Peer Evals");

            //
            //  EDIT BELOW
            //
            EditFormData(form, memberNames);
            //
            //  STOP EDITING
            //

            form.setDestination(FormApp.DestinationType.SPREADSHEET, evalResponseIds[i][0]);

            //
            //  Publish Form
            //
            form.setPublished(true);

            SpreadsheetApp.flush();
            const resultsSheets = formResultsSheet.getSheets();

            for (let r = 0; r < resultsSheets.length; r++) {
                if (resultsSheets[r].getFormUrl() == null) {
                    continue;
                }
                if (FormApp.openByUrl(resultsSheets[r].getFormUrl()).getId() == form.getId()) {
                    resultsSheets[r].setName(teamName);
                }
            }

            //Write that value back to the 'Document Link' column in the spreadsheet. 
            formSheet.getRange(t + 2, i + 2).setValue(form.shortenFormUrl(form.getPublishedUrl()));
        }

        const scriptTab = formResultsSheet.getSheetByName('Script Tab');
        scriptTab.activate();
        formResultsSheet.moveActiveSheet(1);
    }

    //updateProgress(22);
}

async function getFolderLocation() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sheetId = ss.getId();

    const folders = DriveApp.getFileById(sheetId).getParents();

    const rootFolderId = folders.next().getId();

    //Logger.log(rootFolderId);

    var variablesSheet = ss.getSheetByName('Script Variables');

    variablesSheet.getRange(3, 2).setValue(rootFolderId);

    //updateProgress(4);
}

async function parseStudentTeamData() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const dataSheet = ss.getSheetByName("myCourses Export");
    const studentCount = dataSheet.getLastRow() - 1;

    const studentData = dataSheet.getRange(2, 1, studentCount + 1, dataSheet.getLastColumn()).getValues();

    const headerData = dataSheet.getRange(1, 1, 1, dataSheet.getLastColumn()).getValues();
    const userNameIndex = headerData[0].indexOf('Username');
    const firstNameIndex = headerData[0].indexOf('First Name');
    const lastNameIndex = headerData[0].indexOf('Last Name');
    const teamIndex = headerData[0].indexOf('Teams');

    let classData = [];
    let teamData = {};

    for (let i = 0; i < studentCount; ++i) {
        //  Remove end row characters
        //const studentData = studentsData[i][0].replace("#", "").split(",");

        //
        //  Username,  First Name,  Last Name,   Team
        classData.push([studentData[i][userNameIndex], studentData[i][firstNameIndex], studentData[i][lastNameIndex], studentData[i][teamIndex]]);

        const studentName = studentData[i][firstNameIndex] + " " + studentData[i][lastNameIndex];

        const teamName = studentData[i][teamIndex];

        if (Object.hasOwn(teamData, teamName)) {
            teamData[teamName].push(studentName);
        }
        else {
            teamData[teamName] = [studentName];
        }
    }

    const studentSheet = ss.getSheetByName("Students");
    const studentDataRange = studentSheet.getRange(2, 1, studentCount, 4);

    studentDataRange.setValues(classData);


    const teamSheet = ss.getSheetByName('Teams');

    let teamDataArray = [];

    const teamNames = Object.keys(teamData);
    for (let i = 0; i < teamNames.length; ++i) {
        //  Save Team Name
        teamDataArray = [[teamNames[i]]];

        const teamSize = teamData[teamNames[i]].length;

        //  Save Team Size
        teamDataArray[0].push(teamSize);

        //Logger.log(teamDataArray);

        teamSheet.getRange(i + 2, 1, 1, 2).setValues(teamDataArray);
    }

    //updateProgress(16);
}

function EditFormData(form, memberNames) {
    //
    //  Get All Items of the Form
    //
    let formItems = form.getItems();

    //  I5
    formItems[5].asCheckboxGridItem().setColumns(memberNames);

    //  I7, 8, 9
    formItems[7].asGridItem().setRows(memberNames);
    formItems[8].asGridItem().setRows(memberNames);
    formItems[9].asGridItem().setRows(memberNames);

    //
    //  Peer Feedback
    //  I 11, 12
    //
    for (let p = 0; p < memberNames.length; ++p) {
        //  Explain {MemberName}'s key contributions this past milestone to the game and/or the team.
        formItems[11].asParagraphTextItem().duplicate().setTitle('Explain ' + memberNames[p] + '\'s key contributions this past milestone to the game and/or the team.');

        //  Provide written feedback for {MemberName}'s on how the team can help support them in their current role or in making improvements to their contributions.
        formItems[12].asParagraphTextItem().duplicate().setTitle('Provide written feedback for ' + memberNames[p] + ' on how the team can help support them in their current role or in making improvements to their contributions.');
    }
    //
    //  Delete Original Template Items
    //
    form.deleteItem(11);
    form.deleteItem(11);
}


//#region Generate Eval Folders
async function generateEvalsFolders() {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const dataSheet = ss.getSheetByName('Instructions');
    const evalNameTemp = dataSheet.getRange(6, 3).getValue();
    const evalCount = dataSheet.getRange(8, 3).getValue();

    for (let evalIndex = 0; evalIndex < evalCount; ++evalIndex) {
        generateEvalFolder(evalIndex, evalNameTemp);
    }

    //updateProgress(10);
}

async function generateEvalFolder(evalIndex, evalNameTemp) {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    const evalSheet = ss.getSheetByName('Generated Eval IDs');

    const variablesSheet = ss.getSheetByName('Script Variables');
    const rootFolderID = variablesSheet.getRange(3, 2).getValue();
    const destFolder = DriveApp.getFolderById(rootFolderID);
    const responseSheetID = variablesSheet.getRange(2, 2).getValue();
    let evalFolderID = "";

    const groupSheet = ss.getSheetByName('Group Folder IDs');
    const formSheet = ss.getSheetByName('Team Forms');

    const evalName = evalNameTemp + (evalIndex + 1);
    //Logger.log(evalName);

    //
    //  Name Eval
    //
    if (!evalSheet.getRange(evalIndex + 2, 1).getValue()) {
        evalSheet.getRange(evalIndex + 2, 1).setValue(evalName);
    }

    //continue;
    //
    //  Generate New Eval Folder
    //
    if (!evalSheet.getRange(evalIndex + 2, 2).getValue()) {
        //Create a folder for each Eval, named according to the parent folder.
        const newFolder = destFolder.createFolder(evalName);

        evalFolderID = newFolder.getId();

        evalSheet.getRange(evalIndex + 2, 2).setValue(evalFolderID);
    }
    else {
        evalFolderID = evalSheet.getRange(evalIndex + 2, 2).getValue();
    }

    //continue;
    //
    //  Generate Copy of Response Sheet
    //
    if (!evalSheet.getRange(evalIndex + 2, 3).getValue()) {
        //Generate the response sheet and name it according to the appropriate Script Variables field
        const templateResponseSheet = DriveApp.getFileById(responseSheetID);
        const evalFolder = DriveApp.getFolderById(evalFolderID);
        let responseSheet = templateResponseSheet.makeCopy(evalName + "_Results", evalFolder);

        //Overwrite the Script Variables Parent Folder ID field with the current parent/root folder ID
        //Possibly redundant, but this is just in case the value was empty or invalid (i.e. it's now just the ss parent folder)
        const evalSheetData = [[responseSheet.getId(), false, false]];
        evalSheet.getRange(evalIndex + 2, 3, 1, 3).setValues(evalSheetData);
    }

    //
    //  Add New Column on Gourp Folder Sheet
    //
    if (!groupSheet.getRange(1, evalIndex + 2).getValue()) {
        groupSheet.getRange(1, evalIndex + 2).setValue(evalName + "_ID");
    }

    //
    //  Add New Column on  Team Form Sheet
    //
    if (!formSheet.getRange(1, evalIndex + 2).getValue()) {
        formSheet.getRange(1, evalIndex + 2).setValue(evalName + "_Link");
    }
}
//#endregion


//  Has logic to check if folder has already been made
async function generateGroupFolders() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const evalSheet = ss.getSheetByName('Generated Eval IDs');
    const evalCount = evalSheet.getLastRow() - 1;
    const evalFolderIds = evalSheet.getRange(2, 2, evalCount).getValues();

    const teamSheet = ss.getSheetByName('Teams');
    const teamCount = teamSheet.getLastRow() - 1;
    const teamNames = teamSheet.getRange(2, 1, teamCount).getValues();

    const groupSheet = ss.getSheetByName('Group Folder IDs');

    for (let evalIndex = 0; evalIndex < evalFolderIds.length; ++evalIndex) {
        const folderID = evalFolderIds[evalIndex][0];
        //Logger.log(folderID);

        for (let teamIndex = 0; teamIndex < teamCount; ++teamIndex) {
            //  Skip group if already has a folder for this eval folder
            if (!groupSheet.getRange(teamIndex + 2, evalIndex + 2).getValue()) {
                //Create a folder for the team, named according to the parent folder.
                const evalFolder = DriveApp.getFolderById(folderID);
                const newFolder = evalFolder.createFolder(teamNames[teamIndex][0] + ' Evals');

                //Write that value back to the 'Folder ID' column in the Group Folder IDs Sheet.
                groupSheet.getRange(teamIndex + 2, evalIndex + 2).setValue(newFolder.getId());
            }
        }
    }

    //updateProgress(20);
}

async function generateFormsLinkDoc() {
    //Get the Current Spreadsheet (Workbook)
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    //
    //  Need to change this to look up the text in the later sheet
    //
    const dataSheet = ss.getSheetByName('Instructions');
    const evalNameTemp = dataSheet.getRange(6, 3).getValue();

    const evalSheet = ss.getSheetByName('Generated Eval IDs');
    const evalCount = evalSheet.getLastRow() - 1;

    const teamSheet = ss.getSheetByName('Teams');
    let teamCount = teamSheet.getLastRow() - 1;
    const teamNames = teamSheet.getRange(2, 1, teamCount).getValues();

    const formSheet = ss.getSheetByName('Team Forms');
    const formLinks = formSheet.getRange(2, 2, teamCount, evalCount).getValues();

    const variablesSheet = ss.getSheetByName('Script Variables');
    const rootFolderID = variablesSheet.getRange(3, 2).getValue();
    const destFolder = DriveApp.getFolderById(rootFolderID);
    const linkDocID = variablesSheet.getRange(4, 2).getValue();
    const googleDocTemplate = DriveApp.getFileById(linkDocID);

    //Using the row data in a template literal, we make a copy of our template document in our destinationFolder
    const copy = googleDocTemplate.makeCopy(evalNameTemp + 'Team Form Links', destFolder);
    //Once we have the copy, we then open it using the DocumentApp
    const doc = DocumentApp.openById(copy.getId());

    //All of the content lives in the body, so we get that for editing
    const body = doc.getBody();

    let linkData = "";
    for (let i = 0; i < evalCount; ++i) {
        body.appendParagraph(evalNameTemp + (i + 1));
        //linkData = linkData.concat(evalNameTemp + (i + 1), "\r");
        for (let t = 0; t < teamCount; ++t) {
            body.appendListItem(teamNames[t] + " Link").setGlyphType(DocumentApp.GlyphType.BULLET).setLinkUrl(formLinks[t][i]);
            //linkData = linkData.concat(teamNames[t], " - ", formLinks[t][i], "\r");
        }
    }

    //body.replaceText('{{Data}}', linkData);

    doc.saveAndClose();



    //updateProgress(24);
}

//#region Send Class Data to All Result Sheets
async function sendClassDataToResultSheets() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const evalSheet = ss.getSheetByName('Generated Eval IDs');
    const evalCount = evalSheet.getLastRow() - 1;
    const evalSheetIds = evalSheet.getRange(2, 3, evalCount, 3).getValues();

    const teamSheet = ss.getSheetByName('Teams');
    let teamCount = teamSheet.getLastRow() - 1;

    const folderSheet = ss.getSheetByName("Group Folder IDs");

    for (let evalIndex = 0; evalIndex < evalSheetIds.length; ++evalIndex) {
        //
        //  Student Data
        //
        if (evalSheetIds[evalIndex][1] != true) {
            sendStudentDataToResultSheet(evalSheetIds[0][0]);

            evalSheet.getRange(2 + evalIndex, 4).setValue(true);
        }
        else {
            Logger.log('Student Data Already Sent');
        }

        //
        //  Team Data
        //
        if (evalSheetIds[evalIndex][2] != true) {
            sendTeamDataToResultSheet(evalSheetIds[0][0], folderSheet.getRange(2 + evalIndex, 2, teamCount).getValues());

            evalSheet.getRange(2 + evalIndex, 5).setValue(true);
        }
        else {
            Logger.log('Team Data Already Sent');
        }
    }

    //updateProgress(18);
}

async function sendStudentDataToResultSheet(sheetId) {
    //
    //  Get Student Data
    //
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const studentSheet = ss.getSheetByName('Students');
    let studentCount = studentSheet.getLastRow() - 1;
    let studentDataRange = studentSheet.getRange(2, 1, studentCount, 4).getValues();


    //
    //  Send Student Data in Response Sheet
    //
    const rs = SpreadsheetApp.openById(sheetId);

    let resultSheet = rs.getSheetByName("Students");

    let classData = [];

    for (let s = 0; s < studentCount; ++s) {
        classData.push([studentDataRange[s][0], studentDataRange[s][1] + " " + studentDataRange[s][2], studentDataRange[s][3]]);
    }

    resultSheet.getRange(2, 1, studentCount, 3).setValues(classData);
}

async function sendTeamDataToResultSheet(sheetId, folderIds) {
    //
    //  Get Team Data
    //
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const teamSheet = ss.getSheetByName('Teams');
    let teamCount = teamSheet.getLastRow() - 1;
    let teamDataRange = teamSheet.getRange(2, 1, teamCount, 2).getValues();



    //
    //  Send Team Data
    //
    const rs = SpreadsheetApp.openById(sheetId);

    let resultSheet = rs.getSheetByName("Teams");

    let data = [];

    for (let t = 0; t < teamCount; ++t) {
        data.push([teamDataRange[t][0], teamDataRange[t][1], folderIds[t]]);
    }

    resultSheet.getRange(2, 1, teamCount, 3).setValues(data);
}
//#endregion