const k_STEPS_SHEET = 'Steps';
const k_VARS_SHEET = 'Script Vars';
const k_STUDENTS_SHEET = 'Students';
const k_TEAMS_SHEET = 'Teams';

function onOpen() {
    const ui = SpreadsheetApp.getUi();
    const menu = ui.createMenu('Peer Eval Tools');
    menu.addItem('Grade Students', 'gradeStudents');
    menu.addItem('Generate Individual Docs', 'generatePeerEvalDocs');
    menu.addItem('Publish Individual Docs', 'shareFeedbackDocs');
    menu.addItem('Get Template IDs', 'getTemplateIDs');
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

function validateScript() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets();

    getTemplateIDs();

    const variablesSheet = ss.getSheetByName(k_VARS_SHEET);

    let status = true;

    try {
        const docTemplateID = variablesSheet.getRange(2, 2).getValue();
        const googleDocTemplate = DriveApp.getFileById(docTemplateID);
    }
    catch (err) {
        status = false;

        const sheetUI = SpreadsheetApp.getUi();

        const error = sheetUI.alert("Error Accessing Templates. Check Script Vars TAB.");

        return;
    }
    finally {
        updateProgress(2, status);
    }
}

function getTemplateIDs() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets();

    const variablesSheet = ss.getSheetByName(k_VARS_SHEET);
    const docTemplateURL = variablesSheet.getRange(3, 2).getValue();
    const templateFile = DocumentApp.openByUrl(docTemplateURL);

    const templateID = templateFile.getId();

    let studentDataRange = variablesSheet.getRange(2, 2);
    studentDataRange.setValue(templateID);
}

function gradeStudents() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets();
    let sheet;

    //
    //  Find all the students that submitted a response
    //
    let students = [];
    for (let s = 0; s < allSheets.length; ++s) {

        if (allSheets[s].getFormUrl() == null) {
            continue;
        }

        sheet = allSheets[s];

        let emails = sheet.getRange(2, 2, 6).getValues();

        for (let i = 0; i < emails.length; ++i) {
            if (emails[i] == "") break;

            const studentID = emails[i].toString().split("@")[0];

            students.push(studentID);
        }
    }
    //students.sort();

    let studentsSheet = ss.getSheetByName(k_STUDENTS_SHEET);
    let studentCount = studentsSheet.getLastRow() - 1;
    const classRoster = studentsSheet.getRange(2, 1, studentCount).getValues();

    //
    //  Search for which students did and did not submit a response
    //
    let grades = [];
    for (let i = 0; i < classRoster.length; ++i) {
        //Logger.log(classRoster[i].toString());

        if (students.includes(classRoster[i].toString())) {
            grades.push([true]);
        } else {
            grades.push([false]);
        }
    }

    //
    //  Update grades on the sheet
    //
    studentsSheet.getRange(2, 5, studentCount).setValues(grades);

    updateProgress(4);
}

function generatePeerEvalDocs() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets();

    //
    //  Have to get new links to docs
    //
    const variablesSheet = ss.getSheetByName(k_VARS_SHEET);
    const docTemplateID = variablesSheet.getRange(2, 2).getValue();
    const googleDocTemplate = DriveApp.getFileById(docTemplateID);

    const teamSheet = ss.getSheetByName(k_TEAMS_SHEET);
    const groupFolderIDs = teamSheet.getRange(2, 3, teamSheet.getLastRow() - 1).getValues();

    const studentsSheet = ss.getSheetByName(k_STUDENTS_SHEET);
    let studentCount = studentsSheet.getLastRow() - 1;
    const studentData = studentsSheet.getRange(2, 2, studentCount, 2).getValues();
    let studentFeedbackData = [];
    let linksData = [];

    let teamName;
    let teamsData = [];
    //
    //  Build info team data
    //
    for (let s = 0; s < studentCount; ++s) {
        teamName = studentData[s][1];
        //Logger.log(teamName);

        const team = teamsData.find(function (e) {
            return e.name === teamName;
        });

        if (team) {
            team.students.push({ name: studentData[s][0], workResponses: [], supportResponses: [] });
        }
        else {
            teamsData.push({ name: teamName, folderID: groupFolderIDs[teamsData.length][0], students: [{ name: studentData[s][0], workResponses: [], supportResponses: [] }] });
        }
    }

    //
    //  Collect team response data
    //
    for (let t = 0; t < teamsData.length; ++t) {
        //Logger.log(teamsData[t][0].toString());
        const teamSheet = ss.getSheetByName(teamsData[t].name);

        const teamSize = teamsData[t].students.length;
        //Logger.log(teamSize);

        //const firstResponseIndex = teamSheet.getLastColumn() - (teamSize * 2) + 1;

        const teamResponses = teamSheet.getRange(1, 4, teamSize + 1, teamSheet.getLastColumn()).getValues();

        //
        //  Calc Ratings
        //
        const ratings = [
            { index: 0, NI: 0, S: 0, EE: 0 },
            { index: 1, NI: 0, S: 0, EE: 0 },
            { index: 2, NI: 0, S: 0, EE: 0 },
            { index: 3, NI: 0, S: 0, EE: 0 },
            { index: 4, NI: 0, S: 0, EE: 0 },
            { index: 5, NI: 0, S: 0, EE: 0 }
        ];
        for (let r = 0; r < teamResponses.length; ++r) {
            for (let i = 0; i < ratings.length; ++i) {
                //Logger.log(teamResponses[r][i]);
                switch (teamResponses[r][i]) {
                    case "Needs Improvement":
                        ratings[i].NI += 1;
                        break;
                    case "Satisfactory":
                        ratings[i].S += 1;
                        break;
                    case "Exceeds Expectations":
                        ratings[i].EE += 1;
                        break;
                }
            }
        }
        teamsData[t].ratings = ratings;

        //
        //  Collect written responses
        //
        for (let s = 0; s < teamSize; ++s) {
            const studentName = teamsData[t].students[s].name;
            //Logger.log(studentName);

            const studentFirstIndex = teamResponses[0].findIndex(function (e) {
                return e.toString().includes(studentName);
            });

            if (studentFirstIndex >= 0) {
                for (let i = 0; i < teamSize; ++i) {
                    teamsData[t].students[s].workResponses.push(teamResponses[i][studentFirstIndex]);
                    teamsData[t].students[s].supportResponses.push(teamResponses[i][studentFirstIndex + 1]);
                }
            }
        }
    }

    //
    //  Create a doc for each memeber of each team
    //
    const length = teamsData.length;
    for (let t = 0; t < length; ++t) {
        const destinationFolder = DriveApp.getFolderById(teamsData[t].folderID);

        const ratingIndexStr = '{{Stat' + (t + 1) + '_';

        for (let s = 0; s < teamsData[t].students.length; ++s) {
            const studentName = teamsData[t].students[s].name;
            // Create and open a document. 
            //Using the row data in a template literal, we make a copy of our template document in our destinationFolder
            const copy = googleDocTemplate.makeCopy(`${studentName} Feedback`, destinationFolder)
            //Once we have the copy, we then open it using the DocumentApp
            const doc = DocumentApp.openById(copy.getId())

            //All of the content lives in the body, so we get that for editing
            const body = doc.getBody();
            body.replaceText('{{Name}}', studentName);

            //
            //  Team Ratings
            //
            for (let r = 0; r < teamsData[t].ratings.length; ++r) {
                const ratingIndexStr = '{{Stat' + (r + 1) + '_';
                body.replaceText(ratingIndexStr + 'NI}}', teamsData[t].ratings[r].NI);

                body.replaceText(ratingIndexStr + 'S}}', teamsData[t].ratings[r].S);

                body.replaceText(ratingIndexStr + 'EE}}', teamsData[t].ratings[r].EE);
            }

            //
            //  Written Feedback
            //
            const workFeedbackString = teamsData[t].students[s].workResponses.join('\n\n');
            const supportFeedbackString = teamsData[t].students[s].supportResponses.join('\n\n');

            body.replaceText('{{WorkFeedback}}', workFeedbackString);
            body.replaceText('{{SupportFeedback}}', supportFeedbackString);

            doc.saveAndClose();

            const docFile = DriveApp.getFileById(doc.getId());
            docFile.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);

            linksData.push({ name: studentName, link: docFile.getUrl() });
        }
    }

    //
    //  Put all the URLs into an Array to be put into a Sheet
    //
    let studentNames = studentsSheet.getRange(2, 2, studentCount).getValues();
    let links = [];
    for (let i = 0; i < studentNames.length; ++i) {
        //Logger.log(classRoster[i].toString());

        const data = linksData.find(function (e) {
            return e.name === studentNames[i][0];
        })

        if (data) {
            links.push([data.link]);
        }
        else {
            links.push(["ERROR"]);
        }
    }

    //
    //  Save URLs to the Students Sheet
    //
    let studentDataRange = studentsSheet.getRange(2, 4, studentCount);
    studentDataRange.clear({ contentsOnly: true });
    studentDataRange.setValues(links);

    updateProgress(6);
}

function shareFeedbackDocs() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const studnetsSheet = ss.getSheetByName(k_STUDENTS_SHEET);
    let studentCount = studnetsSheet.getLastRow() - 1;
    let docURLSRange = studnetsSheet.getRange(2, 1, studentCount, 4).getValues();

    //studentCount = 1;
    for (let i = 0; i < studentCount; i++) {
        const email = docURLSRange[i][0] + "@g.rit.edu";
        //Logger.log(email);

        //
        //  Stop here if testing
        //
        //continue;
        const feedbackDoc = DocumentApp.openByUrl(docURLSRange[i][3]);
        let docAsFile = DriveApp.getFileById(feedbackDoc.getId());
        //feedbackDoc.addViewer("email"); //<--- Can share with this, but it won't send an email notification

        //Will notify them with an email. <--- Commented out to prevent accidentally sending until ready.
        docAsFile.addViewer(email); //Will need to append @g.rit.edu to the username
    }

    updateProgress(8);
}



