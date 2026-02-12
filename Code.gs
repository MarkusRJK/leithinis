let CONFIG = getConfig();
let ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

// this function enables testing with test spreadsheets
function getConfig() {
    return {
        // must not be a xls but native google sheet!!!
        // get the id from the hash between .../d/<file id>/...
        SPREADSHEET_ID: '138tAk5pET_AR0ExR774Ko0YPi_-jfFgrEg8NLqBQy0Q',

        // Classlist's sheet and column assignment:
        classlistName:  'Classlist',
        classnameColumn: 0,
        timeColumn:      1,
        teacherColumn:   2,

        // Paymentlinks sheet and column assignment:
        paymentLinks: 'Paymentlinks',
        amountColumn:   0,
        sumupColumn:    1,
        paypalColumn:   2,
        revoluteColumn: 3,

        // Memberships' sheet and column assignment:
        memberslistName: 'Memberships',
        familyIdColumn:     'N',
        emailColumn:          2,
        eircodeColumn:        3,
        addressColumn:        4,
        phoneColumn:          5, // this column needs to be updated so it does not convert to a numerical value
        totalFeeColumn:       6,
        feePaidColumn:        7,
        payMethodColumn:      8,
        juniorClassesColumn: 11,
        adultClassesColumn:  12,

        // attachments to email template:
        ATTACHMENT_ID_1: '1o86K_58MtdbTQ71l5H90WL8ly2Q3FsDE',
        ATTACHMENT_ID_2: '1mRIuXYQoZZUmia5eeL7BFyxZRAmcWJSl'
    };
}

function doGet() {
    // Use .evaluate() to process the <?!= include(...) ?> tags    
    return HtmlService.createTemplateFromFile('Index')
        .evaluate()
        .setTitle('Class Registration')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// used with createTemplateFromFile to include style and javascript
// directives from separate files:
function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function sendConfirmationEmail(parentData, classList) {
  // 1. Prepare the HTML template
  var template = HtmlService.createTemplateFromFile('Confirmation_Mail');
  template.parentData = parentData;
  template.classList = classList;
  
  var emailBody = template.evaluate().getContent();

  // 2. Fetch attachments from Google Drive
  var file1 = DriveApp.getFileById(CONFIG.ATTACHMENT_ID_1).getBlob();
  var file2 = DriveApp.getFileById(CONFIG.ATTACHMENT_ID_2).getBlob();

  // 3. Send the Email
  MailApp.sendEmail({
    to: parentData.email,
    subject: "Registration Confirmation - " + parentData.lastName + " Family",
    htmlBody: emailBody,
    attachments: [file1, file2]
  });
}

// read the classlist from the spreadsheet's sheet Classlist
function getClassList() {
    var sheet = ss.getSheetByName(CONFIG.classlistName);
    const data = sheet.getRange("A2:C" + sheet.getLastRow()).getValues();

    // Convert rows to objects
    const classList = data.map(row => {
        return {
            name:    row[CONFIG.classnameColumn],
            time:    row[CONFIG.timeColumn],
            teacher: row[CONFIG.teacherColumn] 
        };
    });
    return classList;
}

// read the list of payment links from spreadsheets sheet Paymentlinks
function getPaymentLinks() {
    // FIXME: add half pay links
    var sheet = ss.getSheetByName(CONFIG.paymentLinks);
    const data = sheet.getRange("A2:D" + sheet.getLastRow()).getValues();

    // Convert rows to objects
    const paymentLinks = data.map(row => {
        return {
            amount:   row[CONFIG.amountColumn],
            sumup:    row[CONFIG.sumupColumn],
            paypal:   row[CONFIG.paypalColumn],
            revolute: row[CONFIG.revoluteColumn] 
        };
    });
    return paymentLinks;
}

function getMemberships() {
    var sheet = ss.getSheetByName(CONFIG.memberslistName);
    const startColumn = 'A';
    const endColumn = CONFIG.familyIdColumn;
    const startRow = '2';
    const range = startColumn + startRow + ':' + endColumn;
    const data = sheet.getRange(range + sheet.getLastRow()).getValues();
    const familyIdColumnNo = endColumn.charCodeAt(0) - startColumn.charCodeAt(0);

    // Convert rows to objects
    const memberships = data.map(row => {
        return (row[familyIdColumnNo]);
    });
    return memberships;
}

function findAndReplaceParentData(parentData) {
  var sheet = ss.getSheetByName("Memberships");
  const url = ss.getUrl();

  // first row is read too, but should have no impact because find should
  // not return it
  const data = sheet.getDataRange().getValues();
  const startColumn = 'A';
  const familyIdColumnNo = CONFIG.familyIdColumn.charCodeAt(0) - startColumn.charCodeAt(0)
  // Find the row index where the email matches (Column B is index 1)
  const rowIndex = data.findIndex(row => String(row[familyIdColumnNo]) === String(parentData.familyId));
  
  if (rowIndex !== -1) {
    const sheetRowNumber = rowIndex + 1; // Array is 0-indexed, Sheets are 1-indexed
    // getRange(row, column, numRows, numColumns) - read one row with index sheetRowNumber
    // return 2D array but with one row only:
    var row = sheet.getRange(sheetRowNumber, 1, 1, familyIdColumnNo+1);
    var rowValues2D = row.getValues();
    var fees = sheet.getRange(sheetRowNumber, CONFIG.totalFeeColumn+1, 1, 2);
    var feesFormulas2D = fees.getFormulasR1C1();
    var counts = sheet.getRange(sheetRowNumber, CONFIG.juniorClassesColumn+1, 1, 2);
    var countsFormulas2D = counts.getFormulasR1C1();

    // new email? OK accept
    rowValues2D[0][CONFIG.emailColumn] = parentData.email;
    // new address - or only wrongly written - accept if Eircode changed
    if (rowValues2D[0][CONFIG.eircodeColumn] != parentData.eircode) {
        // update new address
        rowValues2D[0][CONFIG.eircodeColumn] = parentData.eircode;
        rowValues2D[0][CONFIG.addressColumn] = parentData.address;
    } // else ignore address update: Leithinis may have corrected/reformatted the address - so leave it

    // append phone number if not yet contained in phoneColumn
    if ( ! rowValues2D[0][CONFIG.phoneColumn].includes(parentData.mobile)) {
        rowValues2D[0][CONFIG.phoneColumn] += "," + formatPhoneNo(parentData.mobile);
    }
    // append payment method with each update: one can trace each amount and its payment method
    rowValues2D[0][CONFIG.payMethodColumn]     += "," + parentData.payMethod;
    row.setValues(rowValues2D);

    // add fees and no of classes not by integer-+ but
    // string concat resulting in field values =20+130 
    // this way two registrations/payments can be traced better
    // how they add up
    // rewrite the cells with formulas
    feesFormulas2D[0][0]    += "+" + parentData.totalFee;
    feesFormulas2D[0][1]    += "+" + parentData.feePaid;
    countsFormulas2D[0][0]  += "+" + parentData.juniorClasses;
    countsFormulas2D[0][1]  += "+" + parentData.adultClasses;
    
    fees.setFormulasR1C1(feesFormulas2D);
    counts.setFormulasR1C1(countsFormulas2D);
    
    return parentData.familyId + " row updated!";
  }
  return parentData.familyId + " not found.";
}

function formatPhoneNo(phone) {
    return (phone.slice(0,2) === "08" ? 'M:' : 'L:') + phone;
}

function processData(parentData, classList) {
    var classRegistrations = ss.getSheetByName("Class Registration");
    var memberShips = ss.getSheetByName("Memberships");

    if (classList && classList.length != 0) {
        classList.forEach(function(thisClass, index, roChildren) {
            classRegistrations.appendRow([
                thisClass.firstName + " " + thisClass.lastName,
                thisClass.firstName,
                thisClass.lastName,        
                thisClass.className,
                thisClass.classTime,
                thisClass.teacher,
                thisClass.dateOfBirth,
                // does not make sense to save isChild - make sure DOB exists when isChild
                //thisClass.isChild ? "Yes" : "No",
                thisClass.primContactFirstName,
                thisClass.primContactLastName,
                formatPhoneNo(thisClass.primContactPhone),
                "no", // message sent
                "no", // confirmed
                thisClass.medication,
                thisClass.allowMedAssist,
                thisClass.allowSocialMedia,
                thisClass.isOtherBranchMember,
                new Date(),
                parentData.familyId]);
        });
    }

    if (parentData.membership === 0) {
        // indicates that this family already paid the membership
        // ==> membership sheet contains a line for this family that should be updated
        findAndReplaceParentData(parentData);
    } else {
        memberShips.appendRow([
            parentData.firstName,
            parentData.lastName,
            parentData.email,
            parentData.eircode,
            parentData.address,
            formatPhoneNo(parentData.mobile),
            "=" + parentData.totalFee,
            "=" + parentData.feePaid,
            parentData.payMethod,
            new Date(),
            parentData.membership,
            "=" + parentData.juniorClasses,
            "=" + parentData.adultClasses,
            parentData.familyId
        ]);
    }

    try {
        sendConfirmationEmail(parentData, classList);
    } catch (e) {
        console.log("Email failed to send: " + e.toString());
        // We don't return an error here so the user still sees their registration was successful
    }

    return "Successfully registered " + classList.length + " classes for the " + parentData.lastName + " family.";
}
