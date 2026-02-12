// all Google scripts run in a global space -> no include/import needed

// this function enables testing with test spreadsheets
function getTestConfig() {
    return {
        // must not be a xls but native google sheet!!!
        // get the id from the hash between .../d/<file id>/...
        SPREADSHEET_ID: '189pQIb1UHYKRvPdHwhkXKRls5CA3tlC96_3s7XekkdA',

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

function mockParentData() {
    const mockParent = {
        firstName: "Test",
        lastName: "User",
        email: 'markus.kohler@udo.edu', // must be a real email for the send mail test
        address: 'Test Road, Test Village',
        eircode: 'T12T123',
        mobile: '0812345678',
        totalFee: 150,
        feePaid: 50,
        payMethod: 'Cash',
        membership: 1,
        juniorClasses: 2,
        adultClasses:  1,
        familyId: "TEST-123"
    };
    return mockParent;
}

function mockClasslistData() {
    const mockClassList = [
        { firstName: "Junior1", lastName: "Kid", className: "Fiddle", classTime: "10:00", teacher: "M. O'Connor",
          dateOfBirth: "01/01/2001", primContactFirstName: "Custodian1", primContactLastName: "of Kid", 
          primContactPhone: "0812345678", medication: "Sweets", allowMedAssist: "yes", allowSocialMedia: "yes",
          isOtherBranchMember: "no" },
        { firstName: "Junior2", lastName: "Kid", className: "Tin Whistle", classTime: "11:00", teacher: "S. Smith",
          dateOfBirth: "02/02/2002", primContactFirstName: "Custodian2", primContactLastName: "of Kid", 
          primContactPhone: "0812345678", medication: "Sweets", allowMedAssist: "yes", allowSocialMedia: "yes",
          isOtherBranchMember: "no" }
    ];
    return mockClassList;
}

function testEmailSendingWithEmptyClasslistResultsInEmailWithoutTable() {
    // 1. Create mock parent data
    const mockParent = mockParentData();

    // 2. Create mock class list
    const mockClasses = [];

    console.log("Starting testEmailSendingWithEmptyClasslistResultsInEmailWithoutTable...");
    
    // 3. Call your actual function from Code.gs
    try {
        sendConfirmationEmail(mockParent, mockClasses);
        console.log("Test finished: Check your inbox.");
    } catch (e) {
        console.error("Test failed: " + e.message);
    }
}

function testEmailSending() {
    // 1. Create mock parent data
    const mockParent = mockParentData();

    // 2. Create mock class list
    const mockClasses = mockClasslistData();

    console.log("Starting testEmailSending...");
    
    // 3. Call your actual function from Code.gs
    try {
        sendConfirmationEmail(mockParent, mockClasses);
        console.log("Test finished: Check your inbox.");
    } catch (e) {
        console.error("Test failed: " + e.message);
    }
}

function testGetClassList() {
    CONFIG = getTestConfig();
    ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

    console.log("Starting testGetClassList...");

    try {
        const classList = getClassList();

        // random field assertions:
        var passed = classList[0].name === "4-Sting-Banjo Junior Improver";
        passed = passed && classList[0].time    === "18:30-19:30";
        passed = passed && classList[0].teacher === "Iarlaith";

        passed = passed && classList[5].name    === "Button Accordion Mixed";
        passed = passed && classList[10].time   === "17:30-18:00";
        passed = passed && classList[3].teacher === "Eamonn";

        console.log("Test " + (passed ? "passed" : "failed"));
    } catch (e) {
        console.error("Test failed: " + e.message);
    }
}

function testFindAndReplaceParentDataWithDiffEircodeResultsInFullUpdate() {
    CONFIG = getTestConfig();
    ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const url = ss.getUrl();
    var sheet = ss.getSheetByName("Memberships");
    const parentData = mockParentData();

    console.log("Starting testFindAndReplaceParentData...");

    try {
        const startColumn = 'A';
        const sheetRowNumber = 2; // rows indexing starts with 1!!!
        const familyIdColumnNo = CONFIG.familyIdColumn.charCodeAt(0) - startColumn.charCodeAt(0);
        var row = sheet.getRange(sheetRowNumber, 1, 1, familyIdColumnNo+1);
        var rowValues2Dold = row.getValues();
        var fees = sheet.getRange(sheetRowNumber, CONFIG.totalFeeColumn+1, 1, 2);
        var feesFormulas2Dold = fees.getFormulasR1C1();
        var counts = sheet.getRange(sheetRowNumber, CONFIG.juniorClassesColumn+1, 1, 2);
        var countsFormulas2Dold = counts.getFormulasR1C1();
        
        // make parentData's email different from test spreadsheet (which is markus.kohler@udo.edu for other tests)
        parentData.email = "test@gmail.com"; 

        const result = findAndReplaceParentData(parentData); // changes test spreadsheet!! -> needs to be restored
        var rowValues2Dnew = sheet.getRange(sheetRowNumber, 1, 1, familyIdColumnNo+1).getValues();

        // restore spreadsheet:
        row.setValues(rowValues2Dold);
        fees.setFormulasR1C1(feesFormulas2Dold);
        counts.setFormulasR1C1(countsFormulas2Dold);

        var passed = result === "TEST-123 row updated!";
        passed = passed && rowValues2Dnew[0][CONFIG.emailColumn] === parentData.email;
        passed = passed && rowValues2Dnew[0][CONFIG.eircodeColumn] === parentData.eircode;
        passed = passed && rowValues2Dnew[0][CONFIG.addressColumn] === parentData.address;
        passed = passed && rowValues2Dnew[0][CONFIG.phoneColumn] === rowValues2Dold[0][CONFIG.phoneColumn] + "," + formatPhoneNo(parentData.mobile);
        passed = passed && rowValues2Dnew[0][CONFIG.payMethodColumn]  === rowValues2Dold[0][CONFIG.payMethodColumn] + "," + parentData.payMethod;

        passed = passed && rowValues2Dnew[0][CONFIG.totalFeeColumn]      === rowValues2Dold[0][CONFIG.totalFeeColumn] + parentData.totalFee;
        passed = passed && rowValues2Dnew[0][CONFIG.feePaidColumn]       === rowValues2Dold[0][CONFIG.feePaidColumn] + parentData.feePaid;
        passed = passed && rowValues2Dnew[0][CONFIG.juniorClassesColumn] === rowValues2Dold[0][CONFIG.juniorClassesColumn] + parentData.juniorClasses;
        passed = passed && rowValues2Dnew[0][CONFIG.adultClassesColumn]  === rowValues2Dold[0][CONFIG.adultClassesColumn] + parentData.adultClasses;
    
        console.log("Test " + (passed ? "passed" : "failed"));
    } catch (e) {
        console.error("Test failed: " + e.message);
    }
}
