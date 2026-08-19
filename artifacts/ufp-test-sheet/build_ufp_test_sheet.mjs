import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "outputs/ufp-end-to-end-testing";
await fs.mkdir(outputDir, { recursive: true });

const workbook = Workbook.create();
const sheet = workbook.worksheets.add("UFP Test Cases");
sheet.showGridLines = false;

const rows = [
  [
    "New user completes enrollment successfully and receives a voucher.",
    "New user completes the Universal Form enrollment successfully and receives an eFSO voucher.",
    "Website: submit Screen 1 (MFS1) and retain leadID. Submit Screen 2 (MFS2) with the leadID and eligibility values. EC3: App Launcher > Accounts > find the Person Account by email; open related Enrollment and eCard fulfillment records.",
    "Account\nSELECT Id, FirstName, LastName, PersonEmail, PersonBirthdate, PersonMobilePhone, AcquisitionProgram__c, PreviousMeterCGMBrand__pc, Product_Interested__c, Day1ProgramStatus__c, Day1ProgramConsent__pc, Day_1_Program_Consent_Date__c, FreeSensorOfferstatus__c, SMSOptIn__pc\nFROM Account\nWHERE IsPersonAccount = true AND PersonEmail = '{{email}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;\n\nEnrollment\nSELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Acquisition_Name__c, Stage__c, CreatedDate, LastModifiedDate\nFROM Enrollment__c\nWHERE Account__r.PersonEmail = '{{email}}' AND Acquisition_Name__c = '{{acquisitionProgram}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;\n\neCard\nSELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Account__r.PreviousMeterCGMBrand__pc, Account__r.Product_Interested__c, eCardType__c, Status__c, MemberID__c, Group__c, BIN__c, eCardIssueDate__c, eCardExpirationDate__c\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Lead creation after Screen 1 submission.",
    "Lead is created or the latest open matching Lead is updated after Screen 1 submission. Confirm the UFP Stage field is stored on Lead.Stage__c.",
    "Website: submit Screen 1 with firstName, lastName, email, AcquisitionProgram, and Stage. EC3: App Launcher > Leads > search by email > open the latest unconverted Lead.",
    "SELECT Id, FirstName, LastName, Email, Phone, MobilePhone, Street, City, State, PostalCode, Country, Stage__c, IsConverted, ConvertedAccountId, CreatedDate, LastModifiedDate\nFROM Lead\nWHERE IsConverted = false\n  AND FirstName = '{{firstName}}'\n  AND LastName = '{{lastName}}'\n  AND Email = '{{email}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Enrollment creation after Screen 2 submission.",
    "Enrollment is created or updated after Screen 2, and the submitted UFP Stage is stored without translation on Enrollment.Stage__c.",
    "Website: submit Screen 2 with AccountId or leadID, AcquisitionProgram, and Stage. EC3: App Launcher > Accounts > open Person Account > Related > Enrollments > open the latest record for the acquisition program.",
    "SELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Acquisition_Name__c, Stage__c, CreatedDate, LastModifiedDate\nFROM Enrollment__c\nWHERE Account__r.PersonEmail = '{{email}}'\n  AND Acquisition_Name__c = '{{acquisitionProgram}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Successful eligibility validation in EC3.",
    "Successful eFSO eligibility validation in EC3. Confirm the Account’s eligibility-related fields and metadata-driven program criteria support the expected result.",
    "Website: submit eligible Screen 2 values. EC3: App Launcher > Accounts > open Person Account > Details. Review the Free Sensor Offer and Day 1 fields; then open Program Eligibility Settings for the applicable program type.",
    "SELECT Id, FirstName, LastName, PersonEmail, PersonBirthdate, AcquisitionProgram__c, InsuranceType__pc, MarketingOptIn__pc, EligibilitySelfCertification__c, DependentSelfCertification__c, Caregiver_First_Name__c, Caregiver_Last_Name__c, Caregiver_Age_Consent__c, PreviousMeterCGMBrand__pc, Product_Interested__c, Day1ProgramConsent__pc, Day1ProgramStatus__c, FreeSensorOfferstatus__c\nFROM Account\nWHERE IsPersonAccount = true AND PersonEmail = '{{email}}';",
    ""
  ],
  [
    "Voucher generation and retrieval from Valaries.",
    "UFP provisions and activates the primary TrialCard eCard before DML. If it has no usable card or activation fails, UFP activates an unused emergency backup card, marks it used, and saves the fulfillment with IsMemberIdFromStash__c = true. After the successful save, an operations email is sent with Account ID, fulfillment ID, member ID, group, BIN, card type, and status; email failure is logged and does not change the website response.",
    "Website: complete an eligible Screen 2 submission. EC3: App Launcher > Accounts > open Person Account > Related > eCard Fulfillment Requests. Validate the website response member, group, BIN, issue date, expiry, and IsMemberIdFromStash__c against the latest fulfillment record. Validate TrialCard/Valerias externally; validate the operations notification only when IsMemberIdFromStash__c is true.",
    "SELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Account__r.PreviousMeterCGMBrand__pc, Account__r.Product_Interested__c, Case__c, eCardType__c, Status__c, FulfillmentType__c, MemberID__c, Group__c, BIN__c, eCardIssueDate__c, eCardExpirationDate__c, IsMemberIdFromStash__c, eSavingCardType__c, SensorNDCID__c, Program_Code__c, Card_Program_Code__c\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Voucher display on the website.",
    "Voucher details are returned to the website from the persisted fulfilled eCard record. Confirm the website eCard payload matches EC3.",
    "Website: inspect the Screen 2 response for eCard status, card type, memberId, groupId, binNumber, issueDate, expirationDate, and Reissued. EC3: App Launcher > Accounts > Person Account > Related > eCard Fulfillment Requests.",
    "SELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, eCardType__c, Status__c, MemberID__c, Group__c, BIN__c, eCardIssueDate__c, eCardExpirationDate__c, IsMemberIdFromStash__c, IsReIssued__c, ReissueCount__c\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "SFMC email delivery with voucher details.",
    "SFMC email delivery contains the voucher details. The supplied UFP source files contain SMS opt-in callout handling; validate voucher-email delivery in SFMC using the EC3 Person Contact and email values.",
    "EC3: App Launcher > Accounts > open Person Account > Details. Record Person Contact ID and email, then validate the subscriber/contact and voucher-email delivery in SFMC. Confirm the eCard details match the delivered content.",
    "Account contact\nSELECT Id, PersonContactId, PersonEmail, PersonMobilePhone, SMSOptIn__pc, AcquisitionProgram__c\nFROM Account\nWHERE IsPersonAccount = true AND PersonEmail = '{{email}}';\n\neCard values\nSELECT Id, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Status__c, MemberID__c, Group__c, BIN__c, eCardIssueDate__c, eCardExpirationDate__c, IsMemberIdFromStash__c\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Existing lead/user continues and completes enrollment.",
    "Existing lead or existing user continues through Screen 2 and completes enrollment. Confirm lead conversion when a leadID is used, or Account continuation when an AccountId is used.",
    "Website: submit Screen 2 with the Screen 1 correlation ID. EC3: for leadID, open Lead and confirm conversion; for AccountId, open Person Account. In both paths, open Related > Enrollments and validate the program and Stage.",
    "Lead conversion (leadID path)\nSELECT Id, FirstName, LastName, Email, Stage__c, IsConverted, ConvertedAccountId, ConvertedDate\nFROM Lead\nWHERE Email = '{{email}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;\n\nAccount / Enrollment\nSELECT Id, FirstName, LastName, PersonEmail, AcquisitionProgram__c, PreviousMeterCGMBrand__pc, Product_Interested__c, FreeSensorOfferstatus__c\nFROM Account\nWHERE IsPersonAccount = true AND PersonEmail = '{{email}}';\n\nSELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Acquisition_Name__c, Stage__c, LastModifiedDate\nFROM Enrollment__c\nWHERE Account__r.PersonEmail = '{{email}}' AND Acquisition_Name__c = '{{acquisitionProgram}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Existing user completes enrollment and receives the previously issued voucher with an updated expiration date, while the voucher reissue is communicated to Valarie's.",
    "Existing user with an expired fulfilled eFSO card completes an eligible Screen 2 request and receives a reissued voucher with an updated expiry. Confirm the old fulfillment is marked reissued and TrialCard/Valerias receives the reissue synchronization.",
    "Website: submit eligible Screen 2 with AccountId for a user whose latest fulfilled eFSO card is expired. EC3: App Launcher > Accounts > Person Account > Related > eCard Fulfillment Requests. Compare the latest and parent fulfillment. Validate TrialCard/Valerias externally.",
    "SELECT Id, Name, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Account__r.PreviousMeterCGMBrand__pc, Account__r.Product_Interested__c, ParentECard__c, eCardType__c, Status__c, MemberID__c, Group__c, BIN__c, eCardIssueDate__c, eCardExpirationDate__c, IsMemberIdFromStash__c, IsReIssued__c, ReissueCount__c, FulfillmentType__c, Program_Code__c, Card_Program_Code__c\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 2;",
    ""
  ],
  [
    "Ineligible user journey.",
    "Ineligible user journey. Screen 2 must save the Account and Enrollment Stage but return statusCode 226 with no eCard details and no new eFSO fulfillment.",
    "Website: submit an ineligible Screen 2 scenario (for example, non-qualifying criteria or same Previous Meter and Product Interested). EC3: App Launcher > Accounts > Person Account > Details and Related > Enrollments / eCard Fulfillment Requests.",
    "Account\nSELECT Id, PersonEmail, AcquisitionProgram__c, Day1ProgramStatus__c, Day1ProgramConsent__pc, FreeSensorOfferstatus__c, PreviousMeterCGMBrand__pc, Product_Interested__c\nFROM Account\nWHERE IsPersonAccount = true AND PersonEmail = '{{email}}';\n\nEnrollment\nSELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Acquisition_Name__c, Stage__c, LastModifiedDate\nFROM Enrollment__c\nWHERE Account__r.PersonEmail = '{{email}}' AND Acquisition_Name__c = '{{acquisitionProgram}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;\n\neCard check\nSELECT Id, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Account__r.PreviousMeterCGMBrand__pc, Account__r.Product_Interested__c, Status__c, IsMemberIdFromStash__c, CreatedDate\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Integration and data flow validation across Website, EC3, Valaries, and SFMC.",
    "Validate end-to-end data flow across Website, EC3, TrialCard/Valerias, and SFMC. Confirm the same Account, enrollment stage, eCard identifiers, and contact identifiers are used across systems.",
    "Website: retain the Screen 1 and Screen 2 request/response IDs. EC3: verify Person Account, Enrollment, and eCard record. External: verify TrialCard/Valerias member details and SFMC subscriber/email using PersonContactId.",
    "Account\nSELECT Id, PersonContactId, PersonEmail, AcquisitionProgram__c, PreviousMeterCGMBrand__pc, Product_Interested__c, Day1ProgramStatus__c, FreeSensorOfferstatus__c\nFROM Account\nWHERE IsPersonAccount = true AND PersonEmail = '{{email}}';\n\nEnrollment\nSELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Acquisition_Name__c, Stage__c\nFROM Enrollment__c\nWHERE Account__r.PersonEmail = '{{email}}' AND Acquisition_Name__c = '{{acquisitionProgram}}';\n\neCard\nSELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Account__r.PreviousMeterCGMBrand__pc, Account__r.Product_Interested__c, Status__c, MemberID__c, Group__c, BIN__c, eCardIssueDate__c, eCardExpirationDate__c, IsMemberIdFromStash__c\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 1;",
    ""
  ],
  [
    "Error handling and recovery scenarios for key system integrations.",
    "Source-confirmed failure results: missing Stage returns 400 / 'Stage value is missing'; missing AcquisitionProgram returns 400 / 'Acquisition Program value is missing'; Screen 2 correlation or update failures return 402 / 'Exception occurred while updating Account'; and card-plan or fulfillment failures return 401 / 'Exception occurred while creating Account'. A primary-card failure followed by a successful backup is not a 401: it creates an eFSO fulfillment with IsMemberIdFromStash__c = true, returns 217, and sends an operations email after the fulfillment is saved. Missing mandatory fields stop before record processing; card preflight occurs before Account, Lead, Enrollment, Case, or fulfillment DML.",
    "Website: test missing Stage/AcquisitionProgram, invalid AccountId, primary-card failure with successful backup, and primary-plus-backup failure. EC3: inspect Lead, Account, Enrollment, Case, and eCard Fulfillment Requests by email. For a successful backup, verify IsMemberIdFromStash__c = true and the operations notification; for both-card failure, verify 401 and no new fulfillment.",
    "Lead check\nSELECT Id, FirstName, LastName, Email, Stage__c, IsConverted, ConvertedAccountId, LastModifiedDate\nFROM Lead\nWHERE Email = '{{email}}'\nORDER BY LastModifiedDate DESC\nLIMIT 1;\n\nFulfillment check\nSELECT Id, Account__c, Account__r.PersonEmail, Account__r.AcquisitionProgram__c, Account__r.PreviousMeterCGMBrand__pc, Account__r.Product_Interested__c, Case__c, eCardType__c, Status__c, MemberID__c, Group__c, BIN__c, IsMemberIdFromStash__c, CreatedDate\nFROM eCardFulfillmentRequest__c\nWHERE Account__r.PersonEmail = '{{email}}' AND eCardType__c = 'eFSO'\nORDER BY CreatedDate DESC\nLIMIT 5;\n\nCase check\nSELECT Id, CaseNumber, AccountId, Account.PersonEmail, Account.AcquisitionProgram__c, Status, CreatedDate\nFROM Case\nWHERE Account.PersonEmail = '{{email}}'\nORDER BY CreatedDate DESC\nLIMIT 5;",
    ""
  ]
];

const testIds = [
  "UFP-01", "UFP-02", "UFP-03", "UFP-04", "UFP-05", "UFP-06",
  "UFP-07", "UFP-08", "UFP-09", "UFP-10", "UFP-11", "UFP-12"
];
const testRows = rows.map((row, index) => [testIds[index], ...row]);

sheet.mergeCells("A1:F1");
sheet.getRange("A1").values = [["UFP End-to-End Testing"]];
sheet.getRange("A1:F1").format = {
  fill: "#1F4E78",
  font: { name: "Aptos Display", size: 16, bold: true, color: "#FFFFFF" },
  horizontalAlignment: "center",
  verticalAlignment: "center"
};
sheet.getRange("A1:F1").format.rowHeight = 30;

sheet.mergeCells("A2:F2");
sheet.getRange("A2").values = [["Universal Form REST endpoint: /api/UFPAccountCreate | Source-derived test navigation and Salesforce reference queries"]];
sheet.getRange("A2:F2").format = {
  fill: "#D9EAF7",
  font: { name: "Aptos", size: 10, color: "#1F1F1F" },
  horizontalAlignment: "center",
  verticalAlignment: "center"
};
sheet.getRange("A2:F2").format.rowHeight = 22;

sheet.mergeCells("A3:F3");
sheet.getRange("A3").values = [["Replace {{placeholders}} with the test values. SFMC and TrialCard/Valerias checks are external validations; the supplied UFP Apex files do not provide an SFMC voucher-email log object."]];
sheet.getRange("A3:F3").format = {
  fill: "#FFF2CC",
  font: { name: "Aptos", size: 9, italic: true, color: "#5B4A00" },
  horizontalAlignment: "left",
  verticalAlignment: "center",
  wrapText: true
};
sheet.getRange("A3:F3").format.rowHeight = 32;

const headers = [["Test ID", "Functional detail", "Detailed explanation", "EC3 navigation", "Reference query", "Test Result (Pass/Fail)"]];
sheet.getRange("A5:F5").values = headers;
sheet.getRange("A5:F5").format = {
  fill: "#70AD47",
  font: { name: "Aptos", size: 10, bold: true, color: "#FFFFFF" },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
  borders: { preset: "all", style: "thin", color: "#A6A6A6" }
};
sheet.getRange("A5:F5").format.rowHeight = 28;

sheet.getRange("A6:F17").values = testRows;
sheet.getRange("A6:F17").format = {
  font: { name: "Aptos", size: 10, color: "#1F1F1F" },
  verticalAlignment: "top",
  wrapText: true,
  borders: {
    insideHorizontal: { style: "thin", color: "#D9E2F3" },
    bottom: { style: "thin", color: "#A6A6A6" },
    left: { style: "thin", color: "#A6A6A6" },
    right: { style: "thin", color: "#A6A6A6" }
  }
};
sheet.getRange("A6:A17").format = {
  fill: "#EAF3E5",
  font: { name: "Aptos", size: 10, bold: true, color: "#2F5D22" },
  horizontalAlignment: "center",
  verticalAlignment: "top",
  wrapText: true
};
sheet.getRange("B6:B17").format = {
  fill: "#FFFFFF",
  font: { name: "Aptos", size: 10, color: "#1F1F1F" },
  horizontalAlignment: "left",
  verticalAlignment: "top",
  wrapText: true
};
sheet.getRange("C6:C17").format = {
  fill: "#EAF3E5",
  font: { name: "Aptos", size: 10, color: "#1F1F1F" },
  verticalAlignment: "top",
  wrapText: true
};
sheet.getRange("D6:D17").format = {
  fill: "#DDEBF7",
  font: { name: "Aptos", size: 10, color: "#1F1F1F" },
  verticalAlignment: "top",
  wrapText: true
};
sheet.getRange("E6:E17").format = {
  fill: "#F8FAFC",
  font: { name: "Consolas", size: 8, color: "#1F1F1F" },
  verticalAlignment: "top",
  wrapText: true
};
sheet.getRange("F6:F17").format = {
  fill: "#FFFFFF",
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true
};

sheet.getRange("A:A").format.columnWidth = 12;
sheet.getRange("B:B").format.columnWidth = 36;
sheet.getRange("C:C").format.columnWidth = 42;
sheet.getRange("D:D").format.columnWidth = 48;
sheet.getRange("E:E").format.columnWidth = 76;
sheet.getRange("F:F").format.columnWidth = 18;

const rowHeights = [200, 112, 100, 160, 235, 120, 130, 165, 165, 160, 185, 235];
for (let i = 0; i < rowHeights.length; i++) {
  sheet.getRange(`A${i + 6}:F${i + 6}`).format.rowHeight = rowHeights[i];
}

sheet.getRange("F6:F17").dataValidation = {
  rule: { type: "list", values: ["Pass", "Fail", "Blocked"] }
};
sheet.getRange("F6:F17").conditionalFormats.add("containsText", {
  text: "Pass",
  format: { fill: "#C6E0B4", font: { bold: true, color: "#2F5D22" } }
});
sheet.getRange("F6:F17").conditionalFormats.add("containsText", {
  text: "Fail",
  format: { fill: "#F4CCCC", font: { bold: true, color: "#9C0006" } }
});
sheet.getRange("F6:F17").conditionalFormats.add("containsText", {
  text: "Blocked",
  format: { fill: "#FFE699", font: { bold: true, color: "#7F6000" } }
});

sheet.tables.add("A5:F17", true, "UfpTestCases");
sheet.freezePanes.freezeRows(5);
sheet.freezePanes.freezeColumns(1);

const inspection = await workbook.inspect({
  kind: "table",
  range: "UFP Test Cases!A1:F17",
  include: "values,formulas",
  tableMaxRows: 17,
  tableMaxCols: 6
});
console.log("Inspection completed for UFP Test Cases A1:F17.");

const formulaErrors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "formula error scan"
});
console.log("Formula-error scan completed.");

const preview = await workbook.render({
  sheetName: "UFP Test Cases",
  range: "A1:F17",
  scale: 1,
  format: "png"
});
await fs.writeFile(`${outputDir}/UFP_End_to_End_Testing_preview.png`, new Uint8Array(await preview.arrayBuffer()));

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(`${outputDir}/UFP_End_to_End_Testing.xlsx`);
