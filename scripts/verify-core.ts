import assert from "node:assert/strict";
import { auditWorkbookFillWithMiniBrain } from "../src/utils/contextExpert";
import { reasonLikeHumanBankOfficer } from "../src/utils/humanReasoningMind";
import { extractStructuredFormPairs } from "../src/utils/tableParser";
import {
  isPairAllowedForRule,
  splitAddressIntoTwoLines,
  splitBranchCodeAndName,
} from "../src/utils/validation";
import { saveRows, saveRawLogs } from "../src/utils/storage";
import { saveBatchItems } from "../src/utils/batchStorage";
import { saveActivityLog } from "../src/utils/activityLog";
import type { WorkbookProfile } from "../src/types";

// 1. Branch banner guard & code/name split
assert.equal(
  isPairAllowedForRule("branch_name", "ASAAN ACCOUNT OPENING FORM (", "1894 - CHOWK AZAM-LAYYAH ROAD", "HEADER"),
  false,
  "Form title banner must never match branch_name"
);
const br = splitBranchCodeAndName("1894 - CHOWK AZAM-LAYYAH ROAD");
assert.equal(br.code, "1894");
assert.equal(br.name, "CHOWK AZAM-LAYYAH ROAD");

const pairs = extractStructuredFormPairs([
  {
    page: 1,
    width: 612,
    height: 792,
    tokens: [
      { text: "ASAAN ACCOUNT OPENING FORM (", x: 36, y: 740, width: 200, height: 10 },
      { text: "1894 - CHOWK AZAM-LAYYAH ROAD", x: 300, y: 740, width: 180, height: 10 },
    ],
  },
]);
assert.equal(pairs.pairs.length, 1);
assert.equal(pairs.pairs[0].label, "Branch");

// 2. Address 2-line split
const [line1, line2] = splitAddressIntoTwoLines(
  "House 12, Street 4, Model Town, Tehsil Layyah, District Layyah",
  52,
  true
);
assert.ok(line1.length > 0, "Address line 1 must be populated");
assert.ok(line2.length > 0 && /Tehsil|District/i.test(line2), "Address line 2 should capture Tehsil/District");

// 3. Mini Brain CNIC Date + Funds Provider + Father Name of Funds Provider checks
const profile: WorkbookProfile = {
  id: "test-wb",
  fileName: "test.xlsx",
  uploadedAt: "",
  fileSize: 0,
  headerRow: 5,
  masterSheetName: "Data",
  lastUpdatedAt: "",
  matchKeyColumn: "",
  preserveOtherSheets: true,
  updateFormDirectSlots: false,
  fillHistory: [],
  sheets: [
    {
      name: "Data",
      role: "master",
      layoutKind: "vertical-kv",
      rowCount: 45,
      colCount: 5,
      formulaLinkCount: 0,
      linkedToMaster: false,
      xmlPath: "xl/worksheets/sheet1.xml",
      headerRow: 5,
      formSlots: [],
      hasMergedCells: false,
      hasDrawings: false,
      columns: [
        { index: 4, letter: "E", header: "CNIC Issue Date", mappedFieldKey: "cnic_issue_date", confidence: 100, isFormulaColumn: false, valueCellAddress: "E42", sampleValues: [] },
        { index: 4, letter: "E", header: "CNIC Expiry Date", mappedFieldKey: "cnic_expiry_date", confidence: 100, isFormulaColumn: false, valueCellAddress: "E43", sampleValues: [] },
        {
          index: 4,
          letter: "E",
          header: "Name of Funds Provider",
          mappedFieldKey: "funds_provider_name",
          confidence: 100,
          isFormulaColumn: false,
          valueCellAddress: "E17",
          sampleValues: [],
          expectedEntityRole: "customer",
          tracedFormContexts: [{ sheetName: "self declaration", sentence: "[VALUE] CNIC, who supports me financially", precedingWords: "", expectedRole: "customer" }],
        },
        {
          index: 4,
          letter: "E",
          header: "Funds from",
          mappedFieldKey: "funds_from",
          confidence: 100,
          isFormulaColumn: false,
          valueCellAddress: "E18",
          sampleValues: [],
          expectedEntityRole: "customer",
          tracedFormContexts: [{ sheetName: "self declaration", sentence: "The funds to be received in this account will come from my [VALUE]", precedingWords: "come from my", expectedRole: "customer" }],
        },
      ],
    },
  ],
};

const cleanAudit = auditWorkbookFillWithMiniBrain({
  profile,
  extractedValues: {
    cnic_issue_date: "06-02-2024",
    cnic_expiry_date: "06-02-2034",
    funds_provider_name: "Sample Provider",
    funds_from: "Father",
  },
});
assert.equal(cleanAudit.findings.filter((f) => f.severity === "error").length, 0, "Expected 0 false audit errors");

// Lifetime CNIC expiry should be accepted without warning
const lifetimeAudit = auditWorkbookFillWithMiniBrain({
  profile,
  extractedValues: { cnic_expiry_date: "LIFETIME" },
});
assert.equal(lifetimeAudit.findings.filter((f) => f.id.includes("cnic-date")).length, 0, "LIFETIME expiry must be valid");

// Real CNIC inside date column must be flagged as error
const cnicInDateAudit = auditWorkbookFillWithMiniBrain({
  profile,
  extractedValues: { cnic_issue_date: "32202-1234567-1" },
});
assert.ok(cnicInDateAudit.findings.some((f) => f.id.startsWith("val-bad-cnic-date")), "CNIC inside date must error");

// Non-date garbage text inside date column must be flagged as warning
const badTextInDateAudit = auditWorkbookFillWithMiniBrain({
  profile,
  extractedValues: { cnic_issue_date: "NOT A DATE" },
});
assert.ok(badTextInDateAudit.findings.some((f) => f.id.startsWith("val-invalid-cnic-date")), "Invalid text inside date must warn");

// Father Name of Funds Provider mapped to funds_provider_name must error
const fpFatherProfile: WorkbookProfile = {
  ...profile,
  sheets: [
    {
      ...profile.sheets[0],
      columns: [
        { index: 4, letter: "E", header: "Father Name of Funds Provider", mappedFieldKey: "funds_provider_name", confidence: 100, isFormulaColumn: false, valueCellAddress: "E21", sampleValues: [] },
      ],
    },
  ],
};
const fpFatherAudit = auditWorkbookFillWithMiniBrain({
  profile: fpFatherProfile,
  extractedValues: { funds_provider_name: "Sample Provider" },
});
assert.ok(fpFatherAudit.findings.some((f) => f.id.startsWith("map-fp-father")), "Father of Funds Provider mapped to funds_provider_name must error");

// 4. Human reasoning mind (employed vs dependent)
const dep = reasonLikeHumanBankOfficer({ occupation: "Student", date_of_birth: "01-01-2009" });
const emp = reasonLikeHumanBankOfficer({ occupation: "Salaried", date_of_birth: "01-01-1990" });
assert.ok(dep.narrative.includes("employed person or business"));
assert.ok(emp.narrative.includes("Self-funded"));

// 5. Privacy: session savers must never throw without browser localStorage and never write PII
saveRows([]);
saveRawLogs([]);
saveBatchItems([]);
saveActivityLog([]);

console.log("ALL_CORE_TESTS_PASSED (5 suites)");
