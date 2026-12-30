import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { ensurePdfRuntimeCompat } from "../src/utils/pdfCompat";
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

// 6. PDF.js ES2024/ES2025 compatibility regression guard (fixes "a.toHex is not a function")
const u8Proto = Uint8Array.prototype as unknown as Record<string, unknown>;
const u8Ctor = Uint8Array as unknown as Record<string, unknown>;
const promiseCtor = Promise as unknown as Record<string, unknown>;
const mathObj = Math as unknown as Record<string, unknown>;
const savedToHex = u8Proto.toHex;
const savedToBase64 = u8Proto.toBase64;
const savedFromBase64 = u8Ctor.fromBase64;
const savedWithResolvers = promiseCtor.withResolvers;
const savedSumPrecise = mathObj.sumPrecise;
delete u8Proto.toHex;
delete u8Proto.toBase64;
delete u8Ctor.fromBase64;
delete promiseCtor.withResolvers;
delete mathObj.sumPrecise;
try {
  ensurePdfRuntimeCompat();
  assert.equal((new Uint8Array([0x00, 0x0f, 0xab, 0xff]) as unknown as { toHex: () => string }).toHex(), "000fabff");
  const encoded = (new Uint8Array([72, 105]) as unknown as { toBase64: () => string }).toBase64();
  assert.equal(encoded, "SGk=");
  assert.deepEqual(Array.from((u8Ctor.fromBase64 as (s: string) => Uint8Array)("SGk=")), [72, 105]);
  const pr = (promiseCtor.withResolvers as () => { promise: Promise<string>; resolve: (v: string) => void })();
  pr.resolve("ok");
  assert.equal((mathObj.sumPrecise as (vals: number[]) => number)([0.1, 0.2, 0.3]), 0.6);
} finally {
  if (savedToHex) u8Proto.toHex = savedToHex;
  if (savedToBase64) u8Proto.toBase64 = savedToBase64;
  if (savedFromBase64) u8Ctor.fromBase64 = savedFromBase64;
  if (savedWithResolvers) promiseCtor.withResolvers = savedWithResolvers;
  if (savedSumPrecise) mathObj.sumPrecise = savedSumPrecise;
}
const workerFile = path.resolve(process.cwd(), "public/pdf.worker.min.mjs");
assert.ok(fs.existsSync(workerFile), "public/pdf.worker.min.mjs must exist");
const workerHead = fs.readFileSync(workerFile, "utf8").slice(0, 600);
assert.ok(workerHead.includes("sb-pdfjs-compat-v1"), "public/pdf.worker.min.mjs must include legacy compat banner");
assert.ok(workerHead.includes("toHex"), "public/pdf.worker.min.mjs must include toHex guard");

console.log("ALL_CORE_TESTS_PASSED (6 suites)");
