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
import { extractFieldsFromDocument } from "../src/utils/extractor";
import { explainFieldToLabel } from "../src/utils/semanticBrain";
import type { ParsedPdfDocument, SheetTemplate, WorkbookProfile } from "../src/types";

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

// 7. v2.1.7 Regression Suite: semantic false-match blocking, value-bleed cleanup, Branch fallback & Country matching
assert.equal(
  isPairAllowedForRule("residence_status", "Present Address", "PO", "CUSTOMER INFORMATION", "Residence Status"),
  false,
  "Residence Status must reject Present Address / PO"
);
assert.equal(
  isPairAllowedForRule("religion", "Expected Credit", "13", "CUSTOMER INFORMATION", "Religion"),
  false,
  "Religion must reject Expected Credit / 13"
);
assert.equal(
  explainFieldToLabel("religion", "Religion", ["religion", "faith"], "Expected Credit", [], "balanced").score,
  0,
  "Religion semantic score against Expected Credit must be 0"
);
assert.equal(
  isPairAllowedForRule("currency", "Primary ID Document Type", "CN", "ACCOUNT INFORMATION", "Currency"),
  false,
  "Currency must reject Primary ID Document Type / CN"
);
assert.equal(
  isPairAllowedForRule("currency", "Currency", "PKR", "ACCOUNT INFORMATION", "Currency"),
  true,
  "Currency must accept valid Currency / PKR"
);
assert.equal(
  isPairAllowedForRule("branch_code", "Branch", "1894 - CHOWK AZAM-LAYYAH ROAD", "HEADER", "Branch Code"),
  true,
  "Branch Code must accept combined Branch pair with numeric code"
);
assert.equal(
  isPairAllowedForRule("branch_name", "Branch", "1894 - CHOWK AZAM-LAYYAH ROAD", "HEADER", "Branch Name"),
  true,
  "Branch Name must accept combined Branch pair with branch name"
);
assert.equal(
  isPairAllowedForRule("country_of_residence", "Country of Tax Residence", "PAKISTAN", "CRS", "Country of Residence"),
  true,
  "Country of Residence must accept Country of Tax Residence"
);

// Label value-bleed splitting & wrapped multi-line labels in tableParser
const bleedPairs = extractStructuredFormPairs([
  {
    page: 1,
    width: 612,
    height: 792,
    tokens: [
      { text: "Account Number 4520102784", x: 36, y: 720, width: 140, height: 10 },
      { text: "Branch 1894 - CHOWK AZAM-LAYYAH ROAD", x: 36, y: 690, width: 200, height: 10 },
      { text: "Father Husband Name ATTA MUHAMMAD", x: 36, y: 660, width: 185, height: 10 },
      { text: "Country of Birth PAKISTAN", x: 36, y: 630, width: 150, height: 10 },
      { text: "Name as per CNIC", x: 36, y: 600, width: 90, height: 10 },
      { text: "Country of", x: 36, y: 570, width: 55, height: 10 },
      { text: "Residence", x: 36, y: 558, width: 55, height: 10 },
      { text: "PAKISTAN", x: 165, y: 558, width: 60, height: 10 },
      { text: "Date", x: 300, y: 690, width: 40, height: 10 },
      { text: "29-12-2026", x: 420, y: 690, width: 70, height: 10 },
      { text: "IBAN", x: 300, y: 720, width: 40, height: 10 },
      { text: "PK62NBPA1894004520102784", x: 420, y: 720, width: 150, height: 10 },
      { text: "CIF No", x: 300, y: 660, width: 40, height: 10 },
      { text: "26006735", x: 420, y: 660, width: 70, height: 10 },
    ],
  },
]);
const accPair = bleedPairs.pairs.find((p) => /^account\s+number$/i.test(p.label));
const brPair = bleedPairs.pairs.find((p) => /^branch$/i.test(p.label));
const fatherPair = bleedPairs.pairs.find((p) => /^father\s+husband\s+name$/i.test(p.label));
const cobPair = bleedPairs.pairs.find((p) => /^country\s+of\s+birth$/i.test(p.label));
const blankCnicNamePair = bleedPairs.pairs.find((p) => /^name\s+as\s+per\s+cnic$/i.test(p.label));
const corPair = bleedPairs.pairs.find((p) => /^country\s+of\s+residence$/i.test(p.label));
assert.ok(accPair && accPair.value === "4520102784", `Expected clean Account Number split, got ${JSON.stringify(bleedPairs.pairs)}`);
assert.ok(brPair && brPair.value.includes("1894"), `Expected clean Branch split, got ${JSON.stringify(bleedPairs.pairs)}`);
assert.ok(fatherPair && fatherPair.value === "ATTA MUHAMMAD", `Expected Father Husband Name split, got ${JSON.stringify(bleedPairs.pairs)}`);
assert.ok(cobPair && cobPair.value === "PAKISTAN", `Expected Country of Birth split, got ${JSON.stringify(bleedPairs.pairs)}`);
assert.ok(blankCnicNamePair && blankCnicNamePair.value === "", `Expected bare Name as per CNIC to stay blank, got ${JSON.stringify(bleedPairs.pairs)}`);
assert.ok(corPair && corPair.value === "PAKISTAN", `Expected wrapped Country of + Residence to merge cleanly, got ${JSON.stringify(bleedPairs.pairs)}`);

// End-to-end Branch Code + Branch Name fallback when template has NO combined `branch` field
const mockDoc: ParsedPdfDocument = {
  fileName: "mock.pdf",
  fileSize: 0,
  buffer: new ArrayBuffer(0),
  pageCount: 1,
  script: "english",
  hasLegacyEncodedUrdu: false,
  lines: [{ id: "ln-1", page: 1, y: 740, x: 36, text: "Branch 1894 - CHOWK AZAM-LAYYAH ROAD", tokens: [], column: "full", script: "english" }],
  segments: [],
  fullText: "Branch 1894 - CHOWK AZAM-LAYYAH ROAD",
  hasTextLayer: true,
  hasSideBySideColumns: false,
  pairs: [
    {
      id: "kv-p1-0",
      page: 1,
      section: "HEADER",
      label: "Branch",
      value: "1894 - CHOWK AZAM-LAYYAH ROAD",
      occurrence: 1,
      labelX: 36,
      valueX: 140,
      y: 740,
      normX: 0.22,
      normY: 0.06,
      normW: 0.35,
      normH: 0.025,
    },
    {
      id: "kv-p1-1",
      page: 1,
      section: "CUSTOMER INFORMATION",
      label: "Present Address",
      value: "PO",
      occurrence: 1,
      labelX: 36,
      valueX: 140,
      y: 620,
      normX: 0.22,
      normY: 0.22,
      normW: 0.15,
      normH: 0.025,
    },
    {
      id: "kv-p1-2",
      page: 1,
      section: "ACCOUNT INFORMATION",
      label: "Expected Credit",
      value: "13",
      occurrence: 1,
      labelX: 36,
      valueX: 140,
      y: 590,
      normX: 0.22,
      normY: 0.26,
      normW: 0.1,
      normH: 0.025,
    },
    {
      id: "kv-p1-3",
      page: 1,
      section: "CUSTOMER INFORMATION",
      label: "Primary ID Document Type",
      value: "CN",
      occurrence: 1,
      labelX: 36,
      valueX: 140,
      y: 560,
      normX: 0.22,
      normY: 0.3,
      normW: 0.1,
      normH: 0.025,
    },
  ],
  extractedAt: "",
};
const mockTpl: SheetTemplate = {
  id: "tpl-v217",
  name: "Test Template",
  sheetName: "Data",
  description: "",
  detectKeywords: [],
  fields: [
    { id: "f1", key: "branch_name", label: "Branch Name", type: "text", required: false, anchors: ["branch name"], regex: "" },
    { id: "f2", key: "branch_code", label: "Branch Code", type: "text", required: false, anchors: ["branch code"], regex: "" },
    { id: "f3", key: "residence_status", label: "Residence Status", type: "text", required: false, anchors: ["residence status"], regex: "" },
    { id: "f4", key: "religion", label: "Religion", type: "text", required: false, anchors: ["religion"], regex: "" },
    { id: "f5", key: "currency", label: "Currency", type: "text", required: false, anchors: ["currency"], regex: "" },
    { id: "f6", key: "country_of_birth", label: "Country of Birth", type: "text", required: false, anchors: ["country of birth"], regex: "" },
  ],
};
const mockExt = extractFieldsFromDocument(mockDoc, mockTpl, []);
assert.equal(mockExt.rowValues.branch_code, "1894", "Fallback must extract branch_code 1894");
assert.equal(mockExt.rowValues.branch_name, "CHOWK AZAM-LAYYAH ROAD", "Fallback must extract branch_name");
assert.equal(mockExt.rowValues.residence_status, "", "Residence Status must stay blank when only Present Address/PO exists");
assert.equal(mockExt.rowValues.religion, "", "Religion must stay blank when only Expected Credit/13 exists");
assert.equal(mockExt.rowValues.currency, "", "Currency must stay blank when only Primary ID/CN exists");
assert.equal(mockExt.rowValues.country_of_birth, "", "Country of Birth must stay blank when absent from PDF");

// 8. Full AOF + Bilingual Urdu/English + Joint multi-applicant extraction verification
import JSZip from "jszip";
import { DEFAULT_TEMPLATES } from "../src/data/templates";
import { analyzeExcelWorkbook } from "../src/utils/workbookAnalyzer";
import { buildExcelAwareTemplate, computeAutoSelectedFieldKeys } from "../src/utils/excelRequirementSync";
import { fillWorkbookSurgically } from "../src/utils/workbookSurgicalFill";
import { extractAllApplicantsFromDocument, buildJointSeparatePackets } from "../src/utils/jointExtractor";
import { renderWorkbookFormsPreview, buildPrintableDocumentHtml } from "../src/utils/formPdfRenderer";
import { extractWorkbookVisuals } from "../src/utils/xlsxStyleReader";
import { buildPacketZipBytes } from "../src/utils/packetFolderExport";

const aofTemplate = DEFAULT_TEMPLATES.find((t) => t.id === "tpl-bank-aof")!;
const bilingualTemplate = DEFAULT_TEMPLATES.find((t) => t.id === "tpl-bilingual")!;

function makePair(
  id: string,
  section: string,
  label: string,
  value: string,
  occurrence = 1,
  page = 1
) {
  return {
    id,
    page,
    section,
    label,
    value,
    occurrence,
    labelX: 36,
    valueX: 160,
    y: 700 - occurrence * 20,
    normX: 0.25,
    normY: 0.1,
    normW: 0.3,
    normH: 0.025,
  };
}

const fullAofDoc: ParsedPdfDocument = {
  fileName: "Full_AOF.pdf",
  fileSize: 1024,
  buffer: new ArrayBuffer(0),
  pageCount: 2,
  script: "bilingual",
  hasLegacyEncodedUrdu: false,
  lines: [],
  segments: [],
  fullText: "ACCOUNT OPENING FORM CIF NO TITLE OF ACCOUNT ZAKAT EXEMPTED FATCA STATUS SPECIMEN SIGNATURE CARD",
  hasTextLayer: true,
  hasSideBySideColumns: true,
  pairs: [
    makePair("p1", "HEADER", "Branch", "1894 - CHOWK AZAM-LAYYAH ROAD"),
    makePair("p2", "HEADER", "Opening Date", "29-12-2026"),
    makePair("p3", "HEADER", "Account Number", "4520102784"),
    makePair("p4", "HEADER", "IBAN", "PK62NBPA1894004520102784"),
    makePair("p5", "HEADER", "CIF No", "26006735"),
    makePair("p6", "HEADER", "Title of Account", "TANZEELA RANI"),
    makePair("p7", "CUSTOMER INFORMATION", "Name as per CNIC", "TANZEELA RANI"),
    makePair("p8", "CUSTOMER INFORMATION", "Customer Type", "INDIVIDUAL"),
    makePair("p9", "CUSTOMER INFORMATION", "Father/ Husband Name", "ATTA MUHAMMAD"),
    makePair("p10", "CUSTOMER INFORMATION", "Mother Name", "MUMTAZ BIBI"),
    makePair("p11", "CUSTOMER INFORMATION", "Place of Birth", "CHOUBARA LAYYAH"),
    makePair("p12", "CUSTOMER INFORMATION", "Country of Birth", "PAKISTAN"),
    makePair("p13", "CUSTOMER INFORMATION", "Date of Birth", "2008-02-06"),
    makePair("p14", "CUSTOMER INFORMATION", "Nationality", "PAKISTANI"),
    makePair("p15", "CUSTOMER INFORMATION", "Residence Status", "RESIDENT"),
    makePair("p16", "CUSTOMER INFORMATION", "Country of Residence", "PAKISTAN"),
    makePair("p17", "CUSTOMER INFORMATION", "Religion", "ISLAM"),
    makePair("p18", "CUSTOMER INFORMATION", "Gender", "FEMALE"),
    makePair("p19", "CUSTOMER INFORMATION", "CNIC No", "32201-8318416-8"),
    makePair("p20", "CUSTOMER INFORMATION", "CNIC Issue Date", "04-03-2026"),
    makePair("p21", "CUSTOMER INFORMATION", "CNIC Expiry Date", "04-03-2036"),
    makePair("p22", "CUSTOMER INFORMATION", "Present Address", "House 12, Mohallah Saddar, Tehsil Layyah, District Layyah"),
    makePair("p23", "CUSTOMER INFORMATION", "City", "LAYYAH", 1),
    makePair("p24", "CUSTOMER INFORMATION", "Permanent Address", "Chak 120 TDA, Layyah"),
    makePair("p25", "CUSTOMER INFORMATION", "City", "MULTAN", 2),
    makePair("p26", "CUSTOMER INFORMATION", "Email", "tanzeela@example.com"),
    makePair("p27", "CUSTOMER INFORMATION", "Mobile No", "0300-1234567"),
    makePair("p28", "CUSTOMER INFORMATION", "Other Phone", "0301-7654321"),
    makePair("p29", "CUSTOMER INFORMATION", "Residence Phone", "0606-412345"),
    makePair("p30", "EMPLOYMENT", "Office Phone", "0606-498765"),
    makePair("p31", "CUSTOMER INFORMATION", "Marital Status", "Single"),
    makePair("p32", "EMPLOYMENT", "Occupation", "Salaried"),
    makePair("p33", "EMPLOYMENT", "Monthly Income", "75000"),
    makePair("p34", "EMPLOYMENT", "Employer Name", "GOVT GIRLS HIGH SCHOOL"),
    makePair("p35", "EMPLOYMENT", "Business Address", "Main Bazar, Chowk Azam"),
    makePair("p36", "EMPLOYMENT", "Designation", "Teacher"),
    makePair("p37", "ACCOUNT INFORMATION", "Account Type", "4559 - Asaan Current Account"),
    makePair("p38", "ACCOUNT INFORMATION", "Mandate of Account", "Single"),
    makePair("p39", "ACCOUNT INFORMATION", "Currency", "PKR"),
    makePair("p40", "ACCOUNT INFORMATION", "Zakat Exempted", "No"),
    makePair("p41", "ACCOUNT INFORMATION", "Purpose of Account", "Salary"),
    makePair("p42", "ACCOUNT INFORMATION", "Source of Income", "Salary"),
    makePair("p43", "NEXT OF KIN", "Next of Kin Name", "ATTA MUHAMMAD", 1, 2),
    makePair("p44", "NEXT OF KIN", "Next of Kin CNIC", "32201-1111111-1", 1, 2),
    makePair("p45", "NEXT OF KIN", "Relationship", "Father", 1, 2),
    makePair("p46", "NEXT OF KIN", "Next of Kin Contact", "0302-9998887", 1, 2),
    makePair("p47", "CUSTOMER INFORMATION", "FATCA Status", "No", 1, 2),
    makePair("p48", "CUSTOMER INFORMATION", "PEP Exposed", "", 1, 2),
  ],
  extractedAt: "",
};

// Build minimal valid .xlsx workbook in-memory with Vertical-KV Master Data sheet + Linked Form sheet with exact Print Settings
async function buildTestWorkbookBuffer(): Promise<{
  buffer: ArrayBuffer;
  expectedPageSetupXml: string;
  expectedPageMarginsXml: string;
  expectedPrintOptionsXml: string;
  expectedRowBreaksXml: string;
  expectedPrintAreaXml: string;
}> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );
  const expectedPrintAreaXml = `<definedName name="_xlnm.Print_Area" localSheetId="1">AOF_Form!$A$1:$D$22</definedName>`;
  zip.file(
    "xl/workbook.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Data" sheetId="1" r:id="rId1"/>
    <sheet name="AOF_Form" sheetId="2" r:id="rId2"/>
  </sheets>
  <definedNames>
    ${expectedPrintAreaXml}
  </definedNames>
</workbook>`
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`
  );

  const kvRows: [number, string, string][] = [
    [2, "Branch Code", "0001"],
    [3, "Branch Name", "OLD BRANCH"],
    [4, "Title of Account", "OLD TITLE"],
    [5, "Account Number", "0000000001"],
    [6, "IBAN", "PK00OLDIBAN000000000001"],
    [7, "Account Holder Name", "OLD NAME"],
    [8, "Father Name", "OLD FATHER"],
    [9, "CNIC", "00000-0000000-0"],
    [10, "Date of Birth", "01-01-1990"],
    [11, "Country of Birth", "OLD COUNTRY"],
    [12, "Country of Residence", "OLD COUNTRY"],
    [13, "Address Line 1", "OLD LINE 1"],
    [14, "Address Line 2", "OLD LINE 2"],
    [15, "City / State", "OLD CITY"],
    [16, "Email Address", "old@example.com"],
    [17, "Mobile No", "03000000000"],
    [18, "PEP Exposed", "NO_PRESERVE"],
  ];

  const dataRowsXml = kvRows
    .map(
      ([r, lbl, val]) => `<row r="${r}">
  <c r="D${r}" t="inlineStr"><is><t>${lbl}</t></is></c>
  <c r="E${r}" t="inlineStr"><is><t>${val}</t></is></c>
</row>`
    )
    .join("\n");

  zip.file(
    "xl/worksheets/sheet1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="D2:E18"/>
  <sheetData>
    ${dataRowsXml}
  </sheetData>
</worksheet>`
  );

  const expectedPrintOptionsXml = `<printOptions horizontalCentered="1" gridLines="0"/>`;
  const expectedPageMarginsXml = `<pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>`;
  const expectedPageSetupXml = `<pageSetup paperSize="9" scale="85" orientation="landscape" fitToWidth="1" fitToHeight="0"/>`;
  const expectedRowBreaksXml = `<rowBreaks count="1" manualBreakCount="1"><brk id="18" max="16383" man="1"/></rowBreaks>`;

  zip.file(
    "xl/worksheets/sheet2.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:D22"/>
  <cols>
    <col min="1" max="1" width="22" customWidth="1"/>
    <col min="2" max="2" width="28" customWidth="1"/>
    <col min="3" max="3" width="20" customWidth="1"/>
    <col min="4" max="4" width="28" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>ACCOUNT OPENING FORM</t></is></c></row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Title of Account</t></is></c>
      <c r="B3" t="str"><f>Data!E4</f><v>OLD TITLE</v></c>
      <c r="C3" t="inlineStr"><is><t>IBAN</t></is></c>
      <c r="D3" t="str"><f>Data!E6</f><v>PK00OLDIBAN000000000001</v></c>
    </row>
    <row r="5">
      <c r="A5" t="inlineStr"><is><t>CNIC</t></is></c>
      <c r="B5" t="str"><f>Data!E9</f><v>00000-0000000-0</v></c>
      <c r="C5" t="inlineStr"><is><t>Branch Code</t></is></c>
      <c r="D5" t="str"><f>Data!E2</f><v>0001</v></c>
    </row>
    <row r="20">
      <c r="A20" t="inlineStr"><is><t>Address Line 1</t></is></c>
      <c r="B20" t="str"><f>Data!E13</f><v>OLD LINE 1</v></c>
      <c r="C20" t="inlineStr"><is><t>Address Line 2</t></is></c>
      <c r="D20" t="str"><f>Data!E14</f><v>OLD LINE 2</v></c>
    </row>
  </sheetData>
  ${expectedPrintOptionsXml}
  ${expectedPageMarginsXml}
  ${expectedPageSetupXml}
  ${expectedRowBreaksXml}
</worksheet>`
  );

  const buffer = await zip.generateAsync({ type: "arraybuffer" });
  return {
    buffer,
    expectedPageSetupXml,
    expectedPageMarginsXml,
    expectedPrintOptionsXml,
    expectedRowBreaksXml,
    expectedPrintAreaXml,
  };
}

async function runAsyncSuites() {
  const wbFixture = await buildTestWorkbookBuffer();
  const analyzed = await analyzeExcelWorkbook(
    "NBP_Test.xlsx",
    wbFixture.buffer,
    aofTemplate
  );
  assert.equal(analyzed.masterSheetName, "Data", "Vertical-KV Data sheet must be detected as master");
  const { effectiveTemplate, syncedWorkbook } = buildExcelAwareTemplate(
    aofTemplate,
    analyzed
  );
  assert.ok(syncedWorkbook, "Synced workbook must be returned");
  const dataCols = analyzed.sheets.find((s) => s.name === "Data")!.columns;
  const ibanCol = dataCols.find((c) => /iban/i.test(c.header));
  assert.equal(ibanCol?.mappedFieldKey, "iban", "IBAN column must heal/map to canonical 'iban' key");

  // Full extraction against synced Excel-aware AOF template
  const aofExt = extractFieldsFromDocument(fullAofDoc, effectiveTemplate, []);
  assert.equal(aofExt.rowValues.branch_code, "1894");
  assert.equal(aofExt.rowValues.branch_name, "CHOWK AZAM-LAYYAH ROAD");
  assert.equal(aofExt.rowValues.iban, "PK62NBPA1894004520102784");
  assert.equal(aofExt.rowValues.account_number, "4520102784");
  assert.equal(aofExt.rowValues.cif_no, "26006735");
  assert.equal(aofExt.rowValues.title_of_account, "TANZEELA RANI");
  assert.equal(aofExt.rowValues.name_as_per_cnic, "TANZEELA RANI");
  assert.equal(aofExt.rowValues.father_husband_name, "ATTA MUHAMMAD");
  assert.equal(aofExt.rowValues.mother_name, "MUMTAZ BIBI");
  assert.equal(aofExt.rowValues.country_of_birth, "PAKISTAN");
  assert.equal(aofExt.rowValues.country_of_residence, "PAKISTAN");
  assert.equal(aofExt.rowValues.present_city, "LAYYAH");
  assert.equal(aofExt.rowValues.permanent_city, "MULTAN");
  assert.equal(aofExt.rowValues.identity_no, "32201-8318416-8");
  assert.equal(aofExt.rowValues.residence_phone, "0606-412345");
  assert.equal(aofExt.rowValues.office_phone, "0606-498765");
  assert.equal(aofExt.rowValues.gender, "FEMALE");
  assert.equal(aofExt.rowValues.religion, "ISLAM");
  assert.equal(aofExt.rowValues.currency, "PKR");
  assert.equal(aofExt.rowValues.mandate_of_account, "Single");
  assert.equal(aofExt.rowValues.next_of_kin_name, "ATTA MUHAMMAD");
  assert.equal(aofExt.rowValues.next_of_kin_cnic, "32201-1111111-1");
  assert.ok(aofExt.rowValues.present_address_1.includes("House 12"), "Present Address Line 1 populated");
  assert.ok(/Tehsil|District/i.test(aofExt.rowValues.present_address_2), "Present Address Line 2 populated");
  assert.equal(aofExt.rowValues.pep_exposed || "", "", "Blank PDF PEP cell must stay blank");

  // Auto-selection checks Excel mapping & preserves blank cells
  const autoKeys = computeAutoSelectedFieldKeys(aofExt.fields, syncedWorkbook!, true);
  assert.ok(autoKeys.has("iban"), "Auto-selected keys must include iban");
  assert.ok(autoKeys.has("country_of_birth"), "Auto-selected keys must include country_of_birth");
  assert.ok(!autoKeys.has("pep_exposed"), "Blank PEP field must not be auto-selected");

  // Test lockedExcelCellRefs (E10 = Date of Birth) & excludedPdfCellRefs (E6 = IBAN)
  const lockedRefs = new Set<string>(["E10"]);
  const excludedPdfRefs = new Set<string>(["E6"]);
  const fillRes = await fillWorkbookSurgically({
    profile: syncedWorkbook!,
    sourceBuffer: wbFixture.buffer,
    extractedValues: aofExt.rowValues,
    selectedFieldKeys: autoKeys,
    mode: "update",
    template: effectiveTemplate,
    lockedExcelCellRefs: lockedRefs,
    excludedPdfCellRefs: excludedPdfRefs,
  });

  const outZip = await JSZip.loadAsync(fillRes.buffer);
  const outSheet1 = await outZip.file("xl/worksheets/sheet1.xml")!.async("string");
  const outSheet2 = await outZip.file("xl/worksheets/sheet2.xml")!.async("string");
  const outWbXml = await outZip.file("xl/workbook.xml")!.async("string");

  assert.ok(outSheet1.includes("1894"), "Branch code must be filled into sheet1");
  assert.ok(outSheet1.includes("CHOWK AZAM-LAYYAH ROAD"), "Branch name must be filled into sheet1");
  assert.ok(outSheet1.includes("32201-8318416-8"), "CNIC must be filled into sheet1");
  assert.ok(outSheet1.includes("01-01-1990"), "lockedExcelCellRefs E10 must preserve OLD Date of Birth");
  assert.ok(outSheet1.includes("PK00OLDIBAN000000000001"), "excludedPdfCellRefs E6 must preserve OLD IBAN");
  assert.ok(outSheet1.includes("NO_PRESERVE"), "Blank unchecked E18 must preserve NO_PRESERVE");
  assert.ok(!outSheet2.includes("<v>OLD TITLE</v>"), "Stale cached formula <v> on linked form must be cleared");
  assert.ok(outSheet2.includes("<f>Data!E4</f>"), "Form formula <f> must stay intact");
  assert.ok(outWbXml.includes('fullCalcOnLoad="1"'), "workbook.xml must enable fullCalcOnLoad");

  // Suite 9b: Exact byte-for-byte Excel Print Settings & Print Area preservation
  assert.ok(outSheet2.includes(wbFixture.expectedPageSetupXml), "pageSetup XML must remain 100% unmodified");
  assert.ok(outSheet2.includes(wbFixture.expectedPageMarginsXml), "pageMargins XML must remain 100% unmodified");
  assert.ok(outSheet2.includes(wbFixture.expectedPrintOptionsXml), "printOptions XML must remain 100% unmodified");
  assert.ok(outSheet2.includes(wbFixture.expectedRowBreaksXml), "rowBreaks XML must remain 100% unmodified");
  assert.ok(outWbXml.includes(wbFixture.expectedPrintAreaXml), "_xlnm.Print_Area must remain 100% unmodified");

  // Suite 10: Preview & Printable HTML Rendering + excludedPdfCellRefs & printSetup fidelity
  const visuals = await extractWorkbookVisuals(wbFixture.buffer, analyzed.sheets);
  const pages = renderWorkbookFormsPreview({
    profile: syncedWorkbook!,
    sourceBuffer: wbFixture.buffer,
    selectedSheetNames: ["AOF_Form"],
    records: [
      {
        id: "current-pdf",
        label: "TANZEELA RANI",
        sourceFile: "Full_AOF.pdf",
        role: "Primary Applicant",
        values: aofExt.rowValues,
        selectedFieldKeys: autoKeys,
        lockedExcelCellRefs: lockedRefs,
        excludedPdfCellRefs: excludedPdfRefs,
      },
    ],
    combineJointRecords: false,
    config: {
      paperSize: "Letter",
      orientation: "portrait",
      margins: "normal",
      fitToWidth: false,
      showGridlines: false,
      showHeaderFooter: false,
      headerTitle: "",
      autoFillFormSlots: false,
      includeEmptyRows: true,
      pageRange: "",
      useExcelPrintSetup: true,
    },
    visualsBySheet: visuals,
    selectedFieldKeys: autoKeys,
    lockedExcelCellRefs: lockedRefs,
    excludedPdfCellRefs: excludedPdfRefs,
  });
  assert.equal(pages.length, 1);
  const flatText = pages[0].rows.flat().map((c) => c.text).join(" | ");
  assert.ok(flatText.includes("TANZEELA RANI"), "Formula-linked AOF_Form must render filled Title of Account");
  assert.ok(flatText.includes("32201-8318416-8"), "Formula-linked AOF_Form must render filled CNIC");
  assert.ok(flatText.includes("PK00OLDIBAN000000000001"), "Preview formula Data!E6 must preserve OLD IBAN when E6 is excluded on PDF side");
  assert.equal(pages[0].printSetup?.paperSize, "A4", "Visual reader must preserve paperSize A4");
  assert.equal(pages[0].printSetup?.orientation, "landscape", "Visual reader must preserve landscape orientation");
  assert.equal(pages[0].printSetup?.scale, 85, "Visual reader must preserve 85% scale");

  const html = buildPrintableDocumentHtml(
    pages,
    {
      paperSize: "Letter",
      orientation: "portrait",
      margins: "normal",
      fitToWidth: false,
      showGridlines: false,
      showHeaderFooter: false,
      headerTitle: "",
      autoFillFormSlots: false,
      includeEmptyRows: true,
      pageRange: "",
      useExcelPrintSetup: true,
    },
    "NBP_Test.xlsx"
  );
  assert.ok(
    html.includes("size: A4 landscape; margin: 0.4in 0.3in 0.4in 0.3in;"),
    "Printable HTML @page rule must mirror Excel sheet pageSetup & margins verbatim"
  );
  assert.ok(html.includes("break-after:page"), "Printable HTML must honor manual rowBreak");

  // Suite 11: Bilingual Urdu + English & Joint Multi-Applicant checks
  const biDoc: ParsedPdfDocument = {
    fileName: "Urdu_Invoice.pdf",
    fileSize: 500,
    buffer: new ArrayBuffer(0),
    pageCount: 1,
    script: "bilingual",
    hasLegacyEncodedUrdu: false,
    lines: [],
    segments: [],
    fullText: "انوائس نمبر تاریخ نام کل رقم شناختی کارڈ",
    hasTextLayer: true,
    hasSideBySideColumns: false,
    pairs: [
      makePair("u1", "HEADER", "انوائس نمبر", "INV-2026-88"),
      makePair("u2", "HEADER", "تاریخ", "29-12-2026"),
      makePair("u3", "HEADER", "نام", "محمد عمران"),
      makePair("u4", "HEADER", "شناختی کارڈ", "35202-7654321-1"),
      makePair("u5", "HEADER", "فون نمبر", "0300-9876543"),
      makePair("u6", "HEADER", "پتہ", "گلبرگ، لاہور"),
      makePair("u7", "HEADER", "کل رقم", "PKR 45,500"),
    ],
    extractedAt: "",
  };
  const biExt = extractFieldsFromDocument(biDoc, bilingualTemplate, []);
  assert.equal(biExt.rowValues.document_number, "INV-2026-88");
  assert.equal(biExt.rowValues.document_date, "29-12-2026");
  assert.equal(biExt.rowValues.full_name, "محمد عمران");
  assert.equal(biExt.rowValues.cnic_or_tax_id, "35202-7654321-1");
  assert.equal(biExt.rowValues.total_amount, "45500");

  const jointDoc: ParsedPdfDocument = {
    ...fullAofDoc,
    fileName: "Joint_App.pdf",
    pageCount: 2,
    pairs: [
      makePair("j1", "HEADER", "Title of Account", "ALI & SANA", 1, 1),
      makePair("j2", "CUSTOMER INFORMATION", "Name as per CNIC", "ALI RAZA", 1, 1),
      makePair("j3", "CUSTOMER INFORMATION", "CNIC No", "35201-1111111-1", 1, 1),
      makePair("j4", "CUSTOMER INFORMATION", "Occupation", "Student", 1, 1),
      makePair("j5", "JOINT APPLICANT 2", "Name as per CNIC", "SANA ALI", 1, 2),
      makePair("j6", "JOINT APPLICANT 2", "CNIC No", "35201-2222222-2", 1, 2),
      makePair("j7", "JOINT APPLICANT 2", "Occupation", "Salaried", 1, 2),
    ],
  };
  const detectedApplicants = extractAllApplicantsFromDocument(jointDoc, aofTemplate);
  const jointPackets = buildJointSeparatePackets(
    detectedApplicants.map((app, idx) => ({
      id: `joint-${idx}`,
      label: app.label,
      sourceFile: jointDoc.fileName,
      role: app.role,
      values: app.extraction.rowValues,
      accountTitle: app.accountTitle,
      customerName: app.customerName,
      incomeStatus: app.incomeStatus,
    })),
    { mode: "joint-minor-eos" }
  );
  assert.equal(jointPackets.length, 2, "Must detect 2 separate joint holders across pages");
  assert.equal(jointPackets[0].customerName, "ALI RAZA");
  assert.equal(jointPackets[1].customerName, "SANA ALI");
  assert.equal(jointPackets[0].values.title_of_account, "ALI & SANA");
  assert.equal(jointPackets[1].values.title_of_account, "ALI & SANA");
  assert.equal(jointPackets[0].values.funds_provider_name, "SANA ALI");
  assert.ok(
    jointPackets[0].values.source_of_income?.includes("Dependent on SANA ALI"),
    "Dependent joint holder must link source_of_income to funds provider"
  );

  // 12. Packet ZIP integrity, filename collision safety, XML 1.0 control-char stripping & self-closing cell safety
  const longApplicant = "MUHAMMAD_" + "A".repeat(140) + ".xlsx";
  const packetZip = await buildPacketZipBytes("4520247838 - REHANA KOUSAR", [
    { fileName: longApplicant, data: fillRes.buffer },
    { fileName: longApplicant, data: fillRes.buffer },
    { fileName: "CON.html", data: "<html><body>CON reserved name check</body></html>" },
  ]);
  assert.equal(packetZip.bytes[0], 0x50, "ZIP must start with P");
  assert.equal(packetZip.bytes[1], 0x4b, "ZIP must start with K");
  assert.equal(packetZip.fileCount, 3, "ZIP must include all 3 files without overwriting duplicates");
  const reloadedPacketZip = await JSZip.loadAsync(packetZip.bytes);
  const zipPaths = Object.keys(reloadedPacketZip.files).filter((k) => !reloadedPacketZip.files[k].dir);
  assert.equal(zipPaths.length, 3, "Reloaded ZIP must contain 3 distinct files");
  assert.ok(zipPaths.every((p) => p.endsWith(".xlsx") || p.endsWith(".html")), "Extensions must be preserved even on long names");
  assert.ok(zipPaths.some((p) => p.endsWith("/_CON.html")), "Windows reserved names like CON must be safely prefixed");

  // Self-closing <c r="A3" s="1"/> immediately before <c r="B3" t="s"><f>Data!E4</f><v>0</v></c> + invalid XML control chars
  const edgeZip = await JSZip.loadAsync(wbFixture.buffer);
  edgeZip.file(
    "xl/sharedStrings.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>OLD TITLE</t></si></sst>`
  );
  const edgeFormXml = (await edgeZip.file("xl/worksheets/sheet2.xml")!.async("string")).replace(
    `<c r="A3" t="inlineStr"><is><t>Title of Account</t></is></c>\n      <c r="B3" t="str"><f>Data!E4</f><v>OLD TITLE</v></c>`,
    `<c r="A3" s="1"/><c r="B3" t="s"><f>Data!E4</f><v>0</v></c>`
  );
  edgeZip.file("xl/worksheets/sheet2.xml", edgeFormXml);
  const edgeBuf = await edgeZip.generateAsync({ type: "arraybuffer", compression: "DEFLATE", platform: "DOS" });
  const edgeAnalyzed = await analyzeExcelWorkbook("Edge_Test.xlsx", edgeBuf, effectiveTemplate);
  const edgeFill = await fillWorkbookSurgically({
    profile: edgeAnalyzed,
    sourceBuffer: edgeBuf,
    extractedValues: {
      ...aofExt.rowValues,
      title_of_account: "TANZEELA\x00\x0B\x1F RANI",
    },
    mode: "update",
    template: effectiveTemplate,
  });
  const edgeOutZip = await JSZip.loadAsync(edgeFill.buffer);
  const edgeOutSheet1 = await edgeOutZip.file("xl/worksheets/sheet1.xml")!.async("string");
  const edgeOutSheet2 = await edgeOutZip.file("xl/worksheets/sheet2.xml")!.async("string");
  assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(edgeOutSheet1), "XML 1.0 control characters must be stripped from filled .xlsx XML");
  assert.ok(edgeOutSheet1.includes("TANZEELA RANI"), "Sanitized account title must be written cleanly into sheet1.xml");
  assert.ok(
    edgeOutSheet2.includes(`<c r="A3" s="1"/><c r="B3"><f>Data!E4</f></c>`),
    `Self-closing cell A3 must remain intact and t="s" + stale <v> must be stripped cleanly from B3; meta=${JSON.stringify({ updated: edgeFill.updatedCells, sheet: edgeFill.sheetName, master: edgeAnalyzed.masterSheetName, sheets: edgeAnalyzed.sheets.map((s) => [s.name, s.xmlPath]) })} got: ${edgeOutSheet2}`
  );

  // Suite 13: Differing banking labels (Expected Monthly Debit Amount <-> Expected Monthly Turnover), bilingual Branch, Transaction Count rejection
  const debitAmountMatch = explainFieldToLabel(
    "monthly_income",
    "Expected Monthly Turnover",
    ["expected monthly turnover", "turnover", "monthly income"],
    "Expected Monthly Debit Amount"
  );
  assert.ok(
    debitAmountMatch.score >= 70,
    `Expected Monthly Debit Amount must match monthly_income / turnover with high confidence; got score ${debitAmountMatch.score}`
  );

  const creditTurnoverMatch = explainFieldToLabel(
    "monthly_income",
    "Expected Monthly Turnover",
    ["expected monthly turnover", "turnover", "monthly income"],
    "Expected Monthly Credit Turnover"
  );
  assert.ok(
    creditTurnoverMatch.score >= 70,
    `Expected Monthly Credit Turnover must match monthly_income / turnover; got score ${creditTurnoverMatch.score}`
  );

  // Transaction count (e.g. Expected No. of Credit Transactions: 13) must NEVER match monthly_income, religion, or other fields
  assert.equal(
    isPairAllowedForRule("monthly_income", "Expected No. of Credit Transactions", "13", "FINANCIAL"),
    false,
    "Transaction count label must never match monthly_income / turnover"
  );
  assert.equal(
    isPairAllowedForRule("religion", "Expected No. of Credit Transactions", "13", "FINANCIAL"),
    false,
    "Transaction count label must never match religion"
  );

  // Bilingual Branch label "Branch برانچ" must match branch_code and branch_name
  assert.equal(
    isPairAllowedForRule("branch_code", "Branch برانچ", "1894 - CHOWK AZAM", "HEADER"),
    true,
    "Bilingual branch label must match branch_code"
  );
  assert.equal(
    isPairAllowedForRule("branch_name", "Branch برانچ", "1894 - CHOWK AZAM", "HEADER"),
    true,
    "Bilingual branch label must match branch_name"
  );

  // Country of birth & Country of Residence / Tax Residency
  const cobMatch = explainFieldToLabel(
    "country_of_birth",
    "Country of Birth",
    ["country of birth", "cob"],
    "Country of Birth"
  );
  assert.ok(cobMatch.score >= 80, `Country of Birth must match country_of_birth; got score ${cobMatch.score}`);

  const corMatch = explainFieldToLabel(
    "country_of_residence",
    "Country of Residence",
    ["country of residence", "residence country", "tax residency"],
    "Country of Tax Residency"
  );
  assert.ok(corMatch.score >= 75, `Country of Tax Residency must match country_of_residence; got score ${corMatch.score}`);

  console.log("ALL_CORE_TESTS_PASSED (13 suites)");
}

runAsyncSuites().catch((err) => {
  console.error("TEST_SUITE_FAILED:", err);
  process.exit(1);
});

