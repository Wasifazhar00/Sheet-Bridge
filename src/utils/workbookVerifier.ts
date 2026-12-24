import JSZip from "jszip";
import type {
  CustomSynonymEntry,
  SheetTemplate,
  WorkbookProfile,
} from "../types";
import { parseFlexibleDate } from "./validation";
import {
  parseInlineLabelValueCell,
  type CellWriteAudit,
  type SurgicalFillResult,
} from "./workbookSurgicalFill";

export type RiskSeverity = "ok" | "warning" | "error";

export interface VerifiedCellCheck {
  sheetName: string;
  cellRef: string;
  layoutKind: CellWriteAudit["layoutKind"];
  matchedLabel: string;
  fieldKey: string;
  expectedValue: string;
  readBackValue: string;
  matchConfidence: number;
  matchReason: string;
  status: RiskSeverity;
  note: string;
}

export interface SheetPrintPreservationCheck {
  sheetName: string;
  role: "master" | "form" | "other";
  xmlByteIdentical: boolean;
  pageSetupPreserved: boolean;
  pageMarginsPreserved: boolean;
  printOptionsPreserved: boolean;
  printAreaBefore: string;
  printAreaAfter: string;
  printAreaPreserved: boolean;
  paperOrientationSummary: string;
}

export interface WorkbookVerificationReport {
  verifiedAt: string;
  workbookName: string;
  masterSheetName: string;
  targetRow: number;
  mode: "append" | "update";
  totalWrittenCells: number;
  tableCellsCount: number;
  inlineLabelCellsCount: number;
  pairSlotsCount: number;
  formCellsUpdated: number;
  exactReadBackMatches: number;
  mismatches: VerifiedCellCheck[];
  riskyAssignments: VerifiedCellCheck[];
  allCellChecks: VerifiedCellCheck[];
  skippedFormulaCells: CellWriteAudit[];
  unmappedPdfFields: { key: string; label: string; value: string }[];
  printChecks: SheetPrintPreservationCheck[];
  allFormSheetsByteIdentical: boolean;
  allPrintAreasPreserved: boolean;
  overallStatus: "pass" | "warning" | "error";
  headline: string;
}

const XML_ENTITIES: Record<string, string> = {
  "&amp;": "&",
  "&lt;": "<",
  "&gt;": ">",
  "&quot;": '"',
  "&apos;": "'",
};

function decodeEntities(s: string): string {
  return s
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _m;
    })
    .replace(/&#(\d+);/g, (_m, dec) => {
      const code = parseInt(dec, 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _m;
    })
    .replace(/&(amp|lt|gt|quot|apos);/g, (m) => XML_ENTITIES[m] ?? m);
}

async function readSharedStringsMap(zip: JSZip): Promise<string[]> {
  const sstXml = await zip.file("xl/sharedStrings.xml")?.async("string");
  if (!sstXml) return [];
  const items: string[] = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/gi;
  let m: RegExpExecArray | null;
  while ((m = siRe.exec(sstXml)) !== null) {
    const tParts = m[1].match(/<t[^>]*>([\s\S]*?)<\/t>/gi) ?? [];
    items.push(decodeEntities(tParts.map((tp) => tp.replace(/<\/?t[^>]*>/gi, "")).join("")));
  }
  return items;
}

function readCellTextFromXml(
  sheetXml: string,
  cellRef: string,
  sharedStrings: string[]
): string {
  const rowMatch = cellRef.match(/(\d+)$/);
  if (!rowMatch) return "";
  const rowNum = rowMatch[1];
  const rowRe = new RegExp(`<row\\b[^>]*\\br="${rowNum}"[^>]*>([\\s\\S]*?)</row>`, "i");
  const rMatch = sheetXml.match(rowRe);
  if (!rMatch) return "";
  const cellRe = new RegExp(`<c\\b[^>]*\\br="${cellRef}"[^>]*(?:/>|>[\\s\\S]*?</c>)`, "i");
  const cMatch = rMatch[1].match(cellRe);
  if (!cMatch) return "";
  const full = cMatch[0];
  if (/\bt="s"/i.test(full)) {
    const v = full.match(/<v>(\d+)<\/v>/i);
    if (v) return (sharedStrings[parseInt(v[1], 10)] ?? "").trim();
  }
  const t = full.match(/<t[^>]*>([\s\S]*?)<\/t>/i);
  if (t) return decodeEntities(t[1]).trim();
  const v = full.match(/<v>([\s\S]*?)<\/v>/i);
  return v ? decodeEntities(v[1]).trim() : "";
}

function extractPrintAreasBySheet(workbookXml: string | undefined): Map<string, string> {
  const map = new Map<string, string>();
  if (!workbookXml) return map;

  // Map 0-based localSheetId -> sheet name
  const sheetNames: string[] = [];
  const sheetTags = workbookXml.match(/<sheet\b[^>]*\/?>/gi) ?? [];
  for (const tag of sheetTags) {
    const nm = tag.match(/\bname="([^"]*)"/i)?.[1];
    if (nm) sheetNames.push(decodeEntities(nm));
  }

  const defRe = /<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/gi;
  let m: RegExpExecArray | null;
  while ((m = defRe.exec(workbookXml)) !== null) {
    const attrs = m[1];
    const body = decodeEntities(m[2].trim());
    if (!/\bname="_xlnm\.Print_Area"/i.test(attrs)) continue;
    const localIdStr = attrs.match(/\blocalSheetId="(\d+)"/i)?.[1];
    if (localIdStr !== undefined) {
      const nm = sheetNames[parseInt(localIdStr, 10)];
      if (nm) map.set(nm, body);
    }
  }
  return map;
}

function extractTag(xml: string, tagName: string): string {
  return (
    xml.match(new RegExp(`<${tagName}\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${tagName}>)`, "i"))?.[0] ?? ""
  );
}

function describePageSetup(tag: string): string {
  if (!tag) return "Excel default";
  const paperCode = tag.match(/\bpaperSize="(\d+)"/i)?.[1];
  const paper = paperCode === "1" ? "Letter" : paperCode === "5" ? "Legal" : paperCode === "9" ? "A4" : paperCode ? `Paper#${paperCode}` : "Default";
  const orient = tag.match(/\borientation="([^"]+)"/i)?.[1] || "portrait";
  const scale = tag.match(/\bscale="(\d+)"/i)?.[1];
  const fitW = tag.match(/\bfitToWidth="(\d+)"/i)?.[1];
  const fitH = tag.match(/\bfitToHeight="(\d+)"/i)?.[1];
  const fit = fitW || fitH ? ` · Fit ${fitW ?? "auto"}x${fitH ?? "auto"}` : scale ? ` · ${scale}%` : "";
  return `${paper} ${orient}${fit}`;
}

/**
 * Semantic sanity check to catch wrong-field fills (e.g. CNIC digits in a Name cell,
 * Date inside a Mobile cell, Account # inside CNIC, or Father/Mother swap hints).
 */
function checkSemanticValueFit(fieldKey: string, value: string, label: string): { status: RiskSeverity; note: string } {
  const fk = fieldKey.toLowerCase();
  const lbl = label.toLowerCase();
  const coreVal = (() => {
    const inline = parseInlineLabelValueCell(value);
    return inline && inline.value ? inline.value.trim() : value.trim();
  })();

  if (!coreVal) {
    return { status: "warning", note: "Written value is empty." };
  }

  const digits = coreVal.replace(/\D/g, "");
  const looksLikeCnic = /^\d{5}-?\d{7}-?\d$/.test(coreVal.replace(/\s+/g, ""));
  const looksLikeIban = /^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(coreVal.replace(/\s+/g, ""));
  const looksLikeDate = Boolean(parseFlexibleDate(coreVal)) || /^life\s*time$/i.test(coreVal);
  const looksLikePureDigits = /^\d{6,}$/.test(coreVal.replace(/[\s-]/g, ""));

  if ((fk.includes("name") || fk.includes("title")) && (looksLikeCnic || looksLikeIban || looksLikeDate || looksLikePureDigits)) {
    return {
      status: "error",
      note: `Looks like an ID/number/date inside a name/title field ("${label}").`,
    };
  }

  if ((fk === "identity_no" || fk.includes("cnic")) && !fk.includes("date") && !fk.includes("issue") && !fk.includes("expiry")) {
    if (digits.length !== 13) {
      return { status: "warning", note: `CNIC cell has ${digits.length} digits (expected 13).` };
    }
  }

  if (fk === "iban" && !looksLikeIban) {
    return { status: "warning", note: "IBAN format does not look valid." };
  }

  if ((fk === "mobile_no" || fk.includes("contact") || fk.includes("phone")) && (looksLikeDate || /[A-Za-z]{3,}/.test(coreVal))) {
    return { status: "error", note: `Text/date detected inside phone field ("${label}").` };
  }

  if ((fk.includes("date") || fk === "date_of_birth") && !looksLikeDate) {
    return { status: "warning", note: `Value does not look like a date inside "${label}".` };
  }

  // Anti-swap label check
  if (/(father|husband)/.test(lbl) && fk.includes("mother")) {
    return { status: "error", note: "Mother field mapped to a Father/Husband cell label!" };
  }
  if (/mother/.test(lbl) && /(father|husband)/.test(fk)) {
    return { status: "error", note: "Father/Husband field mapped to a Mother cell label!" };
  }
  if (/present|current|mailing/.test(lbl) && fk.includes("permanent")) {
    return { status: "error", note: "Permanent Address mapped to a Present Address cell!" };
  }
  if (/permanent/.test(lbl) && /(present|current|mailing)/.test(fk)) {
    return { status: "error", note: "Present Address mapped to a Permanent Address cell!" };
  }
  if (/issue/.test(lbl) && fk.includes("expiry")) {
    return { status: "error", note: "Expiry Date mapped to an Issue Date cell!" };
  }
  if (/expir/.test(lbl) && fk.includes("issue")) {
    return { status: "error", note: "Issue Date mapped to an Expiry Date cell!" };
  }
  if (/(kin|nominee|emergency)/.test(lbl) && !/(kin|nominee)/.test(fk)) {
    return { status: "error", note: "Applicant field mapped to a Next of Kin / Nominee cell!" };
  }
  if (!/(kin|nominee|emergency)/.test(lbl) && /(kin|nominee)/.test(fk)) {
    return { status: "error", note: "Next of Kin / Nominee field mapped to a primary applicant cell!" };
  }

  return { status: "ok", note: "Verified exact read-back & semantic fit." };
}

export async function verifyWorkbookFill(params: {
  profile: WorkbookProfile;
  sourceBuffer: ArrayBuffer;
  fillResult: SurgicalFillResult;
  extractedValues: Record<string, string>;
  template?: SheetTemplate;
  customSynonyms?: CustomSynonymEntry[];
}): Promise<WorkbookVerificationReport> {
  const { profile, sourceBuffer, fillResult, extractedValues, template } = params;

  const [origZip, outZip] = await Promise.all([
    JSZip.loadAsync(sourceBuffer.slice(0)),
    JSZip.loadAsync(fillResult.buffer.slice(0)),
  ]);

  const [outShared, origWbXml, outWbXml] = await Promise.all([
    readSharedStringsMap(outZip),
    origZip.file("xl/workbook.xml")?.async("string"),
    outZip.file("xl/workbook.xml")?.async("string"),
  ]);

  const origPrintAreas = extractPrintAreasBySheet(origWbXml);
  const outPrintAreas = extractPrintAreasBySheet(outWbXml);

  // 1) Read-back every written cell from the REAL generated .xlsx and run semantic checks
  const xmlCache = new Map<string, string>();
  const allCellChecks: VerifiedCellCheck[] = [];
  const mismatches: VerifiedCellCheck[] = [];
  const riskyAssignments: VerifiedCellCheck[] = [];
  let exactReadBackMatches = 0;

  for (const ch of fillResult.writtenChanges) {
    const sheetInfo = profile.sheets.find((s) => s.name === ch.sheetName);
    let sheetXml = sheetInfo ? xmlCache.get(sheetInfo.xmlPath) : undefined;
    if (sheetInfo && sheetXml === undefined) {
      sheetXml = (await outZip.file(sheetInfo.xmlPath)?.async("string")) ?? "";
      xmlCache.set(sheetInfo.xmlPath, sheetXml);
    }

    const readBack = sheetXml ? readCellTextFromXml(sheetXml, ch.cellRef, outShared) : "";
    const exactMatch = readBack.trim() === ch.newValue.trim();
    if (exactMatch) exactReadBackMatches += 1;

    const sem = checkSemanticValueFit(ch.fieldKey, ch.newValue, ch.matchedLabel);
    const status: RiskSeverity = !exactMatch
      ? "error"
      : sem.status === "error"
      ? "error"
      : sem.status === "warning" || ch.matchConfidence < 80
      ? "warning"
      : "ok";

    const note = !exactMatch
      ? `Read-back mismatch: expected "${ch.newValue}", found "${readBack || "(blank)"}".`
      : ch.matchConfidence < 80 && sem.status === "ok"
      ? `Moderate label match (${ch.matchConfidence}%) — double-check "${ch.matchedLabel}".`
      : sem.note;

    const entry: VerifiedCellCheck = {
      sheetName: ch.sheetName,
      cellRef: ch.cellRef,
      layoutKind: ch.layoutKind,
      matchedLabel: ch.matchedLabel,
      fieldKey: ch.fieldKey,
      expectedValue: ch.newValue,
      readBackValue: readBack,
      matchConfidence: ch.matchConfidence,
      matchReason: ch.matchReason,
      status,
      note,
    };

    allCellChecks.push(entry);
    if (!exactMatch) mismatches.push(entry);
    if (status === "error" || status === "warning") riskyAssignments.push(entry);
  }

  // 2) Byte-for-byte Form Sheet & Print Settings / Print Area preservation check
  const printChecks: SheetPrintPreservationCheck[] = [];
  for (const sheet of profile.sheets) {
    const [origXml, outXml] = await Promise.all([
      origZip.file(sheet.xmlPath)?.async("string"),
      outZip.file(sheet.xmlPath)?.async("string"),
    ]);
    const oXml = origXml ?? "";
    const nXml = outXml ?? "";
    const xmlByteIdentical = oXml === nXml;
    const pageSetupPreserved = extractTag(oXml, "pageSetup") === extractTag(nXml, "pageSetup");
    const pageMarginsPreserved = extractTag(oXml, "pageMargins") === extractTag(nXml, "pageMargins");
    const printOptionsPreserved = extractTag(oXml, "printOptions") === extractTag(nXml, "printOptions");
    const printAreaBefore = origPrintAreas.get(sheet.name) ?? "";
    const printAreaAfter = outPrintAreas.get(sheet.name) ?? "";
    const printAreaPreserved = printAreaBefore === printAreaAfter;

    printChecks.push({
      sheetName: sheet.name,
      role: sheet.role,
      xmlByteIdentical,
      pageSetupPreserved,
      pageMarginsPreserved,
      printOptionsPreserved,
      printAreaBefore,
      printAreaAfter,
      printAreaPreserved,
      paperOrientationSummary: describePageSetup(extractTag(nXml, "pageSetup")),
    });
  }

  const formChecks = printChecks.filter((p) => p.role === "form");
  const allFormSheetsByteIdentical = formChecks.every((p) => p.xmlByteIdentical);
  const allPrintAreasPreserved = printChecks.every(
    (p) => p.printAreaPreserved && p.pageSetupPreserved && p.pageMarginsPreserved && p.printOptionsPreserved
  );

  // 3) Identify extracted PDF fields that had no target slot inside the Data sheet
  const writtenKeys = new Set(fillResult.writtenChanges.map((c) => c.fieldKey));
  const unmappedPdfFields: { key: string; label: string; value: string }[] = [];
  for (const [k, v] of Object.entries(extractedValues)) {
    const val = (v ?? "").trim();
    if (!val || writtenKeys.has(k)) continue;
    const tplField = template?.fields.find((f) => f.key === k);
    unmappedPdfFields.push({
      key: k,
      label: tplField?.label || k.replace(/_/g, " "),
      value: val,
    });
  }

  const hasErrors =
    mismatches.length > 0 ||
    !allFormSheetsByteIdentical ||
    !allPrintAreasPreserved ||
    riskyAssignments.some((r) => r.status === "error");
  const hasWarnings = riskyAssignments.some((r) => r.status === "warning");

  const overallStatus = hasErrors ? "error" : hasWarnings ? "warning" : "pass";
  const headline = hasErrors
    ? `Found ${mismatches.length + riskyAssignments.filter((r) => r.status === "error").length} issue(s) to fix before printing.`
    : hasWarnings
    ? `All ${exactReadBackMatches}/${fillResult.writtenChanges.length} cells verified; ${riskyAssignments.length} item(s) to double-check.`
    : `Passed: ${exactReadBackMatches}/${fillResult.writtenChanges.length} cells verified, all ${formChecks.length} form sheets & print areas untouched.`;

  return {
    verifiedAt: new Date().toISOString(),
    workbookName: profile.fileName,
    masterSheetName: fillResult.sheetName,
    targetRow: fillResult.rowNumber,
    mode: fillResult.mode,
    totalWrittenCells: fillResult.writtenChanges.length,
    tableCellsCount: fillResult.writtenChanges.filter((c) => c.layoutKind === "table-column").length,
    inlineLabelCellsCount: fillResult.inlineLabelCellsUpdated,
    pairSlotsCount: fillResult.pairSlotsUpdated,
    formCellsUpdated: fillResult.formCellsUpdated,
    exactReadBackMatches,
    mismatches,
    riskyAssignments,
    allCellChecks,
    skippedFormulaCells: fillResult.skippedCells,
    unmappedPdfFields,
    printChecks,
    allFormSheetsByteIdentical,
    allPrintAreasPreserved,
    overallStatus,
    headline,
  };
}

export interface VerifierChatMessage {
  id: string;
  role: "assistant" | "user";
  text: string;
  highlights?: { badge: string; detail: string; status: RiskSeverity }[];
  timestamp: string;
}

/**
 * 100% offline Mini Verifier Chatbot engine specific to the loaded PDF & Excel workbook.
 * Answers questions about filled cells, Label:Value cells, wrong-field risks, form links,
 * missing PDF fields, and Print Area / layout preservation — zero internet, zero API keys.
 */
export function answerVerifierChatQuestion(
  rawQuestion: string,
  report: WorkbookVerificationReport | null,
  profile: WorkbookProfile | null,
  extractedValues: Record<string, string>
): VerifierChatMessage {
  const q = rawQuestion.trim().toLowerCase();
  const makeMsg = (
    text: string,
    highlights?: VerifierChatMessage["highlights"]
  ): VerifierChatMessage => ({
    id: `msg-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    role: "assistant",
    text,
    highlights,
    timestamp: new Date().toISOString(),
  });

  if (!profile) {
    return makeMsg("Please upload or load an Excel workbook (.xlsx) first so I can inspect your Data sheet, form links, and print settings.");
  }

  if (!report) {
    return makeMsg(
      'Click "Test Fill & Verify" above so I can run a safe in-memory fill on your workbook, re-read every changed cell, and verify all form sheets and print areas.'
    );
  }

  // 1) Print Area / Layout preservation questions
  if (/(print|area|margin|orient|paper|layout|unchanged|untouched|page\s*setup|visual)/.test(q)) {
    const formChecks = report.printChecks.filter((p) => p.role === "form");
    const targetSheet = formChecks.find((p) => q.includes(p.sheetName.toLowerCase()));
    const list = targetSheet ? [targetSheet] : formChecks.slice(0, 12);
    const highlights = list.map((p) => ({
      badge: p.sheetName,
      detail: `${p.paperOrientationSummary} · Print Area: ${p.printAreaAfter || "Full sheet"} · ${
        p.xmlByteIdentical ? "Byte-identical" : "Modified"
      }`,
      status: (p.xmlByteIdentical && p.printAreaPreserved && p.pageSetupPreserved ? "ok" : "error") as RiskSeverity,
    }));
    const msg =
      report.allFormSheetsByteIdentical && report.allPrintAreasPreserved
        ? `All ${formChecks.length} form sheet(s) are 100% byte-for-byte untouched. Saved paper size, orientation, margins, scaling, and Print Areas are fully preserved with zero visual changes.`
        : `Attention: some sheet XML or print settings differed. Check the highlighted items below.`;
    return makeMsg(msg, highlights);
  }

  // 2) Label:Value cells & multi-pair rows
  if (/(label\s*[:\s]\s*value|inline|pair|colon|multiple\s*label)/.test(q)) {
    const special = report.allCellChecks.filter(
      (c) => c.layoutKind === "inline-label-value" || c.layoutKind === "row-label-value-pair"
    );
    if (special.length === 0) {
      return makeMsg(
        `No inline "Label: Value" cells or multi-pair rows needed updating inside "${report.masterSheetName}". Standard table filling updated ${report.tableCellsCount} column cell(s) in row ${report.targetRow}.`
      );
    }
    return makeMsg(
      `Found and filled ${report.inlineLabelCellsCount} inline "Label: Value" cell(s) and ${report.pairSlotsCount} row Label|Value pair cell(s) inside "${report.masterSheetName}":`,
      special.slice(0, 14).map((c) => ({
        badge: `${c.sheetName}!${c.cellRef}`,
        detail: `${c.matchedLabel} → "${c.readBackValue}" (${c.matchConfidence}%)`,
        status: c.status,
      }))
    );
  }

  // 3) Errors, mismatches, risky / wrong field checks
  if (/(error|wrong|risk|warn|problem|issue|mismatch|swap|mistake|bad|check\s*all|verify)/.test(q)) {
    if (report.mismatches.length === 0 && report.riskyAssignments.length === 0) {
      return makeMsg(
        `Looks great! ${report.exactReadBackMatches}/${report.totalWrittenCells} filled cells read back identically from the .xlsx, zero wrong-field swaps were detected, and all form sheets & print areas stayed untouched.`,
        report.allCellChecks.slice(0, 8).map((c) => ({
          badge: `${c.cellRef}`,
          detail: `${c.matchedLabel}: "${c.readBackValue}"`,
          status: "ok" as RiskSeverity,
        }))
      );
    }
    return makeMsg(
      `Found ${report.mismatches.length} read-back mismatch(es) and ${report.riskyAssignments.length} risky item(s) to review:`,
      report.riskyAssignments.slice(0, 12).map((c) => ({
        badge: `${c.cellRef} (${c.matchedLabel})`,
        detail: `${c.note} Value: "${c.readBackValue}"`,
        status: c.status,
      }))
    );
  }

  // 4) Missing / unmapped PDF fields (distinguish protected formulas from truly unmapped fields)
  if (/(missing|unmapped|skip|not\s*filled|left\s*out|empty)/.test(q)) {
    if (report.unmappedPdfFields.length === 0) {
      return makeMsg(`Every extracted PDF field with a value was matched and filled into "${report.masterSheetName}".`);
    }
    const protectedByKey = new Map(report.skippedFormulaCells.map((s) => [s.fieldKey, s]));
    const protectedCount = report.unmappedPdfFields.filter((u) => protectedByKey.has(u.key)).length;
    const summaryNote =
      protectedCount > 0
        ? ` (${protectedCount} skipped because the target cell holds a protected formula)`
        : "";
    return makeMsg(
      `${report.unmappedPdfFields.length} extracted PDF field(s) were not overwritten in "${report.masterSheetName}"${summaryNote}:`,
      report.unmappedPdfFields.slice(0, 12).map((u) => {
        const prot = protectedByKey.get(u.key);
        return {
          badge: u.label,
          detail: prot
            ? `Protected formula at ${prot.cellRef} (PDF: "${u.value}")`
            : `No matching slot — PDF value: "${u.value}"`,
          status: (prot ? "ok" : "warning") as RiskSeverity,
        };
      })
    );
  }

  // 5) Formula links / trace questions
  if (/(formula|link|trace|protect|safe)/.test(q)) {
    const master = profile.sheets.find((s) => s.name === profile.masterSheetName);
    const linked = (master?.columns || []).filter((c) => c.tracedFormLabels && c.tracedFormLabels.length > 0);
    if (linked.length === 0) {
      return makeMsg(
        `${report.skippedFormulaCells.length} formula cell(s) were protected from overwriting. Your linked form sheets remain strictly read-only.`
      );
    }
    return makeMsg(
      `${linked.length} column(s) in "${profile.masterSheetName}" feed formulas on your form sheets (and ${report.skippedFormulaCells.length} formula cell(s) were protected):`,
      linked.slice(0, 12).map((c) => ({
        badge: `${c.letter} (${c.header})`,
        detail: `Used by: ${c.tracedFormLabels!.slice(0, 3).join(", ")}`,
        status: "ok" as RiskSeverity,
      }))
    );
  }

  // 6) Specific field lookup (e.g. "where does CNIC go?", "check father name", "mobile")
  const tokens = q
    .replace(/(where|does|go|check|show|find|what|is|the|for|in|my|excel|pdf|cell|value|filled|\?)/g, " ")
    .split(/\s+/)
    .map((t) => t.trim())
    .filter((t) => t.length >= 2);

  if (tokens.length > 0) {
    const hits = report.allCellChecks.filter((c) => {
      const hay = `${c.matchedLabel} ${c.fieldKey} ${c.readBackValue} ${c.cellRef}`.toLowerCase();
      return tokens.some((t) => hay.includes(t));
    });
    if (hits.length > 0) {
      return makeMsg(
        `Matched ${hits.length} filled cell(s) for "${tokens.join(" ")}":`,
        hits.slice(0, 10).map((c) => ({
          badge: `${c.sheetName}!${c.cellRef}`,
          detail: `${c.matchedLabel} = "${c.readBackValue}" (${c.matchReason}, ${c.matchConfidence}%)`,
          status: c.status,
        }))
      );
    }

    const pdfHit = Object.entries(extractedValues).find(([k, v]) => {
      const hay = `${k} ${v}`.toLowerCase();
      return v.trim() && tokens.some((t) => hay.includes(t));
    });
    if (pdfHit) {
      return makeMsg(
        `Found "${pdfHit[0].replace(/_/g, " ")}" in the PDF with value "${pdfHit[1]}", but no matching column or Label:Value slot was found inside "${report.masterSheetName}".`
      );
    }
  }

  // 7) Friendly summary fallback
  return makeMsg(
    `${report.headline} Filled ${report.totalWrittenCells} cell(s) in "${report.masterSheetName}" (${report.tableCellsCount} table, ${report.inlineLabelCellsCount} Label:Value, ${report.pairSlotsCount} row pairs). Ask me about any field (e.g. "check CNIC", "father name"), "Label:Value cells", "risky fields", "missing fields", or "print area".`
  );
}
