import * as XLSX from "xlsx";

/**
 * Creates a completely fictional sample multi-sheet Excel workbook in memory
 * (Master_Data + formula-linked Summary_Form + Checklist_Form) with Excel-defined
 * print setup metadata so users can safely test extraction, read-only form preservation,
 * and Excel print-style PDF previews offline with zero real customer data.
 */
export function createSampleBankingWorkbook(): File {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Master Data Sheet (100% fictional placeholder record)
  const masterAoa = [
    ["Account Number", "IBAN", "CIF No", "Title of Account", "Father Name", "CNIC", "Mobile No", "Date of Birth", "Present City", "Account Type", "Reference Officer"],
    ["1000000001", "XX00DEMO0000001000000001", "90000001", "SAMPLE APPLICANT ONE", "SAMPLE FATHER NAME", "00000-0000000-0", "0300-0000000", "1990-01-01", "SAMPLE CITY", "Standard Account", "DEMO OFFICER"],
  ];
  const masterWs = XLSX.utils.aoa_to_sheet(masterAoa);
  masterWs["!cols"] = [
    { wch: 16 }, { wch: 28 }, { wch: 12 }, { wch: 24 }, { wch: 22 },
    { wch: 18 }, { wch: 16 }, { wch: 14 }, { wch: 16 }, { wch: 22 }, { wch: 18 },
  ];
  masterWs["!margins"] = { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.25, footer: 0.25 };
  XLSX.utils.book_append_sheet(wb, masterWs, "Master_Data");

  // Sheet 2: Formula-linked Summary Form (auto-updates from Master_Data, kept strictly read-only!)
  const summaryWs = XLSX.utils.aoa_to_sheet([
    ["SUMMARY FORM (AUTO-LINKED)", ""],
    ["", ""],
    ["Reference / Account No", { f: "INDEX(Master_Data!A:A,COUNTA(Master_Data!A:A))" }],
    ["IBAN", { f: "INDEX(Master_Data!B:B,COUNTA(Master_Data!A:A))" }],
    ["ID / CIF No", { f: "INDEX(Master_Data!C:C,COUNTA(Master_Data!A:A))" }],
    ["Full Name / Title", { f: "INDEX(Master_Data!D:D,COUNTA(Master_Data!A:A))" }],
    ["Father / Guardian Name", { f: "INDEX(Master_Data!E:E,COUNTA(Master_Data!A:A))" }],
    ["National ID", { f: "INDEX(Master_Data!F:F,COUNTA(Master_Data!A:A))" }],
    ["Mobile No", { f: "INDEX(Master_Data!G:G,COUNTA(Master_Data!A:A))" }],
    ["City", { f: "INDEX(Master_Data!I:I,COUNTA(Master_Data!A:A))" }],
  ]);
  summaryWs["!cols"] = [{ wch: 24 }, { wch: 34 }];
  summaryWs["!margins"] = { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.25, footer: 0.25 };
  XLSX.utils.book_append_sheet(wb, summaryWs, "Summary_Form");

  // Sheet 3: Formula-linked Checklist Form (landscape-friendly layout)
  const checklistWs = XLSX.utils.aoa_to_sheet([
    ["VERIFICATION CHECKLIST FORM", "", "", ""],
    ["", "", "", ""],
    ["Full Name", { f: "INDEX(Master_Data!D:D,COUNTA(Master_Data!A:A))" }, "ID / CIF No", { f: "INDEX(Master_Data!C:C,COUNTA(Master_Data!A:A))" }],
    ["Reference No", { f: "INDEX(Master_Data!A:A,COUNTA(Master_Data!A:A))" }, "National ID", { f: "INDEX(Master_Data!F:F,COUNTA(Master_Data!A:A))" }],
    ["Mobile No", { f: "INDEX(Master_Data!G:G,COUNTA(Master_Data!A:A))" }, "City", { f: "INDEX(Master_Data!I:I,COUNTA(Master_Data!A:A))" }],
    ["Account Type", { f: "INDEX(Master_Data!J:J,COUNTA(Master_Data!A:A))" }, "Reference Officer", { f: "INDEX(Master_Data!K:K,COUNTA(Master_Data!A:A))" }],
  ]);
  checklistWs["!cols"] = [{ wch: 20 }, { wch: 28 }, { wch: 18 }, { wch: 26 }];
  checklistWs["!margins"] = { left: 0.4, right: 0.4, top: 0.45, bottom: 0.45, header: 0.2, footer: 0.2 };
  XLSX.utils.book_append_sheet(wb, checklistWs, "Checklist_Form");

  const out = XLSX.write(wb, { type: "array", bookType: "xlsx" }) as ArrayBuffer;
  return new File([out], "Sample_Forms_Workbook.xlsx", {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
