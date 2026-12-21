import * as XLSX from "xlsx";

/**
 * Creates a realistic sample multi-sheet personal banking Excel workbook in memory
 * (Master_Data + formula-linked AOF_Summary + KYC_Form with blank labeled slots)
 * so users can immediately test studying and filling a multi-sheet .xlsx file offline.
 */
export function createSampleBankingWorkbook(): File {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Master Data Sheet
  const masterAoa = [
    ["Account Number", "IBAN", "CIF No", "Account Title", "Father Name", "CNIC", "Mobile No", "Date of Birth", "Present City", "Account Type", "Opening Officer"],
    ["4520100001", "PK00NBPA0000004520100001", "25000011", "ALI HASSAN", "MUHAMMAD AKRAM", "32201-1111111-1", "03001234567", "1995-05-12", "LAYYAH", "NBP Choice Current Account", "WASIF AZHAR"],
  ];
  const masterWs = XLSX.utils.aoa_to_sheet(masterAoa);
  masterWs["!cols"] = [
    { wch: 16 }, { wch: 28 }, { wch: 12 }, { wch: 24 }, { wch: 20 },
    { wch: 18 }, { wch: 15 }, { wch: 14 }, { wch: 14 }, { wch: 30 }, { wch: 18 },
  ];
  XLSX.utils.book_append_sheet(wb, masterWs, "Master_Data");

  // Sheet 2: Formula-linked Print Form (auto-pulls from Master_Data, kept untouched!)
  const aofWs = XLSX.utils.aoa_to_sheet([
    ["ACCOUNT OPENING SUMMARY FORM", ""],
    ["", ""],
    ["Account Number", { f: "INDEX(Master_Data!A:A,COUNTA(Master_Data!A:A))" }],
    ["IBAN", { f: "INDEX(Master_Data!B:B,COUNTA(Master_Data!A:A))" }],
    ["CIF No", { f: "INDEX(Master_Data!C:C,COUNTA(Master_Data!A:A))" }],
    ["Account Title", { f: "INDEX(Master_Data!D:D,COUNTA(Master_Data!A:A))" }],
    ["Father Name", { f: "INDEX(Master_Data!E:E,COUNTA(Master_Data!A:A))" }],
    ["CNIC", { f: "INDEX(Master_Data!F:F,COUNTA(Master_Data!A:A))" }],
    ["Mobile No", { f: "INDEX(Master_Data!G:G,COUNTA(Master_Data!A:A))" }],
    ["City", { f: "INDEX(Master_Data!I:I,COUNTA(Master_Data!A:A))" }],
  ]);
  aofWs["!cols"] = [{ wch: 22 }, { wch: 32 }];
  XLSX.utils.book_append_sheet(wb, aofWs, "AOF_Print_Form");

  // Sheet 3: Standalone KYC Form Sheet with plain labeled empty slots
  const kycWs = XLSX.utils.aoa_to_sheet([
    ["KYC CHECKLIST FORM", "", "", ""],
    ["", "", "", ""],
    ["Customer Name", "", "CIF No", ""],
    ["Account Number", "", "CNIC", ""],
    ["Mobile No", "", "Occupation", ""],
    ["Present Address", "", "Monthly Income", ""],
  ]);
  kycWs["!cols"] = [{ wch: 20 }, { wch: 28 }, { wch: 18 }, { wch: 26 }];
  XLSX.utils.book_append_sheet(wb, kycWs, "KYC_Form");

  const out = XLSX.write(wb, { type: "array", bookType: "xlsx" }) as ArrayBuffer;
  return new File([out], "Banking_Forms_Workbook.xlsx", {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
