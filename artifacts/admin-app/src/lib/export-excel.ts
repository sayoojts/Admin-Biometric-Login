import ExcelJS from "exceljs";

interface BiometricRecord {
  date: string | null;
  empCode: string | null;
  name: string | null;
  inTime: string | null;
  outTime: string | null;
  workTime: string | null;
  overtime: string | null;
  lateIn: string | null;
  status: string | null;
  remark: string | null;
}

function parseDDMMYYYY(dateStr: string): Date {
  const [day, month, year] = dateStr.split("/").map(Number);
  return new Date(year, month - 1, day);
}

const DAY_NAMES = ["SUN", "MON", "TUE", "WED", "THU", "FRI", "SAT"];

// ── Cell background colours ───────────────────────────────────────────────────
const BG = {
  green:   "FF36A95C", // RGB(54, 169, 92)   — working day
  orange:  "FFFFA500", // RGB(255, 165, 0)   — SAT / SUN
  pink:    "FFE6B8AF", // RGB(230, 184, 175) — leave
  yellow:  "FFFFFF99", // holiday
  billing: "FF92D050", // billing days row
};

// ── Font text colours ─────────────────────────────────────────────────────────
const TEXT = {
  darkPink:  "FF843C28", // dark brick-red — readable on pink background
  darkGreen: "FF375623", // dark forest green — readable on billing green background
};

function solidFill(argb: string): ExcelJS.Fill {
  return { type: "pattern", pattern: "solid", fgColor: { argb } };
}

// ── Font definitions ──────────────────────────────────────────────────────────
// Row 6 & 7 data cells: Arial 10, non-bold
const FONT_DATA: Partial<ExcelJS.Font> = { name: "Arial", size: 10, bold: false, italic: false };

// Label column (col 1): bold + italic, Arial 10
const FONT_LABEL: Partial<ExcelJS.Font> = { name: "Arial", size: 10, bold: true, italic: true };

// Value column (col 2) for info + summary rows: non-bold, Arial 10
const FONT_VALUE: Partial<ExcelJS.Font> = { name: "Arial", size: 10, bold: false, italic: false };

// Total leave days — label bold+italic, value non-bold; both dark pink text
const FONT_LEAVE_LABEL: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: true, italic: true,
  color: { argb: TEXT.darkPink },
};
const FONT_LEAVE_VALUE: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: false, italic: false,
  color: { argb: TEXT.darkPink },
};

// Billing Days — label bold+italic, value non-bold; both dark green text
const FONT_BILLING_LABEL: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: true, italic: true,
  color: { argb: TEXT.darkGreen },
};
const FONT_BILLING_VALUE: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: false, italic: false,
  color: { argb: TEXT.darkGreen },
};

// ── Borders ───────────────────────────────────────────────────────────────────
const THIN: Partial<ExcelJS.Border> = { style: "thin" };

function applyOutsideBorder(
  sheet: ExcelJS.Worksheet,
  startRow: number,
  endRow: number,
  startCol: number,
  endCol: number,
) {
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startCol; c <= endCol; c++) {
      const border: Partial<ExcelJS.Borders> = {};
      if (r === startRow) border.top    = THIN;
      if (r === endRow)   border.bottom = THIN;
      if (c === startCol) border.left   = THIN;
      if (c === endCol)   border.right  = THIN;
      sheet.getCell(r, c).border = border;
    }
  }
}

// ── Value classification ──────────────────────────────────────────────────────
function getCellValue(record: BiometricRecord, date: Date): string {
  const status = record.status?.toUpperCase() ?? "";
  const dow = DAY_NAMES[date.getDay()];

  if (status === "WO") return dow === "SAT" ? "SAT" : "SUN";
  if (dow === "SAT") return "SAT";
  if (dow === "SUN") return "SUN";
  if (status === "HL" || status.includes("HOLIDAY")) return "Holiday";
  if (
    status === "A" ||
    status === "LV" ||
    status.includes("LEAVE") ||
    status.includes("ABSENT")
  ) return "Leave";
  if (record.inTime && record.inTime !== "--:--" && record.inTime !== "")
    return record.inTime;
  return "--";
}

// ── Main export ───────────────────────────────────────────────────────────────
export async function exportAttendanceExcel(
  records: BiometricRecord[],
  fromDateStr: string,
  toDateStr: string,
  positions?: Map<string, string>, // empCode → position
): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Admin Portal";

  const byEmployee = new Map<string, BiometricRecord[]>();
  for (const r of records) {
    const key = r.empCode ?? "UNKNOWN";
    if (!byEmployee.has(key)) byEmployee.set(key, []);
    byEmployee.get(key)!.push(r);
  }

  const allDates = [
    ...new Set(records.map((r) => r.date).filter(Boolean) as string[]),
  ].sort((a, b) => parseDDMMYYYY(a).getTime() - parseDDMMYYYY(b).getTime());

  for (const [, empRecords] of byEmployee) {
    const empName = empRecords[0]?.name ?? empRecords[0]?.empCode ?? "Employee";
    const sheetName = empName.replace(/[*?:/\\[\]]/g, "").slice(0, 31);
    const sheet = workbook.addWorksheet(sheetName);

    sheet.getColumn(1).width = 22;
    const lastDataCol = allDates.length + 1;
    for (let c = 2; c <= lastDataCol; c++) sheet.getColumn(c).width = 7;

    const byDate = new Map<string, BiometricRecord>();
    for (const r of empRecords) if (r.date) byDate.set(r.date, r);

    const firstDate = parseDDMMYYYY(allDates[0]);
    const monthName = firstDate.toLocaleString("en-US", { month: "long" });
    const year = firstDate.getFullYear();

    // ── Info rows 1-4: label bold+italic, value non-bold ──────────
    const empCode0 = empRecords[0]?.empCode ?? "";
    const position = positions?.get(empCode0) ?? undefined;

    const infoRows: [number, string, string | number | undefined][] = [
      [1, "Employee", empName],
      [2, "Position",  position],
      [3, "Year",      year],
      [4, "Month",     monthName],
    ];
    for (const [rowNum, label, value] of infoRows) {
      const c1 = sheet.getCell(rowNum, 1);
      c1.value = label;
      c1.font  = FONT_LABEL;
      if (value !== undefined) {
        const c2 = sheet.getCell(rowNum, 2);
        c2.value = value;
        c2.font  = FONT_VALUE;  // non-bold
      }
    }

    // ── Rows 6 & 7: green fill, Arial 10 non-bold ─────────────────
    for (let c = 2; c <= lastDataCol; c++) {
      for (const r of [6, 7]) {
        const cell = sheet.getCell(r, c);
        cell.fill      = solidFill(BG.green);
        cell.alignment = { horizontal: "center", vertical: "bottom" };
        cell.font      = { ...FONT_DATA };
      }
    }

    // "Date" / "Time" labels in col 1 — Arial 10 non-bold
    sheet.getCell(6, 1).value = "Date";
    sheet.getCell(6, 1).font  = { ...FONT_DATA };
    sheet.getCell(7, 1).value = "Time";
    sheet.getCell(7, 1).font  = { ...FONT_DATA };

    // Date numbers row 6
    allDates.forEach((dateStr, i) => {
      const cell = sheet.getCell(6, i + 2);
      cell.value = parseDDMMYYYY(dateStr).getDate();
      cell.font  = { ...FONT_DATA };
    });

    // Time values row 7 + colour overrides
    let workingDays = 0;
    let leaveDays   = 0;
    let holidays    = 0;

    allDates.forEach((dateStr, i) => {
      const date   = parseDDMMYYYY(dateStr);
      const record = byDate.get(dateStr);
      const col    = i + 2;
      const cell7  = sheet.getCell(7, col);
      const cell6  = sheet.getCell(6, col);

      if (!record) return;

      const val = getCellValue(record, date);
      cell7.value = val;
      cell7.font  = { ...FONT_DATA };  // always Arial 10 non-bold

      if (val === "SAT" || val === "SUN") {
        cell7.fill = solidFill(BG.orange);
        cell6.fill = solidFill(BG.orange);
      } else if (val === "Holiday") {
        cell7.fill = solidFill(BG.yellow);
        cell6.fill = solidFill(BG.yellow);
        holidays++;
      } else if (val === "Leave") {
        cell7.fill = solidFill(BG.pink);
        cell6.fill = solidFill(BG.pink);
        leaveDays++;
      } else if (val !== "--" && val !== "") {
        workingDays++;
      }
    });

    // Outside border on rows 6-7 block
    applyOutsideBorder(sheet, 6, 7, 2, lastDataCol);

    // ── Summary rows ──────────────────────────────────────────────
    // Row 9: Total working days — label bold+italic, value non-bold
    const r9l = sheet.getCell(9, 1);
    const r9v = sheet.getCell(9, 2);
    r9l.value = "Total working days";
    r9l.font  = FONT_LABEL;
    r9v.value = workingDays;
    r9v.font  = FONT_VALUE;

    // Row 10: Total leave days — dark pink text on pink fill, both cells
    const r10l = sheet.getCell(10, 1);
    const r10v = sheet.getCell(10, 2);
    r10l.value = "Total leave days";
    r10l.font  = FONT_LEAVE_LABEL;
    r10l.fill  = solidFill(BG.pink);
    r10v.value = leaveDays;
    r10v.font  = FONT_LEAVE_VALUE;
    r10v.fill  = solidFill(BG.pink);

    // Row 11: Total Holidays — label bold+italic, value non-bold
    const r11l = sheet.getCell(11, 1);
    const r11v = sheet.getCell(11, 2);
    r11l.value = "Total Holidays";
    r11l.font  = FONT_LABEL;
    r11v.value = holidays;
    r11v.font  = FONT_VALUE;

    // Row 13: Billing Days — dark green text on billing green fill, both cells
    const r13l = sheet.getCell(13, 1);
    const r13v = sheet.getCell(13, 2);
    r13l.value = "Billing Days";
    r13l.font  = FONT_BILLING_LABEL;
    r13l.fill  = solidFill(BG.billing);
    r13v.font  = FONT_BILLING_VALUE;
    r13v.fill  = solidFill(BG.billing);
  }

  // Trigger download
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a   = document.createElement("a");
  a.href    = url;
  a.download = `attendance_${fromDateStr.replace(/\//g, "-")}_to_${toDateStr.replace(/\//g, "-")}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
