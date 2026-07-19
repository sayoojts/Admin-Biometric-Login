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

// ── Colours ───────────────────────────────────────────────────────────────────
const COLOR = {
  green:   "FF36A95C", // RGB(54, 169, 92)   — working day
  orange:  "FFFFA500", // RGB(255, 165, 0)   — SAT / SUN
  pink:    "FFE6B8AF", // RGB(230, 184, 175) — leave
  yellow:  "FFFFFF99", // holiday
  billing: "FF92D050", // billing days row
};

function solidFill(argb: string): ExcelJS.Fill {
  return { type: "pattern", pattern: "solid", fgColor: { argb } };
}

// ── Fonts ─────────────────────────────────────────────────────────────────────
// Labels: Employee, Position, Year, Month, Total working days, Total Holidays,
//         Billing Days — bold + italic, Arial 10
const FONT_LABEL: Partial<ExcelJS.Font> = { name: "Arial", size: 10, bold: true, italic: true };

// Total leave days — same but pink font colour
const FONT_LEAVE_LABEL: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: true, italic: true,
  color: { argb: COLOR.pink },
};

// Date numbers and time values — Calibri 11, non-bold, non-italic
const FONT_DATA: Partial<ExcelJS.Font> = { name: "Calibri", size: 11, bold: false, italic: false };

// ── Borders ───────────────────────────────────────────────────────────────────
const THIN: Partial<ExcelJS.Border> = { style: "thin" };

/** Outside-only border around a rectangular block (mimics VBA xlEdge* approach). */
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

// ── Main export function ──────────────────────────────────────────────────────
export async function exportAttendanceExcel(
  records: BiometricRecord[],
  fromDateStr: string,
  toDateStr: string,
): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Admin Portal";

  // Group by employee
  const byEmployee = new Map<string, BiometricRecord[]>();
  for (const r of records) {
    const key = r.empCode ?? "UNKNOWN";
    if (!byEmployee.has(key)) byEmployee.set(key, []);
    byEmployee.get(key)!.push(r);
  }

  // Sorted unique dates
  const allDates = [
    ...new Set(records.map((r) => r.date).filter(Boolean) as string[]),
  ].sort((a, b) => parseDDMMYYYY(a).getTime() - parseDDMMYYYY(b).getTime());

  for (const [, empRecords] of byEmployee) {
    const empName = empRecords[0]?.name ?? empRecords[0]?.empCode ?? "Employee";
    const sheetName = empName.replace(/[*?:/\\[\]]/g, "").slice(0, 31);
    const sheet = workbook.addWorksheet(sheetName);

    // Column widths
    sheet.getColumn(1).width = 22;
    const lastDataCol = allDates.length + 1; // col 1 = label; data starts at col 2
    for (let c = 2; c <= lastDataCol; c++) sheet.getColumn(c).width = 7;

    // Date → record lookup
    const byDate = new Map<string, BiometricRecord>();
    for (const r of empRecords) if (r.date) byDate.set(r.date, r);

    const firstDate = parseDDMMYYYY(allDates[0]);
    const monthName = firstDate.toLocaleString("en-US", { month: "long" });
    const year = firstDate.getFullYear();

    // ── Info rows 1-4 ─────────────────────────────────────────────
    // Labels + values: bold + italic, Arial 10
    const infoRows: [number, string, string | number | undefined][] = [
      [1, "Employee", empName],
      [2, "Position",  undefined],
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
        c2.font  = FONT_LABEL;
      }
    }

    // ── Step 1: Paint ALL date columns green in rows 6 & 7 ────────
    for (let c = 2; c <= lastDataCol; c++) {
      for (const r of [6, 7]) {
        const cell = sheet.getCell(r, c);
        cell.fill      = solidFill(COLOR.green);
        cell.alignment = { horizontal: "center", vertical: "bottom" };
        cell.font      = { ...FONT_DATA }; // Calibri 11, non-bold
      }
    }

    // Row-label cells (col 1): "Date" and "Time" — Calibri 11, non-bold
    const labelDate = sheet.getCell(6, 1);
    labelDate.value = "Date";
    labelDate.font  = { ...FONT_DATA };

    const labelTime = sheet.getCell(7, 1);
    labelTime.value = "Time";
    labelTime.font  = { ...FONT_DATA };

    // ── Step 2: Write date numbers into row 6 (Calibri 11, non-bold) ──
    allDates.forEach((dateStr, i) => {
      const cell = sheet.getCell(6, i + 2);
      cell.value = parseDDMMYYYY(dateStr).getDate();
      cell.font  = { ...FONT_DATA }; // ensure non-bold
    });

    // ── Step 3: Write time values + override colours in row 7 ─────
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

      if (val === "SAT" || val === "SUN") {
        cell7.fill = solidFill(COLOR.orange);
        cell6.fill = solidFill(COLOR.orange);
        // Font stays Calibri 11 non-bold (already set)
      } else if (val === "Holiday") {
        cell7.fill = solidFill(COLOR.yellow);
        cell6.fill = solidFill(COLOR.yellow);
        holidays++;
      } else if (val === "Leave") {
        cell7.fill = solidFill(COLOR.pink);
        cell6.fill = solidFill(COLOR.pink);
        leaveDays++;
      } else if (val !== "--" && val !== "") {
        // Working day: keep green fill, Calibri 11 non-bold
        workingDays++;
      }
      // "--" absent: keep green, no extra changes
    });

    // ── Step 4: Outside border on rows 6-7 block ──────────────────
    applyOutsideBorder(sheet, 6, 7, 2, lastDataCol);

    // ── Summary rows ──────────────────────────────────────────────
    // Rows 9, 11: bold + italic, Arial 10
    // Row 10: bold + italic, Arial 10, pink font colour
    const summaryDefs: [number, string, number, Partial<ExcelJS.Font>][] = [
      [9,  "Total working days", workingDays, FONT_LABEL],
      [10, "Total leave days",   leaveDays,   FONT_LEAVE_LABEL],
      [11, "Total Holidays",     holidays,    FONT_LABEL],
    ];
    for (const [rowNum, label, value, font] of summaryDefs) {
      const c1 = sheet.getCell(rowNum, 1);
      const c2 = sheet.getCell(rowNum, 2);
      c1.value = label;
      c1.font  = font;
      c2.value = value;
      c2.font  = font;
      if (rowNum === 10) {
        c1.fill = solidFill(COLOR.pink);
        c2.fill = solidFill(COLOR.pink);
      }
    }

    // Row 13: Billing Days — bold + italic, Arial 10, keep green fill
    const b1 = sheet.getCell(13, 1);
    const b2 = sheet.getCell(13, 2);
    b1.value = "Billing Days";
    b1.font  = FONT_LABEL;
    b1.fill  = solidFill(COLOR.billing);
    b2.fill  = solidFill(COLOR.billing);
    b2.font  = FONT_LABEL;
  }

  // ── Trigger download ──────────────────────────────────────────────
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
