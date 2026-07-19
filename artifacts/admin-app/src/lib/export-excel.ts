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

// ARGB colour constants (matching the VBA macro exactly)
const COLOR = {
  green:   "FF36A95C", // RGB(54, 169, 92)  — normal working day
  orange:  "FFFFA500", // RGB(255, 165, 0)  — SAT / SUN
  pink:    "FFE6B8AF", // RGB(230, 184, 175) — Leave
  yellow:  "FFFFFF99", // holiday (unchanged)
  billing: "FF92D050", // billing days row
  white:   "FFFFFFFF",
};

function solidFill(argb: string): ExcelJS.Fill {
  return { type: "pattern", pattern: "solid", fgColor: { argb } };
}

const THIN: Partial<ExcelJS.Border> = { style: "thin" };

/**
 * Apply an outside-only border to a rectangular range (rows × cols).
 * Mimics the VBA xlEdgeLeft/Right/Top/Bottom approach.
 */
function applyOutsideBorder(
  sheet: ExcelJS.Worksheet,
  startRow: number,
  endRow: number,
  startCol: number,
  endCol: number,
) {
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startCol; c <= endCol; c++) {
      const cell = sheet.getCell(r, c);
      const border: Partial<ExcelJS.Borders> = {};
      if (r === startRow) border.top    = THIN;
      if (r === endRow)   border.bottom = THIN;
      if (c === startCol) border.left   = THIN;
      if (c === endCol)   border.right  = THIN;
      cell.border = border;
    }
  }
}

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

export async function exportAttendanceExcel(
  records: BiometricRecord[],
  fromDateStr: string,
  toDateStr: string,
): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Admin Portal";

  // Group records by employee code
  const byEmployee = new Map<string, BiometricRecord[]>();
  for (const r of records) {
    const key = r.empCode ?? "UNKNOWN";
    if (!byEmployee.has(key)) byEmployee.set(key, []);
    byEmployee.get(key)!.push(r);
  }

  // Collect all unique dates in sorted order
  const allDates = [
    ...new Set(records.map((r) => r.date).filter(Boolean) as string[]),
  ].sort((a, b) => parseDDMMYYYY(a).getTime() - parseDDMMYYYY(b).getTime());

  for (const [, empRecords] of byEmployee) {
    const empName = empRecords[0]?.name ?? empRecords[0]?.empCode ?? "Employee";
    const sheetName = empName.replace(/[*?:/\\[\]]/g, "").slice(0, 31);
    const sheet = workbook.addWorksheet(sheetName);

    // Column widths
    sheet.getColumn(1).width = 22;
    const lastDataCol = allDates.length + 1; // 1-indexed; col 1 is label
    for (let c = 2; c <= lastDataCol; c++) {
      sheet.getColumn(c).width = 7;
    }

    // Build date → record lookup
    const byDate = new Map<string, BiometricRecord>();
    for (const r of empRecords) {
      if (r.date) byDate.set(r.date, r);
    }

    const firstDate = parseDDMMYYYY(allDates[0]);
    const monthName = firstDate.toLocaleString("en-US", { month: "long" });
    const year = firstDate.getFullYear();

    // ── Info header rows 1-4 ─────────────────────────────────────
    const setHeader = (rowNum: number, label: string, value?: string | number) => {
      const row = sheet.getRow(rowNum);
      const c1 = row.getCell(1);
      c1.value = label;
      c1.font = { bold: true, name: "Arial", size: 10 };
      if (value !== undefined) {
        const c2 = row.getCell(2);
        c2.value = value;
        c2.font = { name: "Arial", size: 10 };
      }
    };

    setHeader(1, "Employee", empName);
    setHeader(2, "Position");
    setHeader(3, "Year", year);
    setHeader(4, "Month", monthName);

    // ── Step 1: Paint ALL date columns green in rows 6 & 7 ───────
    // (mirrors: With rng … .Interior.Color = RGB(54,169,92))
    for (let c = 2; c <= lastDataCol; c++) {
      for (const r of [6, 7]) {
        const cell = sheet.getCell(r, c);
        cell.fill = solidFill(COLOR.green);
        cell.alignment = { horizontal: "center", vertical: "bottom" };
        cell.font = { name: "Arial", size: 10 };
      }
    }

    // Row 6 label
    const labelCell6 = sheet.getCell(6, 1);
    labelCell6.value = "Date";
    labelCell6.font = { bold: true, name: "Arial", size: 10 };

    // Row 7 label
    const labelCell7 = sheet.getCell(7, 1);
    labelCell7.value = "Time";
    labelCell7.font = { bold: true, name: "Arial", size: 10 };

    // ── Step 2: Write date numbers into row 6 ────────────────────
    allDates.forEach((dateStr, i) => {
      const cell = sheet.getCell(6, i + 2);
      cell.value = parseDDMMYYYY(dateStr).getDate();
    });

    // ── Step 3: Write time values + override colours in row 7 ────
    let workingDays = 0;
    let leaveDays = 0;
    let holidays = 0;

    allDates.forEach((dateStr, i) => {
      const date = parseDDMMYYYY(dateStr);
      const record = byDate.get(dateStr);
      const col = i + 2;
      const cell7 = sheet.getCell(7, col);
      const cell6 = sheet.getCell(6, col);

      if (!record) return;

      const val = getCellValue(record, date);
      cell7.value = val;

      if (val === "SAT" || val === "SUN") {
        // Override both rows to orange (VBA: ws.Cells(7,i) + ws.Cells(6,i))
        cell7.fill = solidFill(COLOR.orange);
        cell6.fill = solidFill(COLOR.orange);
        cell7.font = { name: "Arial", size: 10, bold: true };
        cell6.font = { name: "Arial", size: 10, bold: true };
      } else if (val === "Holiday") {
        cell7.fill = solidFill(COLOR.yellow);
        cell6.fill = solidFill(COLOR.yellow);
        holidays++;
      } else if (val === "Leave") {
        cell7.fill = solidFill(COLOR.pink);
        cell6.fill = solidFill(COLOR.pink);
        leaveDays++;
      } else if (val !== "--" && val !== "") {
        // Green is already set; just bold the time value
        cell7.font = { name: "Arial", size: 10, bold: true };
        workingDays++;
      } else {
        // "--" absent: keep green background, no extra style
      }
    });

    // ── Step 4: Outside border on the rows 6-7 block ─────────────
    applyOutsideBorder(sheet, 6, 7, 2, lastDataCol);

    // ── Summary rows ─────────────────────────────────────────────
    const writeSummary = (
      rowNum: number,
      label: string,
      value: number,
      fill?: string,
    ) => {
      const row = sheet.getRow(rowNum);
      const c1 = row.getCell(1);
      const c2 = row.getCell(2);
      c1.value = label;
      c1.font = { bold: true, name: "Arial", size: 10 };
      c2.value = value;
      c2.font = { name: "Arial", size: 10 };
      if (fill) {
        c1.fill = solidFill(fill);
        c2.fill = solidFill(fill);
      }
    };

    writeSummary(9, "Total working days", workingDays);
    writeSummary(10, "Total leave days", leaveDays, COLOR.pink);
    writeSummary(11, "Total Holidays", holidays);

    // Row 13: Billing Days
    const r13c1 = sheet.getCell(13, 1);
    const r13c2 = sheet.getCell(13, 2);
    r13c1.value = "Billing Days";
    r13c1.font = { bold: true, name: "Arial", size: 10 };
    r13c1.fill = solidFill(COLOR.billing);
    r13c2.fill = solidFill(COLOR.billing);
  }

  // ── Trigger download ─────────────────────────────────────────
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `attendance_${fromDateStr.replace(/\//g, "-")}_to_${toDateStr.replace(/\//g, "-")}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
