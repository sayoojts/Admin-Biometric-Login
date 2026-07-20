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
  pink:    "FFE6B8AF", // RGB(230, 184, 175) — leave / missing / half-day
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
const FONT_DATA: Partial<ExcelJS.Font> = { name: "Arial", size: 10, bold: false, italic: false };

const FONT_LABEL: Partial<ExcelJS.Font> = { name: "Arial", size: 10, bold: true, italic: true };

const FONT_VALUE: Partial<ExcelJS.Font> = { name: "Arial", size: 10, bold: false, italic: false };

const FONT_LEAVE_LABEL: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: true, italic: true,
  color: { argb: TEXT.darkPink },
};
const FONT_LEAVE_VALUE: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: false, italic: false,
  color: { argb: TEXT.darkPink },
};

const FONT_BILLING_LABEL: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: true, italic: true,
  color: { argb: TEXT.darkGreen },
};
const FONT_BILLING_VALUE: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: false, italic: false,
  color: { argb: TEXT.darkGreen },
};

// Pink data font — dark pink text, Arial 10 non-bold (for missing / half-day hours)
const FONT_PINK_DATA: Partial<ExcelJS.Font> = {
  name: "Arial", size: 10, bold: false, italic: false,
  color: { argb: TEXT.darkPink },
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

// ── Hours computation ─────────────────────────────────────────────────────────
type HoursResult =
  | { kind: "missing"; label: "No CI" | "No CO" }
  | { kind: "ok"; display: string; minutes: number };

function computeHours(
  inTime: string | null,
  outTime: string | null,
): HoursResult {
  const clean = (t: string | null) =>
    t && t.trim() !== "" && t.trim() !== "--" && t.trim() !== "--:--"
      ? t.trim()
      : null;

  const inT  = clean(inTime);
  const outT = clean(outTime);

  if (!inT) return { kind: "missing", label: "No CI" };
  if (!outT) return { kind: "missing", label: "No CO" };

  const [ih, im] = inT.split(":").map(Number);
  const [oh, om] = outT.split(":").map(Number);

  if (isNaN(ih) || isNaN(im) || isNaN(oh) || isNaN(om))
    return { kind: "missing", label: "No CI" };

  const diff = oh * 60 + om - (ih * 60 + im);
  if (diff <= 0) return { kind: "missing", label: "No CO" };

  const h = Math.floor(diff / 60);
  const m = diff % 60;
  return { kind: "ok", display: `${h}:${String(m).padStart(2, "0")}`, minutes: diff };
}

// ── Day type classification ───────────────────────────────────────────────────
type DayType = "working" | "weekend" | "holiday" | "leave";

function getDayType(record: BiometricRecord, date: Date): DayType {
  const status = record.status?.toUpperCase() ?? "";
  const dow = DAY_NAMES[date.getDay()];

  if (status === "WO" || dow === "SAT" || dow === "SUN") return "weekend";
  if (status === "HL" || status.includes("HOLIDAY")) return "holiday";
  if (
    status === "A" ||
    status === "LV" ||
    status.includes("LEAVE") ||
    status.includes("ABSENT")
  ) return "leave";
  return "working";
}

// ── Main export ───────────────────────────────────────────────────────────────
export async function exportAttendanceExcel(
  records: BiometricRecord[],
  fromDateStr: string,
  toDateStr: string,
  positions?: Map<string, string>,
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

  // Derive month name from the from-date (DD/MM/YYYY)
  const fromDateParsed = parseDDMMYYYY(fromDateStr);
  const fileMonthName  = fromDateParsed.toLocaleString("en-US", { month: "long" });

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
    const year      = firstDate.getFullYear();

    // ── Info rows 1-4 ─────────────────────────────────────────────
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
        c2.font  = FONT_VALUE;
        // Year: align left
        if (label === "Year") {
          c2.alignment = { horizontal: "left" };
        }
      }
    }

    // ── Rows 6, 7, 8: pre-fill green where data cols exist ────────
    for (let c = 2; c <= lastDataCol; c++) {
      for (const r of [6, 7]) {
        const cell = sheet.getCell(r, c);
        cell.fill      = solidFill(BG.green);
        cell.alignment = { horizontal: "center", vertical: "bottom" };
        cell.font      = { ...FONT_DATA };
      }
      // Row 8 starts transparent — only painted on half-day cols
    }

    // Col-1 labels
    sheet.getCell(6, 1).value = "Date";
    sheet.getCell(6, 1).font  = { ...FONT_DATA };
    sheet.getCell(7, 1).value = "Hours";
    sheet.getCell(7, 1).font  = { ...FONT_DATA };
    sheet.getCell(8, 1).font  = { ...FONT_DATA };

    // Date numbers row 6
    allDates.forEach((dateStr, i) => {
      const cell = sheet.getCell(6, i + 2);
      cell.value = parseDDMMYYYY(dateStr).getDate();
      cell.font  = { ...FONT_DATA };
    });

    // Hours row 7 + half-day row 8 + colour logic
    let workingDays = 0;
    let leaveDays   = 0; // supports 0.5 increments for half-days
    let holidays    = 0;

    allDates.forEach((dateStr, i) => {
      const date   = parseDDMMYYYY(dateStr);
      const record = byDate.get(dateStr);
      const col    = i + 2;
      const cell6  = sheet.getCell(6, col);
      const cell7  = sheet.getCell(7, col);
      const cell8  = sheet.getCell(8, col);

      if (!record) return;

      const dayType = getDayType(record, date);

      if (dayType === "weekend") {
        const label = DAY_NAMES[date.getDay()] === "SAT" ? "SAT" : "SUN";
        cell7.value = label;
        cell7.fill  = solidFill(BG.orange);
        cell7.font  = { ...FONT_DATA };
        cell6.fill  = solidFill(BG.orange);

      } else if (dayType === "holiday") {
        cell7.value = "Holiday";
        cell7.fill  = solidFill(BG.yellow);
        cell7.font  = { ...FONT_DATA };
        cell6.fill  = solidFill(BG.yellow);
        holidays++;

      } else if (dayType === "leave") {
        cell7.value = "Leave";
        cell7.fill  = solidFill(BG.pink);
        cell7.font  = { ...FONT_PINK_DATA };
        cell6.fill  = solidFill(BG.pink);
        leaveDays++;

      } else {
        // Working day — compute hours
        const result = computeHours(record.inTime, record.outTime);

        if (result.kind === "missing") {
          // "No CI" or "No CO" — pink bg + dark pink text, no row-8 label, no leave count
          cell7.value = result.label;
          cell7.fill  = solidFill(BG.pink);
          cell7.font  = { ...FONT_PINK_DATA };
          cell6.fill  = solidFill(BG.pink);
          cell6.font  = { ...FONT_DATA, color: { argb: TEXT.darkPink } };
        } else if (result.minutes <= 4 * 60) {
          // Half-day — pink bg + dark pink text + "half day" in row 8
          cell7.value = result.display;
          cell7.fill  = solidFill(BG.pink);
          cell7.font  = { ...FONT_PINK_DATA };
          cell6.fill  = solidFill(BG.pink);
          cell6.font  = { ...FONT_DATA, color: { argb: TEXT.darkPink } };

          cell8.value     = "half day";
          cell8.fill      = solidFill(BG.pink);
          cell8.font      = { ...FONT_PINK_DATA };
          cell8.alignment = { horizontal: "center", vertical: "bottom" };

          leaveDays += 0.5;
        } else {
          // Normal working day — green (already pre-filled)
          cell7.value = result.display;
          cell7.font  = { ...FONT_DATA };
          workingDays++;
        }
      }
    });

    // Outside border on rows 6-7 only
    applyOutsideBorder(sheet, 6, 7, 2, lastDataCol);

    // ── Summary rows ──────────────────────────────────────────────
    const r10 = sheet.getCell(10, 1);
    const r10v = sheet.getCell(10, 2);
    r10.value  = "Total working days";
    r10.font   = FONT_LABEL;
    r10v.value = workingDays;
    r10v.font  = FONT_VALUE;

    const r11l = sheet.getCell(11, 1);
    const r11v = sheet.getCell(11, 2);
    r11l.value = "Total leave days";
    r11l.font  = FONT_LEAVE_LABEL;
    r11l.fill  = solidFill(BG.pink);
    r11v.value = leaveDays;
    r11v.font  = FONT_LEAVE_VALUE;
    r11v.fill  = solidFill(BG.pink);

    const r12l = sheet.getCell(12, 1);
    const r12v = sheet.getCell(12, 2);
    r12l.value = "Total Holidays";
    r12l.font  = FONT_LABEL;
    r12v.value = holidays;
    r12v.font  = FONT_VALUE;

    const r14l = sheet.getCell(14, 1);
    const r14v = sheet.getCell(14, 2);
    r14l.value = "Billing Days";
    r14l.font  = FONT_BILLING_LABEL;
    r14l.fill  = solidFill(BG.billing);
    r14v.font  = FONT_BILLING_VALUE;
    r14v.fill  = solidFill(BG.billing);
  }

  // Trigger download
  const buffer = await workbook.xlsx.writeBuffer();
  const blob   = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a   = document.createElement("a");
  a.href    = url;
  a.download = `Attendance sheet ${fileMonthName} (Bangalore).xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
