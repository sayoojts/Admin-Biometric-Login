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

function getCellValue(record: BiometricRecord, date: Date): string {
  const status = record.status?.toUpperCase() ?? "";
  const dow = DAY_NAMES[date.getDay()];

  if (status === "WO") return dow === "SAT" ? "SAT" : "SUN";
  if (dow === "SAT") return "SAT";
  if (dow === "SUN") return "SUN";
  if (status === "HL" || status.includes("HOLIDAY")) return "Holiday";
  if (status === "A" || status === "LV" || status.includes("LEAVE") || status.includes("ABSENT")) return "Leave";
  if (record.inTime && record.inTime !== "--:--" && record.inTime !== "") return record.inTime;
  return "--";
}

const FILL = {
  present:  { type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: "FF00B050" } },
  weekend:  { type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: "FFFFC000" } },
  leave:    { type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: "FFFFC7CE" } },
  holiday:  { type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: "FFFFE699" } },
  leaveRow: { type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: "FFFFC7CE" } },
  billing:  { type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: "FF92D050" } },
};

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
  const allDates = [...new Set(records.map((r) => r.date).filter(Boolean) as string[])]
    .sort((a, b) => {
      return parseDDMMYYYY(a).getTime() - parseDDMMYYYY(b).getTime();
    });

  for (const [, empRecords] of byEmployee) {
    const empName = empRecords[0]?.name ?? empRecords[0]?.empCode ?? "Employee";
    const sheetName = empName.replace(/[*?:/\\[\]]/g, "").slice(0, 31);
    const sheet = workbook.addWorksheet(sheetName);

    // Column widths
    sheet.getColumn(1).width = 22;
    for (let i = 2; i <= allDates.length + 1; i++) {
      sheet.getColumn(i).width = 7;
    }

    // Build date → record lookup
    const byDate = new Map<string, BiometricRecord>();
    for (const r of empRecords) {
      if (r.date) byDate.set(r.date, r);
    }

    const firstDate = parseDDMMYYYY(allDates[0]);
    const monthName = firstDate.toLocaleString("en-US", { month: "long" });
    const year = firstDate.getFullYear();

    // ── Header rows ──────────────────────────────────────────────
    const setHeader = (rowNum: number, label: string, value: string | number | null) => {
      const row = sheet.getRow(rowNum);
      row.getCell(1).value = label;
      row.getCell(1).font = { bold: true };
      if (value !== null) row.getCell(2).value = value;
    };

    setHeader(1, "Employee", empName);
    setHeader(2, "Position", null);
    setHeader(3, "Year", year);
    setHeader(4, "Month", monthName);

    // ── Row 6: Date numbers ───────────────────────────────────────
    const dateRow = sheet.getRow(6);
    dateRow.getCell(1).value = "Date";
    dateRow.getCell(1).font = { bold: true };
    allDates.forEach((dateStr, i) => {
      const cell = dateRow.getCell(i + 2);
      cell.value = parseDDMMYYYY(dateStr).getDate();
      cell.alignment = { horizontal: "center" };
      cell.font = { bold: true };
    });

    // ── Row 7: Times with color coding ───────────────────────────
    const timeRow = sheet.getRow(7);
    timeRow.getCell(1).value = "Time";
    timeRow.getCell(1).font = { bold: true };

    let workingDays = 0;
    let leaveDays = 0;
    let holidays = 0;

    allDates.forEach((dateStr, i) => {
      const date = parseDDMMYYYY(dateStr);
      const record = byDate.get(dateStr);
      const cell = timeRow.getCell(i + 2);
      cell.alignment = { horizontal: "center", vertical: "middle" };

      if (!record) return;

      const val = getCellValue(record, date);
      cell.value = val;

      if (val === "SAT" || val === "SUN") {
        cell.fill = FILL.weekend;
        cell.font = { bold: true };
      } else if (val === "Holiday") {
        cell.fill = FILL.holiday;
        cell.font = { bold: true };
        holidays++;
      } else if (val === "Leave") {
        cell.fill = FILL.leave;
        leaveDays++;
      } else if (val !== "--" && val !== "") {
        cell.fill = FILL.present;
        cell.font = { color: { argb: "FFFFFFFF" }, bold: true };
        workingDays++;
      }
    });

    // ── Summary rows ─────────────────────────────────────────────
    const summaryRow = (rowNum: number, label: string, value: number | null, fill?: typeof FILL.leaveRow) => {
      const row = sheet.getRow(rowNum);
      const c1 = row.getCell(1);
      const c2 = row.getCell(2);
      c1.value = label;
      c1.font = { bold: true };
      if (value !== null) c2.value = value;
      if (fill) {
        c1.fill = fill;
        c2.fill = fill;
      }
    };

    summaryRow(9, "Total working days", workingDays);
    summaryRow(10, "Total leave days", leaveDays, FILL.leaveRow);
    summaryRow(11, "Total Holidays", holidays);

    const billingRow = sheet.getRow(13);
    billingRow.getCell(1).value = "Billing Days";
    billingRow.getCell(1).font = { bold: true };
    billingRow.getCell(1).fill = FILL.billing;
    billingRow.getCell(2).fill = FILL.billing;
  }

  // Generate blob and trigger download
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
