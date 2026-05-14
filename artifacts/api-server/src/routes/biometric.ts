import { Router, type Request, type Response } from "express";
import { GetBiometricReportQueryParams } from "@workspace/api-zod";

const router = Router();

function requireAuth(req: Request, res: Response): boolean {
  if (!req.session.userId) {
    res.status(401).json({ error: "Not authenticated" });
    return false;
  }
  return true;
}

router.get("/report", async (req: Request, res: Response) => {
  if (!requireAuth(req, res)) return;

  const parsed = GetBiometricReportQueryParams.safeParse(req.query);
  if (!parsed.success) {
    res.status(400).json({ error: "Invalid query parameters" });
    return;
  }

  const corpId = process.env.ETIMEOFFICE_CORP_ID;
  const username = process.env.ETIMEOFFICE_USERNAME;
  const password = process.env.ETIMEOFFICE_PASSWORD;

  if (!corpId || !username || !password) {
    res.status(500).json({
      error: "eTimeOffice credentials are not configured. Set ETIMEOFFICE_CORP_ID, ETIMEOFFICE_USERNAME, and ETIMEOFFICE_PASSWORD.",
    });
    return;
  }

  const { empCode = "ALL", fromDate, toDate } = parsed.data;

  const authString = Buffer.from(`${corpId}:${username}:${password}:true`).toString("base64");
  const url = `https://api.etimeoffice.com/api/DownloadInOutPunchData?Empcode=${encodeURIComponent(empCode)}&FromDate=${encodeURIComponent(fromDate)}&ToDate=${encodeURIComponent(toDate)}`;

  req.log.info({ url, empCode, fromDate, toDate }, "Fetching biometric report");

  const response = await fetch(url, {
    headers: {
      Authorization: `Basic ${authString}`,
    },
  });

  if (!response.ok) {
    req.log.error({ status: response.status }, "eTimeOffice API error");
    res.status(502).json({ error: `eTimeOffice API returned ${response.status}` });
    return;
  }

  const rawData = await response.json() as unknown;

  // Normalize the raw API response into our BiometricReport shape
  let records: Array<Record<string, string | null>> = [];

  if (Array.isArray(rawData)) {
    records = rawData;
  } else if (rawData && typeof rawData === "object" && "Data" in (rawData as Record<string, unknown>)) {
    const data = (rawData as Record<string, unknown>).Data;
    if (Array.isArray(data)) records = data;
  }

  const normalized = records.map((r) => ({
    date: r["Date"] ?? r["date"] ?? null,
    empCode: r["EmpCode"] ?? r["empCode"] ?? r["Empcode"] ?? null,
    name: r["Name"] ?? r["name"] ?? null,
    inTime: r["InTime"] ?? r["inTime"] ?? r["In Time"] ?? null,
    outTime: r["OutTime"] ?? r["outTime"] ?? r["Out Time"] ?? null,
    workTime: r["WorkTime"] ?? r["workTime"] ?? r["Work Time"] ?? null,
    overtime: r["Overtime"] ?? r["overtime"] ?? r["OT"] ?? null,
    lateIn: r["LateIn"] ?? r["lateIn"] ?? r["Late In"] ?? null,
    status: r["Status"] ?? r["status"] ?? null,
    remark: r["Remark"] ?? r["remark"] ?? null,
  }));

  const present = normalized.filter((r) => r.status?.toLowerCase().includes("present") || r.inTime).length;
  const absent = normalized.filter((r) => r.status?.toLowerCase().includes("absent")).length;
  const lateIn = normalized.filter((r) => r.lateIn && r.lateIn !== "00:00" && r.lateIn !== "0").length;

  res.json({
    records: normalized,
    summary: {
      total: normalized.length,
      present,
      absent,
      lateIn,
    },
  });
});

export default router;
