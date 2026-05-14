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

  const corpId = process.env.ETIMEOFFICE_CORP_ID?.trim();
  const username = process.env.ETIMEOFFICE_USERNAME?.trim();
  const password = process.env.ETIMEOFFICE_PASSWORD?.trim();

  if (!corpId || !username || !password) {
    res.status(500).json({
      error: "eTimeOffice credentials are not configured. Set ETIMEOFFICE_CORP_ID, ETIMEOFFICE_USERNAME, and ETIMEOFFICE_PASSWORD.",
    });
    return;
  }

  const { empCode = "ALL", fromDate, toDate } = parsed.data;

  // Basic Auth: username field = "corpId:username:password:true", password field = ""
  // Postman encodes as base64("corpId:username:password:true:") — trailing colon from empty password
  const authString = Buffer.from(`${corpId}:${username}:${password}:true:`).toString("base64");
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

  req.log.info({ rawData: JSON.stringify(rawData).slice(0, 500) }, "eTimeOffice raw response");

  // Check for API-level error in the response body
  if (rawData && typeof rawData === "object" && (rawData as Record<string, unknown>).Error === true) {
    const msg = (rawData as Record<string, unknown>).Msg as string ?? "eTimeOffice error";
    req.log.error({ msg }, "eTimeOffice returned error");
    res.status(502).json({ error: msg });
    return;
  }

  // Actual field names from API docs:
  // InOutPunchData[] → Empcode, INTime, OUTTime, WorkTime, OverTime, Status, DateString, Remark, Erl_Out, Late_In, Name
  let records: Array<Record<string, string | null>> = [];

  if (Array.isArray(rawData)) {
    records = rawData;
  } else if (rawData && typeof rawData === "object") {
    const obj = rawData as Record<string, unknown>;
    const data = obj["InOutPunchData"] ?? obj["Data"] ?? obj["data"];
    if (Array.isArray(data)) records = data;
  }

  const normalized = records.map((r) => ({
    date: r["DateString"] ?? r["Date"] ?? r["date"] ?? null,
    empCode: r["Empcode"] ?? r["EmpCode"] ?? r["empCode"] ?? null,
    name: r["Name"] ?? r["name"] ?? null,
    inTime: r["INTime"] ?? r["InTime"] ?? r["inTime"] ?? null,
    outTime: r["OUTTime"] ?? r["OutTime"] ?? r["outTime"] ?? null,
    workTime: r["WorkTime"] ?? r["workTime"] ?? null,
    overtime: r["OverTime"] ?? r["Overtime"] ?? r["overtime"] ?? null,
    lateIn: r["Late_In"] ?? r["LateIn"] ?? r["lateIn"] ?? null,
    status: r["Status"] ?? r["status"] ?? null,
    remark: r["Remark"] ?? r["remark"] ?? null,
  }));

  // Present = has an IN time punch; Absent = status contains A or Absent
  const present = normalized.filter((r) => r.inTime && r.inTime !== "--:--" && r.inTime !== "").length;
  const absent = normalized.filter((r) => {
    const s = r.status?.toUpperCase() ?? "";
    return s === "A" || s.includes("ABSENT");
  }).length;
  const lateIn = normalized.filter((r) => r.lateIn && r.lateIn !== "00:00" && r.lateIn !== "--:--" && r.lateIn !== "0").length;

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
