import { useState, useMemo } from "react";
import { format, startOfMonth } from "date-fns";
import { Download, FileSpreadsheet, Search, Users, CheckCircle2, XCircle, Clock } from "lucide-react";
import { useGetBiometricReport, useListEmployees } from "@workspace/api-client-react";
import { exportAttendanceExcel } from "@/lib/export-excel";

import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { Badge } from "@/components/ui/badge";
import { Skeleton } from "@/components/ui/skeleton";

function formatDateForApi(dateString: string) {
  if (!dateString) return "";
  const [year, month, day] = dateString.split("-");
  return `${day}/${month}/${year}`;
}

export function BiometricPage() {
  const [empCode, setEmpCode] = useState("ALL");
  
  // Local state for dates in yyyy-MM-dd for native date inputs
  const today = new Date();
  const firstDayOfMonth = startOfMonth(today);
  
  const [fromDate, setFromDate] = useState(format(firstDayOfMonth, "yyyy-MM-dd"));
  const [toDate, setToDate] = useState(format(today, "yyyy-MM-dd"));

  // Auto-fetch ALL employees for current month to populate the dropdown
  const employeeListParams = {
    empCode: "ALL",
    fromDate: format(firstDayOfMonth, "dd/MM/yyyy"),
    toDate: format(today, "dd/MM/yyyy"),
  };
  const { data: employeeListData } = useGetBiometricReport(employeeListParams, {
    query: { staleTime: 5 * 60 * 1000 },
  });

  const employeeOptions = useMemo(() => {
    if (!employeeListData?.records) return [];
    const seen = new Map<string, string>();
    for (const r of employeeListData.records) {
      if (r.empCode && !seen.has(r.empCode)) {
        seen.set(r.empCode, r.name ?? r.empCode);
      }
    }
    return [...seen.entries()]
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([code, name]) => ({ code, name }));
  }, [employeeListData]);

  // Saved employee positions (for Excel export)
  const { data: savedEmployees = [] } = useListEmployees();
  const positionsMap = useMemo(() => {
    const m = new Map<string, string>();
    for (const e of savedEmployees) {
      if (e.empCode && e.position) m.set(e.empCode, e.position);
    }
    return m;
  }, [savedEmployees]);

  // The values we actually query with (passed to hook)
  // null means "not yet fetched"; non-null triggers the query
  const [submittedParams, setSubmittedParams] = useState<{
    empCode: string;
    fromDate: string;
    toDate: string;
  } | null>(null);

  const { data: report, isFetching, error } = useGetBiometricReport(
    submittedParams ?? { empCode: "ALL", fromDate: "", toDate: "" },
    {
      query: {
        enabled: submittedParams !== null,
        staleTime: 0,
      },
    }
  );

  const handleFetch = () => {
    setSubmittedParams({
      empCode: empCode.trim() || "ALL",
      fromDate: formatDateForApi(fromDate),
      toDate: formatDateForApi(toDate),
    });
  };

  const handleExportCSV = () => {
    if (!report?.records || report.records.length === 0) return;
    
    const headers = ["Date", "Emp Code", "Name", "In Time", "Out Time", "Work Time", "Overtime", "Late In", "Status", "Remark"];
    
    const rows = report.records.map(r => [
      r.date || "",
      r.empCode || "",
      r.name || "",
      r.inTime || "",
      r.outTime || "",
      r.workTime || "",
      r.overtime || "",
      r.lateIn || "",
      r.status || "",
      r.remark || ""
    ]);
    
    const csvContent = [
      headers.join(","),
      ...rows.map(e => e.map(field => `"${field}"`).join(","))
    ].join("\n");
    
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", `biometric_report_${formatDateForApi(fromDate).replace(/\//g, "-")}_to_${formatDateForApi(toDate).replace(/\//g, "-")}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const [isExportingExcel, setIsExportingExcel] = useState(false);

  const handleExportExcel = async () => {
    if (!report?.records || report.records.length === 0) return;
    setIsExportingExcel(true);
    try {
      await exportAttendanceExcel(
        report.records,
        submittedParams?.fromDate ?? formatDateForApi(fromDate),
        submittedParams?.toDate ?? formatDateForApi(toDate),
        positionsMap,
      );
    } finally {
      setIsExportingExcel(false);
    }
  };

  const getStatusColor = (status: string | null) => {
    if (!status) return "bg-gray-100 text-gray-800 dark:bg-gray-800 dark:text-gray-300";
    const s = status.toUpperCase();
    if (s.includes("PR") || s.includes("PRESENT") || s === "P") return "bg-green-100 text-green-800 border-green-200";
    if (s.includes("AB") || s.includes("ABSENT") || s === "A") return "bg-red-100 text-red-800 border-red-200";
    if (s.includes("WO") || s.includes("WEEKOFF")) return "bg-blue-100 text-blue-800 border-blue-200";
    if (s.includes("HL") || s.includes("HOLIDAY")) return "bg-purple-100 text-purple-800 border-purple-200";
    if (s.includes("LV") || s.includes("LEAVE")) return "bg-yellow-100 text-yellow-800 border-yellow-200";
    return "bg-gray-100 text-gray-800 border-gray-200";
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
        <div>
          <h2 className="text-2xl font-bold tracking-tight text-foreground">Biometric Attendance</h2>
          <p className="text-muted-foreground">Review employee attendance records from the external system.</p>
        </div>
      </div>

      <Card className="border-none shadow-sm">
        <CardContent className="p-4 sm:p-6">
          <div className="flex flex-col md:flex-row items-end gap-4">
            <div className="space-y-2 w-full md:w-auto flex-1 max-w-[240px]">
              <label className="text-sm font-medium text-foreground">Employee</label>
              <Select value={empCode} onValueChange={setEmpCode}>
                <SelectTrigger className="bg-white">
                  <SelectValue placeholder="Select employee" />
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value="ALL">All Employees</SelectItem>
                  {employeeOptions.map(({ code, name }) => (
                    <SelectItem key={code} value={code}>
                      {code} — {name}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>
            </div>
            <div className="space-y-2 w-full md:w-auto flex-1 max-w-[200px]">
              <label className="text-sm font-medium text-foreground">From Date</label>
              <Input 
                type="date" 
                value={fromDate} 
                onChange={(e) => setFromDate(e.target.value)} 
                className="bg-white"
              />
            </div>
            <div className="space-y-2 w-full md:w-auto flex-1 max-w-[200px]">
              <label className="text-sm font-medium text-foreground">To Date</label>
              <Input 
                type="date" 
                value={toDate} 
                onChange={(e) => setToDate(e.target.value)} 
                className="bg-white"
              />
            </div>
            <Button onClick={handleFetch} disabled={isFetching} className="w-full md:w-auto gap-2">
              {isFetching ? <Clock className="w-4 h-4 animate-spin" /> : <Search className="w-4 h-4" />}
              Fetch Report
            </Button>
            
            {report?.records && report.records.length > 0 && (
              <div className="flex gap-2 ml-auto">
                <Button onClick={handleExportCSV} variant="outline" className="w-full md:w-auto gap-2">
                  <Download className="w-4 h-4" />
                  Export CSV
                </Button>
                <Button
                  onClick={handleExportExcel}
                  disabled={isExportingExcel}
                  variant="outline"
                  className="w-full md:w-auto gap-2 border-green-600 text-green-700 hover:bg-green-50"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  {isExportingExcel ? "Generating…" : "Export Excel"}
                </Button>
              </div>
            )}
          </div>
        </CardContent>
      </Card>

      {error ? (
        <Card className="border-destructive/50 bg-destructive/5">
          <CardContent className="p-6 text-center text-destructive">
            <XCircle className="w-8 h-8 mx-auto mb-2 opacity-50" />
            <p className="font-medium">Failed to fetch report</p>
            <p className="text-sm opacity-80">{(error as any)?.response?.data?.error || "An unexpected error occurred."}</p>
          </CardContent>
        </Card>
      ) : isFetching ? (
        <div className="space-y-6">
          <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
            {[1, 2, 3, 4].map(i => (
              <Card key={i} className="border-none shadow-sm"><CardContent className="p-6"><Skeleton className="h-16 w-full" /></CardContent></Card>
            ))}
          </div>
          <Card className="border-none shadow-sm">
            <CardContent className="p-0">
              <div className="p-4 border-b"><Skeleton className="h-8 w-1/4" /></div>
              <div className="p-4 space-y-4">
                {[1, 2, 3, 4, 5].map(i => <Skeleton key={i} className="h-12 w-full" />)}
              </div>
            </CardContent>
          </Card>
        </div>
      ) : report ? (
        <>
          <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
            <Card className="border-none shadow-sm">
              <CardHeader className="pb-2 pt-6 px-6">
                <CardTitle className="text-sm font-medium text-muted-foreground flex items-center justify-between">
                  Total Records
                  <Users className="w-4 h-4 text-primary" />
                </CardTitle>
              </CardHeader>
              <CardContent className="px-6 pb-6">
                <div className="text-3xl font-bold text-foreground">{report.summary.total}</div>
              </CardContent>
            </Card>
            <Card className="border-none shadow-sm">
              <CardHeader className="pb-2 pt-6 px-6">
                <CardTitle className="text-sm font-medium text-muted-foreground flex items-center justify-between">
                  Present
                  <CheckCircle2 className="w-4 h-4 text-green-500" />
                </CardTitle>
              </CardHeader>
              <CardContent className="px-6 pb-6">
                <div className="text-3xl font-bold text-foreground">{report.summary.present}</div>
              </CardContent>
            </Card>
            <Card className="border-none shadow-sm">
              <CardHeader className="pb-2 pt-6 px-6">
                <CardTitle className="text-sm font-medium text-muted-foreground flex items-center justify-between">
                  Absent
                  <XCircle className="w-4 h-4 text-red-500" />
                </CardTitle>
              </CardHeader>
              <CardContent className="px-6 pb-6">
                <div className="text-3xl font-bold text-foreground">{report.summary.absent}</div>
              </CardContent>
            </Card>
            <Card className="border-none shadow-sm">
              <CardHeader className="pb-2 pt-6 px-6">
                <CardTitle className="text-sm font-medium text-muted-foreground flex items-center justify-between">
                  Late In
                  <Clock className="w-4 h-4 text-yellow-500" />
                </CardTitle>
              </CardHeader>
              <CardContent className="px-6 pb-6">
                <div className="text-3xl font-bold text-foreground">{report.summary.lateIn}</div>
              </CardContent>
            </Card>
          </div>

          <Card className="border-none shadow-sm overflow-hidden">
            <div className="overflow-x-auto">
              <Table>
                <TableHeader className="bg-muted/50">
                  <TableRow>
                    <TableHead className="w-[100px]">Date</TableHead>
                    <TableHead>Emp Code</TableHead>
                    <TableHead>Name</TableHead>
                    <TableHead>In Time</TableHead>
                    <TableHead>Out Time</TableHead>
                    <TableHead>Work Time</TableHead>
                    <TableHead>Overtime</TableHead>
                    <TableHead>Late In</TableHead>
                    <TableHead>Status</TableHead>
                    <TableHead>Remark</TableHead>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {report.records.length === 0 ? (
                    <TableRow>
                      <TableCell colSpan={10} className="h-24 text-center text-muted-foreground">
                        No records found for the selected criteria.
                      </TableCell>
                    </TableRow>
                  ) : (
                    report.records.map((record, i) => (
                      <TableRow key={i} className="hover:bg-muted/30">
                        <TableCell className="font-medium whitespace-nowrap">{record.date}</TableCell>
                        <TableCell className="text-muted-foreground whitespace-nowrap">{record.empCode}</TableCell>
                        <TableCell className="whitespace-nowrap">{record.name}</TableCell>
                        <TableCell className="text-green-600 font-medium whitespace-nowrap">{record.inTime}</TableCell>
                        <TableCell className="text-red-600 font-medium whitespace-nowrap">{record.outTime}</TableCell>
                        <TableCell className="whitespace-nowrap">{record.workTime}</TableCell>
                        <TableCell className="text-blue-600 whitespace-nowrap">{record.overtime}</TableCell>
                        <TableCell className="text-yellow-600 whitespace-nowrap">{record.lateIn}</TableCell>
                        <TableCell className="whitespace-nowrap">
                          <Badge variant="outline" className={getStatusColor(record.status)}>
                            {record.status}
                          </Badge>
                        </TableCell>
                        <TableCell className="text-muted-foreground truncate max-w-[150px]" title={record.remark || ""}>
                          {record.remark}
                        </TableCell>
                      </TableRow>
                    ))
                  )}
                </TableBody>
              </Table>
            </div>
          </Card>
        </>
      ) : (
        <div className="flex flex-col items-center justify-center py-20 px-4 text-center border-2 border-dashed rounded-xl border-border bg-white">
          <div className="w-12 h-12 rounded-full bg-primary/10 flex items-center justify-center mb-4">
            <Search className="w-6 h-6 text-primary" />
          </div>
          <h3 className="text-lg font-medium text-foreground">No data fetched yet</h3>
          <p className="text-sm text-muted-foreground max-w-sm mt-1">
            Select your filter criteria and click "Fetch Report" to pull data from the biometric system.
          </p>
        </div>
      )}
    </div>
  );
}
