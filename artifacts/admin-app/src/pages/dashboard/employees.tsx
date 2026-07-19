import { useState, useEffect } from "react";
import { Pencil, Check, X, Users } from "lucide-react";
import {
  useListEmployees,
  useUpsertEmployee,
  useGetBiometricReport,
} from "@workspace/api-client-react";
import { format, startOfMonth } from "date-fns";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { useQueryClient } from "@tanstack/react-query";

interface EditState {
  empCode: string;
  name: string;
  position: string;
}

export function EmployeesPage() {
  const queryClient = useQueryClient();
  const [editState, setEditState] = useState<EditState | null>(null);
  const [saving, setSaving] = useState(false);

  // Load saved employees from DB
  const { data: savedEmployees = [], isLoading } = useListEmployees();

  // Load current month employee list from eTimeOffice to auto-sync new ones
  const today = new Date();
  const firstOfMonth = startOfMonth(today);
  const { data: biometricData } = useGetBiometricReport(
    {
      empCode: "ALL",
      fromDate: format(firstOfMonth, "dd/MM/yyyy"),
      toDate: format(today, "dd/MM/yyyy"),
    },
    { query: { staleTime: 5 * 60 * 1000 } },
  );

  const upsertMutation = useUpsertEmployee();

  // Auto-sync new employees from eTimeOffice (only add, don't overwrite positions)
  useEffect(() => {
    if (!biometricData?.records) return;
    const seen = new Map<string, string>();
    for (const r of biometricData.records) {
      if (r.empCode && r.name && !seen.has(r.empCode)) {
        seen.set(r.empCode, r.name);
      }
    }
    const savedCodes = new Set(savedEmployees.map((e) => e.empCode));
    for (const [empCode, name] of seen) {
      if (!savedCodes.has(empCode)) {
        upsertMutation.mutate(
          { empCode, data: { name, position: "" } },
          { onSuccess: () => queryClient.invalidateQueries({ queryKey: ["listEmployees"] }) },
        );
      }
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [biometricData, savedEmployees.length]);

  const startEdit = (emp: { empCode: string; name: string; position: string | null }) => {
    setEditState({ empCode: emp.empCode, name: emp.name, position: emp.position ?? "" });
  };

  const cancelEdit = () => setEditState(null);

  const saveEdit = async () => {
    if (!editState) return;
    setSaving(true);
    try {
      await upsertMutation.mutateAsync({
        empCode: editState.empCode,
        data: { name: editState.name, position: editState.position },
      });
      await queryClient.invalidateQueries({ queryKey: ["listEmployees"] });
      setEditState(null);
    } finally {
      setSaving(false);
    }
  };

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-2xl font-bold tracking-tight text-foreground">Employees</h2>
        <p className="text-muted-foreground">
          Manage employee details. Positions are used in the Excel export.
        </p>
      </div>

      <Card className="border-none shadow-sm overflow-hidden">
        <CardHeader className="pb-3 pt-5 px-6">
          <CardTitle className="text-base font-semibold flex items-center gap-2">
            <Users className="w-4 h-4 text-primary" />
            Employee List
          </CardTitle>
        </CardHeader>
        <CardContent className="p-0">
          {isLoading ? (
            <div className="p-8 text-center text-muted-foreground text-sm">Loading…</div>
          ) : savedEmployees.length === 0 ? (
            <div className="p-8 text-center text-muted-foreground text-sm">
              No employees yet. Fetch a biometric report to auto-import employees.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <Table>
                <TableHeader className="bg-muted/50">
                  <TableRow>
                    <TableHead className="w-[120px]">Emp Code</TableHead>
                    <TableHead>Name</TableHead>
                    <TableHead>Position</TableHead>
                    <TableHead className="w-[80px] text-right">Edit</TableHead>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {savedEmployees.map((emp) => {
                    const isEditing = editState?.empCode === emp.empCode;
                    return (
                      <TableRow key={emp.empCode} className="hover:bg-muted/30">
                        <TableCell className="font-mono text-sm text-muted-foreground">
                          {emp.empCode}
                        </TableCell>
                        <TableCell>
                          {isEditing ? (
                            <Input
                              value={editState.name}
                              onChange={(e) =>
                                setEditState((s) => s && { ...s, name: e.target.value })
                              }
                              className="h-8 text-sm"
                            />
                          ) : (
                            <span className="font-medium">{emp.name}</span>
                          )}
                        </TableCell>
                        <TableCell>
                          {isEditing ? (
                            <Input
                              value={editState.position}
                              onChange={(e) =>
                                setEditState((s) => s && { ...s, position: e.target.value })
                              }
                              placeholder="e.g. Software Engineer"
                              className="h-8 text-sm"
                            />
                          ) : (
                            <span className="text-muted-foreground">
                              {emp.position || <span className="italic opacity-50">—</span>}
                            </span>
                          )}
                        </TableCell>
                        <TableCell className="text-right">
                          {isEditing ? (
                            <div className="flex gap-1 justify-end">
                              <Button
                                size="sm"
                                variant="ghost"
                                className="h-7 w-7 p-0 text-green-600 hover:text-green-700"
                                onClick={saveEdit}
                                disabled={saving}
                              >
                                <Check className="w-4 h-4" />
                              </Button>
                              <Button
                                size="sm"
                                variant="ghost"
                                className="h-7 w-7 p-0 text-muted-foreground"
                                onClick={cancelEdit}
                                disabled={saving}
                              >
                                <X className="w-4 h-4" />
                              </Button>
                            </div>
                          ) : (
                            <Button
                              size="sm"
                              variant="ghost"
                              className="h-7 w-7 p-0 text-muted-foreground hover:text-foreground"
                              onClick={() => startEdit(emp)}
                            >
                              <Pencil className="w-4 h-4" />
                            </Button>
                          )}
                        </TableCell>
                      </TableRow>
                    );
                  })}
                </TableBody>
              </Table>
            </div>
          )}
        </CardContent>
      </Card>
    </div>
  );
}
