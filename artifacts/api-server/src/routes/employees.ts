import { Router, type Request, type Response } from "express";
import { db, employeesTable } from "@workspace/db";

const router = Router();

function requireAuth(req: Request, res: Response): boolean {
  if (!req.session.userId) {
    res.status(401).json({ error: "Not authenticated" });
    return false;
  }
  return true;
}

router.get("/", async (req: Request, res: Response) => {
  if (!requireAuth(req, res)) return;
  const rows = await db.select().from(employeesTable).orderBy(employeesTable.empCode);
  res.json(rows);
});

router.put("/:empCode", async (req: Request, res: Response) => {
  if (!requireAuth(req, res)) return;

  const { empCode } = req.params;
  const body = req.body as Record<string, unknown>;
  const name = typeof body["name"] === "string" ? body["name"].trim() : "";
  const position = typeof body["position"] === "string" ? body["position"].trim() : null;

  if (!name) {
    res.status(400).json({ error: "name is required" });
    return;
  }

  const [row] = await db
    .insert(employeesTable)
    .values({ empCode, name, position: position || null, updatedAt: new Date() })
    .onConflictDoUpdate({
      target: employeesTable.empCode,
      set: { name, position: position || null, updatedAt: new Date() },
    })
    .returning();

  res.json(row);
});

export default router;
