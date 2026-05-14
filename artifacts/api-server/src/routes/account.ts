import { Router, type Request, type Response } from "express";
import { db, usersTable } from "@workspace/db";
import { eq } from "drizzle-orm";
import { hashPassword, verifyPassword } from "../lib/auth";
import { UpdateAccountBody } from "@workspace/api-zod";

const router = Router();

function requireAuth(req: Request, res: Response): boolean {
  if (!req.session.userId) {
    res.status(401).json({ error: "Not authenticated" });
    return false;
  }
  return true;
}

router.patch("/", async (req: Request, res: Response) => {
  if (!requireAuth(req, res)) return;

  const parsed = UpdateAccountBody.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({ error: "Invalid request body" });
    return;
  }

  const { firstName, lastName, currentPassword, newPassword } = parsed.data;

  const users = await db.select().from(usersTable).where(eq(usersTable.id, req.session.userId!));
  const user = users[0];

  if (!user) {
    res.status(404).json({ error: "User not found" });
    return;
  }

  const updates: Partial<typeof usersTable.$inferInsert> = {};

  if (firstName !== undefined) updates.firstName = firstName;
  if (lastName !== undefined) updates.lastName = lastName;

  if (newPassword) {
    if (!currentPassword) {
      res.status(400).json({ error: "Current password is required to change password" });
      return;
    }
    const valid = await verifyPassword(currentPassword, user.password);
    if (!valid) {
      res.status(400).json({ error: "Current password is incorrect" });
      return;
    }
    updates.password = await hashPassword(newPassword);
  }

  const updated = await db
    .update(usersTable)
    .set(updates)
    .where(eq(usersTable.id, req.session.userId!))
    .returning();

  const u = updated[0];
  res.json({
    id: u.id,
    username: u.username,
    firstName: u.firstName,
    lastName: u.lastName,
    isAdmin: u.isAdmin,
  });
});

export default router;
