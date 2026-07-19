import { Router, type IRouter } from "express";
import healthRouter from "./health";
import authRouter from "./auth";
import accountRouter from "./account";
import biometricRouter from "./biometric";
import employeesRouter from "./employees";

const router: IRouter = Router();

router.use(healthRouter);
router.use("/auth", authRouter);
router.use("/account", accountRouter);
router.use("/biometric", biometricRouter);
router.use("/employees", employeesRouter);

export default router;
