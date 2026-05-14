import { Router, type IRouter } from "express";
import healthRouter from "./health";
import authRouter from "./auth";
import accountRouter from "./account";
import biometricRouter from "./biometric";

const router: IRouter = Router();

router.use(healthRouter);
router.use("/auth", authRouter);
router.use("/account", accountRouter);
router.use("/biometric", biometricRouter);

export default router;
