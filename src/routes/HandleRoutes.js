import { Router } from "express";

const HandlingRoutes = Router();

import TripRouter from "../modules/TripData/trip.routes.js";


HandlingRoutes.use("/trip", TripRouter);

export default HandlingRoutes;