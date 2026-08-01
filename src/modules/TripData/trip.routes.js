import { addTrip, ExportExcelData, PdfDataEtract, HtmlExtract } from "./trip.controller.js";
import { Router } from "express";
import upload from "../../middleware/uploads.js";

const TripRouter = Router();

TripRouter.post("/uploadexcelfile", upload.single("excelfile"), addTrip);
TripRouter.post("/uploadpdffile", upload.array("pdffile"), PdfDataEtract);
TripRouter.get("/", ExportExcelData);



export default TripRouter;