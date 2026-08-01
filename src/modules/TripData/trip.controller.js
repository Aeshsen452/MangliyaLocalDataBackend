import { Err } from "../../utils/errorhandling.js";
import xls from "xlsx";
import path from "path"

import exceljs from "exceljs";

import fs from "fs";
import { readFile } from "node:fs/promises";
import { PDFParse } from "pdf-parse";

import * as cheerio from "cheerio";




const DateFormat = (serial) => {

    if (!serial) return;

    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    const date = new Date(excelEpoch.getTime() + serial * 86400000);
    const result = {
        date: date.toISOString().split("T")[0],
        time: date.toISOString().split("T")[1].split(".")[0],
    };

    return new Date(`${result.date}T${result.time}`);
}

const TimeFormat = (time) => {
    if (!time) return;
    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    const date = new Date(excelEpoch.getTime() + time * 86400000);

    const newTime = date.toISOString().split("T")[1].split(".")[0];

    GivenTime: '02:00:00'

    const [hours, minutes] = newTime.split(":");

    return {
        newTime,
        hours,
        minutes
    };

}


export const addTrip = Err(async (req, res) => {


    const file = req.file;

    const FilePath = path.join(process.cwd(), "uploads", file.filename);
    const workbook = xls.readFile(FilePath);
    const sheetname = workbook.SheetNames[3];

    const sheet = workbook.Sheets[sheetname];
    const data = xls.utils.sheet_to_json(sheet);

    const insiderData = data.map((i) => {
        const date = i["DATE"];
        const rpf = i["RPS NO."];
        const vechicleNumber = i["V.NO."];
        const driverName = i["Drvier Name "];
        const route = i["Route "];
        const DispatchTime = i["DISPATCH TIME"];
        const InTime = i["IN TIME"];
        const GivenTime = i["GIVEN TIME"]


        const { newTime, hours, minutes } = TimeFormat(GivenTime)

        return {
            DispatchTime: DateFormat(DispatchTime),
            InTime: DateFormat(InTime),
            date: date.toString().replaceAll(".", "/"),
            driverName,
            route,
            rpf,
            vechicleNumber,
            GivenHour: hours,
            GivenMinutes: minutes,
            TimeTaken: newTime
        }


    });

    console.log(insiderData);




    res.status(200).json({ message: "process success", data: insiderData })
})


export const ExportExcelData = Err(async (req, res) => {

    const tripsheetno = "34097576"
    const vehiclenumber = "MP09ZN9566"
    const tripsheettime = "01:21:00"
    const tripsheetdate = "28/07/2026"

    const Data = [
        { waybillno: "100039084810", loadedweight: "220", pkg: "11" },
        { waybillno: "500275304500", loadedweight: "242", pkg: "20" },
        { waybillno: "100039058690", loadedweight: "210", pkg: "1" },
        { waybillno: "506216068653", loadedweight: "234", pkg: "2" },
        { waybillno: "100039085801", loadedweight: "481", pkg: "3" },
        { waybillno: "100039064030", loadedweight: "110", pkg: "6" },
        { waybillno: "500977157094", loadedweight: "109", pkg: "6" },
        { waybillno: "500746773642", loadedweight: "140", pkg: "10" },
        { waybillno: "100039027917", loadedweight: "113", pkg: "10" },
        { waybillno: "100039034638", loadedweight: "449", pkg: "30" },
        { waybillno: "100039058148", loadedweight: "370", pkg: "30" },
        { waybillno: "100039031780", loadedweight: "326", pkg: "31" },
        { waybillno: "506216073374", loadedweight: "533", pkg: "54" },
        { waybillno: "512436000024", loadedweight: "769", pkg: "64" },
        { waybillno: "100039085013", loadedweight: "1127", pkg: "161" },
    ]

    const newData = Data.map((item, index) => {
        return {
            ...item,
            tripsheetno,
            vehiclenumber,
            tripsheettime,
            tripsheetdate,
            srno: index + 1
        }
    })


    const workbook = new exceljs.Workbook();
    const worksheet = workbook.addWorksheet("deewaData");

    worksheet.columns = [
        {
            header: "SR NO", key: "srno", width: 20
        },
        {
            header: "TRIPSHIT DATE", key: "tripsheetdate"
        },
        {
            header: "TRIPSHIT TIME", key: "tripsheettime"
        },
        {
            header: "VEHICLE NO", key: "vehiclenumber", width: 50
        },
        {
            header: "TRIPSHIT NO", key: "tripsheetno"
        },
        {
            header: "WAYBILL NO", key: "waybillno"
        },
        {
            header: "LOADED WEIGHT", key: "loadedweight"
        },
        {
            header: "NO OF PKG", key: "pkg"
        }

    ]

    worksheet.addRows(newData);

    res.setHeader(
        "Content-Type",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    res.setHeader(
        "content-Disposition",
        "attachment; filename=deewa.xlsx"
    )

    await workbook.xlsx.write(res);
    res.end();

})






const CleaningData = async (FilePath) => {

    if (!FilePath) return;
    const buffer = await readFile(FilePath);
    const parser = new PDFParse({
        data: buffer
    });

    const result = await parser.getText();


    const arr = result.text.split("\n");

    const vechileNumber = arr[3];
    const PreparedDate = arr[4];
    const tripshitnumber = arr[5];

    const index = arr.findIndex(item => item.includes("Total Packages"));

    const extractingData = arr.slice(10, index);



    await parser.destroy();


    const mergedData = [];

    // for (let i = 0; i < extractingData.length; i++) {
    //     const line = extractingData[i];

    //     if (/^\d+\s+\t?.{0,10}$/.test(line) && extractingData[i + 1]) {
    //         const sno = line.match(/^\d+/)?.[0];
    //         mergedData.push(sno + " \t" + extractingData[i + 1]);
    //         i++;
    //     } else {
    //         mergedData.push(line);
    //     }
    // }



    for (let i = 0; i < extractingData.length; i++) {
        const line = extractingData[i];

        const parts = line.split("\t");

        const isBrokenRow =
            /^\d+\s*$/.test(parts[0].trim()) &&
            (!parts[1] || !/^\d{10,}/.test(parts[1].trim()));

        if (isBrokenRow && extractingData[i + 1]) {
            const sno = parts[0].trim();
            mergedData.push(`${sno} \t${extractingData[i + 1]}`);
            i++;
        } else {
            mergedData.push(line);
        }
    }



    const newExtractingData = mergedData.filter((item) => /^\d/.test(item));




    const allwaybills = newExtractingData.filter((item, index) => index % 2 === 0);

    const dateFormat = newExtractingData.filter((item, index) => index % 2 !== 0);

    // console.log({
    //     vechileNumber,
    //     allwaybills,
    //     dateFormat,
    //     PreparedDate,
    //     tripshitnumber
    // })


    return {
        vechileNumber,
        allwaybills,
        dateFormat,
        PreparedDate,
        tripshitnumber
    }






}


const makeActualData = (data) => {

    const { vechileNumber, tripshitnumber, PreparedDate, allwaybills, dateFormat } = data

    const Vno = vechileNumber.split("\t")[1];
    const TripShit = tripshitnumber.split("\t")[1];

    const [waste, DateTime] = PreparedDate.split("\t")[1].split(",");

    const Date = DateTime.slice(11)
    const Time = DateTime.slice(0, 10);

    const PreparedActualData = []


    for (let i = 0; i < allwaybills.length; i++) {

        const wayString = allwaybills[i]
        const ArrivalString = dateFormat[i];

        // calculating waybills

        const newWayData = wayString.split("\t");
        const wayno = newWayData[1].match(/^\d+/)?.[0];
        const weight = newWayData[2]?.match(/^\d+/)?.[0] || 0
        const pakage = newWayData[3]?.match(/^\d+/)?.[0] || 0


        // calculating arrival 



        const [arrivalDate, address] = ArrivalString?.split("\t");


        const Consignee = address?.split("-")[0];

        const obj = {
            Vno: i === 0 ? Vno : "",
            TripShit: i === 0 ? TripShit : "",
            Date: i === 0 ? Date : "",
            Time: i === 0 ? Time : "",
            wayno,
            weight,
            pakage,
            arrivalDate: arrivalDate.trim(),
            Consignee
        }

        PreparedActualData.push(obj);

    }



    const TotalPackage = PreparedActualData.reduce(
        (current, item) => current + (Number(item.pakage) || 0),
        0
    );
    const TotalWeight = PreparedActualData.reduce(
        (current, item) => current + (Number(item.weight) || 0),
        0
    );

    const Party = new Set(PreparedActualData.map(item => item.Consignee)).size
    const WayBillNo = PreparedActualData.length;


    const newData = PreparedActualData.map((item, index) => {
        return {
            ...item,
            TotalPackage: index === 0 ? TotalPackage : "",
            TotalWeight: index === 0 ? TotalWeight : "",
            Party: index === 0 ? Party : "",
            WayBillNo: index === 0 ? WayBillNo : ""

        }
    })


    return newData;


}



export const PdfDataEtract = Err(async (req, res) => {
    const files = req.files;
    if (!files) return res.status(400).json({ message: "Internal Server Error" });




    const newData1 = await Promise.all(
        files.map(async (file) => {
            const FilePath = path.join(process.cwd(), "uploads", file.filename);
            const newData = await CleaningData(FilePath);
            const CompanyData = makeActualData(newData);
            return CompanyData
        })
    )

    const freshData = newData1.flat();

    const ReadyData = freshData.map((d, index) => {

        return {
            SNo: index + 1,
            date: d.Time,
            time: d.Date,
            vehicleNo: d.Vno,
            tripSheetNumber: d.TripShit,
            WAYBILLNO: d.wayno,
            ArrivalDate: d.arrivalDate,
            wt: d.weight,
            pkg: d.pakage,
            Consignee: d.Consignee,
            TotalPackage: d.TotalPackage,
            TotalWeight: d.TotalWeight,
            Party: d.Party,
            WayBillNo: d.WayBillNo
        }
    })


    const workbook = new exceljs.Workbook();
    const worksheet = workbook.addWorksheet("deewaData");

    worksheet.columns = [
        {
            header: "SR NO", key: "SNo", width: 20
        },
        {
            header: "TRIPSHIT DATE", key: "date", width: 20
        },
        {
            header: "TRIPSHIT TIME", key: "time", width: 20
        },
        {
            header: "VEHICLE NO", key: "vehicleNo", width: 20
        },
        {
            header: "TRIPSHIT NO", key: "tripSheetNumber", width: 20
        },
        {
            header: "WAYBILL NO", key: "WAYBILLNO", width: 20
        },
        {
            header: "Waybill Arrival Date", key: "ArrivalDate", width: 20
        },
        {
            header: "LOADED WEIGHT", key: "wt", width: 20
        },
        {
            header: "NO OF PKG", key: "pkg", width: 20
        },
        {
            header: "Consignee", key: "Consignee", width: 30
        },
        {
            header: "TotalPakage", key: "TotalPackage", width: 20
        },
        {
            header: "TotalWeight", key: "TotalWeight", width: 20
        },
        {
            header: "TotalWaybillNo", key: "WayBillNo", width: 20
        },
        {
            header: "TotalParty", key: "Party", width: 20
        },


    ]

    worksheet.addRows(ReadyData);

    res.setHeader(
        "Content-Type",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    res.setHeader(
        "content-Disposition",
        "attachment; filename=deewa.xlsx"
    )

    await workbook.xlsx.write(res);
    res.end();


})















const filesExtractingData = async (FilePath) => {
    const html = await readFile(FilePath, "utf-8");

    const $ = cheerio.load(html);

    const text = $("body")
        .text()
        .replace(/\r/g, "")
        .replace(/\t/g, "")
        .replace(/\n\s*\n/g, "\n")
        .replace(/[ ]{2,}/g, " ")
        .trim();



    const vehicleNo =
        text.match(/VEHICLE\s+NO\.?\s*:\s*([A-Z0-9-]+)/i)?.[1];

    const preparedBy =
        text.match(/PREPARED\s+BY,?DATE\s*:\s*([^\n]+)/i)?.[1]?.trim();

    const tripSheetNumber = text.match(/ROUTE:\s*([0-9]+)/i)?.[1]?.trim();



    const [number, dateTime] = preparedBy.split(",");

    const time = dateTime.slice(11);
    const date = dateTime.slice(0, 10);

    const rows = [];

    $("table tr").each((index, row) => {

        const cols = $(row)
            .find("td")
            .map((i, col) => $(col).text().trim())
            .get();

        if (cols.length) {
            rows.push(cols);
        }

    });


    const FourthPostion = rows.filter(arr => arr.length === 14);
    const filterArr = rows.filter(arr => arr.length === 16);


    if (FourthPostion.length !== 0) {
        const PrepareArray = Array(16).fill("").map((item, index) => {
            if (index === 0) return '4'
            if (index === 2) return FourthPostion[0][1]
            if (index === 6) return FourthPostion[0][5]
            if (index === 8) return FourthPostion[0][7]
            return item
        })

        filterArr.splice(4, 0, PrepareArray)

    }

    const Company = rows.filter(arr => arr.length === 5);


    const ActualData = Company.slice(3);
    ActualData.splice(3, 1);

    const newArr = filterArr.slice(1);



    const Data = newArr.map((item, index) => {

        const [Consignee, add] = ActualData[index][3].split("-");
        return {
            SNo: item[0],
            WAYBILLNO: item[2],
            wt: item[6],
            pkg: item[8],
            vehicleNo,
            tripSheetNumber,
            time,
            date,
            ArrivalDate: ActualData[index][1],
            Consignee
        }
    })

    return Data;

}

export const HtmlExtract = Err(async (req, res) => {
    const files = req.files;
    if (!files) return res.status(400).json({ message: "Internal Server Error" });



    const ExcelData = await Promise.all(
        files.map(async (file) => {
            const FilePath = path.join(process.cwd(), "uploads", file.filename);
            return await filesExtractingData(FilePath);
        })

    )

    const Data = ExcelData.flat();

    const workbook = new exceljs.Workbook();
    const worksheet = workbook.addWorksheet("deewaData");

    worksheet.columns = [
        {
            header: "SR NO", key: "SNo", width: 20
        },
        {
            header: "TRIPSHIT DATE", key: "date", width: 20
        },
        {
            header: "TRIPSHIT TIME", key: "time", width: 20
        },
        {
            header: "VEHICLE NO", key: "vehicleNo", width: 20
        },
        {
            header: "TRIPSHIT NO", key: "tripSheetNumber", width: 20
        },
        {
            header: "WAYBILL NO", key: "WAYBILLNO", width: 20
        },
        {
            header: "Waybill Arrival Date", key: "ArrivalDate", width: 20
        },
        {
            header: "LOADED WEIGHT", key: "wt", width: 20
        },
        {
            header: "NO OF PKG", key: "pkg", width: 20
        },
        {
            header: "Consignee", key: "Consignee", width: 30
        }

    ]

    worksheet.addRows(Data);

    res.setHeader(
        "Content-Type",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    res.setHeader(
        "content-Disposition",
        "attachment; filename=deewa.xlsx"
    )

    await workbook.xlsx.write(res);
    res.end();


})




























