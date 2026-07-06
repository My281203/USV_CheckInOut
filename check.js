require("dotenv").config();

const sql = require("mssql");
const hana = require("@sap/hana-client");
const ExcelJS = require("exceljs");

const fromDate = process.env.FROM_DATE;
const toDate = process.env.TO_DATE;
const sapSchema = process.env.SAP_SCHEMA;

if (!fromDate || !toDate) {
    throw new Error(
        "FROM_DATE / TO_DATE missing in .env"
    );
}
console.log(
    `Checking ${fromDate} -> ${toDate}`
);
async function getMesData() {

    const pool = await sql.connect({
        server: process.env.MES_SERVER,
        database: process.env.MES_DATABASE,
        user: process.env.MES_USER,
        password: process.env.MES_PASSWORD,
        options: {
            trustServerCertificate: true
        }
    });

    const result = await pool.request()
        .input("fromDate", sql.Date, fromDate)
        .input("toDate", sql.Date, toDate)
        .query(`
            SELECT
                U.WOCd,
                M.DocEntry,
                M.DocStatus,
                M.IFStatus,
                M.IFDisStatus,
                M.IFRef1,
                M.IFDisRef1,
                D.LineNum,
                D.ItemCode,
                D.Quantity,
                D.WhsCd,
                M.IFMessage,
                M.IFDisMessage
            FROM production.PROD_IN_OUT_MST M
            JOIN production.PROD_IN_OUT_DTL D
                ON D.DocEntry = M.DocEntry
            JOIN production.USV_WO_MST U
                ON U.Id = M.WOId
            WHERE CAST(M.DocDate AS DATE)
                  BETWEEN @fromDate AND @toDate
        `);

    return result.recordset;
}

async function getSapData(docEntries) {

    if (!docEntries.length)
        return [];

    const conn = hana.createConnection();

    conn.connect({
        serverNode: process.env.SAP_SERVER,
        uid: process.env.SAP_USER,
        pwd: process.env.SAP_PASSWORD,
    });

    const query = `
        SELECT *
        FROM (

            SELECT
                a."DocEntry",
                b."U_POPLine",
                b."ItemCode",
                b."Quantity",
                b."WhsCode",
                a."U_WONum",
                c."Type",
                b."DocDate"

            FROM "${sapSchema}"."OIGE" a
            JOIN "${sapSchema}"."IGE1" b
                ON b."DocEntry" = a."DocEntry"
            LEFT JOIN "${sapSchema}"."OWOR" c
                ON c."DocEntry" = b."BaseEntry"

            UNION ALL

            SELECT
                a."DocEntry",
                b."U_POPLine",
                b."ItemCode",
                b."Quantity",
                b."WhsCode",
                a."U_WONum",
                c."Type",
                b."DocDate"

            FROM "${sapSchema}"."OIGN" a
            JOIN "${sapSchema}"."IGN1" b
                ON b."DocEntry" = a."DocEntry"
            LEFT JOIN "${sapSchema}"."OWOR" c
                ON c."DocEntry" = b."BaseEntry"

        ) T
        WHERE T."DocEntry" IN (${docEntries.join(",")})
        `;

    const rows = conn.exec(query);

    conn.disconnect();

    return rows;
}

function compareData(mesRows, sapRows) {

    const errors = [];

    // SAP Map
    // Key = SAP DocEntry
    const sapMap = new Map();

    for (const row of sapRows) {

        const key = Number(row.DocEntry);

        if (!sapMap.has(key)) {
            sapMap.set(key, []);
        }

        sapMap.get(key).push(row);
    }

    function isSpecialPWO(woCd) {

        return String(woCd)
            .toUpperCase()
            .startsWith("P");
    }

    function addError(
        mes,
        refType,
        sapDocEntry,
        message,
        sapLine = null
    ) {

        errors.push({
            WOCd: mes.WOCd,

            MESDocEntry: mes.DocEntry,
            LineNum: mes.LineNum,

            RefType: refType,

            SAPDocEntry: sapDocEntry,
            SAPLineNum: sapLine?.U_POPLine,

            MESItemCode: mes.ItemCode,
            // SAPItemCode: sapLine?.ItemCode,

            MESQty: mes.Quantity,
            SAPQty: sapLine?.Quantity,

            MESWhs: mes.WhsCd,
            // SAPWhs: sapLine?.WhsCode,

            Error: message
        });
    }

    function isSameQty(a, b) {

        return (
            Math.abs(
                Number(a) -
                Number(b)
            ) < 0.000001
        );
    }

    function findMatchingSapLine(
        sapLines,
        mes,
        expectedType
    ) {

        const isPWO =
            isSpecialPWO(
                mes.WOCd
            );

        return sapLines.find(s => {

            const lineMatched =
                Number(s.U_POPLine)
                ===
                Number(mes.LineNum);

            if (!lineMatched)
                return false;

            if (isPWO)
                return true;

            return s.Type === expectedType;
        });
    }

    for (const mes of mesRows) {

        // ==================================
        // P
        // ==================================
        const isPWO =
            isSpecialPWO(
                mes.WOCd
            );

        if (
            Number(mes.IFStatus) === 9 &&
            mes.IFRef1
        ) {

            const sapLines =
                sapMap.get(
                    Number(mes.IFRef1)
                ) || [];

            if (!sapLines.length) {

                addError(
                    mes,
                    "IFRef1",
                    mes.IFRef1,
                    "Missing SAP P"
                );

                continue;
            }

            const sap =
                findMatchingSapLine(
                    sapLines,
                    mes,
                    "P"
                );

            if (!sap) {

                addError(
                    mes,
                    "IFRef1",
                    mes.IFRef1,
                    "LineNum Not Found In SAP P"
                );

                continue;
            }

            if (
                sap.ItemCode !== mes.ItemCode
            ) {

                addError(
                    mes,
                    "IFRef1",
                    mes.IFRef1,
                    "ItemCode Mismatch",
                    sap
                );
            }

            if (
                !isSameQty(
                    sap.Quantity,
                    mes.Quantity
                )
            ) {

                addError(
                    mes,
                    "IFRef1",
                    mes.IFRef1,
                    "Qty Mismatch",
                    sap
                );
            }

            if (
                sap.WhsCode !== mes.WhsCd
            ) {

                addError(
                    mes,
                    "IFRef1",
                    mes.IFRef1,
                    "Warehouse Mismatch",
                    sap
                );
            }

            if (
                !isPWO &&
                sap.Type !== "P"
            ) {

                addError(
                    mes,
                    "IFRef1",
                    mes.IFRef1,
                    `Type Should Be P (Actual=${sap.Type})`,
                    sap
                );
            }
        }

        // ==================================
        // D
        // ==================================

        if (
            mes.DocStatus === "A" &&
            Number(mes.IFStatus) === 9 &&
            Number(mes.IFDisStatus) === 9 &&
            mes.IFDisRef1
        ) {

            const sapLines =
                sapMap.get(
                    Number(mes.IFDisRef1)
                ) || [];

            if (!sapLines.length) {

                addError(
                    mes,
                    "IFDisRef1",
                    mes.IFDisRef1,
                    "Missing SAP D"
                );

                continue;
            }

            const sap =
                findMatchingSapLine(
                    sapLines,
                    mes,
                    "D"
                );

            if (!sap) {

                addError(
                    mes,
                    "IFDisRef1",
                    mes.IFDisRef1,
                    "LineNum Not Found In SAP D"
                );

                continue;
            }

            if (
                sap.ItemCode !== mes.ItemCode
            ) {

                addError(
                    mes,
                    "IFDisRef1",
                    mes.IFDisRef1,
                    "ItemCode Mismatch",
                    sap
                );
            }

            if (
                !isSameQty(
                    sap.Quantity,
                    mes.Quantity
                )
            ) {

                addError(
                    mes,
                    "IFDisRef1",
                    mes.IFDisRef1,
                    "Qty Mismatch",
                    sap
                );
            }

            if (
                sap.WhsCode !== mes.WhsCd
            ) {

                addError(
                    mes,
                    "IFDisRef1",
                    mes.IFDisRef1,
                    "Warehouse Mismatch",
                    sap
                );
            }
        }
    }

    return errors;
}

async function exportExcel(errors) {

    const workbook = new ExcelJS.Workbook();

    const sheet = workbook.addWorksheet(
        "ERROR"
    );

    sheet.columns = [

        {
            header: "WOCd",
            key: "WOCd",
            width: 25
        },

        {
            header: "MESDocEntry",
            key: "MESDocEntry",
            width: 15
        },

        {
            header: "LineNum",
            key: "LineNum",
            width: 10
        },

        {
            header: "RefType",
            key: "RefType",
            width: 15
        },

        {
            header: "SAPDocEntry",
            key: "SAPDocEntry",
            width: 15
        },

        {
            header: "MESItemCode",
            key: "MESItemCode",
            width: 30
        },
        // {
        //     header: "SAPItemCode",
        //     key: "SAPItemCode",
        //     width: 30
        // },
        {
            header: "MESQty",
            key: "MESQty",
            width: 15
        },
        // {
        //     header: "SAPQty",
        //     key: "SAPQty",
        //     width: 15
        // },
        {
            header: "MESWhs",
            key: "MESWhs",
            width: 12
        },
        // {
        //     header: "SAPWhs",
        //     key: "SAPWhs",
        //     width: 12
        // },

        {
            header: "Error",
            key: "Error",
            width: 40
        }

    ];

    errors.forEach(r => {
        sheet.addRow(r);
    });

    const fileName =
        `./output/result_${Date.now()}.xlsx`;

    await workbook.xlsx.writeFile(
        fileName
    );

    console.log(
        "Output:",
        fileName
    );
}

(async () => {

    console.log("Loading MES...");

    const mesRows =
        await getMesData();

    console.log(
        "MES Rows:",
        mesRows.length
    );

    const docEntries = [
        ...new Set(
            mesRows
                .flatMap(r => [
                    r.IFRef1,
                    r.IFDisRef1
                ])
                .filter(Boolean)
        )
    ];

    console.log("Loading SAP...");

    const sapRows =
        await getSapData(docEntries);

    console.log(
        "SAP Rows:",
        sapRows.length
    );

    const errors =
        compareData(
            mesRows,
            sapRows
        );

    console.log(
        "Error Count:",
        errors.length
    );

    await exportExcel(errors);

    console.log(
        "Done -> output/result.xlsx"
    );

})().catch(err => {

    console.error(err);

});