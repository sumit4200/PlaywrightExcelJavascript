import ExcelJS, { Worksheet } from "exceljs";

interface CellPosition {
    row: number;
    column: number;
}

async function writeExcelTest(
    searchText: string,
    replaceText: string,
    filePath: string
): Promise<void> {

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);

    const worksheet = workbook.getWorksheet("Sheet1");

    if (!worksheet) {
        throw new Error("Worksheet 'Sheet1' not found");
    }

    const output: CellPosition = await readExcel(worksheet, searchText);

    if (output.row === -1) {
        throw new Error(`'${searchText}' not found in worksheet`);
    }

    const cell = worksheet.getCell(output.row, output.column);
    cell.value = replaceText;

    await workbook.xlsx.writeFile(filePath);
}

async function readExcel(
    worksheet: Worksheet,
    searchText: string
): Promise<CellPosition> {

    const output: CellPosition = {
        row: -1,
        column: -1
    };

    worksheet.eachRow((row, rowNumber) => {

        row.eachCell((cell, colNumber) => {

            if (cell.value?.toString() === searchText) {
                output.row = rowNumber;
                output.column = colNumber;
            }

        });

    });

    return output;
}

writeExcelTest("Apple", "sumit", "D://download.xlsx");