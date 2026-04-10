const path = require("path");
const fs = require("fs/promises");
const ExcelJS = require("exceljs");

function applyDropdownValidation(worksheet, rangeAddress, formulaRange) {
  const [from, to] = rangeAddress.split(":");
  const fromCell = worksheet.getCell(from);
  const toCell = worksheet.getCell(to);

  for (let row = fromCell.row; row <= toCell.row; row += 1) {
    for (let col = fromCell.col; col <= toCell.col; col += 1) {
      worksheet.getCell(row, col).dataValidation = {
        type: "list",
        allowBlank: true,
        formulae: [formulaRange],
        showErrorMessage: true,
        errorTitle: "Giá trị không hợp lệ",
        error: "Vui lòng chọn giá trị trong danh sách.",
      };
    }
  }
}

/** Công thức nhập từ tồn kho (XUẤT HÀNG) theo tháng/năm, cửa hàng và mặt hàng (sheet DANH MỤC B2/B3). */
function reportImportFromStockFormula(row, itemCellRef) {
  const invalidMonthYear = `OR($A${row}="",$B${row}="",LEN($A${row})-LEN(SUBSTITUTE($A${row},"/",""))<>1,IFERROR(VALUE(LEFT($A${row},FIND("/",$A${row})-1)),0)<1,IFERROR(VALUE(LEFT($A${row},FIND("/",$A${row})-1)),0)>12,LEN(RIGHT($A${row},4))<>4,IFERROR(VALUE(RIGHT($A${row},4)),0)=0)`;
  const monthExpr = `IFERROR(VALUE(LEFT($A${row},FIND("/",$A${row})-1)),0)`;
  const yearExpr = `IFERROR(VALUE(RIGHT($A${row},4)),0)`;
  const monthStart = `DATE(${yearExpr},${monthExpr},1)`;
  const monthEnd = `EDATE(${monthStart},1)`;
  const sum = `SUMIFS('XUẤT NHẬP TỒN'!$D$2:$D$1000,'XUẤT NHẬP TỒN'!$E$2:$E$1000,$B${row},'XUẤT NHẬP TỒN'!$C$2:$C$1000,"XUẤT HÀNG",'XUẤT NHẬP TỒN'!$B$2:$B$1000,${itemCellRef},'XUẤT NHẬP TỒN'!$A$2:$A$1000,">="&${monthStart},'XUẤT NHẬP TỒN'!$A$2:$A$1000,"<"&${monthEnd})`;
  return `IF(${invalidMonthYear},"",${sum})`;
}

function reportTotalImportFormula(row) {
  const invalidMonthYear = `OR($A${row}="",$B${row}="",LEN($A${row})-LEN(SUBSTITUTE($A${row},"/",""))<>1,IFERROR(VALUE(LEFT($A${row},FIND("/",$A${row})-1)),0)<1,IFERROR(VALUE(LEFT($A${row},FIND("/",$A${row})-1)),0)>12,LEN(RIGHT($A${row},4))<>4,IFERROR(VALUE(RIGHT($A${row},4)),0)=0)`;
  return `IF(${invalidMonthYear},"",$C${row}+$D${row})`;
}

async function generateExcel() {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "NGA code";
  workbook.created = new Date();

  const reportSheet = workbook.addWorksheet("Thống kê");
  reportSheet.columns = [
    { header: "Tháng/Năm", key: "monthYear", width: 16 },
    { header: "Cửa hàng", key: "store", width: 26 },
    {
      header: "Nước giặt nhập tồn kho",
      key: "importGiặc",
      width: 30,
    },
    {
      header: "Nước xả nhập tồn kho",
      key: "importXả",
      width: 30,
    },
    { header: "Tổng nhập tồn kho (C + D)", key: "importTotal", width: 22 },
  ];
  reportSheet.getCell("A2").value = `${new Date().getMonth() + 1}/${new Date().getFullYear()}`;
  for (let row = 2; row <= 1000; row += 1) {
    reportSheet.getCell(`A${row}`).numFmt = "@";
    reportSheet.getCell(`C${row}`).value = {
      formula: reportImportFromStockFormula(row, "'DANH MỤC'!$B$2"),
    };
    reportSheet.getCell(`D${row}`).value = {
      formula: reportImportFromStockFormula(row, "'DANH MỤC'!$B$3"),
    };
    reportSheet.getCell(`E${row}`).value = {
      formula: reportTotalImportFormula(row),
    };
  }
  applyDropdownValidation(reportSheet, "B2:B1000", "'DANH MỤC'!$A$2:$A$10");

  const inputSheet = workbook.addWorksheet("XUẤT NHẬP TỒN");
  inputSheet.columns = [
    { header: "Ngày", key: "date", width: 16 },
    { header: "Mặt hàng", key: "item", width: 26 },
    { header: "Loại", key: "type", width: 16 },
    { header: "Số lượng", key: "quantity", width: 14 },
    { header: "Cửa hàng", key: "store", width: 26 },
  ];
  inputSheet.getCell("G1").value = "Tồn giặt";
  inputSheet.getCell("H1").value = {
    formula:
      'SUMIFS($D$2:$D$1000,$B$2:$B$1000,\'DANH MỤC\'!$B$2,$C$2:$C$1000,"NHẬP HÀNG")-SUMIFS($D$2:$D$1000,$B$2:$B$1000,\'DANH MỤC\'!$B$2,$C$2:$C$1000,"XUẤT HÀNG")',
  };
  inputSheet.getCell("G2").value = "Tồn xả";
  inputSheet.getCell("H2").value = {
    formula:
      'SUMIFS($D$2:$D$1000,$B$2:$B$1000,\'DANH MỤC\'!$B$3,$C$2:$C$1000,"NHẬP HÀNG")-SUMIFS($D$2:$D$1000,$B$2:$B$1000,\'DANH MỤC\'!$B$3,$C$2:$C$1000,"XUẤT HÀNG")',
  };
  inputSheet.getCell("G3").value = "Tổng tồn";
  inputSheet.getCell("H3").value = {
    formula: "SUM(H1:H2)",
  };
  for (let row = 2; row <= 1000; row += 1) {
    inputSheet.getCell(`A${row}`).numFmt = "dd/mm/yyyy";
    inputSheet.getCell(`A${row}`).dataValidation = {
      type: "custom",
      formulae: [`OR($A${row}="",ISNUMBER($A${row}))`],
      allowBlank: true,
      showErrorMessage: true,
      errorTitle: "Ngày không hợp lệ",
      error: "Vui lòng nhập ngày hợp lệ (ví dụ: dd/mm/yyyy).",
    };
    inputSheet.getCell(`D${row}`).dataValidation = {
      type: "whole",
      operator: "greaterThanOrEqual",
      formulae: [0],
      allowBlank: true,
      showErrorMessage: true,
      errorTitle: "Số lượng không hợp lệ",
      error: "Số lượng phải là số nguyên lớn hơn hoặc bằng 0.",
    };
  }
  applyDropdownValidation(inputSheet, "B2:B1000", "'DANH MỤC'!$B$2:$B$10");
  applyDropdownValidation(inputSheet, "C2:C1000", "'DANH MỤC'!$C$2:$C$3");
  applyDropdownValidation(inputSheet, "E2:E1000", "'DANH MỤC'!$A$2:$A$10");

  const optionSheet = workbook.addWorksheet("DANH MỤC");
  optionSheet.columns = [
    { header: "Cửa hàng", key: "store", width: 26 },
    { header: "Mặc hàng", key: "item", width: 26 },
    { header: "Loại", key: "type", width: 16 },
  ];
  const stores = [
    "Cửa hàng 1",
    "Cửa hàng 2",
  ];
  const items = ["NƯỚC GIẶT", "NƯỚC XẢ"];
  for (let i = 0; i < stores.length; i += 1) {
    optionSheet.getCell(`A${i + 2}`).value = stores[i];
  }
  optionSheet.getCell("B2").value = items[0];
  optionSheet.getCell("B3").value = items[1];
  optionSheet.getCell("C2").value = "NHẬP HÀNG";
  optionSheet.getCell("C3").value = "XUẤT HÀNG";

  const outputDir = path.join(__dirname, "output");
  await fs.mkdir(outputDir, { recursive: true });

  const fileName = `bao-cao-${Date.now()}.xlsx`;
  const filePath = path.join(outputDir, fileName);

  await workbook.xlsx.writeFile(filePath);
  console.log(`Excel generated: ${filePath}`);
}

generateExcel().catch((error) => {
  console.error("Failed to generate excel file:", error);
  process.exit(1);
});
