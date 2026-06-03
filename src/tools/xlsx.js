import ExcelJS from "exceljs";
import fs from "fs/promises";
import path from "path";

/**
 * 创建 Excel 文件
 */
export async function createXlsx(outputPath, sheets) {
  const workbook = new ExcelJS.Workbook();

  for (const sheetDef of sheets) {
    const ws = workbook.addWorksheet(sheetDef.name);

    // Add headers
    const headerRow = ws.addRow(sheetDef.headers);

    // Style headers
    headerRow.font = { bold: true, size: 12, color: { argb: "FFFFFFFF" } };
    headerRow.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF4472C4" },
    };
    headerRow.alignment = { horizontal: "center", vertical: "middle" };
    headerRow.height = 30;

    // Auto-width columns
    sheetDef.headers.forEach((header, i) => {
      const maxLen = Math.max(
        header.length,
        ...(sheetDef.rows.map((r) => String(r[i] || "").length) || [0])
      );
      ws.getColumn(i + 1).width = Math.min(Math.max(maxLen + 4, 10), 50);
    });

    // Add data rows
    for (const rowData of sheetDef.rows) {
      const row = ws.addRow(rowData);
      row.alignment = { vertical: "middle" };
    }

    // Add borders
    const lastCol = sheetDef.headers.length;
    const lastRow = sheetDef.rows.length + 1;
    for (let r = 1; r <= lastRow; r++) {
      for (let c = 1; c <= lastCol; c++) {
        const cell = ws.getCell(r, c);
        cell.border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" },
        };
      }
    }
  }

  const absPath = path.resolve(outputPath);
  await fs.mkdir(path.dirname(absPath), { recursive: true });
  await workbook.xlsx.writeFile(absPath);

  return `Excel 文件已创建: ${absPath}`;
}
