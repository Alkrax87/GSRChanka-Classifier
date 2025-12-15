const ExcelJS = require('exceljs');

async function filtrarExcel(inputBuffer) {
  const workbook = new ExcelJS.Workbook();

  await workbook.xlsx.load(inputBuffer);

  // Selector de hoja
  const sheet = workbook.getWorksheet(1);

  const outputWorkbook = new ExcelJS.Workbook();
  const outputSheet = outputWorkbook.addWorksheet('Resultados');

  // Manejo de encabezados
  outputSheet.addRow(sheet.getRow(1).values);

  // Recorremos las filas
  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;

    const gasto = row.getCell(3).value;

    // Validación
    const esValido = gasto !== null && gasto !== undefined && String(gasto).trim() !== '';

    if (esValido) {
      outputSheet.addRow(row.values);
    }
  });

  return outputWorkbook;
}

module.exports = filtrarExcel;