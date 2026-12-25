import ExcelJS from 'exceljs';
import {
  CreditRow,
  cellText,
  DoiChieuResult,
  dateKey,
  fixBooleanFonts,
  insertColumnsAfter,
  matchCredits,
  paintRowsRed,
  readInvoices,
} from './common';

/**
 * TPBank
 * file1: hóa đơn (sheet HoaDon_TongQuat), file2: sao kê TPBank.
 * Chèn 2 cột "Số Tiền", "Số Hóa đơn" sau cột Ghi có. So ngày: "Ngày giá trị" với cột H "Ngày" của hóa đơn.
 * Quy tắc ghép/bôi đỏ: xem matchCredits trong common.ts.
 */
export async function xuLyTPBank(file1: Buffer, file2: Buffer): Promise<DoiChieuResult> {
  const invoices = readInvoices(file1);

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(fixBooleanFonts(file2) as any);
  const ws = wb.worksheets[0];

  // tìm dòng header (ô chứa "Ghi có")
  let headerRow = -1;
  let creditCol = -1;
  ws.eachRow((row, rn) => {
    if (headerRow !== -1) return;
    row.eachCell((cell, cn) => {
      if (headerRow === -1 && /Ghi có/i.test(cellText(cell))) {
        headerRow = rn;
        creditCol = cn;
      }
    });
  });
  if (headerRow === -1) throw new Error('File nguồn 2: không tìm thấy cột "Ghi có"');

  let valueDateCol = -1;
  ws.getRow(headerRow).eachCell((cell, cn) => {
    if (valueDateCol === -1 && /Ngày giá trị|Value Date/i.test(cellText(cell))) valueDateCol = cn;
  });
  if (valueDateCol === -1) throw new Error('File nguồn 2: không tìm thấy cột "Ngày giá trị"');

  const creditRows: CreditRow[] = [];
  for (let r = headerRow + 1; r <= ws.rowCount; r++) {
    const v = ws.getRow(r).getCell(creditCol).value;
    const n = typeof v === 'number' ? v : NaN;
    if (!isNaN(n) && n > 0) {
      creditRows.push({ row: r, amount: n, ngay: dateKey(ws.getRow(r).getCell(valueDateCol).value) });
    }
  }

  const { assigned, flaggedRows } = matchCredits(creditRows, invoices);

  const newCol = insertColumnsAfter(ws, creditCol, headerRow, ['Số Tiền', 'Số Hóa đơn']);
  creditRows.forEach((c, ci) => {
    const ii = assigned.get(ci);
    if (ii === undefined) return;
    const row = ws.getRow(c.row);
    row.getCell(newCol).value = invoices[ii].tien;
    row.getCell(newCol + 1).value = invoices[ii].so;
    row.getCell(newCol + 1).alignment = { horizontal: 'right', vertical: 'middle' };
  });
  paintRowsRed(ws, flaggedRows);

  const out = await wb.xlsx.writeBuffer();
  return {
    buffer: Buffer.from(out as ArrayBuffer),
    matched: [...assigned.keys()].filter((ci) => !flaggedRows.has(creditRows[ci].row)).length,
    credits: creditRows.length,
    flagged: flaggedRows.size,
  };
}
