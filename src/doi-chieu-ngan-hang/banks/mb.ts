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
 * MB (Quân đội)
 * file1: hóa đơn (sheet HoaDon_TongQuat), file2: sao kê MB.
 * Chèn 3 cột "Số tiền trên hóa đơn", "Số hóa đơn", "Ngày hóa đơn" sau cột PHÁT SINH CÓ.
 * So ngày: "NGÀY GIAO DỊCH" với cột H "Ngày" của hóa đơn.
 * Quy tắc ghép/bôi đỏ: giống TPBank, xem matchCredits trong common.ts.
 */
export async function xuLyMB(file1: Buffer, file2: Buffer): Promise<DoiChieuResult> {
  const invoices = readInvoices(file1);

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(fixBooleanFonts(file2) as any);
  const ws = wb.worksheets[0];

  // dòng header: ô "PHÁT SINH CÓ"
  let headerRow = -1;
  let creditCol = -1;
  ws.eachRow((row, rn) => {
    if (headerRow !== -1) return;
    row.eachCell((cell, cn) => {
      if (headerRow === -1 && /PHÁT SINH CÓ/i.test(cellText(cell))) {
        headerRow = rn;
        creditCol = cn;
      }
    });
  });
  if (headerRow === -1) throw new Error('File nguồn 2: không tìm thấy cột "PHÁT SINH CÓ"');

  let dateCol = -1;
  let sttCol = -1;
  ws.getRow(headerRow).eachCell((cell, cn) => {
    const t = cellText(cell).trim();
    if (dateCol === -1 && /NGÀY GIAO DỊCH/i.test(t)) dateCol = cn;
    if (sttCol === -1 && /^STT$/i.test(t)) sttCol = cn;
  });
  if (dateCol === -1) throw new Error('File nguồn 2: không tìm thấy cột "NGÀY GIAO DỊCH"');

  const creditRows: CreditRow[] = [];
  for (let r = headerRow + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    // bỏ dòng tổng (không có STT)
    if (sttCol !== -1 && cellText(row.getCell(sttCol)).trim() === '') continue;
    const v = row.getCell(creditCol).value;
    const n = typeof v === 'number' ? v : NaN;
    if (!isNaN(n) && n > 0) creditRows.push({ row: r, amount: n, ngay: dateKey(row.getCell(dateCol).value) });
  }

  const { assigned, flaggedRows } = matchCredits(creditRows, invoices);

  const newCol = insertColumnsAfter(ws, creditCol, headerRow, ['Số tiền trên hóa đơn', 'Số hóa đơn', 'Ngày hóa đơn']);
  creditRows.forEach((c, ci) => {
    const ii = assigned.get(ci);
    if (ii === undefined) return;
    const row = ws.getRow(c.row);
    row.getCell(newCol).value = invoices[ii].tien;
    row.getCell(newCol + 1).value = invoices[ii].so;
    row.getCell(newCol + 2).value = invoices[ii].ngayText;
    row.getCell(newCol + 1).alignment = { horizontal: 'right', vertical: 'middle' };
    row.getCell(newCol + 2).alignment = { horizontal: 'right', vertical: 'middle' };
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
