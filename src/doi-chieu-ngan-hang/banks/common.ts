import PizZip from 'pizzip';
import * as XLSX from 'xlsx';
import type ExcelJS from 'exceljs';

export interface DoiChieuResult {
  buffer: Buffer;
  matched: number;
  credits: number;
  flagged: number;
}

export const MAX_DIFF = 1000; // lệch tiền quá mức này thì bôi đỏ dòng
export const LOWER_PENALTY = 100000; // phạt khi hóa đơn < tiền chuyển khoản

/** Chuẩn hóa ngày về dạng yyyy-mm-dd (hỗ trợ số serial Excel, Date, chuỗi dd/mm/yyyy). */
export function dateKey(v: any): string {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  // ô rich text / công thức / hyperlink của exceljs
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return dateKey(v.richText.map((t: any) => t.text).join(''));
    if ('result' in v) return dateKey(v.result);
    if ('text' in v) return dateKey(v.text);
    return '';
  }
  if (typeof v === 'number') {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return d.toISOString().slice(0, 10);
  }
  const m = String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return '';
}

/** Hungarian (n hàng <= m cột). Trả về cột được gán cho mỗi hàng. */
export function hungarian(a: number[][]): number[] {
  const n = a.length;
  const m = a[0].length;
  const INF = Infinity;
  const u = new Array(n + 1).fill(0);
  const v = new Array(m + 1).fill(0);
  const p = new Array(m + 1).fill(0);
  const way = new Array(m + 1).fill(0);
  for (let i = 1; i <= n; i++) {
    p[0] = i;
    let j0 = 0;
    const minv = new Array(m + 1).fill(INF);
    const used = new Array(m + 1).fill(false);
    do {
      used[j0] = true;
      const i0 = p[j0];
      let delta = INF;
      let j1 = 0;
      for (let j = 1; j <= m; j++) {
        if (used[j]) continue;
        const cur = a[i0 - 1][j - 1] - u[i0] - v[j];
        if (cur < minv[j]) {
          minv[j] = cur;
          way[j] = j0;
        }
        if (minv[j] < delta) {
          delta = minv[j];
          j1 = j;
        }
      }
      for (let j = 0; j <= m; j++) {
        if (used[j]) {
          u[p[j]] += delta;
          v[j] -= delta;
        } else minv[j] -= delta;
      }
      j0 = j1;
    } while (p[j0] !== 0);
    do {
      const j1 = way[j0];
      p[j0] = p[j1];
      j0 = j1;
    } while (j0);
  }
  const res = new Array(n).fill(-1);
  for (let j = 1; j <= m; j++) if (p[j]) res[p[j] - 1] = j - 1;
  return res;
}

// ======================= Phần dùng chung giữa các ngân hàng =======================

export interface Invoice {
  so: any; // số hóa đơn (cột K)
  tien: number; // tiền thanh toán (cột R)
  ngay: string; // yyyy-mm-dd, để so sánh
  ngayText: string; // dd/mm/yyyy, để hiển thị
  used: boolean;
}

export interface CreditRow {
  row: number; // số dòng trong sheet sao kê
  amount: number; // số tiền Ghi có
  ngay: string; // yyyy-mm-dd
}

/** yyyy-mm-dd -> dd/mm/yyyy */
export function toDmy(key: string): string {
  const [y, m, d] = key.split('-');
  return key ? `${d}/${m}/${y}` : '';
}

/** Đọc file hóa đơn (nguồn 1): sheet HoaDon_TongQuat, lấy HTTT = CK (I), ngày (H), số (K), tiền thanh toán (R). */
export function readInvoices(file1: Buffer): Invoice[] {
  const wb1 = XLSX.read(file1, { type: 'buffer' });
  const ws1 = wb1.Sheets['HoaDon_TongQuat'];
  if (!ws1) throw new Error('File nguồn 1 không có sheet "HoaDon_TongQuat"');
  const rows1 = XLSX.utils.sheet_to_json<any[]>(ws1, { header: 1, defval: '', range: 4 }); // bỏ 4 dòng đầu
  const COL_H = 7;
  const COL_I = 8;
  const COL_K = 10;
  const COL_R = 17;
  return rows1
    .filter((r) => String(r[COL_I]).trim().toUpperCase() === 'CK' && r[COL_K] !== '')
    .map((r) => {
      const ngay = dateKey(r[COL_H]);
      return { so: r[COL_K], tien: Number(r[COL_R]) || 0, ngay, ngayText: toDmy(ngay), used: false };
    });
}

/**
 * Ghép tối ưu (Hungarian) trong từng ngày: ưu tiên nhiều cặp lệch <= MAX_DIFF nhất,
 * sau đó tổng chênh lệch tiền nhỏ nhất; ưu tiên hóa đơn có tiền >= tiền chuyển khoản.
 * Mỗi hóa đơn chỉ dùng 1 lần.
 * Cặp lệch > MAX_DIFF vẫn điền hóa đơn gần nhất nhưng bôi đỏ; không có hóa đơn cùng ngày -> để trống + bôi đỏ.
 */
export function matchCredits(creditRows: CreditRow[], invoices: Invoice[]) {
  const assigned = new Map<number, number>(); // index creditRows -> index invoices
  const flaggedRows = new Set<number>(); // số dòng sheet cần bôi đỏ
  const byDate = new Map<string, number[]>();
  creditRows.forEach((c, ci) => {
    if (!byDate.has(c.ngay)) byDate.set(c.ngay, []);
    byDate.get(c.ngay)!.push(ci);
  });
  byDate.forEach((cis, ngay) => {
    const iis = ngay ? invoices.map((inv, ii) => (inv.ngay === ngay ? ii : -1)).filter((x) => x >= 0) : [];
    if (iis.length === 0) return;
    const n = cis.length;
    const m = Math.max(iis.length, n); // thêm cột giả nếu thiếu hóa đơn
    const BIG = 1e9;
    const cost: number[][] = cis.map((ci) =>
      Array.from({ length: m }, (_, j) => {
        if (j >= iis.length) return 1e12; // cột giả = không ghép
        const diff = invoices[iis[j]].tien - creditRows[ci].amount;
        const d = Math.abs(diff);
        if (d > MAX_DIFF) return BIG; // lệch quá ngưỡng = coi như chưa ghép được
        return diff >= 0 ? d : d + LOWER_PENALTY; // hóa đơn nhỏ hơn bị cộng phạt
      }),
    );
    hungarian(cost).forEach((j, r) => {
      if (j < 0 || j >= iis.length || cost[r][j] >= BIG) return;
      assigned.set(cis[r], iis[j]);
      invoices[iis[j]].used = true;
    });
    // dòng chưa ghép được (lệch > MAX_DIFF): điền hóa đơn cùng ngày còn lại gần nhất và bôi đỏ
    cis.forEach((ci) => {
      if (assigned.has(ci)) return;
      let best = -1;
      let bestD = Infinity;
      for (const ii of iis) {
        if (invoices[ii].used) continue;
        const d = Math.abs(invoices[ii].tien - creditRows[ci].amount);
        if (d < bestD) {
          bestD = d;
          best = ii;
        }
      }
      if (best >= 0) {
        assigned.set(ci, best);
        invoices[best].used = true;
        flaggedRows.add(creditRows[ci].row);
      }
    });
  });
  creditRows.forEach((c, ci) => {
    if (!assigned.has(ci)) flaggedRows.add(c.row);
  });
  return { assigned, flaggedRows };
}

/**
 * Chèn `headers.length` cột mới ngay sau cột `afterCol`, copy style từ cột afterCol,
 * dịch độ rộng cột và các vùng gộp ô. Trả về cột mới đầu tiên.
 */
export function insertColumnsAfter(
  ws: ExcelJS.Worksheet,
  afterCol: number,
  headerRow: number,
  headers: string[],
): number {
  const n = headers.length;
  const newCol = afterCol + 1;
  const oldWidths: number[] = [];
  for (let c = 1; c <= ws.columnCount + n; c++) oldWidths[c] = ws.getColumn(c).width ?? 10;

  // gỡ các vùng gộp bị ảnh hưởng, chèn cột, rồi gộp lại ở vị trí mới
  const merges: { top: number; left: number; bottom: number; right: number }[] = Object.values(
    (ws as any)._merges || {},
  ).map((m: any) => ({ ...m.model }));
  const affected = merges.filter((m) => m.right >= newCol);
  affected.forEach((m) => ws.unMergeCells(m.top, m.left, m.bottom, m.right));

  ws.spliceColumns(newCol, 0, ...headers.map(() => [] as any[]));

  affected.forEach((m) => {
    const left = m.left >= newCol ? m.left + n : m.left; // nằm hẳn bên phải thì dịch cả khối
    ws.mergeCells(m.top, left, m.bottom, m.right + n);
  });

  for (let c = ws.columnCount; c > afterCol; c--) {
    ws.getColumn(c).width = c - n >= newCol ? oldWidths[c - n] : 18;
  }
  headers.forEach((h, i) => {
    ws.getColumn(newCol + i).width = 18;
    for (let r = headerRow; r <= ws.rowCount; r++) {
      const src = ws.getRow(r).getCell(afterCol);
      ws.getRow(r).getCell(newCol + i).style = JSON.parse(JSON.stringify(src.style));
    }
    ws.getRow(headerRow).getCell(newCol + i).value = h;
  });
  return newCol;
}

/** Bôi đỏ cả dòng (từ cột 1 đến cột cuối). */
export function paintRowsRed(ws: ExcelJS.Worksheet, rows: Iterable<number>) {
  const lastCol = ws.columnCount;
  for (const rn of rows) {
    const row = ws.getRow(rn);
    for (let c = 1; c <= lastCol; c++) {
      const cell = row.getCell(c);
      // gán style mới (copy) để không lan sang các ô dùng chung style
      cell.style = {
        ...JSON.parse(JSON.stringify(cell.style)),
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF7C80' } },
      };
    }
  }
}

/** Đọc text của ô; ô nằm trong vùng gộp có thể làm exceljs văng lỗi nên trả về '' nếu lỗi. */
export function cellText(cell: ExcelJS.Cell): string {
  try {
    return String(cell.text ?? '');
  } catch {
    return '';
  }
}

/**
 * Một số file sao kê ghi font dạng <b val="false"/> <strike val="false"/>. exceljs coi sự có mặt của thẻ
 * là BẬT (bỏ qua val) nên chữ bị đậm, nghiêng, gạch ngang. Xóa các thẻ có val=false/0 trong styles.xml trước khi load.
 */
export function fixBooleanFonts(buf: Buffer): Buffer {
  const zip = new PizZip(buf);
  const f = zip.file('xl/styles.xml');
  if (!f) return buf;
  const xml = f.asText();
  const fixed = xml.replace(/<(b|i|strike|condense|extend|outline|shadow) val="(false|0)"\s*\/>/g, '');
  if (fixed === xml) return buf;
  zip.file('xl/styles.xml', fixed);
  return zip.generate({ type: 'nodebuffer', compression: 'DEFLATE' });
}
