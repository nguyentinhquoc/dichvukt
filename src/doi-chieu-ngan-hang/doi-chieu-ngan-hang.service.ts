import { Injectable } from '@nestjs/common';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

export interface DoiChieuResult {
  buffer: Buffer;
  matched: number;
  credits: number;
  flagged: number;
}

const LOWER_PENALTY = 100000; // phạt khi hóa đơn < tiền chuyển khoản (luôn thua mọi hóa đơn >= trong ngưỡng)
const MAX_DIFF = 1000; // lệch tiền quá mức này thì bôi đỏ dòng

/** Chuẩn hóa ngày về dạng yyyy-mm-dd (hỗ trợ số serial Excel, Date, chuỗi dd/mm/yyyy). */
function dateKey(v: any): string {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'number') {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return d.toISOString().slice(0, 10);
  }
  const m = String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return '';
}

@Injectable()
export class DoiChieuNganHangService {
  /**
   * file1: sheet HoaDon_TongQuat -> lấy các hóa đơn HTTT = CK (cột I),
   *        số hóa đơn = cột K, tiền thanh toán = cột R.
   * file2: sao kê ngân hàng -> chèn 2 cột "Số Tiền", "Số Hóa đơn" sau cột Ghi có.
   * Mỗi dòng Ghi có được ghép với hóa đơn CK CÙNG NGÀY (Ngày giá trị = cột H "Ngày")
   * có tiền gần nhất, mỗi hóa đơn chỉ dùng 1 lần.
   * Trong ngưỡng, ưu tiên hóa đơn có tiền >= tiền chuyển khoản (vd 20.200: lấy 20.300 trước 20.050).
   * Bôi đỏ dòng nếu không có hóa đơn cùng ngày, hoặc tiền lệch quá 1000.
   */
  async doiChieu(file1: Buffer, file2: Buffer): Promise<DoiChieuResult> {
    // ---- file nguồn 1 ----
    const wb1 = XLSX.read(file1, { type: 'buffer' });
    const ws1 = wb1.Sheets['HoaDon_TongQuat'];
    if (!ws1) throw new Error('File nguồn 1 không có sheet "HoaDon_TongQuat"');
    const rows1 = XLSX.utils.sheet_to_json<any[]>(ws1, {
      header: 1,
      defval: '',
      range: 4, // bỏ 4 dòng đầu (tiêu đề + header)
    });
    const COL_I = 8;
    const COL_H = 7;
    const COL_K = 10;
    const COL_R = 17;
    const invoices = rows1
      .filter((r) => String(r[COL_I]).trim().toUpperCase() === 'CK' && r[COL_K] !== '')
      .map((r) => ({ so: r[COL_K], tien: Number(r[COL_R]) || 0, ngay: dateKey(r[COL_H]), used: false }));

    // ---- file nguồn 2 ----
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(file2 as any);
    const ws = wb.worksheets[0];

    // tìm dòng header (ô chứa "Ghi có")
    let headerRow = -1;
    let creditCol = -1;
    ws.eachRow((row, rn) => {
      if (headerRow !== -1) return;
      row.eachCell((cell, cn) => {
        if (headerRow === -1 && /Ghi có|Credit/i.test(String(cell.text)) && /Ghi có/i.test(String(cell.text))) {
          headerRow = rn;
          creditCol = cn;
        }
      });
    });
    if (headerRow === -1) throw new Error('File nguồn 2: không tìm thấy cột "Ghi có"');

    // cột Ngày giá trị
    let valueDateCol = -1;
    ws.getRow(headerRow).eachCell((cell, cn) => {
      if (valueDateCol === -1 && /Ngày giá trị|Value Date/i.test(String(cell.text))) valueDateCol = cn;
    });
    if (valueDateCol === -1) throw new Error('File nguồn 2: không tìm thấy cột "Ngày giá trị"');

    // danh sách dòng Ghi có
    const creditRows: { row: number; amount: number; ngay: string }[] = [];
    for (let r = headerRow + 1; r <= ws.rowCount; r++) {
      const v = ws.getRow(r).getCell(creditCol).value;
      const n = typeof v === 'number' ? v : NaN;
      if (!isNaN(n) && n > 0) {
        const dv = ws.getRow(r).getCell(valueDateCol).value;
        creditRows.push({ row: r, amount: n, ngay: dateKey(dv) });
      }
    }

    // Ghép tối ưu (Hungarian) trong từng ngày: ưu tiên nhiều cặp lệch <= MAX_DIFF nhất,
    // sau đó tổng chênh lệch tiền nhỏ nhất. Mỗi hóa đơn chỉ dùng 1 lần.
    // Cặp lệch > MAX_DIFF vẫn điền hóa đơn gần nhất nhưng bôi đỏ; không có hóa đơn cùng ngày -> để trống + bôi đỏ.
    const assigned = new Map<number, number>();
    const flaggedRows = new Set<number>();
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
          // ưu tiên hóa đơn có tiền >= tiền chuyển khoản; hóa đơn nhỏ hơn bị cộng phạt
          return diff >= 0 ? d : d + LOWER_PENALTY;
        }),
      );
      const colOfRow = hungarian(cost);
      colOfRow.forEach((j, r) => {
        if (j < 0 || j >= iis.length) return;
        const ci = cis[r];
        if (cost[r][j] >= BIG) return; // xử lý ở bước dưới
        assigned.set(ci, iis[j]);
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

    // ---- chèn 2 cột ----
    const newCol = creditCol + 1;
    const oldWidths: number[] = [];
    for (let c = 1; c <= ws.columnCount + 2; c++) oldWidths[c] = ws.getColumn(c).width ?? 10;
    const merges = Object.values((ws as any)._merges || {}).map((m: any) => m.model);

    ws.spliceColumns(newCol, 0, [], []);

    // độ rộng cột: dịch phải 2 cột
    for (let c = ws.columnCount; c > creditCol; c--) {
      ws.getColumn(c).width = c - 2 >= newCol ? oldWidths[c - 2] : 18;
    }
    ws.getColumn(newCol).width = 16;
    ws.getColumn(newCol + 1).width = 16;

    // merge: nếu merge trải qua vị trí chèn thì mở rộng thêm 2 cột
    for (const m of merges) {
      const { top, left, bottom, right } = m;
      if (left >= newCol) continue; // spliceColumns đã xử lý/không cần
      if (right >= newCol) {
        try {
          ws.unMergeCells(top, left, bottom, right);
        } catch {}
        ws.mergeCells(top, left, bottom, right + 2);
      }
    }

    // style: copy từ cột Ghi có
    const copyStyle = (src: ExcelJS.Cell, dst: ExcelJS.Cell) => {
      dst.style = JSON.parse(JSON.stringify(src.style));
    };
    for (let r = headerRow; r <= ws.rowCount; r++) {
      const src = ws.getRow(r).getCell(creditCol);
      copyStyle(src, ws.getRow(r).getCell(newCol));
      copyStyle(src, ws.getRow(r).getCell(newCol + 1));
    }
    ws.getRow(headerRow).getCell(newCol).value = 'Số Tiền';
    ws.getRow(headerRow).getCell(newCol + 1).value = 'Số Hóa đơn';

    // ---- điền giá trị ----
    creditRows.forEach((c, ci) => {
      const ii = assigned.get(ci);
      if (ii === undefined) return;
      const row = ws.getRow(c.row);
      row.getCell(newCol).value = invoices[ii].tien;
      row.getCell(newCol + 1).value = invoices[ii].so;
      row.getCell(newCol + 1).alignment = { horizontal: 'right', vertical: 'middle' };
    });

    // ---- bôi đỏ dòng ----
    const lastCol = ws.columnCount;
    flaggedRows.forEach((rn) => {
      const row = ws.getRow(rn);
      for (let c = 1; c <= lastCol; c++) {
        const cell = row.getCell(c);
        // gán style mới (copy) để không lan sang các ô dùng chung style
        cell.style = {
          ...JSON.parse(JSON.stringify(cell.style)),
          fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF7C80' } },
        };
      }
    });

    const out = await wb.xlsx.writeBuffer();
    return {
      buffer: Buffer.from(out as ArrayBuffer),
      matched: [...assigned.keys()].filter((ci) => !flaggedRows.has(creditRows[ci].row)).length,
      credits: creditRows.length,
      flagged: flaggedRows.size,
    };
  }
}

/** Hungarian (n hàng <= m cột). Trả về cột được gán cho mỗi hàng. */
function hungarian(a: number[][]): number[] {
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
