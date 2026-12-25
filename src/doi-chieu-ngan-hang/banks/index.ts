import { DoiChieuResult } from './common';
import { xuLyTPBank } from './tpbank';
import { xuLyMB } from './mb';

export interface BankHandler {
  id: string;
  name: string;
  /** file1 = file hóa đơn (nguồn 1), file2 = sao kê ngân hàng (nguồn 2) -> file đích */
  process: (file1: Buffer, file2: Buffer) => Promise<DoiChieuResult>;
}

/** Danh sách ngân hàng được hỗ trợ. Thêm ngân hàng mới: tạo file banks/<ten>.ts rồi khai báo thêm ở đây. */
export const BANKS: BankHandler[] = [
  { id: 'tpbank', name: 'TPBank', process: xuLyTPBank },
  { id: 'mb', name: 'MB (Quân đội)', process: xuLyMB },
];
