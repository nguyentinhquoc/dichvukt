import { BadRequestException, Injectable } from '@nestjs/common';
import { BANKS } from './banks';
import { DoiChieuResult } from './banks/common';

@Injectable()
export class DoiChieuNganHangService {
  listBanks() {
    return BANKS.map((b) => ({ id: b.id, name: b.name }));
  }

  async doiChieu(bankId: string, file1: Buffer, file2: Buffer): Promise<DoiChieuResult> {
    const bank = BANKS.find((b) => b.id === bankId);
    if (!bank) throw new BadRequestException('Ngân hàng không hợp lệ');
    return bank.process(file1, file2);
  }
}
