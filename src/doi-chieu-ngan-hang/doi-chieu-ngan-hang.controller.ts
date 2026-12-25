import { Body, Controller, Get, Post, Render, Req, Res, UploadedFiles, UseGuards, UseInterceptors } from '@nestjs/common';
import { FileFieldsInterceptor } from '@nestjs/platform-express';
import { JwtAuthGuard } from '../auth/jwt-auth.guard';
import { DoiChieuNganHangService } from './doi-chieu-ngan-hang.service';

@Controller('doi-chieu-ngan-hang')
@UseGuards(JwtAuthGuard)
export class DoiChieuNganHangController {
  constructor(private readonly doiChieuService: DoiChieuNganHangService) {}

  private banksView(selected?: string) {
    return this.doiChieuService.listBanks().map((b) => ({ ...b, selected: b.id === selected }));
  }

  @Get()
  @Render('doi-chieu-ngan-hang')
  page() {
    return { title: 'Đối chiếu ngân hàng', banks: this.banksView() };
  }

  @Post('upload')
  @UseInterceptors(FileFieldsInterceptor([{ name: 'file1', maxCount: 1 }, { name: 'file2', maxCount: 1 }]))
  async upload(
    @UploadedFiles() files: { file1?: Express.Multer.File[]; file2?: Express.Multer.File[] },
    @Body('bank') bank: string,
    @Req() req: any,
    @Res() res: any,
  ) {
    // trang gọi bằng fetch (có header này) thì trả lỗi dạng JSON, ngược lại render lại trang
    const isFetch = req.headers['x-requested-with'] === 'fetch';
    const fail = (message: string, selected?: string) =>
      isFetch
        ? res.status(400).json({ error: message })
        : res.render('doi-chieu-ngan-hang', { title: 'Đối chiếu ngân hàng', banks: this.banksView(selected), error: message });

    if (!bank) return fail('Vui lòng chọn ngân hàng');
    const f1 = files?.file1?.[0];
    const f2 = files?.file2?.[0];
    if (!f1 || !f2) {
      return fail('Vui lòng chọn đủ 2 file', bank);
    }
    try {
      const now = new Date();
      const ddmmyyyy = `${String(now.getDate()).padStart(2, '0')}${String(now.getMonth() + 1).padStart(2, '0')}${now.getFullYear()}`;
      const fileName = `DoiChieu_${bank.toUpperCase()}_${ddmmyyyy}.xlsx`;
      const r = await this.doiChieuService.doiChieu(bank, f1.buffer, f2.buffer);
      res.set({
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="${fileName}"`,
        'X-Matched': `${r.matched}/${r.credits}`,
        'X-Flagged': `${r.flagged}`,
      });
      res.send(r.buffer);
    } catch (e: any) {
      return fail(e.message, bank);
    }
  }
}
