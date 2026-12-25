import { Controller, Get, Post, Render, Res, UploadedFiles, UseGuards, UseInterceptors } from '@nestjs/common';
import { FileFieldsInterceptor } from '@nestjs/platform-express';
import { JwtAuthGuard } from '../auth/jwt-auth.guard';
import { DoiChieuNganHangService } from './doi-chieu-ngan-hang.service';

@Controller('doi-chieu-ngan-hang')
@UseGuards(JwtAuthGuard)
export class DoiChieuNganHangController {
  constructor(private readonly doiChieuService: DoiChieuNganHangService) {}

  @Get()
  @Render('doi-chieu-ngan-hang')
  page() {
    return { title: 'Đối chiếu ngân hàng' };
  }

  @Post('upload')
  @UseInterceptors(FileFieldsInterceptor([{ name: 'file1', maxCount: 1 }, { name: 'file2', maxCount: 1 }]))
  async upload(@UploadedFiles() files: { file1?: Express.Multer.File[]; file2?: Express.Multer.File[] }, @Res() res: any) {
    const f1 = files?.file1?.[0];
    const f2 = files?.file2?.[0];
    if (!f1 || !f2) {
      return res.render('doi-chieu-ngan-hang', { title: 'Đối chiếu ngân hàng', error: 'Vui lòng chọn đủ 2 file' });
    }
    try {
      const r = await this.doiChieuService.doiChieu(f1.buffer, f2.buffer);
      res.set({
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="filedich.xlsx"',
        'X-Matched': `${r.matched}/${r.credits}`,
        'X-Flagged': `${r.flagged}`,
      });
      res.send(r.buffer);
    } catch (e: any) {
      return res.render('doi-chieu-ngan-hang', { title: 'Đối chiếu ngân hàng', error: e.message });
    }
  }
}
