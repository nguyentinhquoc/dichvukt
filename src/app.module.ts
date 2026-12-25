import { Module } from '@nestjs/common';
import { ConfigModule } from '@nestjs/config';
import { TypeOrmModule } from '@nestjs/typeorm';
import { AppController } from './app.controller';
import { AppService } from './app.service';
import { DoiChieuNganHangController } from './doi-chieu-ngan-hang/doi-chieu-ngan-hang.controller';
import { DoiChieuNganHangService } from './doi-chieu-ngan-hang/doi-chieu-ngan-hang.service';
import { AuthModule } from './auth/auth.module';
import { CompanyModule } from './company/company.module';
import { User } from './entities/user.entity';
import { Company } from './entities/company.entity';
import { CompanyInfo } from './entities/company-info.entity';

@Module({
  imports: [
    ConfigModule.forRoot({
      isGlobal: true,
    }),
    TypeOrmModule.forRoot({
      type: 'mysql',
      host: process.env.DB_HOST || 'localhost',
      port: parseInt(process.env.DB_PORT || '3306'),
      username: process.env.DB_USERNAME || 'root',
      password: process.env.DB_PASSWORD || '',
      database: process.env.DB_DATABASE || 'ke-toan',
      entities: [User, Company, CompanyInfo],
      synchronize: true, // Tự động tạo bảng (chỉ dùng dev)
    }),
    AuthModule,
    CompanyModule,
  ],
  controllers: [AppController, DoiChieuNganHangController],
  providers: [AppService, DoiChieuNganHangService],
})
export class AppModule {}
