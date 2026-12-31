import { Module } from '@nestjs/common';
import { DatabaseModule } from 'src/database/database.module';
import { ClaudeService } from './claude.service';
import { DriveService } from './drive.service';
import { InvoiceController } from './invoice.controller';
import { InvoiceService } from './invoice.service';
import { PhotoService } from './photo.service';

@Module({
  imports: [DatabaseModule],
  controllers: [InvoiceController],
  providers: [InvoiceService, DriveService, PhotoService, ClaudeService],
})
export class InvoiceModule {}
