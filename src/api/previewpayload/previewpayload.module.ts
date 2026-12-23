import { Module } from '@nestjs/common';
import { PreviewpayloadService } from './previewpayload.service';
import { PreviewpayloadController } from './previewpayload.controller';
import { DatabaseModule } from 'src/database/database.module';
import { EventsModule } from '../events/events.module';
import { Cat6Module } from '../cat6/cat6.module';

@Module({
  imports: [DatabaseModule, EventsModule, Cat6Module],
  controllers: [PreviewpayloadController],
  providers: [PreviewpayloadService],
})
export class PreviewpayloadModule {}
