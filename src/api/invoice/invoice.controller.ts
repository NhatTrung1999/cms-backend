import { pipeline } from 'node:stream/promises';
import {
  Body,
  Controller,
  Get,
  Param,
  Patch,
  Post,
  Query,
  Request,
  Res,
  StreamableFile,
} from '@nestjs/common';
import type { Response } from 'express';
import { getUserId, UserRequest } from 'src/helper/common.helper';
import type {
  InvoiceFields,
  InvoiceFolder,
  InvoiceLogQuery,
} from 'src/types/invoice';
import { InvoiceService } from './invoice.service';

@Controller('invoice')
export class InvoiceController {
  constructor(private readonly invoiceService: InvoiceService) {}

  @Get('get-data')
  async getInvoices(
    @Query('factory') factory: string,
    @Query('year') year: string,
    @Query('month') month: string,
  ) {
    return this.invoiceService.getInvoices({ factory, year, month });
  }

  @Get('get-log')
  async getLogs(@Query() query: InvoiceLogQuery) {
    return this.invoiceService.getLogs(query);
  }

  @Get('export-excel')
  async exportExcel(
    @Query('factory') factory: string,
    @Query('year') year: string,
    @Query('month') month: string,
    @Query('status') status: string,
  ) {
    const file = await this.invoiceService.exportExcel(
      { factory, year, month },
      status,
    );
    return new StreamableFile(file, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      disposition: 'attachment; filename="Invoice.xlsx"',
      length: file.length,
    });
  }

  @Get('export-photos')
  async exportPhotos(
    @Query('factory') factory: string,
    @Query('year') year: string,
    @Query('month') month: string,
    @Query('status') status: string,
    @Res() res: Response,
  ) {
    const zip = await this.invoiceService.exportPhotos(
      { factory, year, month },
      status,
    );
    res.attachment('Invoice_Photos.zip');
    // Stops when someone closes the page. When it goes wrong halfway, the connection is
    // cut, so that the browser does not take half a ZIP for a whole one.
    await pipeline(zip, res).catch(() => undefined);
  }

  @Get('photo/:id')
  async getPhoto(
    @Param('id') id: string,
    @Query('size') size: string | undefined,
    @Res() res: Response,
  ) {
    const { photo, type } = await this.invoiceService.getPhoto(
      id,
      size === 'small',
    );
    // Kept by the browser for a day, so the table does not load it each time.
    res.set('Cache-Control', 'private, max-age=86400').type(type).send(photo);
  }

  @Patch('update/:id')
  async updateInvoice(
    @Param('id') id: string,
    @Body() body: Partial<InvoiceFields>,
    @Request() req: UserRequest,
  ) {
    return this.invoiceService.updateInvoice(id, body, getUserId(req));
  }

  @Get('sync')
  getSync() {
    return this.invoiceService.getSync();
  }

  @Post('sync')
  startSync(@Body() body: InvoiceFolder, @Request() req: UserRequest) {
    const { factory, year, month } = body;
    return this.invoiceService.startSync(
      { factory, year, month },
      getUserId(req),
    );
  }
}
