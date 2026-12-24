import {
  Controller,
  Get,
  NotFoundException,
  Param,
  Query,
  Request,
  Res,
} from '@nestjs/common';
import { FilemanagementService } from './filemanagement.service';
import { getUserId, UserRequest } from 'src/helper/common.helper';
import { Response } from 'express';
import * as fs from 'fs';
import * as path from 'path';

@Controller('filemanagement')
export class FilemanagementController {
  constructor(private readonly filemanagementService: FilemanagementService) {}

  @Get('get-data')
  async getData(
    @Query('Module') module: string,
    @Query('File_Name') file_name: string,
    @Request() req: UserRequest,
    @Query('sortField') sortField: string,
    @Query('sortOrder') sortOrder: string,
  ) {
    const userID = getUserId(req);
    const response = await this.filemanagementService.getData(
      module,
      file_name,
      userID,
      sortField,
      sortOrder,
    );

    return {
      statusCode: 200,
      message: 'Data List successfully!',
      data: response,
    };
  }

  @Get('generate-file-excel')
  async generateFileExcel(
    @Query('Module') module: string,
    @Query('DateFrom') dateFrom: string,
    @Query('DateTo') dateTo: string,
    @Query('Factory') factory: string,
    @Query('RY') ry: string,
    @Request() req: UserRequest,
    // One ticked column arrives as plain text, several as a list.
    @Query('Fields') fields?: string | string[],
    @Query('UnitWeight') unitWeight?: boolean,
    @Query('Weight') weight?: boolean,
    @Query('Departure') departure?: boolean,
  ) {
    const userID = getUserId(req);
    const res = await this.filemanagementService.generateFileExcel(
      module,
      dateFrom,
      dateTo,
      factory,
      ry,
      userID,
      fields === undefined ? undefined : [fields].flat(),
      String(unitWeight) === 'true',
      String(weight) === 'true',
      String(departure) === 'true',
    );
    if (!res) return { statusCode: 401, message: 'Error export!' };
    return {
      statusCode: 200,
      message: 'Export success. Please wait for 5 minutes!',
    };
  }

  @Get('download/:id')
  async downloadFile(@Param('id') id: string, @Res() res: Response) {
    const fileRecord = await this.filemanagementService.getFileById(id);
    if (!fs.existsSync(fileRecord.Path)) {
      throw new NotFoundException('File not found on server');
    }
    return res.download(fileRecord.Path, path.basename(fileRecord.File_Name));
  }
}
