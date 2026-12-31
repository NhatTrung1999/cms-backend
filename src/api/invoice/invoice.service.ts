import { Inject, Injectable, NotFoundException } from '@nestjs/common';
import dayjs from 'dayjs';
import { QueryTypes } from 'sequelize';
import { Sequelize } from 'sequelize-typescript';
import { getOwn } from 'src/helper/object.helper';
import type {
  DrivePhoto,
  InvoiceFields,
  InvoiceFolder,
  InvoiceLog,
  InvoiceLogQuery,
  InvoiceStatus,
  PhotoReading,
  SavedInvoice,
  SyncState,
} from 'src/types/invoice';
import { ClaudeService } from './claude.service';
import { DriveService } from './drive.service';
import { buildInvoiceExcel } from './invoice.excel';
import { cleanFields, getStatus } from './invoice.helper';
import { zipPhotos } from './invoice.zip';
import { PhotoService } from './photo.service';

/** Photos read or saved at the same time. */
const AT_ONCE = 4;

const INVOICE_COLUMNS = `
  ID AS id,
  DriveFileId AS driveFileId,
  Factory AS factory,
  [Year] AS year,
  [Month] AS month,
  [Status] AS status,
  ReceiptNumber AS receiptNumber,
  CONVERT(VARCHAR(10), InvoiceDate, 23) AS date,
  FuelType AS fuelType,
  Liters AS liters,
  PricePerLiter AS pricePerLiter,
  TotalPaid AS totalPaid,
  PlateNumber AS plateNumber,
  StationCode AS stationCode,
  StationName AS stationName`;

/** Columns by which the page can sort the log. */
const LOG_SORT: Record<string, string> = {
  createdDate: 'L.CreatedDate',
  createdBy: 'L.CreatedBy',
  factory: 'I.Factory',
  receiptNumber: 'I.ReceiptNumber',
  field: 'L.Field',
};

const getMessage = (error: unknown) => {
  const message = error instanceof Error ? error.message : String(error);
  return message.includes('invalid_grant')
    ? 'The Google sign-in has expired. Sign in again and update GOOGLE_REFRESH_TOKEN in .env'
    : message;
};

@Injectable()
export class InvoiceService {
  /** One sync at a time, so that nobody pays to read the same photo twice. */
  private sync: SyncState = {
    running: false,
    total: null,
    done: 0,
    failed: 0,
    skipped: [],
    error: null,
  };

  constructor(
    @Inject('EIP') private readonly EIP: Sequelize,
    private readonly driveService: DriveService,
    private readonly photoService: PhotoService,
    private readonly claudeService: ClaudeService,
  ) {}

  // ─── Invoices ──────────────────────────────────────────────────────────────

  async getInvoices(filter: InvoiceFolder) {
    return this.EIP.query<SavedInvoice>(
      `SELECT ${INVOICE_COLUMNS}
        FROM CMW_Invoice
        WHERE (:factory = 'ALL' OR Factory = :factory)
          AND [Year] = :year
          AND (:month = 'ALL' OR [Month] = :month)
        ORDER BY InvoiceDate, CreatedDate, ID`,
      { replacements: { ...filter }, type: QueryTypes.SELECT },
    );
  }

  async exportExcel(filter: InvoiceFolder, status: string) {
    return buildInvoiceExcel(await this.getExported(filter, status));
  }

  async exportPhotos(filter: InvoiceFolder, status: string) {
    const invoices = await this.getExported(filter, status);
    if (invoices.length === 0) {
      throw new NotFoundException('No invoices found!');
    }
    return zipPhotos(invoices, (driveFileId) =>
      this.photoService.getPhoto(driveFileId, false),
    );
  }

  /** Both exports number these invoices in this order; `status` 'ALL' for every status. */
  private async getExported(filter: InvoiceFolder, status: string) {
    return (await this.getInvoices(filter)).filter(
      (invoice) => status === 'ALL' || invoice.status === status,
    );
  }

  /**
   * Saves what someone corrected, and decides again whether the invoice counts. Every
   * changed field is logged; without its log a correction is not saved either.
   */
  async updateInvoice(
    id: string,
    data: Partial<InvoiceFields>,
    userId: string | null,
  ) {
    const fields = cleanFields(data);
    const invoice = await this.getInvoice(id);
    const status = await this.getFinalStatus(fields, invoice, id);
    const saved = { ...fields, status };
    const changes = (Object.keys(saved) as (keyof typeof saved)[])
      .filter((field) => saved[field] !== invoice[field])
      .map((field) => [
        id,
        field,
        invoice[field]?.toString() ?? null,
        saved[field]?.toString() ?? null,
        userId,
      ]);

    await this.EIP.query(
      `SET XACT_ABORT ON;
      BEGIN TRANSACTION;
      UPDATE CMW_Invoice
        SET ReceiptNumber = :receiptNumber,
            InvoiceDate = :date,
            FuelType = :fuelType,
            Liters = :liters,
            PricePerLiter = :pricePerLiter,
            TotalPaid = :totalPaid,
            PlateNumber = :plateNumber,
            StationCode = :stationCode,
            StationName = :stationName,
            [Status] = :status,
            UpdatedBy = :userId,
            UpdatedDate = GETDATE()
        WHERE ID = :id;
      ${
        changes.length > 0
          ? `INSERT INTO CMW_Invoice_Log
              (InvoiceID, Field, OldValue, NewValue, CreatedBy)
              VALUES :changes;`
          : ''
      }
      COMMIT;`,
      { replacements: { ...saved, userId, id, changes } },
    );
    return this.getInvoice(id);
  }

  /** One page of what was corrected from `dateFrom` to `dateTo` (YYYY-MM-DD). */
  async getLogs(query: InvoiceLogQuery) {
    const { dateFrom = '', dateTo = '', factory = 'ALL' } = query;
    const page = Number(query.page) || 1;
    const limit = Number(query.limit) || 20;
    const offset = (page - 1) * limit;

    const column = getOwn(LOG_SORT, query.sortField) ?? LOG_SORT.createdDate;
    const order = [
      `${column} ${query.sortOrder === 'asc' ? 'ASC' : 'DESC'}`,
      // SQL Server does not take the same column twice.
      ...(column === LOG_SORT.createdDate ? [] : ['L.CreatedDate DESC']),
      'L.InvoiceID',
      'L.ID',
    ];

    const data = await this.EIP.query<InvoiceLog & { total: number }>(
      `SELECT L.ID AS id,
              CONVERT(VARCHAR(19), L.CreatedDate, 120) AS createdDate,
              L.CreatedBy AS createdBy,
              I.Factory AS factory,
              I.[Year] AS year,
              I.[Month] AS month,
              I.ReceiptNumber AS receiptNumber,
              L.Field AS field,
              L.OldValue AS oldValue,
              L.NewValue AS newValue,
              COUNT(*) OVER() AS total
        FROM CMW_Invoice_Log L
        JOIN CMW_Invoice I ON I.ID = L.InvoiceID
        WHERE (:dateFrom = '' OR L.CreatedDate >= CAST(:dateFrom AS DATE))
          AND (
            :dateTo = ''
            OR L.CreatedDate < DATEADD(DAY, 1, CAST(:dateTo AS DATE))
          )
          AND (:factory = 'ALL' OR I.Factory = :factory)
        ORDER BY ${order.join(', ')}
        OFFSET :offset ROWS FETCH NEXT :limit ROWS ONLY`,
      {
        replacements: { dateFrom, dateTo, factory, offset, limit },
        type: QueryTypes.SELECT,
      },
    );
    const total = data[0]?.total ?? 0;
    return { data, page, limit, total, hasMore: offset + data.length < total };
  }

  async getPhoto(id: string, isSmall: boolean) {
    const { driveFileId } = await this.getInvoice(id);
    return this.photoService.getPhoto(driveFileId, isSmall);
  }

  private async getInvoice(id: string) {
    const [invoice] = await this.EIP.query<SavedInvoice>(
      `SELECT ${INVOICE_COLUMNS}
        FROM CMW_Invoice
        WHERE CONVERT(VARCHAR(36), ID) = :id`,
      { replacements: { id }, type: QueryTypes.SELECT },
    );
    if (!invoice) throw new NotFoundException('Invoice not found!');
    return invoice;
  }

  /** An invoice that is fine by itself is a duplicate when another photo already counts it. */
  private async getFinalStatus(
    fields: InvoiceFields,
    folder: InvoiceFolder,
    id: string | null,
  ): Promise<InvoiceStatus> {
    const status = getStatus(fields, folder);
    if (status !== 'OK') return status;

    const same = await this.EIP.query(
      `SELECT TOP 1 ID
        FROM CMW_Invoice
        WHERE [Status] = 'OK'
          AND ReceiptNumber = :receiptNumber
          AND InvoiceDate = :date
          AND TotalPaid = :totalPaid
          AND (
            StationCode = :stationCode
            OR StationCode IS NULL
            OR :stationCode IS NULL
          )
          AND (:id IS NULL OR CONVERT(VARCHAR(36), ID) <> :id)`,
      { replacements: { ...fields, id }, type: QueryTypes.SELECT },
    );
    return same.length > 0 ? 'DUPLICATE' : 'OK';
  }

  // ─── Sync from Drive ───────────────────────────────────────────────────────

  getSync() {
    return this.sync;
  }

  /** Starts reading the new photos and answers at once; getSync() tells how far it is. */
  startSync(filter: InvoiceFolder, userId: string | null) {
    if (!this.sync.running) {
      this.sync = {
        running: true,
        total: null,
        done: 0,
        failed: 0,
        skipped: [],
        error: null,
      };
      void this.readNewPhotos(filter, userId)
        .catch((error: unknown) => {
          this.sync.error = getMessage(error);
        })
        .finally(() => {
          this.sync.running = false;
        });
    }
    return this.sync;
  }

  private async readNewPhotos(filter: InvoiceFolder, userId: string | null) {
    const { photos, skipped } = await this.driveService.listPhotos(filter);
    this.sync.skipped = skipped;

    const known = await this.getKnownFolders();
    await this.saveKnownPhotos(
      photos.map(({ id }) => id).filter((id) => known.has(id)),
    );

    const newPhotos: DrivePhoto[] = [];
    for (const photo of photos) {
      const folder = known.get(photo.id);
      if (!folder) newPhotos.push(photo);
      else if (
        folder.factory !== photo.factory ||
        folder.year !== photo.year ||
        folder.month !== photo.month
      ) {
        await this.moveInvoice(folder.id, photo);
      }
    }
    this.sync.total = newPhotos.length;

    for (let i = 0; i < newPhotos.length; i += AT_ONCE) {
      const group = newPhotos.slice(i, i + AT_ONCE);
      // The photo is saved first, so that no invoice is without one.
      const readings = await Promise.allSettled(
        group.map(async ({ id }) => {
          await this.photoService.savePhoto(id);
          return this.claudeService.readPhoto(
            await this.photoService.getReadable(id),
          );
        }),
      );

      // Saved one by one, so that two photos of one invoice in a group are noticed.
      let lastError: unknown;
      let failed = 0;
      for (const [index, reading] of readings.entries()) {
        if (reading.status === 'fulfilled') {
          await this.saveReading(group[index], reading.value, userId);
          this.sync.done += 1;
        } else {
          lastError = reading.reason;
          failed += 1;
        }
      }
      this.sync.failed += failed;
      if (failed > 0) this.sync.error = getMessage(lastError);
      // Nothing works, such as no internet or a wrong key: no use in going on.
      if (failed === group.length) return;
    }
  }

  /** Photos that were read before, but are not on this server, such as after a move. */
  private async saveKnownPhotos(ids: string[]) {
    const unsaved = await this.photoService.getUnsaved(ids);
    for (let i = 0; i < unsaved.length; i += AT_ONCE) {
      const results = await Promise.allSettled(
        unsaved
          .slice(i, i + AT_ONCE)
          .map((id) => this.photoService.savePhoto(id)),
      );
      const failures = results.filter((result) => result.status === 'rejected');
      if (failures.length > 0) {
        this.sync.error = getMessage(failures[0].reason);
      }
      // Nothing works, such as a full disk: no use in going on.
      if (failures.length === results.length) return;
    }
  }

  private async getKnownFolders() {
    const rows = await this.EIP.query<
      InvoiceFolder & { id: string; driveFileId: string }
    >(
      `SELECT ID AS id,
              DriveFileId AS driveFileId,
              Factory AS factory,
              [Year] AS year,
              [Month] AS month
        FROM CMW_Invoice`,
      { type: QueryTypes.SELECT },
    );
    return new Map(rows.map((row) => [row.driveFileId, row]));
  }

  /** The photo was put in another folder on Drive, so it can be in the right month now. */
  private async moveInvoice(id: string, folder: InvoiceFolder) {
    const invoice = await this.getInvoice(id);
    const { factory, year, month } = folder;
    const status =
      invoice.status === 'NOT_FUEL' || invoice.status === 'ERROR'
        ? invoice.status
        : await this.getFinalStatus(invoice, folder, id);

    await this.EIP.query(
      `UPDATE CMW_Invoice
        SET Factory = :factory,
            [Year] = :year,
            [Month] = :month,
            [Status] = :status
        WHERE ID = :id`,
      { replacements: { factory, year, month, status, id } },
    );
  }

  /** The same photo can come from another copy of this system; the first one stays. */
  private async saveReading(
    photo: DrivePhoto,
    reading: PhotoReading,
    userId: string | null,
  ) {
    const { fields, errorMessage = null, rawData = null } = reading;
    const status =
      reading.status ?? (await this.getFinalStatus(fields, photo, null));

    await this.EIP.query(
      `INSERT INTO CMW_Invoice
        (
          DriveFileId, [FileName], UploadedDate, Factory, [Year], [Month],
          ReceiptNumber, InvoiceDate, FuelType, Liters, PricePerLiter,
          TotalPaid, PlateNumber, StationCode, StationName,
          [Status], ErrorMessage, RawData, CreatedBy
        )
        SELECT
          :driveFileId, :fileName, :uploadedDate, :factory, :year, :month,
          :receiptNumber, :date, :fuelType, :liters, :pricePerLiter,
          :totalPaid, :plateNumber, :stationCode, :stationName,
          :status, :errorMessage, :rawData, :userId
        WHERE NOT EXISTS (
          SELECT 1 FROM CMW_Invoice WHERE DriveFileId = :driveFileId
        )`,
      {
        replacements: {
          ...fields,
          driveFileId: photo.id,
          fileName: photo.name.slice(0, 500),
          uploadedDate: dayjs(photo.createdTime).format('YYYY-MM-DDTHH:mm:ss'),
          factory: photo.factory,
          year: photo.year,
          month: photo.month,
          status,
          errorMessage,
          rawData,
          userId,
        },
      },
    );
  }
}
