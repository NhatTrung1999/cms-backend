/** Only OK invoices are counted in the totals. */
export type InvoiceStatus =
  | 'OK'
  | 'NEEDS_REVIEW'
  | 'WRONG_MONTH'
  | 'DUPLICATE'
  | 'NOT_FUEL'
  | 'ERROR';

/** What is on an invoice; null when it is not on it or cannot be read. */
export type InvoiceFields = {
  receiptNumber: string | null;
  /** YYYY-MM-DD */
  date: string | null;
  fuelType: string | null;
  liters: number | null;
  pricePerLiter: number | null;
  totalPaid: number | null;
  plateNumber: string | null;
  stationCode: string | null;
  stationName: string | null;
};

/** The Drive folder a photo is in: factory / year / month (01-12). */
export type InvoiceFolder = { factory: string; year: string; month: string };

export type Invoice = InvoiceFolder &
  InvoiceFields & { id: string; status: InvoiceStatus };

export type SavedInvoice = Invoice & { driveFileId: string };

/** One field that someone corrected on an invoice. */
export type InvoiceLog = InvoiceFolder & {
  id: string;
  /** YYYY-MM-DD HH:mm:ss */
  createdDate: string;
  createdBy: string | null;
  /** As it is now, also when it was the number that was corrected. */
  receiptNumber: string | null;
  field: keyof InvoiceFields | 'status';
  oldValue: string | null;
  newValue: string | null;
};

export type InvoiceLogQuery = {
  dateFrom: string;
  dateTo: string;
  factory: string;
  page: string;
  limit: string;
  sortField: string;
  sortOrder: string;
};

export type DrivePhoto = InvoiceFolder & {
  id: string;
  name: string;
  createdTime: string;
};

export type PhotoFile = { photo: Buffer; type: string };

/** What came out of one photo, before it is compared with the other invoices. */
export type PhotoReading = {
  fields: InvoiceFields;
  /** Set when the photo holds no fuel invoice, or cannot be read at all. */
  status?: 'NOT_FUEL' | 'ERROR';
  errorMessage?: string;
  /** Everything that was read, as JSON. */
  rawData?: string;
};

/** Progress of the reading of new photos, shown to everyone on the page. */
export type SyncState = {
  running: boolean;
  /** New photos found on Drive; null until the folders have been listed. */
  total: number | null;
  done: number;
  /** Photos that failed; they are not saved, so the next sync tries them again. */
  failed: number;
  /** Folders and files that are not in a factory / year / month folder. */
  skipped: string[];
  error: string | null;
};
