import dayjs from 'dayjs';
import { FACTORY_LIST } from 'src/helper/factory.helper';
import type {
  InvoiceFields,
  InvoiceFolder,
  InvoiceStatus,
} from 'src/types/invoice';

export const FUEL_TYPES = [
  'PERTALITE',
  'PERTAMAX',
  'PERTAMAX_TURBO',
  'BIO_SOLAR',
  'DEXLITE',
  'PERTAMINA_DEX',
];

// ─── Drive folders ───────────────────────────────────────────────────────────

/** The only number in a folder name such as '12', 'T12' or 'Tháng 12'. */
const getNumber = (name: string) => /^\D*(\d+)\D*$/.exec(name)?.[1] ?? '';

/** LYY has invoices only, so it is not in the list of the other pages. */
const INVOICE_FACTORIES = [...FACTORY_LIST, 'LYY'];

const getFactoryCode = (name: string) => {
  const code = name.trim().toUpperCase();
  return INVOICE_FACTORIES.includes(code) ? code : null;
};

const getYear = (name: string) => {
  const year = getNumber(name);
  return year.length === 4 ? year : null;
};

const getMonth = (name: string) => {
  const month = Number(getNumber(name));
  return month >= 1 && month <= 12 ? String(month).padStart(2, '0') : null;
};

/** Reads the folder name of each level; null when it is not one of ours. */
export const FOLDER_LEVELS = [getFactoryCode, getYear, getMonth];

// ─── Photos ──────────────────────────────────────────────────────────────────

/** Type of a photo from its first bytes; a file name can be wrong. */
export const getPhotoType = (photo: Buffer) => {
  const head = photo.toString('latin1', 0, 12);
  if (head.startsWith('\xFF\xD8\xFF')) return 'image/jpeg';
  if (head.startsWith('\x89PNG')) return 'image/png';
  if (head.startsWith('RIFF') && head.endsWith('WEBP')) return 'image/webp';
  if (/ftyp(heic|heix)$/.test(head)) return 'image/heic';
  if (head.endsWith('ftypmif1')) return 'image/heif';
  return null;
};

// ─── Fields ──────────────────────────────────────────────────────────────────

const getText = (value: unknown, maxLength: number) =>
  typeof value === 'string' || typeof value === 'number'
    ? String(value).trim().slice(0, maxLength) || null
    : null;

const getAmount = (value: unknown) => {
  const amount = Number(value);
  return amount > 0 && amount < 1e12 ? amount : null;
};

const getDate = (value: unknown) => {
  const date = getText(value, 10);
  return date && dayjs(date).format('YYYY-MM-DD') === date ? date : null;
};

/** Keeps the values that fit in CMW_Invoice; anything else becomes null. */
export const cleanFields = (
  data: Partial<Record<keyof InvoiceFields, unknown>>,
): InvoiceFields => {
  const fuelType = getText(data.fuelType, 50);
  return {
    receiptNumber: getText(data.receiptNumber, 100),
    date: getDate(data.date),
    fuelType: fuelType && FUEL_TYPES.includes(fuelType) ? fuelType : null,
    liters: getAmount(data.liters),
    pricePerLiter: getAmount(data.pricePerLiter),
    totalPaid: getAmount(data.totalPaid),
    plateNumber: getText(data.plateNumber, 50),
    stationCode: getText(data.stationCode, 50),
    stationName: getText(data.stationName, 255),
  };
};

/**
 * Status of an invoice on its own; duplicates are found in the database. Receipts
 * print two decimals of a liter, so half a hundredth of a liter is only rounding.
 * The page shows the same check while someone types (frontend utils/invoice.ts).
 */
export const getStatus = (
  fields: InvoiceFields,
  { year, month }: InvoiceFolder,
): InvoiceStatus => {
  const { receiptNumber, date, fuelType, liters, pricePerLiter, totalPaid } =
    fields;
  if (
    !receiptNumber ||
    !date ||
    !fuelType ||
    !liters ||
    !pricePerLiter ||
    !totalPaid
  ) {
    return 'NEEDS_REVIEW';
  }

  const gap = Math.abs(liters * pricePerLiter - totalPaid);
  const allowed = Math.max(totalPaid * 0.001, pricePerLiter * 0.005) + 0.01;
  if (gap > allowed) return 'NEEDS_REVIEW';

  return date.startsWith(`${year}-${month}`) ? 'OK' : 'WRONG_MONTH';
};
