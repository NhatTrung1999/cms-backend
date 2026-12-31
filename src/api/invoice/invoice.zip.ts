import { once } from 'node:events';
import { Readable } from 'node:stream';
import archiver, { Archiver } from 'archiver';
import type { PhotoFile, SavedInvoice } from 'src/types/invoice';
import { EXTENSIONS } from './photo.service';

type GetPhoto = (driveFileId: string) => Promise<PhotoFile>;

/** '003_LYY_2026-12-05_705014': it starts with the No. of the invoice in the Excel file. */
const getName = (
  { factory, date, receiptNumber }: SavedInvoice,
  index: number,
) =>
  [
    String(index + 1).padStart(3, '0'),
    factory,
    date,
    // Windows does not allow every character in a file name.
    receiptNumber?.replace(/[^\p{L}\p{N}]+/gu, '-'),
  ]
    .filter(Boolean)
    .join('_');

/** One photo at a time, and the next only when the browser has taken the one before. */
const addPhotos = async (
  zip: Archiver,
  invoices: SavedInvoice[],
  getPhoto: GetPhoto,
) => {
  const add = async (name: string, data: Buffer) => {
    const added = once(zip, 'entry');
    zip.append(Readable.from([data]), { name });
    await added;
  };

  const missing: string[] = [];
  for (const [index, invoice] of invoices.entries()) {
    const name = getName(invoice, index);
    const file = await getPhoto(invoice.driveFileId).catch(() => null);
    if (zip.destroyed) return;
    if (file) await add(name + EXTENSIONS[file.type], file.photo);
    else missing.push(name);
  }
  if (missing.length > 0) {
    const lines = ['These photos could not be loaded:', ...missing];
    await add('Missing photos.txt', Buffer.from(lines.join('\r\n')));
  }
  await zip.finalize();
};

/** The photos of the invoices as a ZIP, which is made while it is downloaded. */
export const zipPhotos = (invoices: SavedInvoice[], getPhoto: GetPhoto) => {
  // Only stored: photos do not get smaller.
  const zip = archiver('zip', { store: true });
  addPhotos(zip, invoices, getPhoto).catch((error: Error) =>
    zip.destroy(error),
  );
  return zip;
};
