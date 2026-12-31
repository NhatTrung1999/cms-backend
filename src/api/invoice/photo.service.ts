import { existsSync } from 'node:fs';
import { mkdir, readdir, readFile, rename, writeFile } from 'node:fs/promises';
import { join, parse, resolve } from 'node:path';
import { Injectable, Logger } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import type { PhotoFile } from 'src/types/invoice';
import { DriveService } from './drive.service';
import { getPhotoType } from './invoice.helper';

const DEFAULT_FOLDER = join('uploads', 'invoices');
const UNKNOWN_TYPE = 'application/octet-stream';
export const EXTENSIONS: Record<string, string> = {
  'image/jpeg': '.jpg',
  'image/png': '.png',
  'image/webp': '.webp',
  'image/heic': '.heic',
  'image/heif': '.heif',
  [UNKNOWN_TYPE]: '.bin',
};

/** Longest side in pixels of a photo in the table. */
const SMALL_SIZE = 220;
/** The same for a photo that Claude reads (it looks at no more), or an opened HEIC. */
const LARGE_SIZE = 2576;

/** Browsers cannot show these photos of an iPhone. */
const isHeic = ({ type }: PhotoFile) =>
  type === 'image/heic' || type === 'image/heif';

/**
 * The invoice photos. A sync saves them on this server (INVOICE_STORAGE_PATH), named
 * after their Drive id, so that an invoice keeps its photo when someone deletes it on
 * Drive. A photo that is not saved yet comes from Drive.
 */
@Injectable()
export class PhotoService {
  constructor(
    private readonly driveService: DriveService,
    private readonly configService: ConfigService,
  ) {
    new Logger(PhotoService.name).log(
      `Invoice photos are saved in ${resolve(this.folder)}`,
    );
  }

  /** INVOICE_STORAGE_PATH; the default folder on a computer without that drive. */
  private get folder() {
    const path = this.configService.get<string>('INVOICE_STORAGE_PATH');
    return path && existsSync(parse(resolve(path)).root)
      ? path
      : DEFAULT_FOLDER;
  }

  /**
   * A photo the browser can show. Small ones and HEIC photos are the JPEG that Drive
   * makes of them; without it, the photo itself is sent.
   */
  async getPhoto(id: string, isSmall: boolean): Promise<PhotoFile> {
    const small = isSmall ? await this.getPreview(id, SMALL_SIZE) : null;
    if (small) return small;

    const original = await this.getOriginal(id);
    const large = isHeic(original)
      ? await this.getPreview(id, LARGE_SIZE)
      : null;
    return large ?? original;
  }

  /**
   * The photo for Claude. The JPEG of Drive comes first: Claude takes no HEIC and no
   * very large photos, and does not turn a photo that a phone saved on its side.
   */
  async getReadable(id: string) {
    const { photo } =
      (await this.getPreview(id, LARGE_SIZE)) ?? (await this.getOriginal(id));
    return photo;
  }

  /** Saves a photo as it was taken, with its previews. */
  async savePhoto(id: string) {
    const original = await this.getOriginal(id);
    await this.saveFile(id, original);

    // The small one is the last, so when it is there, everything is there.
    const sizes = isHeic(original) ? [LARGE_SIZE, SMALL_SIZE] : [SMALL_SIZE];
    for (const size of sizes) {
      const preview = await this.getPreview(id, size);
      if (!preview) break;
      await this.saveFile(`${id}-${size}`, preview);
    }
  }

  /** The photos that are not saved, or not with all their previews. */
  async getUnsaved(ids: string[]) {
    const files = await readdir(this.folder).catch((): string[] => []);
    const names = new Set(files.map((file) => parse(file).name));
    return ids.filter((id) => !names.has(`${id}-${SMALL_SIZE}`));
  }

  private async getOriginal(id: string): Promise<PhotoFile> {
    const saved = await this.findFile(id);
    if (saved) return saved;
    const photo = await this.driveService.getPhoto(id);
    return { photo, type: getPhotoType(photo) ?? UNKNOWN_TYPE };
  }

  private async getPreview(id: string, size: number) {
    return (
      (await this.findFile(`${id}-${size}`)) ??
      (await this.driveService.getPreview(id, size))
    );
  }

  /** Also looks in the default folder: photos are there from when the drive was missing. */
  private async findFile(name: string): Promise<PhotoFile | null> {
    for (const folder of new Set([this.folder, DEFAULT_FOLDER])) {
      for (const [type, extension] of Object.entries(EXTENSIONS)) {
        const photo = await readFile(join(folder, name + extension)).catch(
          () => null,
        );
        if (photo) return { photo, type };
      }
    }
    return null;
  }

  /** Written under another name first, so that a stop halfway leaves no broken photo. */
  private async saveFile(name: string, { photo, type }: PhotoFile) {
    const { folder } = this;
    const path = join(folder, name + EXTENSIONS[type]);
    await mkdir(folder, { recursive: true }).catch(() => {
      throw new Error(
        `The photo folder ${folder} cannot be opened. Check INVOICE_STORAGE_PATH in .env`,
      );
    });
    await writeFile(`${path}.tmp`, photo);
    await rename(`${path}.tmp`, path);
  }
}
