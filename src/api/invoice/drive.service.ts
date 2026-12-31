import { Injectable } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { auth, drive, type drive_v3 } from '@googleapis/drive';
import type { DrivePhoto, InvoiceFolder, PhotoFile } from 'src/types/invoice';
import { FOLDER_LEVELS, getPhotoType } from './invoice.helper';

const FOLDER_TYPE = 'application/vnd.google-apps.folder';

/** Reads the invoice photos on Google Drive. Nothing on Drive is ever changed. */
@Injectable()
export class DriveService {
  private client?: drive_v3.Drive;
  private login?: InstanceType<typeof auth.OAuth2>;

  constructor(private readonly configService: ConfigService) {}

  /** Connects at the first use, so the system also starts without these settings. */
  private getClient() {
    if (!this.client) {
      const login = new auth.OAuth2(
        this.configService.getOrThrow<string>('GOOGLE_CLIENT_ID'),
        this.configService.getOrThrow<string>('GOOGLE_CLIENT_SECRET'),
      );
      login.setCredentials({
        refresh_token: this.configService.getOrThrow<string>(
          'GOOGLE_REFRESH_TOKEN',
        ),
      });
      this.login = login;
      this.client = drive({ version: 'v3', auth: login });
    }
    return this.client;
  }

  /**
   * The photos in the factory / year / month folders of the filter ('ALL' for every
   * one), oldest first. `skipped` lists what is not in such a folder or is no photo.
   */
  async listPhotos({ factory, year, month }: InvoiceFolder) {
    const wanted = [factory, year, month];
    const photos: DrivePhoto[] = [];
    const skipped: string[] = [];

    const readFolder = async (folderId: string, path: string[]) => {
      const files = await this.listFolder(folderId);
      await Promise.all(
        files.map(async (file) => {
          const id = file.id!;
          const name = file.name!;
          const level = path.length;
          const isInMonth = level === FOLDER_LEVELS.length;

          if (file.mimeType === FOLDER_TYPE && isInMonth) {
            await readFolder(id, path);
          } else if (file.mimeType === FOLDER_TYPE) {
            const value = FOLDER_LEVELS[level](name);
            if (!value) skipped.push([...path, name].join('/'));
            else if (wanted[level] === 'ALL' || wanted[level] === value) {
              await readFolder(id, [...path, value]);
            }
          } else if (isInMonth && file.mimeType?.startsWith('image/')) {
            const [factory, year, month] = path;
            photos.push({
              id,
              name,
              factory,
              year,
              month,
              createdTime: file.createdTime!,
            });
          } else {
            skipped.push([...path, name].join('/'));
          }
        }),
      );
    };

    await readFolder(
      this.configService.getOrThrow<string>('DRIVE_FOLDER_ID'),
      [],
    );
    photos.sort((a, b) => a.createdTime.localeCompare(b.createdTime));
    return { photos, skipped: skipped.sort() };
  }

  private async listFolder(folderId: string) {
    const files: drive_v3.Schema$File[] = [];
    let pageToken: string | undefined;
    do {
      const { data } = await this.getClient().files.list({
        q: `'${folderId}' in parents and trashed = false`,
        fields: 'nextPageToken, files(id, name, mimeType, createdTime)',
        pageSize: 1000,
        pageToken,
        supportsAllDrives: true,
        includeItemsFromAllDrives: true,
      });
      files.push(...(data.files ?? []));
      pageToken = data.nextPageToken ?? undefined;
    } while (pageToken);
    return files;
  }

  async getPhoto(id: string) {
    const { data } = await this.getClient().files.get(
      { fileId: id, alt: 'media', supportsAllDrives: true },
      { responseType: 'arraybuffer' },
    );
    return Buffer.from(data as unknown as ArrayBuffer);
  }

  /** The JPEG or PNG that Drive makes of a photo; null when there is none. */
  async getPreview(id: string, size: number): Promise<PhotoFile | null> {
    try {
      const { data } = await this.getClient().files.get({
        fileId: id,
        fields: 'thumbnailLink',
        supportsAllDrives: true,
      });
      // The link ends with the size, such as '=s220', and only works when signed in.
      if (!data.thumbnailLink?.match(/=s\d+$/)) return null;
      const response = await this.login!.request<ArrayBuffer>({
        url: data.thumbnailLink.replace(/=s\d+$/, `=s${size}`),
        responseType: 'arraybuffer',
      });
      const photo = Buffer.from(response.data);
      const type = getPhotoType(photo);
      return type && { photo, type };
    } catch {
      return null;
    }
  }
}
