import { Injectable } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import Anthropic from '@anthropic-ai/sdk';
import type { PhotoReading } from 'src/types/invoice';
import { cleanFields, FUEL_TYPES, getPhotoType } from './invoice.helper';

const MODEL = 'claude-opus-5-6';
/** Claude takes 10 MB, counted after base64 has made the photo a third larger. */
const MAX_SIZE = 7 * 1024 * 1024;
/** Room for the answer and for what Claude thinks before it. */
const MAX_TOKENS = 8000;
const TIMEOUT = 2 * 60 * 1000;

const text = (description: string) => ({
  type: ['string', 'null'],
  description,
});
const number = (description: string) => ({
  type: ['number', 'null'],
  description,
});

const fields = {
  documentType: {
    type: 'string',
    enum: [
      'FUEL',
      'ELECTRICITY',
      'WATER',
      'TRANSPORT',
      'OTHER_INVOICE',
      'NOT_INVOICE',
    ],
    description: 'FUEL: hóa đơn xăng dầu. NOT_INVOICE: ảnh không phải hóa đơn',
  },

  receiptNumber: text('No. Trans, Receipt No. hoặc Nomor Nota'),
  date: text('Ngày in trên hóa đơn, dạng YYYY-MM-DD'),
  time: text('Giờ in trên hóa đơn, dạng HH:mm:ss'),
  plateNumber: text('Biển số xe, viết liền'),
  fuelType: {
    type: 'string',
    enum: [...FUEL_TYPES, 'OTHER', 'UNKNOWN'],
    description: 'Jenis BBM, Grade, Nama Produk hoặc Fuel Type',
  },
  liters: number('Volume, tính bằng lít'),
  pricePerLiter: number('Harga Jual, Harga/Liter hoặc Unit Price'),
  totalPaid: number('Dibayar Konsumen, Total hoặc Amount'),

  stationCode: text('Mã trạm SPBU, chỉ lấy số'),
  stationName: text('Tên trạm SPBU'),

  // The fields below are only kept in RawData.
  stationAddress: text('Địa chỉ trạm'),
  shift: text('Shift'),
  pump: text('Pulau/Pompa hoặc Pump No.'),
  operator: text('Operator'),
  priceWithoutSubsidy: number('Harga Non Subsidi, giá mỗi lít'),
  subsidyPerLiter: number('Subsidi Pemerintah, tính trên mỗi lít'),
  totalWithoutSubsidy: number('Tanpa Subsidi, tổng tiền chưa trừ trợ giá'),
  totalSubsidy: number('Subsidi Pemerintah, tổng tiền trợ giá'),
  cash: number('CASH, tiền khách đưa'),
  change: number('CHANGE, tiền thối lại, ghi số dương'),
};

const PROMPT = `Xem ảnh là loại giấy tờ nào và ghi vào documentType.
Nếu là hóa đơn xăng dầu thì đọc các ô còn lại. Nếu là loại khác thì để null các ô còn lại.
- Ngày ghi theo thứ tự ngày/tháng/năm.
- Số lít có thể ghi 36,76 hoặc 36.76 hoặc 20.000 LTR (nghĩa là 20 lít). Tiền có thể ghi 250,000 hoặc 250.000.
- totalPaid là số tiền khách phải trả, không lấy Tanpa Subsidi, CASH hay CHANGE.
- Bỏ qua chữ viết tay.
- Ô nào không có trên hóa đơn hoặc không đọc rõ thì để null (fuelType thì để UNKNOWN), không được đoán hay tự tính ra.`;

const unreadable = (errorMessage: string, rawData?: string): PhotoReading => ({
  fields: cleanFields({}),
  status: 'ERROR',
  errorMessage,
  rawData,
});

/** Lets Claude read an invoice photo. */
@Injectable()
export class ClaudeService {
  private client?: Anthropic;

  constructor(private readonly configService: ConfigService) {}

  /** Connects at the first use, so the system also starts without the key. */
  private getClient() {
    this.client ??= new Anthropic({
      apiKey: this.configService.getOrThrow<string>('ANTHROPIC_API_KEY'),
    });
    return this.client;
  }

  /** Throws when it is worth trying again later; a photo Claude cannot read gives an ERROR. */
  async readPhoto(photo: Buffer): Promise<PhotoReading> {
    const type = getPhotoType(photo);
    if (!type) return unreadable('Not a JPG, PNG, WEBP or HEIC photo');
    if (
      type === 'image/heic' ||
      type === 'image/heif' ||
      photo.length > MAX_SIZE
    ) {
      throw new Error(
        'Google Drive has not prepared this photo yet. Sync again in a few minutes',
      );
    }

    const { content, stop_reason } = await this.getClient().messages.create(
      {
        model: MODEL,
        max_tokens: MAX_TOKENS,
        messages: [
          {
            role: 'user',
            content: [
              {
                type: 'image',
                source: {
                  type: 'base64',
                  media_type: type,
                  data: photo.toString('base64'),
                },
              },
              { type: 'text', text: PROMPT },
            ],
          },
        ],
        output_config: {
          effort: 'low',
          format: {
            type: 'json_schema',
            schema: {
              type: 'object',
              properties: fields,
              required: Object.keys(fields),
              additionalProperties: false,
            },
          },
        },
      },
      { timeout: TIMEOUT },
    );
    const output = content.find((block) => block.type === 'text')?.text;
    if (stop_reason !== 'end_turn' || !output) {
      return unreadable(`Claude gave no full answer (${stop_reason})`, output);
    }

    let data: Record<string, unknown>;
    try {
      data = JSON.parse(output) as Record<string, unknown>;
    } catch {
      return unreadable('Claude gave an incomplete answer', output);
    }
    return data.documentType === 'FUEL'
      ? { fields: cleanFields(data), rawData: output }
      : { fields: cleanFields({}), status: 'NOT_FUEL', rawData: output };
  }
}
