import * as ExcelJS from 'exceljs';
import type { Invoice } from 'src/types/invoice';

// The template of the factories (LYY Automation Fuel Template Export.xlsx): two header
// rows, then a row for each invoice.
const EQUIPMENT = 'Equipment related information\nThông tin thiết bị';
const RECEIPT = 'Invoice / Receipt information\nThông tin hóa đơn/biên lai';
/** What the template wants in a column that is not on an invoice. */
const NOT_ON_INVOICE = 'NA';

const HEADER_ROWS = 2;
const FONT = { name: 'Times New Roman', size: 12 };
const GRAY = 'FFE7E6E6';
const THIN = { style: 'thin' } as const;
const BORDER = { top: THIN, left: THIN, bottom: THIN, right: THIN };

type Column = {
  key: string;
  header: string;
  /** Header above this one; neighbours with the same one share it. */
  group?: string;
  width: number;
  numFmt?: string;
};

const COLUMNS: Column[] = [
  { key: 'no', header: 'No.', width: 8 },
  { key: 'type', group: EQUIPMENT, header: 'Type\nLoại', width: 11 },
  {
    key: 'assetNumber',
    group: EQUIPMENT,
    header: 'Asset number\nMã số tài sản',
    width: 17,
  },
  { key: 'brand', group: EQUIPMENT, header: 'Brand\nNhãn hiệu', width: 13 },
  { key: 'model', group: EQUIPMENT, header: 'Model\nMẫu mã', width: 13 },
  {
    key: 'plateNumber',
    group: EQUIPMENT,
    header: 'Licence plate\nBiển số',
    width: 16,
  },
  {
    key: 'date',
    group: RECEIPT,
    header: 'Date\nNgày',
    width: 15,
    numFmt: 'yyyy-mm-dd',
  },
  {
    key: 'receiptNumber',
    group: RECEIPT,
    header: 'Number\nSố HĐ',
    width: 18,
  },
  { key: 'department', header: 'User department', width: 18 },
  {
    key: 'liters',
    header: 'Quantity (Unit: L)',
    width: 20,
    numFmt: '#,##0.00#',
  },
  {
    key: 'pricePerLiter',
    header: 'Unit Price (Unit: Rp)',
    width: 23,
    numFmt: '#,##0',
  },
  { key: 'amount', header: 'Amount (Unit: Rp)', width: 21, numFmt: '#,##0' },
];

const addHeader = (sheet: ExcelJS.Worksheet) => {
  sheet.getRow(1).values = COLUMNS.map(({ group, header }) => group ?? header);
  sheet.getRow(HEADER_ROWS).values = COLUMNS.map(({ header }) => header);
  sheet.getRow(1).height = 36;
  sheet.getRow(HEADER_ROWS).height = 48;

  for (let first = 0; first < COLUMNS.length; ) {
    const { group } = COLUMNS[first];
    let last = first;
    while (group && COLUMNS[last + 1]?.group === group) last += 1;
    sheet.mergeCells(1, first + 1, group ? 1 : HEADER_ROWS, last + 1);
    first = last + 1;
  }

  for (let row = 1; row <= HEADER_ROWS; row += 1) {
    COLUMNS.forEach((_, index) => {
      const cell = sheet.getCell(row, index + 1);
      cell.font = FONT;
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: GRAY },
      };
      cell.border = BORDER;
      cell.alignment = {
        horizontal: 'center',
        vertical: 'middle',
        wrapText: true,
      };
    });
  }
};

const addInvoice = (
  sheet: ExcelJS.Worksheet,
  invoice: Invoice,
  index: number,
) => {
  const { plateNumber, date, receiptNumber, liters, pricePerLiter } = invoice;
  const row = sheet.addRow({
    no: index + 1,
    type: NOT_ON_INVOICE,
    assetNumber: NOT_ON_INVOICE,
    brand: NOT_ON_INVOICE,
    model: NOT_ON_INVOICE,
    plateNumber,
    date: date && new Date(date),
    receiptNumber,
    department: NOT_ON_INVOICE,
    liters,
    pricePerLiter,
  });
  if (liters && pricePerLiter) {
    row.getCell('amount').value = {
      formula: `${row.getCell('liters').address}*${row.getCell('pricePerLiter').address}`,
      result: liters * pricePerLiter,
    };
  }

  row.height = 20;
  COLUMNS.forEach(({ key, numFmt }) => {
    const cell = row.getCell(key);
    cell.font = FONT;
    cell.border = BORDER;
    cell.alignment = numFmt?.startsWith('#')
      ? { horizontal: 'right', vertical: 'middle', indent: 1 }
      : { horizontal: 'center', vertical: 'middle' };
    if (numFmt) cell.numFmt = numFmt;
  });
};

export const buildInvoiceExcel = async (invoices: Invoice[]) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Invoice', {
    views: [{ state: 'frozen', ySplit: HEADER_ROWS }],
    pageSetup: {
      paperSize: 9, // A4
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      printTitlesRow: `1:${HEADER_ROWS}`,
    },
  });
  sheet.columns = COLUMNS.map(({ key, width }) => ({ key, width }));

  addHeader(sheet);
  invoices.forEach((invoice, index) => addInvoice(sheet, invoice, index));
  return Buffer.from(await workbook.xlsx.writeBuffer());
};
