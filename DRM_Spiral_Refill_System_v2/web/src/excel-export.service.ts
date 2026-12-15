import ExcelJS, { type CellValue } from 'exceljs';

type ReportRow = Record<string, unknown>;
type SheetType = 'summary' | 'sales' | 'excluded';

interface ExportOptions {
  result: {
    summary: ReportRow[];
    included: ReportRow[];
    excluded: ReportRow[];
    start: Date;
    end: Date;
  };
  sourceHeaders: string[];
  selectedSheets: SheetType[];
  themeName: keyof typeof themes;
  outputLanguage: 'ar' | 'en';
}

const themes = {
  ocean: { primary: '173B57', accent: '0C8490', light: 'E7F3F5', zebra: 'F5F9FB', border: 'D8E4EA' },
  green: { primary: '165B46', accent: '29977A', light: 'E7F5EF', zebra: 'F4FAF7', border: 'D5E8DF' },
  berry: { primary: '60364F', accent: 'AA5E79', light: 'F5EAF0', zebra: 'FBF6F8', border: 'EAD9E1' }
} as const;

const arabicHeaders: Record<string, string> = {
  Spiral: 'الحلزون', 'Sold Quantity': 'الكمية المباعة', 'Sold by Price': 'المباع حسب السعر', 'Unit Price': 'سعر القطعة',
  'Refund Quantity': 'المرتجعات', 'Refund by Price': 'المرتجع حسب السعر', Status: 'حالة العملية', Amount: 'المبلغ', Date: 'التاريخ',
  Time: 'الوقت', 'Transaction Type': 'نوع المعاملة', 'Is Void': 'ملغاة؟', TID: 'رقم العملية',
  PAN: 'رقم البطاقة', RRN: 'رقم المرجع', 'Exclusion Reason': 'سبب الاستبعاد'
};
const englishHeaders: Record<string, string> = {
  Status: 'Transaction Status', 'Exclusion Reason': 'Exclusion Reason'
};
const argb = (hex: string) => hex.length === 6 ? `FF${hex}` : hex;
function formatDateTime(date: Date): string {
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const year = date.getFullYear();
  const hour = String(date.getHours()).padStart(2, '0');
  const minute = String(date.getMinutes()).padStart(2, '0');
  const second = String(date.getSeconds()).padStart(2, '0');
  return `${day}/${month}/${year} ${hour}:${minute}:${second}`;
}

function formatDateValue(value: unknown): CellValue {
  if (value instanceof Date) return value;
  if (typeof value === 'number' && value > 0) {
    const date = new Date(1899, 11, 30);
    date.setDate(date.getDate() + Math.floor(value));
    return date;
  }
  if (typeof value === 'string') {
    const text = value.trim();
    const iso = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
    const numeric = text.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
    if (numeric) {
      let day = Number(numeric[1]);
      let month = Number(numeric[2]);
      if (day <= 12 && month > 12) [day, month] = [month, day];
      const date = new Date(Number(numeric[3]), month - 1, day);
      if (!Number.isNaN(date.getTime())) return date;
    }
    const parsed = new Date(text);
    if (!Number.isNaN(parsed.getTime())) return parsed;
  }
  return (value ?? '') as CellValue;
}

function formatTimeValue(value: unknown): CellValue {
  if (value instanceof Date) {
    return (value.getHours() * 3600 + value.getMinutes() * 60 + value.getSeconds()) / 86400;
  }
  if (typeof value === 'number' && value >= 0 && value < 1) return value;
  if (typeof value === 'string') {
    const match = value.trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
    if (match) {
      let hour = Number(match[1]);
      const minute = Number(match[2]);
      const second = Number(match[3] || 0);
      if (match[4]?.toUpperCase() === 'PM' && hour < 12) hour += 12;
      if (match[4]?.toUpperCase() === 'AM' && hour === 12) hour = 0;
      return (hour * 3600 + minute * 60 + second) / 86400;
    }
  }
  return (value ?? '') as CellValue;
}
const fitWidth = (header: string, values: unknown[]) => {
  const widest = values.reduce<number>((max, value) => Math.max(max, String(value ?? '').length), header.length);
  return Math.min(42, Math.max(12, widest + 3));
};

function worksheetRows(type: SheetType, rows: ReportRow[], defaults: string[], language: 'ar' | 'en') {
  const keys = rows.length ? [...new Set(rows.flatMap((row) => Object.keys(row)))] : defaults;
  const headers = keys.map((key) => {
    if (type === 'summary' && key === 'Status') return language === 'ar' ? 'الحالة' : 'Status';
    return (language === 'ar' ? arabicHeaders[key] : englishHeaders[key]) || key;
  });
  const data = rows.map((row) => keys.map((key) => {
    const value = row[key];
    if (type === 'summary' && key === 'Status') {
      return language === 'ar' ? (value === 'Sold' ? 'مباع' : 'بدون مبيعات') : value;
    }
    if (key === 'Date') return formatDateValue(value);
    if (key === 'Time') return formatTimeValue(value);
    return value ?? '';
  }));
  return { keys, headers, data };
}

function addStyledWorksheet(
  workbook: ExcelJS.Workbook,
  type: SheetType,
  title: string,
  rows: ReportRow[],
  defaultKeys: string[],
  options: ExportOptions,
  theme: (typeof themes)[keyof typeof themes]
) {
  const { keys, headers, data } = worksheetRows(type, rows, defaultKeys, options.outputLanguage);
  const sheetName = {
    summary: options.outputLanguage === 'ar' ? 'ملخص الحلزونات' : 'Spiral Summary',
    sales: options.outputLanguage === 'ar' ? 'المبيعات' : 'Sales',
    excluded: options.outputLanguage === 'ar' ? 'المستبعدة' : 'Excluded'
  }[type];
  const sheet = workbook.addWorksheet(sheetName, {
    views: [{ state: 'frozen', ySplit: 4, rightToLeft: options.outputLanguage === 'ar' }]
  });
  const align = options.outputLanguage === 'ar' ? 'right' : 'left';
  const period = options.outputLanguage === 'ar'
    ? `فترة التعبئة: ${formatDateTime(options.result.start)} — ${formatDateTime(options.result.end)}`
    : `Refill period: ${formatDateTime(options.result.start)} — ${formatDateTime(options.result.end)}`;

  const titleRow = sheet.addRow([title]);
  sheet.mergeCells(1, 1, 1, keys.length);
  titleRow.height = 34;
  titleRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(theme.primary) } };
  titleRow.getCell(1).font = { name: 'Aptos', size: 17, bold: true, color: { argb: 'FFFFFFFF' } };
  titleRow.getCell(1).alignment = { vertical: 'middle', horizontal: align, indent: 1 };

  const periodRow = sheet.addRow([period]);
  sheet.mergeCells(2, 1, 2, keys.length);
  periodRow.height = 24;
  periodRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(theme.light) } };
  periodRow.getCell(1).font = { name: 'Aptos', size: 10, color: { argb: argb(theme.primary) } };
  periodRow.getCell(1).alignment = { vertical: 'middle', horizontal: align, indent: 1 };
  sheet.addRow([]);

  const headerRow = sheet.addRow(headers);
  headerRow.height = 27;
  headerRow.eachCell((cell) => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(theme.accent) } };
    cell.font = { name: 'Aptos', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = { bottom: { style: 'medium', color: { argb: argb(theme.primary) } } };
  });

  data.forEach((values, rowIndex) => {
    const row = sheet.addRow(values);
    row.height = 22;
    row.eachCell((cell, column) => {
      const key = keys[column - 1];
      cell.font = { name: 'Aptos', size: 10, color: { argb: 'FF24364B' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowIndex % 2 ? argb(theme.zebra) : 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: typeof cell.value === 'number' ? 'center' : align, wrapText: true };
      cell.border = { bottom: { style: 'thin', color: { argb: argb(theme.border) } } };

      if (type === 'summary' && ['Sold Quantity', 'Unit Price'].includes(key) && cell.value !== 0 && cell.value !== '—') {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F5EC' } };
        cell.font = { name: 'Aptos', size: 10, bold: true, color: { argb: 'FF197044' } };
      }
      if (type === 'summary' && key === 'Refund Quantity' && Number(cell.value) > 0) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDEBEC' } };
        cell.font = { name: 'Aptos', size: 10, bold: true, color: { argb: 'FFB42335' } };
      }
      if (type === 'summary' && key === 'Status' && rows[rowIndex]['Status'] === 'No sales') {
        cell.font = { name: 'Aptos', size: 10, color: { argb: 'FF68788A' } };
      }
      if (type === 'excluded' && key === 'Exclusion Reason') {
        cell.font = { name: 'Aptos', size: 10, color: { argb: 'FFB42335' } };
      }
      if (key === 'Amount' || key === 'Unit Price') cell.numFmt = '#,##0.00';
      if (key === 'Date' && cell.value instanceof Date) cell.numFmt = 'dd/mm/yyyy';
      if (key === 'Time') {
        cell.numFmt = 'HH:mm:ss';
      }
    });
  });

  keys.forEach((key, index) => sheet.getColumn(index + 1).width = fitWidth(headers[index], rows.map((row) => row[key])));
  if (data.length) sheet.autoFilter = { from: { row: 4, column: 1 }, to: { row: data.length + 4, column: keys.length } };
  sheet.pageSetup = { orientation: keys.length > 6 ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

export async function exportStyledReport(options: ExportOptions): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'DRM Spiral Desk';
  workbook.created = new Date();
  workbook.modified = new Date();
  const theme = themes[options.themeName];
  const sheets: Record<SheetType, { titleAr: string; titleEn: string; rows: ReportRow[]; keys: string[] }> = {
    summary: {
      titleAr: 'ملخص مبيعات الحلزونات', titleEn: 'Spiral Sales Summary', rows: options.result.summary,
      keys: ['Spiral', 'Sold Quantity', 'Sold by Price', 'Unit Price', 'Refund Quantity', 'Refund by Price', 'Status']
    },
    sales: {
      titleAr: 'المعاملات المحسوبة', titleEn: 'Counted Transactions', rows: options.result.included,
      keys: [...new Set([...options.sourceHeaders, 'Spiral'])]
    },
    excluded: {
      titleAr: 'المعاملات المستبعدة وأسبابها', titleEn: 'Excluded Transactions and Reasons', rows: options.result.excluded,
      keys: [...new Set([...options.sourceHeaders, 'Exclusion Reason'])]
    }
  };
  for (const type of options.selectedSheets) {
    const sheet = sheets[type];
    addStyledWorksheet(workbook, type, options.outputLanguage === 'ar' ? sheet.titleAr : sheet.titleEn, sheet.rows, sheet.keys, options, theme);
  }

  const data = await workbook.xlsx.writeBuffer();
  const blob = new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = `Spiral_Desk_Report_${new Date().toISOString().slice(0, 10)}.xlsx`;
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
