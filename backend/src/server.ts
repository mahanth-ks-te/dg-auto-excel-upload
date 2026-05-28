import cors from 'cors';
import express from 'express';
import multer from 'multer';
import * as XLSX from 'xlsx';

type ExcelRow = Record<string, string>;

type WorkbookSheet = {
  sheetName: string;
  headers: string[];
  rows: ExcelRow[];
};

type ParseResponse = {
  fileFormat: 'xlsx' | 'csv';
  sheets: WorkbookSheet[];
};

type DownloadRequest = {
  fileFormat: 'xlsx' | 'csv';
  fileName?: string;
  sheets: WorkbookSheet[];
};

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(cors());
app.use(express.json({ limit: '10mb' }));

app.get('/health', (_request, response) => {
  response.json({ status: 'ok' });
});

app.post('/api/excel/parse', upload.single('file'), (request, response) => {
  if (!request.file) {
    response.status(400).json({ message: 'Please upload an Excel or CSV file.' });
    return;
  }

  const fileFormat = detectFileFormat(request.file.originalname);
  const workbook = readWorkbook(request.file.buffer, fileFormat);
  if (workbook.SheetNames.length === 0) {
    response.status(400).json({ message: 'The workbook does not contain any sheets.' });
    return;
  }

  const sheets = workbook.SheetNames.map((sheetName) => {
    const worksheet = workbook.Sheets[sheetName];
    const rowsAsArrays = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      defval: '',
      blankrows: false,
    }) as unknown[][];

    const [firstRow = [], ...dataRows] = rowsAsArrays;
    const rawHeaders = firstRow.map((cell, index) => {
      const value = String(cell ?? '').trim();
      return value.length > 0 ? value : `Column ${index + 1}`;
    });

    const headers = makeUniqueHeaders(rawHeaders);
    const rows = dataRows
      .filter((row) => row.some((cell) => String(cell ?? '').trim().length > 0))
      .map((row) =>
        headers.reduce<ExcelRow>((accumulator, header, index) => {
          accumulator[header] = String(row[index] ?? '');
          return accumulator;
        }, {}),
      );

    return { sheetName, headers, rows };
  });

  const payload: ParseResponse = {
    fileFormat,
    sheets,
  };

  response.json(payload);
});

app.post('/api/excel/download', (request, response) => {
  const { fileFormat, sheets, fileName } = request.body as DownloadRequest;

  if (!Array.isArray(sheets) || sheets.length === 0) {
    response.status(400).json({ message: 'There are no sheets to export.' });
    return;
  }

  const workbook = XLSX.utils.book_new();

  const normalizedFormat = fileFormat === 'csv' ? 'csv' : 'xlsx';
  const safeFileName = sanitizeFileName(fileName || `edited-workbook.${normalizedFormat}`);

  if (normalizedFormat === 'csv') {
    const sheet = sheets[0];

    if (!sheet) {
      response.status(400).json({ message: 'There are no sheets to export.' });
      return;
    }

    const worksheet = buildWorksheet(sheet);
    const csv = XLSX.utils.sheet_to_csv(worksheet);
    response.setHeader('Content-Disposition', `attachment; filename="${safeFileName}"`);
    response.type('text/csv');
    response.send(csv);
    return;
  }

  for (const sheet of sheets) {
    const worksheet = buildWorksheet(sheet);
    XLSX.utils.book_append_sheet(workbook, worksheet, sanitizeSheetName(sheet.sheetName));
  }

  const buffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'buffer' });
  response.setHeader('Content-Disposition', `attachment; filename="${safeFileName}"`);
  response.type('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  response.send(buffer);
});

const port = Number(process.env.PORT || 3000);

app.listen(port, () => {
  console.log(`Excel backend listening on http://localhost:${port}`);
});

function makeUniqueHeaders(headers: string[]): string[] {
  const seen = new Map<string, number>();

  return headers.map((header, index) => {
    const fallback = `Column ${index + 1}`;
    const baseHeader = header.trim() || fallback;
    const occurrence = seen.get(baseHeader) ?? 0;
    seen.set(baseHeader, occurrence + 1);

    return occurrence === 0 ? baseHeader : `${baseHeader} ${occurrence + 1}`;
  });
}

function sanitizeFileName(name: string): string {
  return name.replace(/[<>:\"/\\|?*\u0000-\u001F]/g, '_');
}

function sanitizeSheetName(name: string): string {
  return String(name || 'Sheet1').replace(/[\\/?*\[\]:]/g, '_').slice(0, 31) || 'Sheet1';
}

function buildWorksheet(sheet: WorkbookSheet): XLSX.WorkSheet {
  const headers = makeUniqueHeaders((sheet.headers || []).map((header, index) => {
    const value = String(header ?? '').trim();
    return value.length > 0 ? value : `Column ${index + 1}`;
  }));

  const data = [
    headers,
    ...(sheet.rows || []).map((row) => headers.map((header) => String(row?.[header] ?? ''))),
  ];

  return XLSX.utils.aoa_to_sheet(data);
}

function detectFileFormat(originalName: string): 'xlsx' | 'csv' {
  const extension = originalName.split('.').pop()?.toLowerCase();
  return extension === 'csv' ? 'csv' : 'xlsx';
}

function readWorkbook(buffer: Buffer, fileFormat: 'xlsx' | 'csv'): XLSX.WorkBook {
  if (fileFormat === 'csv') {
    return XLSX.read(buffer.toString('utf8'), { type: 'string' });
  }

  return XLSX.read(buffer, { type: 'buffer' });
}