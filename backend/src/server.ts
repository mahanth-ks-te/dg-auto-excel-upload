import cors from 'cors';
import express from 'express';
import multer from 'multer';
import * as XLSX from 'xlsx';

type ExcelRow = Record<string, string>;

type ParseResponse = {
  sheetName: string;
  fileFormat: 'xlsx' | 'csv';
  headers: string[];
  rows: ExcelRow[];
};

type DownloadRequest = {
  sheetName: string;
  fileFormat: 'xlsx' | 'csv';
  headers: string[];
  rows: ExcelRow[];
  fileName?: string;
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
  const sheetName = workbook.SheetNames[0];

  if (!sheetName) {
    response.status(400).json({ message: 'The workbook does not contain any sheets.' });
    return;
  }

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

  const payload: ParseResponse = {
    sheetName,
    fileFormat,
    headers,
    rows,
  };

  response.json(payload);
});

app.post('/api/excel/download', (request, response) => {
  const { sheetName, fileFormat, headers, rows, fileName } = request.body as DownloadRequest;

  if (!Array.isArray(headers) || headers.length === 0) {
    response.status(400).json({ message: 'There are no columns to export.' });
    return;
  }

  if (!Array.isArray(rows)) {
    response.status(400).json({ message: 'The workbook data is invalid.' });
    return;
  }

  const normalizedHeaders = makeUniqueHeaders(headers.map((header, index) => {
    const value = String(header ?? '').trim();
    return value.length > 0 ? value : `Column ${index + 1}`;
  }));

  const data = [
    normalizedHeaders,
    ...rows.map((row) => normalizedHeaders.map((header) => String(row?.[header] ?? ''))),
  ];

  const worksheet = XLSX.utils.aoa_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName?.trim() || 'Sheet1');

  const normalizedFormat = fileFormat === 'csv' ? 'csv' : 'xlsx';
  const safeFileName = sanitizeFileName(fileName || `edited-workbook.${normalizedFormat}`);

  if (normalizedFormat === 'csv') {
    const csv = XLSX.utils.sheet_to_csv(worksheet);
    response.setHeader('Content-Disposition', `attachment; filename="${safeFileName}"`);
    response.type('text/csv');
    response.send(csv);
    return;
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