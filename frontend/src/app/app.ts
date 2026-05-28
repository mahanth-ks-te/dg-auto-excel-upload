import { HttpClient, HttpErrorResponse, HttpResponse } from '@angular/common/http';
import { FormsModule } from '@angular/forms';
import { Component, computed, inject, signal } from '@angular/core';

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

@Component({
  selector: 'app-root',
  imports: [FormsModule],
  templateUrl: './app.html',
  styleUrl: './app.css'
})
export class App {
  private readonly http = inject(HttpClient);

  protected readonly sheetName = signal('Sheet1');
  protected readonly fileFormat = signal<'xlsx' | 'csv'>('xlsx');
  protected readonly fileName = signal('edited-workbook.xlsx');
  protected readonly sheets = signal<WorkbookSheet[]>([]);
  protected readonly activeSheetName = signal('Sheet1');
  protected readonly loading = signal(false);
  protected readonly error = signal<string | null>(null);
  protected readonly status = signal('Upload an Excel file to start editing.');

  protected readonly activeSheet = computed(() =>
    this.sheets().find((sheet) => sheet.sheetName === this.activeSheetName()) ?? this.sheets()[0],
  );
  protected readonly sheetTabs = computed(() => this.sheets().map((sheet) => sheet.sheetName));
  protected readonly headers = computed(() => this.activeSheet()?.headers ?? []);
  protected readonly rows = computed(() => this.activeSheet()?.rows ?? []);
  protected readonly rowCount = computed(() => this.rows().length);
  protected readonly columnCount = computed(() => this.headers().length);
  protected readonly canDownload = computed(() => this.sheets().length > 0);

  protected onFileSelected(event: Event): void {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];

    if (!file) {
      return;
    }

    this.loadWorkbook(file);
    input.value = '';
  }

  protected updateCell(rowIndex: number, header: string, value: string): void {
    this.updateActiveSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((row, index) => (index === rowIndex ? { ...row, [header]: value } : row)),
    }));
  }

  protected addRow(): void {
    const blankRow = this.headers().reduce<ExcelRow>((accumulator, header) => {
      accumulator[header] = '';
      return accumulator;
    }, {});

    this.updateActiveSheet((sheet) => ({
      ...sheet,
      rows: [...sheet.rows, blankRow],
    }));
    this.status.set('Added a blank row.');
  }

  protected removeRow(rowIndex: number): void {
    this.updateActiveSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.filter((_, index) => index !== rowIndex),
    }));
    this.status.set('Removed a row.');
  }

  protected setActiveSheet(sheetName: string): void {
    if (this.activeSheetName() === sheetName) {
      return;
    }

    this.activeSheetName.set(sheetName);
  }

  protected resetWorkbook(): void {
    this.sheetName.set('Sheet1');
    this.fileFormat.set('xlsx');
    this.fileName.set('edited-workbook.xlsx');
    this.sheets.set([]);
    this.activeSheetName.set('Sheet1');
    this.error.set(null);
    this.status.set('Upload an Excel file to start editing.');
  }

  protected downloadWorkbook(): void {
    if (!this.canDownload()) {
      this.error.set('Upload a workbook before downloading a changed file.');
      return;
    }

    this.loading.set(true);
    this.error.set(null);

    const payload = {
      fileFormat: this.fileFormat(),
      fileName: this.fileName(),
      sheets: this.sheets(),
    };

    this.http
      .post('/api/excel/download', payload, {
        responseType: 'blob',
        observe: 'response',
      })
      .subscribe({
        next: (response: HttpResponse<Blob>) => {
          const blob = response.body;

          if (!blob) {
            this.loading.set(false);
            this.error.set('The server did not return a file.');
            return;
          }

          this.saveBlob(blob, this.fileName());
          this.status.set('Downloaded the edited Excel file.');
          this.loading.set(false);
        },
        error: (error: HttpErrorResponse) => {
          this.loading.set(false);
          this.error.set(this.describeError(error));
        },
      });
  }

  private loadWorkbook(file: File): void {
    this.loading.set(true);
    this.error.set(null);

    const formData = new FormData();
    formData.append('file', file);

    this.http.post<ParseResponse>('/api/excel/parse', formData).subscribe({
      next: (response) => {
        this.fileFormat.set(response.fileFormat || this.detectFileFormat(file.name));
        this.fileName.set(this.buildEditedFileName(file.name, this.fileFormat()));
        const sheets = (response.sheets || []).map((sheet, index) => ({
          sheetName: sheet.sheetName || `Sheet ${index + 1}`,
          headers: sheet.headers.length > 0 ? sheet.headers : this.deriveHeaders(sheet.rows),
          rows: [],
        }));

        const normalizedSheets = (response.sheets || []).map((sheet, index) => {
          const headers = sheets[index]?.headers ?? [];
          return {
            sheetName: sheet.sheetName || `Sheet ${index + 1}`,
            headers,
            rows: sheet.rows.map((row) => this.normalizeRow(row, headers)),
          };
        });

        this.sheets.set(normalizedSheets);
        this.activeSheetName.set(normalizedSheets[0]?.sheetName || 'Sheet1');
        this.sheetName.set(normalizedSheets[0]?.sheetName || 'Sheet1');
        const firstSheetRows = normalizedSheets[0]?.rows.length ?? 0;
        const firstSheetName = normalizedSheets[0]?.sheetName || 'Sheet1';
        this.status.set(
          normalizedSheets.length > 1
            ? `Loaded ${file.name} with ${normalizedSheets.length} sheet(s).`
            : `Loaded ${file.name} with ${firstSheetRows} editable row(s).`,
        );
        this.loading.set(false);
      },
      error: (error: HttpErrorResponse) => {
        this.loading.set(false);
        this.error.set(this.describeError(error));
      },
    });
  }

  private normalizeRow(row: ExcelRow, headers: string[]): ExcelRow {
    return headers.reduce<ExcelRow>((accumulator, header) => {
      accumulator[header] = String(row?.[header] ?? '');
      return accumulator;
    }, {});
  }

  private deriveHeaders(rows: ExcelRow[]): string[] {
    const headers = new Set<string>();

    for (const row of rows) {
      for (const header of Object.keys(row)) {
        headers.add(header);
      }
    }

    return Array.from(headers);
  }

  private buildEditedFileName(originalName: string, fileFormat: 'xlsx' | 'csv'): string {
    const extensionIndex = originalName.lastIndexOf('.');
    const desiredExtension = fileFormat;

    if (extensionIndex === -1) {
      return `${originalName}_edited.${desiredExtension}`;
    }

    const baseName = originalName.slice(0, extensionIndex);
    return `${baseName}_edited.${desiredExtension}`;
  }

  private detectFileFormat(originalName: string): 'xlsx' | 'csv' {
    const extension = originalName.split('.').pop()?.toLowerCase();
    return extension === 'csv' ? 'csv' : 'xlsx';
  }

  private saveBlob(blob: Blob, fileName: string): void {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');

    link.href = url;
    link.download = fileName;
    link.click();

    URL.revokeObjectURL(url);
  }

  private describeError(error: HttpErrorResponse): string {
    if (error.error instanceof Blob) {
      return 'The server returned an unexpected file response.';
    }

    if (typeof error.error?.message === 'string') {
      return error.error.message;
    }

    if (typeof error.message === 'string' && error.message.length > 0) {
      return error.message;
    }

    return 'Something went wrong while processing the workbook.';
  }

  private updateActiveSheet(updater: (sheet: WorkbookSheet) => WorkbookSheet): void {
    const activeSheetName = this.activeSheetName();

    this.sheets.update((sheets) =>
      sheets.map((sheet) => (sheet.sheetName === activeSheetName ? updater(sheet) : sheet)),
    );
  }
}
