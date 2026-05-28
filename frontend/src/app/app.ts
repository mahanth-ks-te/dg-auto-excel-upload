import { HttpClient, HttpErrorResponse, HttpResponse } from '@angular/common/http';
import { FormsModule } from '@angular/forms';
import { Component, computed, inject, signal } from '@angular/core';

type ExcelRow = Record<string, string>;

type ParseResponse = {
  sheetName: string;
  fileFormat: 'xlsx' | 'csv';
  headers: string[];
  rows: ExcelRow[];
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
  protected readonly headers = signal<string[]>([]);
  protected readonly rows = signal<ExcelRow[]>([]);
  protected readonly loading = signal(false);
  protected readonly error = signal<string | null>(null);
  protected readonly status = signal('Upload an Excel file to start editing.');

  protected readonly rowCount = computed(() => this.rows().length);
  protected readonly columnCount = computed(() => this.headers().length);
  protected readonly canDownload = computed(() => this.headers().length > 0);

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
    this.rows.update((rows) =>
      rows.map((row, index) => (index === rowIndex ? { ...row, [header]: value } : row)),
    );
  }

  protected addRow(): void {
    const blankRow = this.headers().reduce<ExcelRow>((accumulator, header) => {
      accumulator[header] = '';
      return accumulator;
    }, {});

    this.rows.update((rows) => [...rows, blankRow]);
    this.status.set('Added a blank row.');
  }

  protected removeRow(rowIndex: number): void {
    this.rows.update((rows) => rows.filter((_, index) => index !== rowIndex));
    this.status.set('Removed a row.');
  }

  protected resetWorkbook(): void {
    this.sheetName.set('Sheet1');
    this.fileFormat.set('xlsx');
    this.fileName.set('edited-workbook.xlsx');
    this.headers.set([]);
    this.rows.set([]);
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
      sheetName: this.sheetName(),
      fileFormat: this.fileFormat(),
      fileName: this.fileName(),
      headers: this.headers(),
      rows: this.rows(),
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
        const headers = response.headers.length > 0 ? response.headers : this.deriveHeaders(response.rows);
        const normalizedRows = response.rows.map((row) => this.normalizeRow(row, headers));

        this.sheetName.set(response.sheetName || 'Sheet1');
        this.fileFormat.set(response.fileFormat || this.detectFileFormat(file.name));
        this.fileName.set(this.buildEditedFileName(file.name, this.fileFormat()));
        this.headers.set(headers);
        this.rows.set(normalizedRows);
        this.status.set(`Loaded ${file.name} with ${normalizedRows.length} editable row(s).`);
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
}
