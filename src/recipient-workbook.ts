import type { Recipients } from './recipient-data';

export type WorkbookSheet = { name: string; hidden: boolean };
export type WorkbookRange = { name: string; sheet: number; cells: string };
type WorkbookLayout = { sheets: WorkbookSheet[]; ranges: WorkbookRange[] };
export type WorkbookRequest = { kind: 'open'; file: File } | { kind: 'read'; sheet: number; range: string };
type WorkbookResult = { kind: 'opened'; layout: WorkbookLayout } | { kind: 'read'; recipients: Recipients };
export type WorkbookResponse = WorkbookResult | { kind: 'error'; message: string };

export const maxWorkbookBytes = 16 * 1024 * 1024;
export const workbookTypes = ['.xlsx', '.xlsm', '.xlsb', '.xls'];

export class RecipientWorkbook {
  private readonly worker = new Worker(new URL('./recipient-workbook-worker.ts', import.meta.url), { type: 'module' });
  private pending?: { complete: (response: WorkbookResponse) => void; fail: (error: Error) => void };
  private stopped = false;

  constructor() {
    this.worker.addEventListener('message', (event: MessageEvent<WorkbookResponse>) => this.pending?.complete(event.data));
    this.worker.addEventListener('error', () => this.close('Quire could not read the workbook. Reopen it or choose another file.'));
  }

  private request(task: WorkbookRequest): Promise<WorkbookResult> {
    if (this.stopped) return Promise.reject(new Error('Reopen the workbook to load its recipients.'));
    if (this.pending) return Promise.reject(new Error('The workbook is already being read.'));
    return new Promise((resolve, reject) => {
      const timeout = setTimeout(() => this.close('The workbook took too long to read. Try a smaller workbook.'), 60_000);
      const finish = () => {
        clearTimeout(timeout);
        this.pending = undefined;
      };
      this.pending = {
        complete: (response) => {
          finish();
          if (response.kind === 'error') reject(new Error(response.message));
          else resolve(response);
        },
        fail: (error) => { finish(); reject(error); },
      };
      try {
        this.worker.postMessage(task);
      } catch {
        this.close('Quire could not open the workbook reader.');
      }
    });
  }

  async open(file: File): Promise<WorkbookLayout> {
    if (file.size > maxWorkbookBytes) throw new Error('Choose an Excel workbook of 16 MB or less.');
    const result = await this.request({ kind: 'open', file });
    if (result.kind !== 'opened') throw new Error('Quire could not list the workbook worksheets.');
    return result.layout;
  }

  async read(sheet: number, range: string): Promise<Recipients> {
    const result = await this.request({ kind: 'read', sheet, range });
    if (result.kind !== 'read') throw new Error('Quire could not read the selected worksheet.');
    return result.recipients;
  }

  close(reason = 'The workbook was closed.'): void {
    if (this.stopped) return;
    this.stopped = true;
    this.worker.terminate();
    this.pending?.fail(new Error(reason));
  }
}
