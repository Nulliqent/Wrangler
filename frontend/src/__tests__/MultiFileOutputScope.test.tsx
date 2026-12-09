import { afterEach, describe, it, expect, vi, beforeEach } from 'vitest';
import { act, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../App';
import { apiClient } from '../api/client';
import type {
  SheetPreview,
  TargetSchema,
  TransformPreviewResponse,
  UploadedSourceFile,
} from '../types/domain';

vi.mock('../api/client', () => ({
  apiClient: {
    listSchemas: vi.fn(),
    createSchema: vi.fn(),
    updateSchema: vi.fn(),
    deleteSchema: vi.fn(),
    inferSchema: vi.fn(),
    uploadSourceFile: vi.fn(),
    deleteSourceFile: vi.fn(),
    previewSheet: vi.fn(),
    previewTransform: vi.fn(),
    exportTransform: vi.fn(),
  },
}));

const mockedApi = vi.mocked(apiClient);

const SCHEMA: TargetSchema = {
  id: 'schema-1',
  name: 'Unified Orders',
  fields: [{ path: 'order.id', type: 'string', required: true, default: null }],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const FILE_A: UploadedSourceFile = {
  upload_id: 'upload-a',
  filename: 'orders_us.xlsx',
  sheets: [
    { name: 'US', row_count: 3 },
    { name: 'Archive', row_count: 2 },
  ],
};
const FILE_B: UploadedSourceFile = {
  upload_id: 'upload-b',
  filename: 'orders_eu.xlsx',
  sheets: [{ name: 'EU', row_count: 4 }],
};
const FILE_C: UploadedSourceFile = {
  upload_id: 'upload-c',
  filename: 'orders_apac.xlsx',
  sheets: [
    { name: 'APAC', row_count: 4 },
    { name: 'Notes', row_count: 1 },
  ],
};

function previewFor(file: UploadedSourceFile, overrides: Partial<SheetPreview> = {}): SheetPreview {
  return {
    upload_id: file.upload_id,
    sheet: file.sheets[0].name,
    header_row: 1,
    headers: ['OrderID'],
    raw_rows: [{ row_number: 1, cells: ['OrderID'] }],
    total_rows: 3,
    merged_regions: [],
    ...overrides,
  };
}

const EMPTY_RESPONSE: TransformPreviewResponse = {
  records: [],
  row_meta: [],
  total_rows: 1,
  valid_rows: 1,
  invalid_rows: 0,
  filtered_total: 1,
  page: 1,
  page_size: 25,
  errors: [],
  field_error_summary: {},
};

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const xlsx = (name: string) => new File(['x'], name, { type: XLSX_TYPE });

type User = ReturnType<typeof userEvent.setup>;

function lastTables(fn: typeof mockedApi.previewTransform) {
  const calls = fn.mock.calls;
  return calls[calls.length - 1][0].tables.map((t) => `${t.upload_id}::${t.sheet}`);
}

describe('Multi-file auto-selection (Step 2) and Output Scope (Step 4)', () => {
  const files: Record<string, UploadedSourceFile> = {
    'orders_us.xlsx': FILE_A,
    'orders_eu.xlsx': FILE_B,
    'orders_apac.xlsx': FILE_C,
  };

  afterEach(() => {
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    mockedApi.listSchemas.mockResolvedValue([SCHEMA]);
    mockedApi.uploadSourceFile.mockImplementation(async (f: File) => files[f.name]);
    mockedApi.previewSheet.mockImplementation(async (uploadId: string) => {
      const file = Object.values(files).find((f) => f.upload_id === uploadId)!;
      return previewFor(file);
    });
    mockedApi.previewTransform.mockResolvedValue(EMPTY_RESPONSE);
    mockedApi.exportTransform.mockResolvedValue({
      jsonText: '[]',
      totalRecords: 0,
      skippedRows: 0,
    });
  });

  async function openStep2(user: User) {
    render(<App />);
    await screen.findByDisplayValue('Unified Orders');
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    return screen.getByLabelText(/upload \.xlsx source files/i);
  }

  const checkbox = (sheet: string, file: string) =>
    screen.getByRole('checkbox', { name: new RegExp(`include ${sheet} from ${file}`, 'i') });

  it('auto-selects only the first sheet of every file in a batch upload', async () => {
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, [xlsx('orders_us.xlsx'), xlsx('orders_eu.xlsx'), xlsx('orders_apac.xlsx')]);
    await screen.findByText('orders_apac.xlsx');

    await waitFor(() => {
      expect(checkbox('US', 'orders_us\\.xlsx')).toBeChecked();
      expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked();
      expect(checkbox('APAC', 'orders_apac\\.xlsx')).toBeChecked();
    });
    expect(checkbox('Archive', 'orders_us\\.xlsx')).not.toBeChecked();
    expect(checkbox('Notes', 'orders_apac\\.xlsx')).not.toBeChecked();
  });

  it('appends sequential uploads, keeps existing selections and cleanup settings, and focuses the new file', async () => {
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, xlsx('orders_us.xlsx'));
    await screen.findByText('orders_us.xlsx');
    await user.click(checkbox('Archive', 'orders_us\\.xlsx'));

    // Change header row on the focused sheet (Archive) to prove settings survive the next upload.
    mockedApi.previewSheet.mockImplementation(async (uploadId, sheet, headerRow = 1) => {
      const file = Object.values(files).find((f) => f.upload_id === uploadId)!;
      return previewFor(file, { sheet, header_row: headerRow });
    });
    await user.clear(screen.getByLabelText(/header row/i));
    await user.type(screen.getByLabelText(/header row/i), '2{Enter}');
    await waitFor(() => expect(mockedApi.previewSheet).toHaveBeenCalledWith('upload-a', 'Archive', 2));

    await user.upload(screen.getByLabelText(/upload \.xlsx source files/i), xlsx('orders_eu.xlsx'));
    await waitFor(() => expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked());

    expect(checkbox('US', 'orders_us\\.xlsx')).toBeChecked();
    expect(checkbox('Archive', 'orders_us\\.xlsx')).toBeChecked();
    // Focus moved to the newly uploaded file's first sheet.
    await waitFor(() => expect(mockedApi.previewSheet).toHaveBeenCalledWith('upload-b', 'EU', 1));
    expect(screen.getByLabelText(/header row/i)).toHaveValue(1);

    // Archive keeps its header row 2 in the Step 4 payload.
    await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
    await waitFor(() => expect(mockedApi.previewTransform).toHaveBeenCalled());
    const payload = mockedApi.previewTransform.mock.calls.at(-1)![0];
    expect(payload.tables.find((t) => t.sheet === 'Archive')?.header_row).toBe(2);
    expect(payload.tables).toHaveLength(3);
  });

  it('does not duplicate a Source Table when the same upload is reported again', async () => {
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, xlsx('orders_us.xlsx'));
    await screen.findByText('orders_us.xlsx');
    await user.upload(screen.getByLabelText(/upload \.xlsx source files/i), xlsx('orders_us.xlsx'));
    await waitFor(() => expect(mockedApi.uploadSourceFile).toHaveBeenCalledTimes(2));

    await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
    await waitFor(() => expect(mockedApi.previewTransform).toHaveBeenCalled());
    expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-a::US']);
  });

  it('blocks Next Step when a newly auto-selected, non-focused sheet has unconfirmed merges', async () => {
    const merge = {
      id: 'A2:A3',
      min_row: 2,
      max_row: 3,
      min_col: 1,
      max_col: 1,
      direction: 'vertical' as const,
      anchor_value: 'EMEA',
      column_header: 'OrderID',
    };
    mockedApi.previewSheet.mockImplementation(async (uploadId: string) => {
      const file = Object.values(files).find((f) => f.upload_id === uploadId)!;
      return previewFor(file, file === FILE_B ? { merged_regions: [merge] } : {});
    });
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, [xlsx('orders_us.xlsx'), xlsx('orders_eu.xlsx')]);
    await waitFor(() => expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked());

    // Focus is on orders_us (clean), but the EU table has an unconfirmed merge.
    await waitFor(() => expect(screen.getByRole('button', { name: /next step/i })).toBeDisabled());
  });

  it('keeps edits made while an upload is pending when the batch commits', async () => {
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, xlsx('orders_us.xlsx'));
    await screen.findByText('orders_us.xlsx');
    await waitFor(() => expect(checkbox('US', 'orders_us\\.xlsx')).toBeChecked());

    let release: (f: UploadedSourceFile) => void = () => {};
    mockedApi.uploadSourceFile.mockImplementationOnce(
      () => new Promise<UploadedSourceFile>((resolve) => (release = resolve)),
    );
    mockedApi.previewSheet.mockImplementation(async (uploadId, sheet, headerRow = 1) => {
      const file = Object.values(files).find((f) => f.upload_id === uploadId)!;
      return previewFor(file, { sheet, header_row: headerRow });
    });
    await user.upload(screen.getByLabelText(/upload \.xlsx source files/i), xlsx('orders_eu.xlsx'));

    // Edit the focused table while the upload is still in flight.
    await user.clear(screen.getByLabelText(/header row/i));
    await user.type(screen.getByLabelText(/header row/i), '2{Enter}');
    await waitFor(() => expect(mockedApi.previewSheet).toHaveBeenCalledWith('upload-a', 'US', 2));
    release(FILE_B);
    await waitFor(() => expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked());

    await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
    await waitFor(() => expect(mockedApi.previewTransform).toHaveBeenCalled());
    const tables = mockedApi.previewTransform.mock.calls.at(-1)![0].tables;
    expect(tables.map((t) => [t.sheet, t.header_row])).toEqual([
      ['US', 2],
      ['EU', 1],
    ]);
  });

  it('keeps a batch that commits while a Source File removal is pending', async () => {
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, xlsx('orders_us.xlsx'));
    await screen.findByText('orders_us.xlsx');
    await waitFor(() => expect(checkbox('US', 'orders_us\\.xlsx')).toBeChecked());

    let releaseUpload: (f: UploadedSourceFile) => void = () => {};
    mockedApi.uploadSourceFile.mockImplementationOnce(
      () => new Promise<UploadedSourceFile>((resolve) => (releaseUpload = resolve)),
    );
    let releaseDelete: () => void = () => {};
    mockedApi.deleteSourceFile.mockImplementationOnce(
      () => new Promise<void>((resolve) => (releaseDelete = resolve)),
    );
    await user.upload(screen.getByLabelText(/upload \.xlsx source files/i), xlsx('orders_eu.xlsx'));
    await user.click(screen.getByRole('button', { name: /remove orders_us\.xlsx/i }));

    releaseUpload(FILE_B);
    await waitFor(() => expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked());
    releaseDelete();

    await waitFor(() => expect(screen.queryByText('orders_us.xlsx')).not.toBeInTheDocument());
    expect(screen.getByText('orders_eu.xlsx')).toBeInTheDocument();
    expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked();
  });

  it('keeps the new file selected and focused when a pending removal resolves before the batch commits', async () => {
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, xlsx('orders_us.xlsx'));
    await screen.findByText('orders_us.xlsx');
    await waitFor(() => expect(checkbox('US', 'orders_us\\.xlsx')).toBeChecked());

    mockedApi.previewSheet.mockImplementation(async (uploadId: string) => {
      const file = Object.values(files).find((f) => f.upload_id === uploadId)!;
      return previewFor(file, file === FILE_B ? { headers: ['EUHeader'] } : {});
    });
    let releaseUpload: (f: UploadedSourceFile) => void = () => {};
    mockedApi.uploadSourceFile.mockImplementationOnce(
      () => new Promise<UploadedSourceFile>((resolve) => (releaseUpload = resolve)),
    );
    let releaseDelete: () => void = () => {};
    mockedApi.deleteSourceFile.mockImplementationOnce(
      () => new Promise<void>((resolve) => (releaseDelete = resolve)),
    );
    await user.upload(screen.getByLabelText(/upload \.xlsx source files/i), xlsx('orders_eu.xlsx'));
    await user.click(screen.getByRole('button', { name: /remove orders_us\.xlsx/i }));

    await act(async () => {
      releaseUpload(FILE_B);
      releaseDelete();
    });

    await waitFor(() => expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked());
    await waitFor(() => expect(screen.queryByText('orders_us.xlsx')).not.toBeInTheDocument());
    expect(within(await screen.findByTestId('extracted-headers')).getByText('EUHeader')).toBeInTheDocument();
  });

  it('does not select the focus file when its preview fails, so merges are never unseen', async () => {
    mockedApi.previewSheet.mockImplementation(async (uploadId: string) => {
      if (uploadId === 'upload-a') throw new Error('preview boom');
      return previewFor(FILE_B);
    });
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, [xlsx('orders_us.xlsx'), xlsx('orders_eu.xlsx')]);

    await waitFor(() => expect(checkbox('EU', 'orders_eu\\.xlsx')).toBeChecked());
    expect(checkbox('US', 'orders_us\\.xlsx')).not.toBeChecked();
    expect(await screen.findByRole('alert')).toHaveTextContent(/could not preview the first source table of "orders_us\.xlsx"/i);
  });

  it('limits concurrent auto-select preview requests', async () => {
    const extra = ['f1', 'f2', 'f3', 'f4', 'f5'].map<UploadedSourceFile>((n) => ({
      upload_id: `up-${n}`,
      filename: `${n}.xlsx`,
      sheets: [{ name: 'S', row_count: 1 }],
    }));
    extra.forEach((f) => (files[f.filename] = f));
    let inFlight = 0;
    let maxInFlight = 0;
    mockedApi.previewSheet.mockImplementation(async (uploadId: string) => {
      inFlight += 1;
      maxInFlight = Math.max(maxInFlight, inFlight);
      await new Promise((r) => setTimeout(r, 10));
      inFlight -= 1;
      return previewFor(Object.values(files).find((f) => f.upload_id === uploadId)!);
    });
    const user = userEvent.setup();
    const input = await openStep2(user);
    await user.upload(input, extra.map((f) => xlsx(f.filename)));
    await waitFor(() => expect(checkbox('S', 'f5\\.xlsx')).toBeChecked());
    expect(checkbox('S', 'f1\\.xlsx')).toBeChecked();
    expect(maxInFlight).toBeLessThanOrEqual(3);
    extra.forEach((f) => delete files[f.filename]);
  });

  describe('Output Scope', () => {
    async function toStep4(user: User, names: string[]) {
      const input = await openStep2(user);
      await user.upload(input, names.map(xlsx));
      await waitFor(() => expect(checkbox('US', 'orders_us\\.xlsx')).toBeChecked());
      await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
      await waitFor(() => expect(mockedApi.previewTransform).toHaveBeenCalled());
      return screen.getByRole('combobox', { name: /output scope/i });
    }

    it('defaults to All Selected (Combined) and offers file and multi-sheet table scopes', async () => {
      const user = userEvent.setup();
      // Archive selected too, so orders_us has 2 selected tables; apac has only 1.
      const input = await openStep2(user);
      await user.upload(input, [xlsx('orders_us.xlsx'), xlsx('orders_apac.xlsx')]);
      await waitFor(() => expect(checkbox('APAC', 'orders_apac\\.xlsx')).toBeChecked());
      await user.click(checkbox('Archive', 'orders_us\\.xlsx'));
      await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
      const select = await screen.findByRole('combobox', { name: /output scope/i });

      expect(select).toHaveValue('all');
      const fileGroup = within(select).getByRole('group', { name: /by source file/i });
      expect(within(fileGroup).getAllByRole('option').map((o) => o.textContent)).toEqual([
        'orders_us.xlsx',
        'orders_apac.xlsx',
      ]);
      const tableGroup = within(select).getByRole('group', {
        name: /by source table \(multi-sheet files\)/i,
      });
      expect(within(tableGroup).getAllByRole('option').map((o) => o.textContent)).toEqual([
        'orders_us.xlsx - US',
        'orders_us.xlsx - Archive',
      ]);
      expect(screen.getByRole('option', { name: /all selected \(combined\)/i })).toBeInTheDocument();
    });

    it('filters the preview payload by file, resets to page 1, and restores all', async () => {
      const user = userEvent.setup();
      const select = await toStep4(user, ['orders_us.xlsx', 'orders_eu.xlsx']);
      expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-a::US', 'upload-b::EU']);

      mockedApi.previewTransform.mockClear();
      await user.selectOptions(select, 'file:upload-b');
      await waitFor(() => expect(mockedApi.previewTransform).toHaveBeenCalled());
      expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-b::EU']);
      expect(mockedApi.previewTransform.mock.calls.at(-1)![0].page).toBe(1);

      await user.selectOptions(select, 'all');
      await waitFor(() =>
        expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-a::US', 'upload-b::EU']),
      );
    });

    it('scopes to a single sheet and names downloads and Send to JSON Compare after it', async () => {
      const createObjectURL = vi.fn(() => 'blob:x');
      vi.stubGlobal('URL', { ...URL, createObjectURL, revokeObjectURL: vi.fn() });
      vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
      const anchors: string[] = [];
      const origAppend = document.body.appendChild.bind(document.body);
      vi.spyOn(document.body, 'appendChild').mockImplementation((node) => {
        if (node instanceof HTMLAnchorElement) anchors.push(node.download);
        return origAppend(node);
      });

      const user = userEvent.setup();
      const input = await openStep2(user);
      await user.upload(input, xlsx('orders_us.xlsx'));
      await screen.findByText('orders_us.xlsx');
      await user.click(checkbox('Archive', 'orders_us\\.xlsx'));
      await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
      const select = await screen.findByRole('combobox', { name: /output scope/i });

      await user.click(screen.getByRole('button', { name: /download \.json/i }));
      await waitFor(() => expect(anchors).toEqual(['unified-orders.json']));

      await user.selectOptions(select, 'table:upload-a::Archive');
      await waitFor(() =>
        expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-a::Archive']),
      );
      await user.click(screen.getByRole('button', { name: /download \.json/i }));
      await waitFor(() => expect(anchors).toContain('orders-us-archive.json'));
      expect(mockedApi.exportTransform.mock.calls.at(-1)![0].tables.map((t) => t.sheet)).toEqual([
        'Archive',
      ]);

      await user.selectOptions(select, 'file:upload-a');
      await user.click(screen.getByRole('button', { name: /download \.json/i }));
      await waitFor(() => expect(anchors).toContain('orders-us.json'));
    });

    it('names the Send to JSON Compare payload after the scoped Source File', async () => {
      mockedApi.previewTransform.mockResolvedValue({ ...EMPTY_RESPONSE, total_rows: 2 });
      const user = userEvent.setup();
      const select = await toStep4(user, ['orders_us.xlsx', 'orders_eu.xlsx']);
      await user.selectOptions(select, 'file:upload-b');
      await waitFor(() => expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-b::EU']));
      await user.click(await screen.findByRole('button', { name: /send to json compare/i }));
      await waitFor(() => expect(mockedApi.exportTransform).toHaveBeenCalled());
      expect(mockedApi.exportTransform.mock.calls.at(-1)![0].tables.map((t) => t.sheet)).toEqual(['EU']);
      expect(await screen.findByText('orders-eu.json')).toBeInTheDocument();
    });

    it('updates counters and the Ignored Rows tab with scope and copies only scoped tables', async () => {
      const ignoredFor = (file: UploadedSourceFile, n: number) => ({
        table_id: `${file.upload_id}::${file.sheets[0].name}`,
        upload_id: file.upload_id,
        source_file: file.filename,
        sheet: file.sheets[0].name,
        row_number: n,
        reason_type: 'manual' as const,
        reason_label: `Manual row ${n}`,
        raw_values: { OrderID: `X-${n}` },
      });
      mockedApi.previewTransform.mockImplementation(async (req) =>
        req.tables.length === 2
          ? {
              ...EMPTY_RESPONSE,
              total_rows: 9,
              valid_rows: 7,
              invalid_rows: 2,
              ignored_count: 2,
              ignored_rows: [ignoredFor(FILE_A, 3), ignoredFor(FILE_B, 4)],
            }
          : {
              ...EMPTY_RESPONSE,
              total_rows: 4,
              valid_rows: 3,
              invalid_rows: 1,
              ignored_count: 1,
              ignored_rows: [ignoredFor(FILE_B, 4)],
            },
      );
      const writeText = vi.spyOn(navigator.clipboard, 'writeText').mockResolvedValue(undefined);
      const user = userEvent.setup();
      const select = await toStep4(user, ['orders_us.xlsx', 'orders_eu.xlsx']);
      const bar = screen.getByRole('region', { name: /validation summary/i });
      await within(bar).findByText(/7 valid/i);
      expect(within(bar).getByText(/2 ignored/i)).toBeInTheDocument();

      await user.selectOptions(select, 'file:upload-b');
      await within(bar).findByText(/3 valid/i);
      expect(within(bar).getByText(/1 invalid/i)).toBeInTheDocument();
      expect(within(bar).getByText(/1 ignored/i)).toBeInTheDocument();

      await user.click(within(bar).getByRole('button', { name: /ignored rows/i }));
      expect(await screen.findByText(/orders_eu\.xlsx · EU #4/)).toBeInTheDocument();
      expect(screen.queryByText(/orders_us\.xlsx · US #3/)).not.toBeInTheDocument();

      await user.click(screen.getByRole('button', { name: /copy to clipboard/i }));
      await waitFor(() => expect(writeText).toHaveBeenCalled());
      expect(mockedApi.exportTransform.mock.calls.at(-1)![0].tables.map((t) => t.sheet)).toEqual([
        'EU',
      ]);
    });

    it('falls back to All Selected when the scoped Source File is removed', async () => {
      mockedApi.deleteSourceFile.mockResolvedValue(undefined);
      const user = userEvent.setup();
      const select = await toStep4(user, ['orders_us.xlsx', 'orders_eu.xlsx']);
      await user.selectOptions(select, 'file:upload-b');
      await waitFor(() =>
        expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-b::EU']),
      );

      await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
      await user.click(screen.getByRole('button', { name: /remove orders_eu\.xlsx/i }));
      await waitFor(() => expect(mockedApi.deleteSourceFile).toHaveBeenCalledWith('upload-b'));
      await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));

      const again = await screen.findByRole('combobox', { name: /output scope/i });
      expect(again).toHaveValue('all');
      await waitFor(() =>
        expect(lastTables(mockedApi.previewTransform)).toEqual(['upload-a::US']),
      );
    });

    it('persists scope across the Excel to JSON Compare tool toggle', async () => {
      const user = userEvent.setup();
      const select = await toStep4(user, ['orders_us.xlsx', 'orders_eu.xlsx']);
      await user.selectOptions(select, 'file:upload-b');

      const switcher = screen.getByRole('group', { name: /tool switcher/i });
      await user.click(within(switcher).getByRole('button', { name: /json compare/i }));
      await user.click(within(switcher).getByRole('button', { name: /excel → json/i }));
      expect(await screen.findByRole('combobox', { name: /output scope/i })).toHaveValue(
        'file:upload-b',
      );
    });
  });
});
