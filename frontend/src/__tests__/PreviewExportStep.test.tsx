import { describe, it, expect, vi, beforeEach } from 'vitest';
import { act, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../App';
import { apiClient } from '../api/client';
import type {
  SheetPreview,
  TableTransformInput,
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
  fields: [
    { path: 'order.id', type: 'string', required: true, default: null },
    { path: 'order.amount', type: 'number', required: true, default: null },
    { path: 'order.currency', type: 'string', required: false, default: 'USD' },
  ],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const FILE_A: UploadedSourceFile = {
  upload_id: 'upload-a',
  filename: 'orders_us.xlsx',
  sheets: [{ name: 'US', row_count: 3 }],
};

const PREVIEW_US: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'US',
  header_row: 1,
  headers: ['OrderID', 'Total', 'Curr'],
  raw_rows: [
    { row_number: 1, cells: ['OrderID', 'Total', 'Curr'] },
    { row_number: 2, cells: ['US-1', '100', 'USD'] },
  ],
  total_rows: 3,
};

const PAGE_1_RESPONSE: TransformPreviewResponse = {
  records: [
    { order: { id: 'US-1', amount: 100, currency: 'USD' } },
    { order: { id: 'US-2', amount: null, currency: 'USD' } },
  ],
  row_meta: [
    {
      table_id: 'upload-a::US',
      upload_id: 'upload-a',
      source_file: 'orders_us.xlsx',
      sheet: 'US',
      row_number: 2,
      is_valid: true,
      errors: [],
    },
    {
      table_id: 'upload-a::US',
      upload_id: 'upload-a',
      source_file: 'orders_us.xlsx',
      sheet: 'US',
      row_number: 3,
      is_valid: false,
      errors: [
        {
          table_id: 'upload-a::US',
          upload_id: 'upload-a',
          source_file: 'orders_us.xlsx',
          sheet: 'US',
          row_number: 3,
          target_path: 'order.amount',
          message: "Could not coerce 'N/A' to number.",
          raw_value: 'N/A',
        },
      ],
    },
  ],
  total_rows: 3,
  valid_rows: 2,
  invalid_rows: 1,
  filtered_total: 3,
  page: 1,
  page_size: 2,
  errors: [
    {
      table_id: 'upload-a::US',
      upload_id: 'upload-a',
      source_file: 'orders_us.xlsx',
      sheet: 'US',
      row_number: 3,
      target_path: 'order.amount',
      message: "Could not coerce 'N/A' to number.",
      raw_value: 'N/A',
    },
  ],
  field_error_summary: {
    'order.amount': {
      count: 1,
      sample_raw_value: 'N/A',
      sample_message: "Could not coerce 'N/A' to number.",
    },
  },
};

const PAGE_2_RESPONSE: TransformPreviewResponse = {
  records: [{ order: { id: 'US-3', amount: 250, currency: 'EUR' } }],
  row_meta: [
    {
      table_id: 'upload-a::US',
      upload_id: 'upload-a',
      source_file: 'orders_us.xlsx',
      sheet: 'US',
      row_number: 4,
      is_valid: true,
      errors: [],
    },
  ],
  total_rows: 3,
  valid_rows: 2,
  invalid_rows: 1,
  filtered_total: 3,
  page: 2,
  page_size: 2,
  errors: PAGE_1_RESPONSE.errors,
  field_error_summary: PAGE_1_RESPONSE.field_error_summary,
};

const ONLY_ERRORS_RESPONSE: TransformPreviewResponse = {
  records: [{ order: { id: 'US-2', amount: null, currency: 'USD' } }],
  row_meta: [PAGE_1_RESPONSE.row_meta![1]],
  total_rows: 3,
  valid_rows: 2,
  invalid_rows: 1,
  filtered_total: 1,
  page: 1,
  page_size: 25,
  errors: PAGE_1_RESPONSE.errors,
  field_error_summary: PAGE_1_RESPONSE.field_error_summary,
};

describe('Step 4: Preview & Export', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    mockedApi.listSchemas.mockResolvedValue([SCHEMA]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet.mockResolvedValue(PREVIEW_US);
    mockedApi.previewTransform.mockImplementation(async (req) => {
      if (req.only_errors) return ONLY_ERRORS_RESPONSE;
      if (req.page === 2) return PAGE_2_RESPONSE;
      return PAGE_1_RESPONSE;
    });
    mockedApi.exportTransform.mockImplementation(async (req) => {
      const data =
        req.mode === 'skip_invalid'
          ? [{ order: { id: 'US-1', amount: 100, currency: 'USD' } }]
          : PAGE_1_RESPONSE.records;
      return {
        jsonText: req.pretty ? JSON.stringify(data, null, 2) : JSON.stringify(data),
        totalRecords: data.length,
        skippedRows: req.mode === 'skip_invalid' ? 1 : 0,
      };
    });
  });

  async function navigateToStep4(user: ReturnType<typeof userEvent.setup>) {
    render(<App />);
    await screen.findByDisplayValue('Unified Orders');

    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx'], 'orders_us.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);
    await screen.findByText('orders_us.xlsx');

    await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
  }

  it('renders summary metrics, paginated Output Records with inline error highlights, and invalid-row filter', async () => {
    const user = userEvent.setup();
    await navigateToStep4(user);

    // Wait for page 1 data to render
    await screen.findByText('US-1');
    expect(screen.getByText('US-2')).toBeInTheDocument();

    // Summary counts
    const summaryBar = screen.getByRole('region', { name: /validation summary/i });
    expect(within(summaryBar).getByText(/3/)).toBeInTheDocument();
    expect(within(summaryBar).getByText(/2 valid/i)).toBeInTheDocument();
    expect(within(summaryBar).getByText(/1 invalid/i)).toBeInTheDocument();

    // Inline crimson error highlight & tooltip on the invalid cell
    const errorCell = screen.getByTestId('invalid-cell-1-order.amount');
    expect(errorCell).toHaveAttribute('title', "Could not coerce 'N/A' to number.");

    // Pagination: click Next page -> loads page 2 (US-3)
    const nextBtn = screen.getByRole('button', { name: /next page/i });
    await user.click(nextBtn);
    await screen.findByText('US-3');
    expect(mockedApi.previewTransform).toHaveBeenCalledWith(
      expect.objectContaining({ page: 2, only_errors: false }),
    );

    // Filter toggle: Invalid rows only -> refetches with only_errors: true
    await user.click(screen.getByRole('button', { name: /invalid rows only/i }));
    await waitFor(() => {
      expect(mockedApi.previewTransform).toHaveBeenCalledWith(
        expect.objectContaining({ page: 1, only_errors: true }),
      );
    });
    expect(screen.getByText('US-2')).toBeInTheDocument();
    expect(screen.queryByText('US-1')).not.toBeInTheDocument();
  });

  it('toggles Pretty/Minified JSON preview, switches export mode, downloads .json, and copies to clipboard', async () => {
    const createObjectURL = vi.fn(() => 'blob:mock-json-url');
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', {
      ...URL,
      createObjectURL,
      revokeObjectURL,
    });
    const clickSpy = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});

    const user = userEvent.setup();
    const writeText = vi.spyOn(navigator.clipboard, 'writeText').mockResolvedValue(undefined);
    await navigateToStep4(user);
    await screen.findByText('US-1');

    // JSON preview starts Pretty-formatted (multi-line)
    const jsonPreview = screen.getByTestId('json-preview-code');
    expect(jsonPreview.textContent).toContain('\n  {');

    // Toggle to Minified -> single-line compact JSON (includes both US-1 and US-2 in fallback mode)
    await user.click(screen.getByRole('button', { name: /^minified$/i }));
    expect(jsonPreview.textContent).not.toContain('\n');
    expect(jsonPreview.textContent).toContain('"US-1"');
    expect(jsonPreview.textContent).toContain('"US-2"');

    // Switch export mode to Skip invalid rows -> live JSON preview immediately excludes invalid US-2
    await user.click(screen.getByRole('button', { name: /skip invalid rows/i }));
    expect(jsonPreview.textContent).toContain('"US-1"');
    expect(jsonPreview.textContent).not.toContain('"US-2"');

    // Download .json triggers exportTransform with mode=skip_invalid, pretty=false
    await user.click(screen.getByRole('button', { name: /download \.json/i }));
    await waitFor(() => {
      expect(mockedApi.exportTransform).toHaveBeenCalledWith(
        expect.objectContaining({
          schema_id: 'schema-1',
          mode: 'skip_invalid',
          pretty: false,
        }),
      );
    });
    expect(createObjectURL).toHaveBeenCalledTimes(1);
    expect(clickSpy).toHaveBeenCalledTimes(1);
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:mock-json-url');

    // Switch back to Pretty and Copy to Clipboard -> shows Copied! confirmation
    await user.click(screen.getByRole('button', { name: /^pretty$/i }));
    await user.click(screen.getByRole('button', { name: /copy to clipboard/i }));
    await waitFor(() => {
      expect(writeText).toHaveBeenCalledWith(
        JSON.stringify([{ order: { id: 'US-1', amount: 100, currency: 'USD' } }], null, 2),
      );
    });
    expect(await screen.findByText(/copied!/i)).toBeInTheDocument();

    clickSpy.mockRestore();
  });

  it('guards getNestedValue against prototype traversal, handles RangeError in formatters, and caps Step 4 JSON preview tokens on huge cell strings', async () => {
    const {
      formatCellValue,
      formatPreviewJson,
      getNestedValue,
      MAX_JSON_PREVIEW_CHARS,
      MAX_JSON_PREVIEW_TOKENS,
    } = await import('../utils/jsonPreview');
    const { getNestedValue: getMappingNestedValue } = await import('../utils/mappingHelpers');

    const craftedRecord = JSON.parse(
      '{"__proto__":{"polluted":"yes"},"constructor":{"bad":1},"prototype":{"p":2},"order":{"id":"ORD-1"},"items":["a","b"]}',
    ) as Record<string, unknown>;

    for (const fn of [getNestedValue, getMappingNestedValue]) {
      expect(fn(craftedRecord, '__proto__.polluted')).toBeUndefined();
      expect(fn(craftedRecord, 'constructor.bad')).toBeUndefined();
      expect(fn(craftedRecord, 'prototype.p')).toBeUndefined();
      expect(fn(craftedRecord, 'toString')).toBeUndefined();
      expect(fn(craftedRecord, 'items.0')).toBeUndefined();
      expect(fn(craftedRecord, 'items.length')).toBeUndefined();
      expect(fn(craftedRecord, 'order.id')).toBe('ORD-1');
    }

    const origStringify = JSON.stringify;
    const rangeSpy = vi.spyOn(JSON, 'stringify').mockImplementation(
      (...args: Parameters<typeof JSON.stringify>) => {
        const val = args[0];
        if (typeof val === 'object' && val !== null && 'boom' in (val as Record<string, unknown>)) {
          throw new RangeError('Invalid string length');
        }
        if (Array.isArray(val) && val.some((item) => item && typeof item === 'object' && 'boom' in item)) {
          throw new RangeError('Invalid string length');
        }
        return origStringify(...args);
      },
    );

    expect(formatCellValue({ boom: true })).toMatch(/unserializable/i);
    expect(formatPreviewJson([{ boom: true }], true)).toMatch(/serialization limits/i);
    rangeSpy.mockRestore();

    // Huge cell strings in Step 4 preview must be capped cleanly without unbounded DOM spans
    const hugeNote = 'X'.repeat(MAX_JSON_PREVIEW_CHARS * 2);
    mockedApi.previewTransform.mockResolvedValue({
      records: [{ order: { id: 'HUGE-1', amount: 1, currency: hugeNote } }],
      row_meta: [
        {
          table_id: 'upload-a::US',
          upload_id: 'upload-a',
          source_file: 'orders_us.xlsx',
          sheet: 'US',
          row_number: 2,
          is_valid: true,
          errors: [],
        },
      ],
      total_rows: 1,
      valid_rows: 1,
      invalid_rows: 0,
      filtered_total: 1,
      page: 1,
      page_size: 25,
      errors: [],
      field_error_summary: {},
    });

    const user = userEvent.setup();
    await navigateToStep4(user);
    await screen.findByText('HUGE-1');

    const jsonCode = screen.getByTestId('json-preview-code');
    expect((jsonCode.textContent ?? '').length).toBeLessThanOrEqual(MAX_JSON_PREVIEW_CHARS);
    expect(jsonCode.querySelectorAll('span').length).toBeLessThanOrEqual(MAX_JSON_PREVIEW_TOKENS);
    expect(screen.getByRole('status')).toHaveTextContent(/preview truncated/i);
  });

  it('tokenizes JSON in single pass without quadratic regex backtracking on truncated escaped-quote strings and memoizes Step 4 hooks', async () => {
    const { MAX_JSON_PREVIEW_CHARS, tokenizeJson } = await import('../utils/jsonPreview');
    const { renderHook } = await import('@testing-library/react');
    const { usePreviewExports } = await import('../hooks/usePreviewExports');
    const { usePreviewExportState } = await import('../hooks/usePreviewExportState');

    // 1. Round-trip token fidelity across keys with whitespace, escaped strings, numbers, booleans, and null
    const sample = '{"key" : "a\\"b", "num": -12.5e+2, "ok": true, "bad": false, "none": null}';
    const tokens = tokenizeJson(sample);
    expect(tokens.map((t) => t.text).join('')).toBe(sample);
    expect(tokens.filter((t) => t.type === 'key').map((t) => t.text)).toEqual([
      '"key"',
      '"num"',
      '"ok"',
      '"bad"',
      '"none"',
    ]);
    expect(tokens.find((t) => t.type === 'number')?.text).toBe('-12.5e+2');

    // 2. Pathological unclosed trailing string with escaped quotes finishes linearly and respects internal maxChars
    const pathological = `{"text":"${'\\"'.repeat(30_000)}`;
    const startMs = performance.now();
    const boundedTokens = tokenizeJson(pathological);
    const elapsedMs = performance.now() - startMs;

    expect(elapsedMs).toBeLessThan(100);
    const totalChars = boundedTokens.reduce((sum, tok) => sum + tok.text.length, 0);
    expect(totalChars).toBeLessThanOrEqual(MAX_JSON_PREVIEW_CHARS);
    expect(boundedTokens.at(-1)?.type).toBe('string');

    // 3. Hook return objects and handlers remain referentially stable across re-renders
    const emptyTableInputs: TableTransformInput[] = [];
    const exportsHook = renderHook(() =>
      usePreviewExports({
        schema: SCHEMA,
        tableInputs: emptyTableInputs,
        exportMode: 'fallback',
        pretty: true,
        totalRows: 0,
      }),
    );
    const firstExportsRef = exportsHook.result.current;
    exportsHook.rerender();
    expect(exportsHook.result.current).toBe(firstExportsRef);

    const stableTables = [
      {
        id: 'upload-a::US',
        upload_id: 'upload-a',
        filename: 'orders_us.xlsx',
        sheet: 'US',
        header_row: 1,
        headers: ['OrderID'],
        total_rows: 1,
      },
    ];
    const stableMappings = {};
    mockedApi.previewTransform.mockResolvedValue(PAGE_1_RESPONSE);

    const stateHook = renderHook(() =>
      usePreviewExportState({
        schema: SCHEMA,
        selectedTables: stableTables,
        tableMappings: stableMappings,
      }),
    );
    await waitFor(() => {
      expect(stateHook.result.current.preview).not.toBeNull();
    });
    const settledStateRef = stateHook.result.current;
    stateHook.rerender();
    expect(stateHook.result.current).toBe(settledStateRef);

    const {
      setPage,
      setExportMode,
      setPretty,
      handleViewModeChange,
      handleRestoreManualRow,
      handleRemoveColumnRule,
    } = settledStateRef;
    act(() => {
      setPretty(false);
    });
    expect(stateHook.result.current.pretty).toBe(false);
    expect(stateHook.result.current.setPage).toBe(setPage);
    expect(stateHook.result.current.setExportMode).toBe(setExportMode);
    expect(stateHook.result.current.setPretty).toBe(setPretty);
    expect(stateHook.result.current.handleViewModeChange).toBe(handleViewModeChange);
    expect(stateHook.result.current.handleRestoreManualRow).toBe(handleRestoreManualRow);
    expect(stateHook.result.current.handleRemoveColumnRule).toBe(handleRemoveColumnRule);
  });
});

