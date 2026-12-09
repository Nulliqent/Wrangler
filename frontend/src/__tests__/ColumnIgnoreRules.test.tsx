import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../App';
import { apiClient } from '../api/client';
import type {
  MergedRegion,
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
    matchProfiles: vi.fn(),
  },
}));

const mockedApi = vi.mocked(apiClient);

const SCHEMA: TargetSchema = {
  id: 'schema-col-rules',
  name: 'Product Status Schema',
  fields: [
    { path: 'status', type: 'string', required: false, default: null },
    { path: 'sku', type: 'string', required: true, default: null },
    { path: 'notes', type: 'string', required: false, default: null },
  ],
  created_at: '2026-12-03T00:00:00Z',
  updated_at: '2026-12-03T00:00:00Z',
};

const WORKBOOK_BASIC: UploadedSourceFile = {
  upload_id: 'upload-basic',
  filename: 'orders_cleanup.xlsx',
  sheets: [{ name: 'Orders', row_count: 6 }],
};

const PREVIEW_BASIC: SheetPreview = {
  upload_id: 'upload-basic',
  sheet: 'Orders',
  header_row: 1,
  headers: ['Status', 'SKU', 'Notes'],
  raw_rows: [
    { row_number: 1, cells: ['Status', 'SKU', 'Notes'] },
    { row_number: 2, cells: ['  Subtotal ', 'SKU-1', 'padded'] },
    { row_number: 3, cells: ['SUBTOTAL', 'SKU-2', 'upper'] },
    { row_number: 4, cells: ['Draft', 'SKU-3', 'N/A'] },
    { row_number: 5, cells: ['Active', null, 'missing sku'] },
    { row_number: 6, cells: ['Active', 'SKU-5', 'valid'] },
  ],
  total_rows: 5,
  total_sheet_rows: 6,
  page: 1,
  page_size: 50,
  merged_regions: [],
};

const WORKBOOK_MERGED: UploadedSourceFile = {
  upload_id: 'upload-merged-disc',
  filename: 'merged_discontinued.xlsx',
  sheets: [{ name: 'Catalog', row_count: 6 }],
};

const REGION_DISCONTINUED: MergedRegion = {
  id: 'A2:A4',
  min_row: 2,
  max_row: 4,
  min_col: 1,
  max_col: 1,
  direction: 'vertical',
  anchor_value: 'Discontinued',
  column_header: 'Status',
};

const REGION_ACTIVE: MergedRegion = {
  id: 'A5:A6',
  min_row: 5,
  max_row: 6,
  min_col: 1,
  max_col: 1,
  direction: 'vertical',
  anchor_value: 'Active',
  column_header: 'Status',
};

const PREVIEW_MERGED: SheetPreview = {
  upload_id: 'upload-merged-disc',
  sheet: 'Catalog',
  header_row: 1,
  headers: ['Status', 'SKU', 'Notes'],
  raw_rows: [
    { row_number: 1, cells: ['Status', 'SKU', 'Notes'] },
    { row_number: 2, cells: ['Discontinued', 'SKU-1', 'legacy a'] },
    { row_number: 3, cells: [null, 'SKU-2', 'legacy b'] },
    { row_number: 4, cells: [null, 'SKU-3', 'legacy c'] },
    { row_number: 5, cells: ['Active', 'SKU-4', 'current a'] },
    { row_number: 6, cells: [null, 'SKU-5', 'current b'] },
  ],
  total_rows: 5,
  total_sheet_rows: 6,
  page: 1,
  page_size: 50,
  merged_regions: [REGION_DISCONTINUED, REGION_ACTIVE],
};

async function openStep2WithFile(
  user: ReturnType<typeof userEvent.setup>,
  workbook: UploadedSourceFile,
  preview: SheetPreview,
) {
  mockedApi.listSchemas.mockResolvedValue([SCHEMA]);
  mockedApi.uploadSourceFile.mockResolvedValue(workbook);
  mockedApi.previewSheet.mockResolvedValue(preview);
  mockedApi.matchProfiles.mockResolvedValue([]);

  render(<App />);
  await screen.findByText('Product Status Schema');

  await user.click(screen.getByRole('button', { name: /2\.\s*Upload & Tables/i }));
  const fileInput = screen.getByLabelText('Upload .xlsx Source Files');
  const file = new File(['xlsx'], workbook.filename, {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  await user.upload(fileInput, file);
  await screen.findByText(workbook.filename);
}

describe('Column garbage-value Row Ignore Rules via cell-click popover (#14)', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('opens a viewport-anchored fixed popover on cell click showing column, value, and trimmed case-insensitive match count, and dismisses on Escape and outside click', async () => {
    const user = userEvent.setup();
    await openStep2WithFile(user, WORKBOOK_BASIC, PREVIEW_BASIC);

    // Click row 2 Status cell ("  Subtotal ")
    const row2Cell = await screen.findByText('SKU-1');
    const row2 = row2Cell.closest('tr')!;
    const statusButton = within(within(row2).getAllByRole('cell')[1]).getByRole('button');
    await user.click(statusButton);

    const dialog = screen.getByRole('dialog', { name: 'Cell cleanup actions' });
    expect(dialog).toHaveClass('fixed');
    expect(within(dialog).getByText(/Row 2 · Status/i)).toBeInTheDocument();
    expect(within(dialog).getByText('"Subtotal"')).toBeInTheDocument();
    // Matches both row 2 ("  Subtotal ") and row 3 ("SUBTOTAL")
    expect(within(dialog).getByText('2 rows')).toBeInTheDocument();

    // Dismiss on Escape
    await user.keyboard('{Escape}');
    expect(screen.queryByRole('dialog', { name: 'Cell cleanup actions' })).not.toBeInTheDocument();

    // Re-open and dismiss on outside click
    await user.click(statusButton);
    expect(screen.getByRole('dialog', { name: 'Cell cleanup actions' })).toBeInTheDocument();
    await user.click(screen.getByText('Source Files (1)'));
    expect(screen.queryByRole('dialog', { name: 'Cell cleanup actions' })).not.toBeInTheDocument();
  });

  it('supports empty-cell matching, multiple OR-combined column rules across columns, removable chips, and live row restoration', async () => {
    const user = userEvent.setup();
    await openStep2WithFile(user, WORKBOOK_BASIC, PREVIEW_BASIC);

    // 1. Add Status = "Subtotal" (ignores rows 2 & 3)
    const row2 = (await screen.findByText('SKU-1')).closest('tr')!;
    await user.click(within(within(row2).getAllByRole('cell')[1]).getByRole('button'));
    await user.click(screen.getByRole('button', { name: /Ignore matching rows/i }));

    expect(screen.getByText('Status = "Subtotal"')).toBeInTheDocument();
    expect(screen.getByRole('tab', { name: /Ignored Rows\s*2/i })).toBeInTheDocument();
    expect(within(row2).getByText('SKU-1').closest('td')).toHaveClass('line-through');

    // 2. Add second value on same column: Status = "Draft" (ignores row 4 -> total 3)
    const row4 = screen.getByText('SKU-3').closest('tr')!;
    await user.click(within(within(row4).getAllByRole('cell')[1]).getByRole('button'));
    const draftDialog = screen.getByRole('dialog', { name: 'Cell cleanup actions' });
    expect(within(draftDialog).getByText('"Draft"')).toBeInTheDocument();
    expect(within(draftDialog).getByText('1 row')).toBeInTheDocument();
    await user.click(within(draftDialog).getByRole('button', { name: /Ignore matching rows/i }));

    expect(screen.getByText('Status = "Draft"')).toBeInTheDocument();
    expect(screen.getByRole('tab', { name: /Ignored Rows\s*3/i })).toBeInTheDocument();

    // 3. Click empty SKU cell on row 5 -> shows (empty) and 1r; adding ignores row 5 -> total 4
    const row5 = screen.getByText('missing sku').closest('tr')!;
    const emptySkuCell = within(row5).getAllByRole('cell')[2];
    await user.click(within(emptySkuCell).getByRole('button'));

    const emptyDialog = screen.getByRole('dialog', { name: 'Cell cleanup actions' });
    expect(within(emptyDialog).getByText(/Row 5 · SKU/i)).toBeInTheDocument();
    expect(within(emptyDialog).getByText('(empty)')).toBeInTheDocument();
    expect(within(emptyDialog).getByText('1 row')).toBeInTheDocument();
    await user.click(within(emptyDialog).getByRole('button', { name: /Ignore matching rows/i }));

    expect(screen.getByText('SKU = (empty)')).toBeInTheDocument();
    expect(screen.getByRole('tab', { name: /Ignored Rows\s*4/i })).toBeInTheDocument();

    // Row 6 ("SKU-5") remains active (not struck through)
    const row6SkuCell = screen.getByText('SKU-5').closest('td')!;
    expect(row6SkuCell).not.toHaveClass('line-through');

    // 4. Remove the Status = "Subtotal" chip -> rows 2 & 3 immediately restored (total ignored drops 4 -> 2)
    await user.click(
      screen.getByRole('button', { name: 'Remove ignore rule Status = "Subtotal"' }),
    );
    expect(screen.queryByText('Status = "Subtotal"')).not.toBeInTheDocument();
    expect(screen.getByRole('tab', { name: /Ignored Rows\s*2/i })).toBeInTheDocument();
    expect(within(row2).getByText('SKU-1').closest('td')).not.toHaveClass('line-through');
  });

  it('executes confirmed Merge Fill Rules strictly before column ignore rules in Step 2 and forwards column rules to Step 3 and Step 4', async () => {
    const user = userEvent.setup();

    const step3Preview: TransformPreviewResponse = {
      records: [{ status: 'Active', sku: 'SKU-4', notes: 'current a' }],
      errors: [],
      field_error_summary: {},
      page: 1,
      page_size: 50,
      total_rows: 2,
      valid_rows: 2,
      invalid_rows: 0,
      ignored_count: 3,
      ignored_rows: [
        {
          table_id: 'upload-merged-disc::Catalog',
          upload_id: 'upload-merged-disc',
          source_file: 'merged_discontinued.xlsx',
          sheet: 'Catalog',
          row_number: 2,
          reason_type: 'column_rule',
          reason_label: 'Column rule: Status = "Discontinued"',
          rule_column: 'Status',
          rule_value: 'Discontinued',
          raw_values: { Status: 'Discontinued', SKU: 'SKU-1', Notes: 'legacy a' },
        },
        {
          table_id: 'upload-merged-disc::Catalog',
          upload_id: 'upload-merged-disc',
          source_file: 'merged_discontinued.xlsx',
          sheet: 'Catalog',
          row_number: 3,
          reason_type: 'column_rule',
          reason_label: 'Column rule: Status = "Discontinued"',
          rule_column: 'Status',
          rule_value: 'Discontinued',
          raw_values: { Status: 'Discontinued', SKU: 'SKU-2', Notes: 'legacy b' },
        },
        {
          table_id: 'upload-merged-disc::Catalog',
          upload_id: 'upload-merged-disc',
          source_file: 'merged_discontinued.xlsx',
          sheet: 'Catalog',
          row_number: 4,
          reason_type: 'column_rule',
          reason_label: 'Column rule: Status = "Discontinued"',
          rule_column: 'Status',
          rule_value: 'Discontinued',
          raw_values: { Status: 'Discontinued', SKU: 'SKU-3', Notes: 'legacy c' },
        },
      ],
    };
    mockedApi.previewTransform.mockResolvedValue(step3Preview);

    await openStep2WithFile(user, WORKBOOK_MERGED, PREVIEW_MERGED);

    // 1. Confirm vertical merges as "Fill down"
    await user.click(screen.getByRole('button', { name: 'Fill down' }));

    // 2. Click row 3's filled Status cell (was null in raw_rows, now filled with "Discontinued")
    const row3 = (await screen.findByText('SKU-2')).closest('tr')!;
    const row3StatusCell = within(row3).getAllByRole('cell')[1];
    expect(row3StatusCell).toHaveTextContent('Discontinued');
    await user.click(within(row3StatusCell).getByRole('button'));

    const dialog = screen.getByRole('dialog', { name: 'Cell cleanup actions' });
    expect(within(dialog).getByText('"Discontinued"')).toBeInTheDocument();
    // All 3 rows in the merged block (rows 2, 3, 4) match!
    expect(within(dialog).getByText('3 rows')).toBeInTheDocument();
    await user.click(within(dialog).getByRole('button', { name: /Ignore matching rows/i }));

    // All 3 rows in the vertically merged "Discontinued" block are ignored together
    expect(screen.getByRole('tab', { name: /Ignored Rows\s*3/i })).toBeInTheDocument();
    expect(screen.getByText('SKU-1').closest('td')).toHaveClass('line-through');
    expect(screen.getByText('SKU-2').closest('td')).toHaveClass('line-through');
    expect(screen.getByText('SKU-3').closest('td')).toHaveClass('line-through');
    expect(screen.getByText('SKU-4').closest('td')).not.toHaveClass('line-through');
    expect(screen.getByText('SKU-5').closest('td')).not.toHaveClass('line-through');

    // 3. Advance to Step 3 and confirm merge_rules + column_rules flow into live preview
    await user.click(screen.getByRole('button', { name: /Next Step/i }));

    await waitFor(() => {
      expect(mockedApi.previewTransform).toHaveBeenCalled();
    });
    const step3Call = mockedApi.previewTransform.mock.calls.at(-1)![0];
    expect(step3Call.tables[0].merge_rules?.default_vertical).toBe('fill');
    expect(step3Call.tables[0].ignore_rules?.column_rules).toEqual([
      { column: 'Status', value: 'Discontinued', match_empty: false },
    ]);

    // 4. Advance to Step 4 and confirm merge_rules + column_rules flow into transform preview
    mockedApi.previewTransform.mockClear();
    await user.click(screen.getByRole('button', { name: /4\.\s*Preview & Export/i }));

    await waitFor(() => {
      expect(mockedApi.previewTransform).toHaveBeenCalled();
    });
    const step4Call = mockedApi.previewTransform.mock.calls.at(-1)![0];
    expect(step4Call.tables[0].merge_rules?.default_vertical).toBe('fill');
    expect(step4Call.tables[0].ignore_rules?.column_rules).toEqual([
      { column: 'Status', value: 'Discontinued', match_empty: false },
    ]);
  });
});
