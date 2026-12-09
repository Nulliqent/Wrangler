import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../App';
import { apiClient } from '../api/client';
import type { SheetPreview, TargetSchema, UploadedSourceFile } from '../types/domain';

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
  },
}));

const mockedApi = vi.mocked(apiClient);

const SAMPLE_SCHEMA: TargetSchema = {
  id: 'schema-1',
  name: 'Product Catalog',
  fields: [{ path: 'product.sku', type: 'string', required: true, default: null }],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const FILE_A: UploadedSourceFile = {
  upload_id: 'upload-a',
  filename: 'vendor_a.xlsx',
  sheets: [
    { name: 'Catalog', row_count: 5 },
    { name: 'Archive', row_count: 2 },
  ],
};

const FILE_B: UploadedSourceFile = {
  upload_id: 'upload-b',
  filename: 'vendor_b.xlsx',
  sheets: [{ name: 'Q4 Pricing', row_count: 4 }],
};

const PREVIEW_CATALOG_R1: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Catalog',
  header_row: 1,
  headers: ['Acme Export Q4'],
  raw_rows: [
    { row_number: 1, cells: ['Acme Export Q4', null, null] },
    { row_number: 2, cells: [null, null, null] },
    { row_number: 3, cells: ['SKU', 'Product Name', 'Price'] },
    { row_number: 4, cells: ['PRD-1', 'Widget', 19.5] },
    { row_number: 5, cells: ['PRD-2', 'Gadget', 42.0] },
  ],
  total_rows: 3,
};

const PREVIEW_CATALOG_R3: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Catalog',
  header_row: 3,
  headers: ['SKU', 'Product Name', 'Price'],
  raw_rows: PREVIEW_CATALOG_R1.raw_rows,
  total_rows: 2,
};

const PREVIEW_Q4: SheetPreview = {
  upload_id: 'upload-b',
  sheet: 'Q4 Pricing',
  header_row: 1,
  headers: ['Item Code', 'Unit Price'],
  raw_rows: [
    { row_number: 1, cells: ['Item Code', 'Unit Price'] },
    { row_number: 2, cells: ['PRD-9', 99.0] },
  ],
  total_rows: 1,
};

describe('Step 2: Upload & Tables', () => {
  beforeEach(() => {
    vi.resetAllMocks();
    localStorage.clear();
    mockedApi.listSchemas.mockResolvedValue([SAMPLE_SCHEMA]);
  });

  async function goToStep2(user: ReturnType<typeof userEvent.setup>) {
    render(<App />);
    await screen.findByDisplayValue('Product Catalog');
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
  }

  it('uploads multiple .xlsx Source Files, toggles worksheets across files, and preserves state across steps', async () => {
    mockedApi.uploadSourceFile
      .mockResolvedValueOnce(FILE_A)
      .mockResolvedValueOnce(FILE_B);
    mockedApi.previewSheet.mockImplementation(async (uploadId: string) =>
      uploadId === 'upload-b' ? PREVIEW_Q4 : PREVIEW_CATALOG_R1,
    );

    const user = userEvent.setup();
    await goToStep2(user);

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'vendor_a.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const f2 = new File(['xlsx-b'], 'vendor_b.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });

    await user.upload(fileInput, [f1, f2]);

    await waitFor(() => {
      expect(mockedApi.uploadSourceFile).toHaveBeenCalledTimes(2);
    });

    expect(await screen.findByText('vendor_a.xlsx')).toBeInTheDocument();
    expect(screen.getByText('vendor_b.xlsx')).toBeInTheDocument();

    // First sheet of first file is auto-selected and previewed
    const catalogCheckbox = screen.getByRole('checkbox', { name: /include catalog from vendor_a\.xlsx/i });
    expect(catalogCheckbox).toBeChecked();

    // First sheet of the second file is auto-selected too; secondary sheets are not
    const q4Checkbox = screen.getByRole('checkbox', { name: /include q4 pricing from vendor_b\.xlsx/i });
    await waitFor(() => expect(q4Checkbox).toBeChecked());
    const archiveCheckbox = screen.getByRole('checkbox', { name: /include archive from vendor_a\.xlsx/i });
    expect(archiveCheckbox).not.toBeChecked();

    // Toggle a secondary worksheet on
    await user.click(archiveCheckbox);
    expect(archiveCheckbox).toBeChecked();

    // Navigate away to Step 1 and back to Step 2 — uploaded files & selections persist
    await user.click(screen.getByRole('button', { name: /1\.\s*target schema/i }));
    expect(screen.getByDisplayValue('Product Catalog')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));

    expect(screen.getByText('vendor_a.xlsx')).toBeInTheDocument();
    expect(screen.getByText('vendor_b.xlsx')).toBeInTheDocument();
    expect(screen.getByRole('checkbox', { name: /include q4 pricing from vendor_b\.xlsx/i })).toBeChecked();
    expect(screen.getByRole('checkbox', { name: /include archive from vendor_a\.xlsx/i })).toBeChecked();
  });

  it('rejects non-.xlsx files with a clear validation error without uploading them', async () => {
    const user = userEvent.setup({ applyAccept: false });
    await goToStep2(user);

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const badFile = new File(['a,b\n1,2'], 'legacy.csv', { type: 'text/csv' });

    await user.upload(fileInput, badFile);

    const alert = await screen.findByRole('alert');
    expect(alert).toHaveTextContent(/\.xlsx/i);
    expect(mockedApi.uploadSourceFile).not.toHaveBeenCalled();
  });

  it('updates header row and extracted column headers when clicking a preview row', async () => {
    mockedApi.uploadSourceFile.mockResolvedValueOnce(FILE_A);
    mockedApi.previewSheet
      .mockResolvedValueOnce(PREVIEW_CATALOG_R1)
      .mockResolvedValueOnce(PREVIEW_CATALOG_R3);

    const user = userEvent.setup();
    await goToStep2(user);

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'vendor_a.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);

    // Wait for initial row 1 preview
    const headersStripInitial = await screen.findByTestId('extracted-headers');
    await waitFor(() => {
      expect(within(headersStripInitial).getByText('Acme Export Q4')).toBeInTheDocument();
    });

    // Click row 3 in the raw preview table to select it as the header row
    const row3Button = screen.getByRole('button', { name: /select row 3 as header/i });
    await user.click(row3Button);

    await waitFor(() => {
      expect(mockedApi.previewSheet).toHaveBeenCalledWith('upload-a', 'Catalog', 3);
    });

    // Extracted headers strip updates to SKU, Product Name, Price
    const headersStrip = await screen.findByTestId('extracted-headers');
    await waitFor(() => {
      expect(within(headersStrip).getByText('SKU')).toBeInTheDocument();
      expect(within(headersStrip).getByText('Product Name')).toBeInTheDocument();
      expect(within(headersStrip).getByText('Price')).toBeInTheDocument();
    });

    // Header row input reflects 3
    expect(screen.getByLabelText(/header row/i)).toHaveValue(3);
  });

  it('removes an uploaded Source File via DELETE API and clears its Source Tables', async () => {
    mockedApi.uploadSourceFile.mockResolvedValueOnce(FILE_A);
    mockedApi.previewSheet.mockResolvedValueOnce(PREVIEW_CATALOG_R1);
    mockedApi.deleteSourceFile.mockResolvedValueOnce(undefined);

    const user = userEvent.setup();
    await goToStep2(user);

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'vendor_a.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);

    expect(await screen.findByText('vendor_a.xlsx')).toBeInTheDocument();

    const removeBtn = screen.getByRole('button', { name: /remove vendor_a\.xlsx/i });
    await user.click(removeBtn);

    await waitFor(() => {
      expect(mockedApi.deleteSourceFile).toHaveBeenCalledWith('upload-a');
    });

    expect(screen.queryByText('vendor_a.xlsx')).not.toBeInTheDocument();
    expect(screen.getByText(/Drop \.xlsx Source Files here/i)).toBeInTheDocument();
  });

  it('paginates raw Source Table rows beyond the first page and resets to page 1 when header row changes', async () => {
    const page1Rows = [
      { row_number: 1, cells: ['SKU', 'Product Name'] },
      ...Array.from({ length: 49 }, (_, idx) => ({
        row_number: idx + 2,
        cells: [`SKU-${idx + 1}`, `Item ${idx + 1}`],
      })),
    ];
    const page2Rows = Array.from({ length: 25 }, (_, idx) => ({
      row_number: idx + 51,
      cells: [`SKU-${idx + 50}`, `Item ${idx + 50}`],
    }));

    const previewPage1: SheetPreview = {
      upload_id: 'upload-a',
      sheet: 'Catalog',
      header_row: 1,
      headers: ['SKU', 'Product Name'],
      raw_rows: page1Rows,
      total_rows: 74,
      total_sheet_rows: 75,
      page: 1,
      page_size: 50,
      merged_regions: [],
    };
    const previewPage2: SheetPreview = {
      ...previewPage1,
      raw_rows: page2Rows,
      page: 2,
    };
    const previewHeaderRow3Page1: SheetPreview = {
      ...previewPage1,
      header_row: 3,
      headers: ['SKU-2', 'Item 2'],
      total_rows: 72,
      page: 1,
    };

    mockedApi.uploadSourceFile.mockResolvedValueOnce(FILE_A);
    mockedApi.previewSheet
      .mockResolvedValueOnce(previewPage1)
      .mockResolvedValueOnce(previewPage2)
      .mockResolvedValueOnce(previewHeaderRow3Page1);

    const user = userEvent.setup();
    await goToStep2(user);

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'vendor_a.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);

    expect(await screen.findByText(/Rows 1–50 of 75/)).toBeInTheDocument();
    expect(screen.getByText(/Page 1 \/ 2/)).toBeInTheDocument();
    expect(screen.getByRole('button', { name: /^prev$/i })).toBeDisabled();
    const nextBtn = screen.getByRole('button', { name: /^next$/i });
    expect(nextBtn).toBeEnabled();

    // Navigate to page 2 (rows beyond the first 50)
    await user.click(nextBtn);

    await waitFor(() => {
      expect(mockedApi.previewSheet).toHaveBeenCalledWith('upload-a', 'Catalog', 1, 2, 50);
    });
    expect(await screen.findByText(/Rows 51–75 of 75/)).toBeInTheDocument();
    expect(screen.getByText(/Page 2 \/ 2/)).toBeInTheDocument();
    expect(screen.getByText('SKU-50')).toBeInTheDocument();
    expect(screen.getByRole('button', { name: /^next$/i })).toBeDisabled();
    expect(screen.getByRole('button', { name: /^prev$/i })).toBeEnabled();

    // Changing header_row while on page 2 resets back to page 1
    const headerInput = screen.getByLabelText(/header row/i);
    await user.clear(headerInput);
    await user.type(headerInput, '3');

    await waitFor(() => {
      expect(mockedApi.previewSheet).toHaveBeenLastCalledWith('upload-a', 'Catalog', 3);
    });
    expect(await screen.findByText(/Page 1 \/ 2/)).toBeInTheDocument();
    expect(screen.getByText(/Rows 1–50 of 75/)).toBeInTheDocument();
  });

  it('badges merged anchor cells (V/H), highlights unconfirmed merges in amber without silently filling, and re-evaluates on header row change', async () => {
    const rawRows = [
      { row_number: 1, cells: ['Q4 Catalog', null, null] },
      { row_number: 2, cells: [null, null, null] },
      { row_number: 3, cells: ['Region', 'SKU', 'Price'] },
      { row_number: 4, cells: ['EMEA', 'PRD-1', 10] },
      { row_number: 5, cells: [null, 'PRD-2', 20] },
      { row_number: 6, cells: ['--- APAC ---', null, null] },
    ];
    const verticalMerge = {
      id: 'A4:A5',
      min_row: 4,
      max_row: 5,
      min_col: 1,
      max_col: 1,
      direction: 'vertical' as const,
      anchor_value: 'EMEA',
      column_header: 'Region',
    };
    const horizontalMerge = {
      id: 'A6:C6',
      min_row: 6,
      max_row: 6,
      min_col: 1,
      max_col: 3,
      direction: 'horizontal' as const,
      anchor_value: '--- APAC ---',
      column_header: 'Region',
    };

    const previewHeader3: SheetPreview = {
      upload_id: 'upload-a',
      sheet: 'Catalog',
      header_row: 3,
      headers: ['Region', 'SKU', 'Price'],
      raw_rows: rawRows,
      total_rows: 3,
      total_sheet_rows: 6,
      page: 1,
      page_size: 50,
      merged_regions: [verticalMerge, horizontalMerge],
    };
    const previewHeader5: SheetPreview = {
      ...previewHeader3,
      header_row: 5,
      headers: ['Column 1', 'PRD-2', '20'],
      total_rows: 1,
      merged_regions: [horizontalMerge],
    };

    mockedApi.uploadSourceFile.mockResolvedValueOnce(FILE_A);
    mockedApi.previewSheet
      .mockResolvedValueOnce(previewHeader3)
      .mockResolvedValueOnce(previewHeader5);

    const user = userEvent.setup();
    await goToStep2(user);

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'vendor_a.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);

    // Anchor cell of vertical merge A4:A5 displays EMEA with V badge in amber
    const verticalAnchorCell = await screen.findByTitle(/EMEA · Merged A4:A5 \(unconfirmed\)/);
    expect(within(verticalAnchorCell).getByText('EMEA')).toBeInTheDocument();
    expect(within(verticalAnchorCell).getByText('V')).toBeInTheDocument();
    expect(verticalAnchorCell.style.backgroundColor).toBe('var(--ms-warning-soft)');

    // Non-anchor cell of vertical merge A4:A5 is highlighted in amber and NOT silently filled
    const verticalFollowerCell = screen.getByTitle(/\(empty\) · Merged A4:A5 \(unconfirmed\)/);
    expect(within(verticalFollowerCell).getByText('—')).toBeInTheDocument();
    expect(within(verticalFollowerCell).queryByText('EMEA')).not.toBeInTheDocument();
    expect(within(verticalFollowerCell).queryByText('V')).not.toBeInTheDocument();
    expect(verticalFollowerCell.style.backgroundColor).toBe('var(--ms-warning-soft)');

    // Anchor cell of horizontal merge A6:C6 displays H badge in amber
    const horizontalAnchorCell = screen.getByTitle(/--- APAC --- · Merged A6:C6 \(unconfirmed\)/);
    expect(within(horizontalAnchorCell).getByText('--- APAC ---')).toBeInTheDocument();
    expect(within(horizontalAnchorCell).getByText('H')).toBeInTheDocument();
    expect(horizontalAnchorCell.style.backgroundColor).toBe('var(--ms-warning-soft)');

    // Changing header_row to 5 re-fetches preview and drops A4:A5 while keeping A6:C6
    await user.click(screen.getByRole('button', { name: /select row 5 as header/i }));

    await waitFor(() => {
      expect(mockedApi.previewSheet).toHaveBeenLastCalledWith('upload-a', 'Catalog', 5);
    });
    await waitFor(() => {
      expect(screen.queryByTitle(/Merged A4:A5/)).not.toBeInTheDocument();
    });
    expect(screen.getByTitle(/--- APAC --- · Merged A6:C6 \(unconfirmed\)/)).toBeInTheDocument();
  });

  it('supports per-row ignore/restore toggles, manual row-number/range input, and inline dimmed visibility toggle', async () => {
    const previewWithNotes: SheetPreview = {
      upload_id: 'upload-a',
      sheet: 'Catalog',
      header_row: 1,
      headers: ['SKU', 'Product Name', 'Price'],
      raw_rows: [
        { row_number: 1, cells: ['SKU', 'Product Name', 'Price'] },
        { row_number: 2, cells: ['NOTE: Internal draft', 'Skip me', null] },
        { row_number: 3, cells: [null, null, null] },
        { row_number: 4, cells: ['PRD-1', 'Widget', 19.5] },
        { row_number: 5, cells: ['FOOTER-1', 'Disclaimer A', null] },
        { row_number: 6, cells: ['FOOTER-2', 'Disclaimer B', null] },
        { row_number: 7, cells: ['PRD-2', 'Gadget', 42.0] },
      ],
      total_rows: 5,
      total_sheet_rows: 7,
      page: 1,
      page_size: 50,
      merged_regions: [],
    };

    mockedApi.uploadSourceFile.mockResolvedValueOnce(FILE_A);
    mockedApi.previewSheet.mockResolvedValueOnce(previewWithNotes);

    const user = userEvent.setup();
    await goToStep2(user);

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'vendor_a.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);

    // Wait for grid to render; blank row 3 is auto-ignored inline by default
    const noteCell = await screen.findByText('NOTE: Internal draft');
    const row2 = noteCell.closest('tr')!;
    expect(row2).not.toHaveAttribute('data-ignored-row', 'true');

    const ignoredTab = screen.getByRole('tab', { name: /ignored rows/i });
    expect(ignoredTab).toHaveTextContent('1');

    // Visibility toggle defaults to showing ignored rows inline
    const visibilityToggle = screen.getByRole('button', { name: /showing ignored inline/i });
    expect(visibilityToggle).toHaveAttribute('aria-pressed', 'true');

    // 1. Per-row ignore toggle on row 2
    await user.click(screen.getByRole('button', { name: /^ignore row 2$/i }));
    expect(row2).toHaveAttribute('data-ignored-row', 'true');
    expect(within(row2).getByText('Skip')).toBeInTheDocument();
    expect(noteCell.closest('td')).toHaveClass('line-through');
    expect(screen.getByRole('button', { name: /^restore row 2$/i })).toBeInTheDocument();
    expect(ignoredTab).toHaveTextContent('2');

    // 2. Manual row-number/range input (e.g., "5-6")
    const rangeInput = screen.getByLabelText(/ignore rows/i);
    await user.type(rangeInput, '5-6');

    const row5 = screen.getByText('FOOTER-1').closest('tr')!;
    const row6 = screen.getByText('FOOTER-2').closest('tr')!;
    const row4 = screen.getByText('PRD-1').closest('tr')!;
    expect(row5).toHaveAttribute('data-ignored-row', 'true');
    expect(row6).toHaveAttribute('data-ignored-row', 'true');
    expect(within(row5).getByText('Skip')).toBeInTheDocument();
    expect(within(row6).getByText('Skip')).toBeInTheDocument();
    expect(row4).not.toHaveAttribute('data-ignored-row', 'true');
    expect(ignoredTab).toHaveTextContent('4');

    // 3. Toggle inline visibility off -> hides ignored rows, keeps active rows
    await user.click(visibilityToggle);
    expect(screen.getByRole('button', { name: /hiding ignored rows/i })).toHaveAttribute(
      'aria-pressed',
      'false',
    );
    expect(screen.queryByText('NOTE: Internal draft')).not.toBeInTheDocument();
    expect(screen.queryByText('FOOTER-1')).not.toBeInTheDocument();
    expect(screen.queryByText('FOOTER-2')).not.toBeInTheDocument();
    expect(screen.getByText('PRD-1')).toBeInTheDocument();
    expect(screen.getByText('PRD-2')).toBeInTheDocument();

    // Toggle inline visibility back on -> ignored rows reappear
    await user.click(screen.getByRole('button', { name: /hiding ignored rows/i }));
    expect(screen.getByText('NOTE: Internal draft')).toBeInTheDocument();
    expect(screen.getByText('FOOTER-1')).toBeInTheDocument();

    // 4. Per-row restore toggle on row 2 reverts its ignored state
    await user.click(screen.getByRole('button', { name: /^restore row 2$/i }));
    const restoredRow2 = screen.getByText('NOTE: Internal draft').closest('tr')!;
    expect(restoredRow2).not.toHaveAttribute('data-ignored-row', 'true');
    expect(screen.getByRole('button', { name: /^ignore row 2$/i })).toBeInTheDocument();
    expect(ignoredTab).toHaveTextContent('3');
  });
});

