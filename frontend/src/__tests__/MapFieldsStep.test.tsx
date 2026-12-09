import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, waitFor, within } from '@testing-library/react';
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
    listProfiles: vi.fn(),
    getProfile: vi.fn(),
    createProfile: vi.fn(),
    updateProfile: vi.fn(),
    deleteProfile: vi.fn(),
    matchProfiles: vi.fn(),
  },
}));

const mockedApi = vi.mocked(apiClient);

const SCHEMA: TargetSchema = {
  id: 'schema-1',
  name: 'Product Catalog',
  fields: [
    { path: 'product.sku', type: 'string', required: true, default: null },
    { path: 'product.full_title', type: 'string', required: true, default: null },
    { path: 'product.price', type: 'number', required: true, default: null },
    { path: 'product.listed_at', type: 'date', required: false, default: null },
    { path: 'meta.vendor', type: 'string', required: false, default: null },
  ],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const FILE_A: UploadedSourceFile = {
  upload_id: 'upload-a',
  filename: 'vendor_a.xlsx',
  sheets: [
    { name: 'Catalog', row_count: 4 },
    { name: 'Discontinued', row_count: 2 },
  ],
};

const PREVIEW_CATALOG: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Catalog',
  header_row: 1,
  headers: ['SKU', 'Brand', 'Model', 'Price', 'Listed'],
  raw_rows: [
    { row_number: 1, cells: ['SKU', 'Brand', 'Model', 'Price', 'Listed'] },
    { row_number: 2, cells: ['  prd-1 ', 'Acme', 'Widget', 'N/A', '2026-03-15'] },
  ],
  total_rows: 3,
};

const PREVIEW_DISCONTINUED: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Discontinued',
  header_row: 1,
  headers: ['Old Code', 'Title'],
  raw_rows: [
    { row_number: 1, cells: ['Old Code', 'Title'] },
    { row_number: 2, cells: ['OLD-9', 'Legacy'] },
  ],
  total_rows: 1,
};

const EMPTY_PREVIEW_RESPONSE: TransformPreviewResponse = {
  records: [
    {
      product: { sku: null, full_title: null, price: null, listed_at: null },
      meta: { vendor: null },
    },
  ],
  total_rows: 3,
  valid_rows: 0,
  invalid_rows: 3,
  page: 1,
  page_size: 1,
  errors: [],
  field_error_summary: {},
};

describe('Step 3: Map Fields (Inline Transform Pipeline)', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    mockedApi.listSchemas.mockResolvedValue([SCHEMA]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet
      .mockResolvedValueOnce(PREVIEW_CATALOG)
      .mockResolvedValueOnce(PREVIEW_DISCONTINUED);
    mockedApi.previewTransform.mockResolvedValue(EMPTY_PREVIEW_RESPONSE);
    mockedApi.matchProfiles.mockResolvedValue([]);
  });

  async function setupAndNavigateToStep3(user: ReturnType<typeof userEvent.setup>) {
    render(<App />);
    await screen.findByDisplayValue('Product Catalog');

    // Step 2: upload workbook and select both sheets
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'vendor_a.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);
    await screen.findByText('vendor_a.xlsx');

    const discCheckbox = screen.getByRole('checkbox', {
      name: /include discontinued from vendor_a\.xlsx/i,
    });
    await user.click(discCheckbox);

    // Step 3: Map Fields
    await user.click(screen.getByRole('button', { name: /3\.\s*map fields/i }));
  }

  it('switches Source Tables while preserving independent Field Mappings and shows active Source Columns', async () => {
    const user = userEvent.setup();
    await setupAndNavigateToStep3(user);

    // Left rail lists both selected Source Tables and active table's Source Columns
    expect(screen.getByRole('button', { name: /catalog/i })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: /discontinued/i })).toBeInTheDocument();

    const colsRegion = screen.getByRole('region', { name: /source columns/i });
    expect(within(colsRegion).getByText('SKU')).toBeInTheDocument();
    expect(within(colsRegion).getByText('Brand')).toBeInTheDocument();

    // Map product.sku -> SKU on Catalog table
    const skuSelect = screen.getByLabelText(/source column 1 for product\.sku/i);
    await user.selectOptions(skuSelect, 'SKU');
    expect(skuSelect).toHaveValue('SKU');

    // Switch to Discontinued table -> its columns appear and product.sku is unmapped
    await user.click(screen.getByRole('button', { name: /discontinued/i }));
    expect(within(colsRegion).getByText('Old Code')).toBeInTheDocument();
    expect(within(colsRegion).queryByText('Brand')).not.toBeInTheDocument();

    const discSkuSelect = screen.getByLabelText(/source column 1 for product\.sku/i);
    expect(discSkuSelect).toHaveValue('');
    await user.selectOptions(discSkuSelect, 'Old Code');
    expect(discSkuSelect).toHaveValue('Old Code');

    // Switch back to Catalog -> SKU mapping was preserved independently
    await user.click(screen.getByRole('button', { name: /catalog/i }));
    expect(screen.getByLabelText(/source column 1 for product\.sku/i)).toHaveValue('SKU');
  });

  it('configures concat, trim, casing, constant, and date format transforms and renders live Row 1 sample output and error pill', async () => {
    mockedApi.previewTransform.mockImplementation(async (req): Promise<TransformPreviewResponse> => {
      const table = req.tables[0];
      const skuRule = table.mappings.find((m) => m.target_path === 'product.sku');
      const titleRule = table.mappings.find((m) => m.target_path === 'product.full_title');
      const vendorRule = table.mappings.find((m) => m.target_path === 'meta.vendor');
      const priceRule = table.mappings.find((m) => m.target_path === 'product.price');

      const skuVal = skuRule?.source_columns[0] === 'SKU'
        ? skuRule.casing === 'upper'
          ? 'PRD-1'
          : 'prd-1'
        : null;
      const titleVal =
        titleRule && titleRule.source_columns.length === 2
          ? `Acme${titleRule.separator}Widget`
          : null;
      const vendorVal = vendorRule?.use_constant ? vendorRule.constant_value : null;

      return {
        records: [
          {
            product: {
              sku: skuVal,
              full_title: titleVal,
              price: null,
              listed_at: '2026-03-15',
            },
            meta: {
              vendor: vendorVal,
            },
          },
        ],
        total_rows: 3,
        valid_rows: priceRule?.source_columns.length ? 0 : 3,
        invalid_rows: priceRule?.source_columns.length ? 3 : 0,
        page: 1,
        page_size: 1,
        errors: [],
        field_error_summary: priceRule?.source_columns.length
          ? {
              'product.price': {
                count: 3,
                sample_raw_value: 'N/A',
                sample_message: "Could not coerce 'N/A' to number.",
              },
            }
          : {},
      };
    });

    const user = userEvent.setup();
    await setupAndNavigateToStep3(user);

    // 1. 1-to-1 + UPPER casing on product.sku (Trim is checked by default)
    const trimCheckbox = screen.getByLabelText(/trim whitespace for product\.sku/i);
    expect(trimCheckbox).toBeChecked();
    await user.selectOptions(screen.getByLabelText(/source column 1 for product\.sku/i), 'SKU');
    await user.selectOptions(screen.getByLabelText(/casing for product\.sku/i), 'upper');

    await waitFor(() => {
      expect(screen.getByTestId('sample-value-product.sku')).toHaveTextContent('PRD-1');
    });

    // 2. Multi-column concatenation with custom separator on product.full_title
    await user.selectOptions(
      screen.getByLabelText(/source column 1 for product\.full_title/i),
      'Brand',
    );
    await user.click(screen.getByRole('button', { name: /add source column for product\.full_title/i }));
    await user.selectOptions(
      screen.getByLabelText(/source column 2 for product\.full_title/i),
      'Model',
    );
    const sepInput = screen.getByLabelText(/separator for product\.full_title/i);
    await user.clear(sepInput);
    await user.type(sepInput, ' - ');

    await waitFor(() => {
      expect(screen.getByTestId('sample-value-product.full_title')).toHaveTextContent('Acme - Widget');
    });

    // 3. Constant mode on meta.vendor
    await user.click(screen.getByRole('button', { name: /use constant for meta\.vendor/i }));
    const constInput = screen.getByLabelText(/constant value for meta\.vendor/i);
    await user.type(constInput, 'VendorA');

    await waitFor(() => {
      expect(screen.getByTestId('sample-value-meta.vendor')).toHaveTextContent('VendorA');
    });

    // 4. Coercion error pill on product.price
    await user.selectOptions(screen.getByLabelText(/source column 1 for product\.price/i), 'Price');
    const errorPill = await screen.findByTestId('error-pill-product.price');
    expect(errorPill).toHaveTextContent(/ERR:\s*"N\/A"\s*\(3 rows\)/i);

    // 5. Date format input is rendered for date fields
    expect(screen.getByLabelText(/date format for product\.listed_at/i)).toBeInTheDocument();
  });

  it('forwards Step 2 manual ignore_rules to live Row 1 sample preview so ignored rows are skipped', async () => {
    const previewWithIgnoredFirstRow: SheetPreview = {
      upload_id: 'upload-a',
      sheet: 'Catalog',
      header_row: 1,
      headers: ['SKU', 'Brand', 'Model', 'Price', 'Listed'],
      raw_rows: [
        { row_number: 1, cells: ['SKU', 'Brand', 'Model', 'Price', 'Listed'] },
        { row_number: 2, cells: ['NOTE: Skip this row', 'Draft', 'Draft', 'bad', null] },
        { row_number: 3, cells: ['PRD-ACTIVE', 'Acme', 'Widget', '29.99', '2026-03-15'] },
        { row_number: 4, cells: ['FOOTER', 'End', null, null, null] },
      ],
      total_rows: 3,
      total_sheet_rows: 4,
      page: 1,
      page_size: 50,
      merged_regions: [],
    };

    mockedApi.previewSheet.mockReset();
    mockedApi.previewSheet.mockResolvedValueOnce(previewWithIgnoredFirstRow);
    mockedApi.previewTransform.mockResolvedValue({
      ...EMPTY_PREVIEW_RESPONSE,
      records: [
        {
          product: { sku: 'PRD-ACTIVE', full_title: null, price: null, listed_at: null },
          meta: { vendor: null },
        },
      ],
      total_rows: 1,
      valid_rows: 1,
      invalid_rows: 0,
      ignored_count: 2,
    });

    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Product Catalog');

    // Step 2: upload workbook, ignore row 2 via toggle and row 4 via manual range
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    await user.upload(
      fileInput,
      new File(['xlsx-a'], 'vendor_a.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
    );
    await screen.findByText('NOTE: Skip this row');

    await user.click(screen.getByRole('button', { name: /^ignore row 2$/i }));
    await user.type(screen.getByLabelText(/ignore rows/i), '4');

    // Step 3: verify live Row 1 preview request includes manual ignore_rules
    await user.click(screen.getByRole('button', { name: /3\.\s*map fields/i }));

    await waitFor(() => {
      expect(mockedApi.previewTransform).toHaveBeenCalledWith(
        expect.objectContaining({
          page: 1,
          page_size: 1,
          tables: [
            expect.objectContaining({
              upload_id: 'upload-a',
              sheet: 'Catalog',
              ignore_rules: {
                manual_rows: [2],
                manual_ranges: '4',
                column_rules: [],
              },
            }),
          ],
        }),
      );
    });

    expect(await screen.findByTestId('sample-value-product.sku')).toHaveTextContent('PRD-ACTIVE');
  });
});

