import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../App';
import { JsonTreeMapper } from '../components/JsonTreeMapper';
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
    listProfiles: vi.fn().mockResolvedValue([]),
    getProfile: vi.fn(),
    createProfile: vi.fn(),
    updateProfile: vi.fn(),
    deleteProfile: vi.fn(),
    matchProfiles: vi.fn().mockResolvedValue([]),
    exportTransform: vi.fn(),
  },
}));

const mockedApi = vi.mocked(apiClient);

const NESTED_SCHEMA: TargetSchema = {
  id: 'schema-nested',
  name: 'Order Record',
  fields: [
    { path: 'product.sku', type: 'string', required: true, default: null },
    { path: 'product.full_title', type: 'string', required: true, default: null },
    { path: 'product.price', type: 'number', required: true, default: null },
    { path: 'product.listed_at', type: 'date', required: false, default: null },
    { path: 'customer.contact.email', type: 'string', required: false, default: null },
    { path: 'meta.vendor', type: 'string', required: false, default: null },
  ],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const FILE_A: UploadedSourceFile = {
  upload_id: 'upload-a',
  filename: 'orders_q1.xlsx',
  sheets: [
    { name: 'Orders', row_count: 4 },
    { name: 'Returns', row_count: 2 },
  ],
};

const PREVIEW_ORDERS: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Orders',
  header_row: 1,
  headers: ['SKU', 'Brand', 'Model', 'Price', 'Email', 'Listed'],
  raw_rows: [
    { row_number: 1, cells: ['SKU', 'Brand', 'Model', 'Price', 'Email', 'Listed'] },
    { row_number: 2, cells: ['  prd-1 ', 'Acme', 'Widget', 'N/A', 'ops@acme.io', '2026-03-15'] },
  ],
  total_rows: 3,
};

const PREVIEW_RETURNS: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Returns',
  header_row: 1,
  headers: ['Return SKU', 'Customer Email'],
  raw_rows: [
    { row_number: 1, cells: ['Return SKU', 'Customer Email'] },
    { row_number: 2, cells: ['RET-7', 'ret@acme.io'] },
  ],
  total_rows: 1,
};

const EMPTY_PREVIEW_RESPONSE: TransformPreviewResponse = {
  records: [
    {
      product: { sku: null, full_title: null, price: null, listed_at: null },
      customer: { contact: { email: null } },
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

describe('Step 3: Interactive JSON-Tree Mapper & View Toggle', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    mockedApi.listSchemas.mockResolvedValue([NESTED_SCHEMA]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet
      .mockResolvedValueOnce(PREVIEW_ORDERS)
      .mockResolvedValueOnce(PREVIEW_RETURNS);
    mockedApi.previewTransform.mockResolvedValue(EMPTY_PREVIEW_RESPONSE);
  });

  async function setupAndNavigateToStep3(user: ReturnType<typeof userEvent.setup>) {
    render(<App />);
    await screen.findByDisplayValue('Order Record');

    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const f1 = new File(['xlsx-a'], 'orders_q1.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, f1);
    await screen.findByText('orders_q1.xlsx');

    const returnsCheckbox = screen.getByRole('checkbox', {
      name: /include returns from orders_q1\.xlsx/i,
    });
    await user.click(returnsCheckbox);

    await user.click(screen.getByRole('button', { name: /3\.\s*map fields/i }));
  }

  it('defaults to Table Pipeline and toggles to JSON-Tree rendering nested braces, line numbers, and leaf keys', async () => {
    const user = userEvent.setup();
    await setupAndNavigateToStep3(user);

    const tableToggle = screen.getByRole('button', { name: /table pipeline/i });
    const jsonTreeToggle = screen.getByRole('button', { name: /json-tree/i });

    expect(tableToggle).toHaveAttribute('aria-pressed', 'true');
    expect(jsonTreeToggle).toHaveAttribute('aria-pressed', 'false');
    expect(screen.getByTestId('mapping-row-product.sku')).toBeInTheDocument();

    // Switch to JSON-Tree view
    await user.click(jsonTreeToggle);

    expect(tableToggle).toHaveAttribute('aria-pressed', 'false');
    expect(jsonTreeToggle).toHaveAttribute('aria-pressed', 'true');
    expect(screen.queryByTestId('mapping-row-product.sku')).not.toBeInTheDocument();

    const tree = screen.getByTestId('json-tree-mapper');
    expect(tree).toBeInTheDocument();

    // Verify nested branch keys and leaf nodes are rendered in tree structure
    expect(within(tree).getByText('"product"')).toBeInTheDocument();
    expect(within(tree).getByText('"customer"')).toBeInTheDocument();
    expect(within(tree).getByText('"contact"')).toBeInTheDocument();
    expect(within(tree).getByText('"meta"')).toBeInTheDocument();

    expect(within(tree).getByTestId('json-tree-leaf-product.sku')).toBeInTheDocument();
    expect(within(tree).getByTestId('json-tree-leaf-customer.contact.email')).toBeInTheDocument();
    expect(within(tree).getByTestId('json-tree-leaf-meta.vendor')).toBeInTheDocument();

    // Verify sequential line numbers starting at 1
    const lineNumbers = within(tree).getAllByTestId('json-tree-line-number');
    expect(lineNumbers.length).toBeGreaterThanOrEqual(14);
    expect(lineNumbers[0]).toHaveTextContent('1');
    expect(lineNumbers[lineNumbers.length - 1]).toHaveTextContent(String(lineNumbers.length));
  });

  it('edits mappings and transforms in JSON-Tree view, renders live sample values and error pills, and preserves full state parity when toggling back to Table Pipeline', async () => {
    mockedApi.previewTransform.mockImplementation(async (req): Promise<TransformPreviewResponse> => {
      const table = req.tables[0];
      const skuRule = table.mappings.find((m) => m.target_path === 'product.sku');
      const titleRule = table.mappings.find((m) => m.target_path === 'product.full_title');
      const vendorRule = table.mappings.find((m) => m.target_path === 'meta.vendor');
      const priceRule = table.mappings.find((m) => m.target_path === 'product.price');
      const emailRule = table.mappings.find((m) => m.target_path === 'customer.contact.email');

      const skuVal =
        skuRule?.source_columns[0] === 'SKU'
          ? skuRule.casing === 'upper'
            ? 'PRD-1'
            : 'prd-1'
          : null;
      const titleVal =
        titleRule && titleRule.source_columns.length === 2
          ? `Acme${titleRule.separator}Widget`
          : null;
      const vendorVal = vendorRule?.use_constant ? vendorRule.constant_value : null;
      const emailVal = emailRule?.source_columns[0] === 'Email' ? 'ops@acme.io' : emailRule?.default_value ?? null;

      return {
        records: [
          {
            product: {
              sku: skuVal,
              full_title: titleVal,
              price: null,
              listed_at: '2026-03-15',
            },
            customer: {
              contact: {
                email: emailVal,
              },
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

    // Switch to JSON-Tree view
    await user.click(screen.getByRole('button', { name: /json-tree/i }));
    const tree = screen.getByTestId('json-tree-mapper');

    // 1. Map product.sku -> SKU + UPPER casing + uncheck trim
    await user.selectOptions(within(tree).getByLabelText(/source column 1 for product\.sku/i), 'SKU');
    await user.selectOptions(within(tree).getByLabelText(/casing for product\.sku/i), 'upper');
    const skuTrim = within(tree).getByLabelText(/trim whitespace for product\.sku/i);
    expect(skuTrim).toBeChecked();
    await user.click(skuTrim);
    expect(skuTrim).not.toBeChecked();

    await waitFor(() => {
      expect(within(tree).getByTestId('sample-value-product.sku')).toHaveTextContent('"PRD-1"');
    });

    // 2. Multi-column concat + separator on product.full_title
    await user.selectOptions(
      within(tree).getByLabelText(/source column 1 for product\.full_title/i),
      'Brand',
    );
    await user.click(
      within(tree).getByRole('button', { name: /add source column for product\.full_title/i }),
    );
    await user.selectOptions(
      within(tree).getByLabelText(/source column 2 for product\.full_title/i),
      'Model',
    );
    const sepInput = within(tree).getByLabelText(/separator for product\.full_title/i);
    await user.clear(sepInput);
    await user.type(sepInput, ' - ');

    await waitFor(() => {
      expect(within(tree).getByTestId('sample-value-product.full_title')).toHaveTextContent(
        '"Acme - Widget"',
      );
    });

    // 3. Constant mode on meta.vendor
    await user.click(within(tree).getByRole('button', { name: /use constant for meta\.vendor/i }));
    await user.type(within(tree).getByLabelText(/constant value for meta\.vendor/i), 'VendorA');

    await waitFor(() => {
      expect(within(tree).getByTestId('sample-value-meta.vendor')).toHaveTextContent('"VendorA"');
    });

    // 4. Date format on product.listed_at and default fallback on customer.contact.email
    await user.type(within(tree).getByLabelText(/date format for product\.listed_at/i), 'MM/DD/YYYY');
    await user.type(
      within(tree).getByLabelText(/default fallback for customer\.contact\.email/i),
      'fallback@acme.io',
    );

    // 5. Coercion error pill on product.price
    await user.selectOptions(
      within(tree).getByLabelText(/source column 1 for product\.price/i),
      'Price',
    );
    const errorPill = await within(tree).findByTestId('error-pill-product.price');
    expect(errorPill).toHaveTextContent(/ERR:\s*"N\/A"\s*\(3 rows\)/i);

    // 6. Toggle back to Table Pipeline and verify every mapping & transform persisted identically
    await user.click(screen.getByRole('button', { name: /table pipeline/i }));
    expect(screen.queryByTestId('json-tree-mapper')).not.toBeInTheDocument();

    expect(screen.getByLabelText(/source column 1 for product\.sku/i)).toHaveValue('SKU');
    expect(screen.getByLabelText(/casing for product\.sku/i)).toHaveValue('upper');
    expect(screen.getByLabelText(/trim whitespace for product\.sku/i)).not.toBeChecked();

    expect(screen.getByLabelText(/source column 1 for product\.full_title/i)).toHaveValue('Brand');
    expect(screen.getByLabelText(/source column 2 for product\.full_title/i)).toHaveValue('Model');
    expect(screen.getByLabelText(/separator for product\.full_title/i)).toHaveValue(' - ');

    expect(screen.getByRole('button', { name: /use constant for meta\.vendor/i })).toHaveAttribute(
      'aria-pressed',
      'true',
    );
    expect(screen.getByLabelText(/constant value for meta\.vendor/i)).toHaveValue('VendorA');
    expect(screen.getByLabelText(/date format for product\.listed_at/i)).toHaveValue('MM/DD/YYYY');
    expect(screen.getByLabelText(/default fallback for customer\.contact\.email/i)).toHaveValue(
      'fallback@acme.io',
    );
    expect(screen.getByLabelText(/source column 1 for product\.price/i)).toHaveValue('Price');
  });

  it('preserves independent Field Mappings across multiple Source Tables when switching between JSON-Tree and Table Pipeline', async () => {
    const user = userEvent.setup();
    await setupAndNavigateToStep3(user);

    // Map product.sku on Orders table in Table Pipeline
    await user.selectOptions(screen.getByLabelText(/source column 1 for product\.sku/i), 'SKU');

    // Switch to JSON-Tree, then switch to Returns table and map its columns
    await user.click(screen.getByRole('button', { name: /json-tree/i }));
    expect(screen.getByLabelText(/source column 1 for product\.sku/i)).toHaveValue('SKU');

    await user.click(screen.getByRole('button', { name: /returns/i }));
    expect(screen.getByLabelText(/source column 1 for product\.sku/i)).toHaveValue('');
    await user.selectOptions(
      screen.getByLabelText(/source column 1 for product\.sku/i),
      'Return SKU',
    );
    await user.selectOptions(
      screen.getByLabelText(/source column 1 for customer\.contact\.email/i),
      'Customer Email',
    );

    // Switch back to Table Pipeline and verify Returns mappings, then switch to Orders and verify Orders mappings
    await user.click(screen.getByRole('button', { name: /table pipeline/i }));
    expect(screen.getByLabelText(/source column 1 for product\.sku/i)).toHaveValue('Return SKU');
    expect(screen.getByLabelText(/source column 1 for customer\.contact\.email/i)).toHaveValue(
      'Customer Email',
    );

    await user.click(screen.getByRole('button', { name: /^orders/i }));
    expect(screen.getByLabelText(/source column 1 for product\.sku/i)).toHaveValue('SKU');
    expect(screen.getByLabelText(/source column 1 for customer\.contact\.email/i)).toHaveValue('');
  });

  it('displays a (missing) option and warning badge when a mapped source column is absent from sourceHeaders', () => {
    render(
      <JsonTreeMapper
        fields={[{ path: 'product.sku', type: 'string', required: true, default: null }]}
        sourceHeaders={['SKU', 'Brand']}
        getRuleForField={() => ({
          target_path: 'product.sku',
          source_columns: ['Legacy_SKU'],
          separator: ' ',
          constant_value: null,
          use_constant: false,
          trim: true,
          casing: 'none',
          date_format: null,
          default_value: null,
        })}
        onUpdateRule={vi.fn()}
        sampleRecord={{ product: { sku: null } }}
        fieldErrorSummary={{}}
        loadingPreview={false}
        hasPreview={true}
      />,
    );

    const select = screen.getByLabelText(/source column 1 for product\.sku/i) as HTMLSelectElement;
    expect(select.value).toBe('Legacy_SKU');
    expect(within(select).getByRole('option', { name: 'Legacy_SKU (missing)' })).toBeInTheDocument();
    expect(screen.getByTestId('json-tree-missing-col-product.sku')).toHaveTextContent('missing');
  });

  it('guards fieldErrorSummary lookups in JsonTreeMapper and FieldMappingTable against prototype-chain and unsafe own keys', async () => {
    const { FieldMappingTable } = await import('../components/FieldMappingTable');
    const { createDefaultRule } = await import('../utils/mappingHelpers');

    const fields = [
      { path: 'toString', type: 'string' as const, required: false, default: null },
      { path: 'valueOf', type: 'string' as const, required: false, default: null },
      { path: 'constructor', type: 'string' as const, required: false, default: null },
      { path: '__proto__', type: 'string' as const, required: false, default: null },
      { path: 'prototype', type: 'string' as const, required: false, default: null },
    ];

    // 1. Empty fieldErrorSummary must NOT match Object.prototype.toString / valueOf / constructor
    const { unmount } = render(
      <JsonTreeMapper
        fields={fields}
        sourceHeaders={['ColA']}
        getRuleForField={(f) => createDefaultRule(f.path)}
        onUpdateRule={vi.fn()}
        sampleRecord={{}}
        fieldErrorSummary={{}}
        loadingPreview={false}
        hasPreview={true}
      />,
    );
    expect(screen.queryByTestId(/error-pill-/)).not.toBeInTheDocument();
    unmount();

    // 2. Crafted JSON with own __proto__/constructor/prototype keys is blocked while legitimate own 'toString' error renders
    const craftedSummary = JSON.parse(
      '{"__proto__":{"count":1,"sample_raw_value":"bad","sample_message":"err"},"constructor":{"count":1,"sample_raw_value":"bad","sample_message":"err"},"prototype":{"count":1,"sample_raw_value":"bad","sample_message":"err"},"toString":{"count":2,"sample_raw_value":"oops","sample_message":"Bad value"}}',
    );

    render(
      <FieldMappingTable
        fields={fields}
        sourceHeaders={['ColA']}
        getRuleForField={(f) => createDefaultRule(f.path)}
        onUpdateRule={vi.fn()}
        sampleRecord={{}}
        fieldErrorSummary={craftedSummary}
        loadingPreview={false}
        hasPreview={true}
      />,
    );

    expect(screen.queryByTestId('error-pill-__proto__')).not.toBeInTheDocument();
    expect(screen.queryByTestId('error-pill-constructor')).not.toBeInTheDocument();
    expect(screen.queryByTestId('error-pill-prototype')).not.toBeInTheDocument();
    expect(screen.queryByTestId('error-pill-valueOf')).not.toBeInTheDocument();
    expect(screen.getByTestId('error-pill-toString')).toHaveTextContent(/ERR:\s*"oops"\s*\(2 rows\)/i);
  });
});
