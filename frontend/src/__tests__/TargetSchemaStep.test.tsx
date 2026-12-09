import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../App';
import { apiClient } from '../api/client';
import type { TargetSchema } from '../types/domain';

vi.mock('../api/client', () => ({
  apiClient: {
    listSchemas: vi.fn(),
    createSchema: vi.fn(),
    updateSchema: vi.fn(),
    deleteSchema: vi.fn(),
    inferSchema: vi.fn(),
  },
}));

const mockedApi = vi.mocked(apiClient);

describe('Wrangler 4-Step Shell & Target Schema Builder', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    document.documentElement.removeAttribute('data-theme');
    localStorage.clear();
  });

  it('shows empty state on first load and toggles Cartographic light / Dark-Room dark theme', async () => {
    mockedApi.listSchemas.mockResolvedValueOnce([]);
    const user = userEvent.setup();

    render(<App />);

    expect(await screen.findByText(/Create your first Target Schema/i)).toBeInTheDocument();
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');

    const themeBtn = screen.getByRole('button', { name: /switch to dark theme/i });
    await user.click(themeBtn);
    expect(document.documentElement.getAttribute('data-theme')).toBe('dark');

    await user.click(screen.getByRole('button', { name: /switch to light theme/i }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');
  });

  it('creates a named Target Schema with nested dot-path fields', async () => {
    mockedApi.listSchemas.mockResolvedValueOnce([]);
    const saved: TargetSchema = {
      id: 'schema-1',
      name: 'Product Catalog',
      fields: [{ path: 'product.sku', type: 'string', required: true, default: null }],
      created_at: '2026-12-02T00:00:00Z',
      updated_at: '2026-12-02T00:00:00Z',
    };
    mockedApi.createSchema.mockResolvedValueOnce(saved);

    const user = userEvent.setup();
    render(<App />);

    await screen.findByText(/Create your first Target Schema/i);
    await user.click(screen.getByRole('button', { name: /new target schema/i }));

    const nameInput = screen.getByLabelText(/schema name/i);
    await user.clear(nameInput);
    await user.type(nameInput, 'Product Catalog');

    const pathInput = screen.getByPlaceholderText(/e\.g\. product\.sku/i);
    await user.type(pathInput, 'product.sku');

    const reqCheckbox = screen.getByRole('checkbox', { name: /required/i });
    await user.click(reqCheckbox);

    await user.click(screen.getByRole('button', { name: /save target schema/i }));

    await waitFor(() => {
      expect(mockedApi.createSchema).toHaveBeenCalledWith({
        name: 'Product Catalog',
        fields: [{ path: 'product.sku', type: 'string', required: true, default: null }],
      });
    });

    expect(await screen.findByText('Product Catalog')).toBeInTheDocument();
  });

  it('infers Target Schema fields from pasted sample JSON', async () => {
    mockedApi.listSchemas.mockResolvedValueOnce([]);
    mockedApi.inferSchema.mockResolvedValueOnce({
      fields: [
        { path: 'product.sku', type: 'string', required: true, default: null },
        { path: 'product.price', type: 'number', required: true, default: null },
      ],
    });

    const user = userEvent.setup();
    render(<App />);

    await screen.findByText(/Create your first Target Schema/i);
    await user.click(screen.getByRole('button', { name: /paste sample json/i }));

    const jsonBox = screen.getByLabelText(/sample json/i);
    await user.click(jsonBox);
    await user.paste('{"product":{"sku":"PRD-1","price":42.5}}');

    await user.click(screen.getByRole('button', { name: /infer fields/i }));

    await waitFor(() => {
      expect(mockedApi.inferSchema).toHaveBeenCalledWith({
        product: { sku: 'PRD-1', price: 42.5 },
      });
    });

    expect(await screen.findByDisplayValue('product.sku')).toBeInTheDocument();
    expect(screen.getByDisplayValue('product.price')).toBeInTheDocument();
  });

  it('imports and exports Target Schema JSON and preserves editor state across step navigation', async () => {
    const existing: TargetSchema = {
      id: 'schema-existing',
      name: 'Vendor Feed',
      fields: [{ path: 'item.code', type: 'string', required: true, default: null }],
      created_at: '2026-12-02T00:00:00Z',
      updated_at: '2026-12-02T00:00:00Z',
    };
    mockedApi.listSchemas.mockResolvedValueOnce([existing]);

    const createObjectURL = vi.fn(() => 'blob:mock-url');
    const revokeObjectURL = vi.fn();
    URL.createObjectURL = createObjectURL;
    URL.revokeObjectURL = revokeObjectURL;

    const user = userEvent.setup();
    render(<App />);

    expect(await screen.findByDisplayValue('Vendor Feed')).toBeInTheDocument();
    expect(screen.getByDisplayValue('item.code')).toBeInTheDocument();

    // Navigate to Step 2 and back to Step 1: editor must remain populated
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    await user.click(screen.getByRole('button', { name: /1\.\s*target schema/i }));
    expect(screen.getByDisplayValue('Vendor Feed')).toBeInTheDocument();
    expect(screen.getByDisplayValue('item.code')).toBeInTheDocument();

    // Export JSON triggers blob creation
    await user.click(screen.getByRole('button', { name: /export json/i }));
    expect(createObjectURL).toHaveBeenCalledTimes(1);
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:mock-url');

    // Import JSON populates editor fields
    const importPayload = JSON.stringify({
      name: 'Imported Orders',
      fields: [{ path: 'order.total', type: 'number', required: true, default: 0 }],
    });
    const file = new File([importPayload], 'orders.schema.json', { type: 'application/json' });
    const fileInput = screen.getByLabelText(/import target schema json/i);
    await user.upload(fileInput, file);

    expect(await screen.findByDisplayValue('Imported Orders')).toBeInTheDocument();
    expect(screen.getByDisplayValue('order.total')).toBeInTheDocument();
  });

  it('validates .json extension, 20 MB size limit before reading, and unsafe field paths on Target Schema import', async () => {
    const existing: TargetSchema = {
      id: 'schema-existing',
      name: 'Safe Schema',
      fields: [{ path: 'item.code', type: 'string', required: true, default: null }],
      created_at: '2026-12-02T00:00:00Z',
      updated_at: '2026-12-02T00:00:00Z',
    };
    mockedApi.listSchemas.mockResolvedValueOnce([existing]);

    const user = userEvent.setup({ applyAccept: false });
    render(<App />);
    await screen.findByDisplayValue('Safe Schema');

    const fileInput = screen.getByLabelText(/import target schema json/i);
    const readAsTextSpy = vi.spyOn(FileReader.prototype, 'readAsText');

    // 1. Non-.json file is rejected before FileReader reads it
    const badExtFile = new File(['{"name":"bad","fields":[{"path":"a"}]}'], 'schema.txt', {
      type: 'text/plain',
    });
    await user.upload(fileInput, badExtFile);
    expect(await screen.findByRole('alert')).toHaveTextContent(/upload a \.json file/i);
    expect(readAsTextSpy).not.toHaveBeenCalled();

    // 2. Oversized .json file (> 20 MB) is rejected before FileReader reads it
    const oversizedFile = new File(['{}'], 'huge.schema.json', { type: 'application/json' });
    Object.defineProperty(oversizedFile, 'size', { value: 21 * 1024 * 1024 });
    await user.upload(fileInput, oversizedFile);
    expect(await screen.findByRole('alert')).toHaveTextContent(/20 MB/i);
    expect(readAsTextSpy).not.toHaveBeenCalled();

    // 3. Unsafe prototype path segments in imported schema JSON are rejected
    const unsafeFile = new File(
      [JSON.stringify({ name: 'Bad', fields: [{ path: 'order.__proto__.id', type: 'string' }] })],
      'unsafe.schema.json',
      { type: 'application/json' },
    );
    await user.upload(fileInput, unsafeFile);
    expect(await screen.findByRole('alert')).toHaveTextContent(/unsafe field path/i);
    expect(screen.getByDisplayValue('Safe Schema')).toBeInTheDocument();

    readAsTextSpy.mockRestore();
  });
});
