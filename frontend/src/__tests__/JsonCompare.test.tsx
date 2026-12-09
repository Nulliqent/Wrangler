import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../App';
import { apiClient } from '../api/client';
import { MAX_VISIBLE_FIELD_DIFFS } from '../components/JsonDiffRecordRow';
import {
  compareArraysByKey,
  compareSortValues,
  discoverCompareKeys,
  discoverWrapperArrayPaths,
  formatDiffValue,
  formatJsonText,
  MAX_DISCOVERED_PATHS,
  MAX_JSON_FILE_BYTES,
  parseJsonInput,
} from '../utils/jsonCompare';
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
    listProfiles: vi.fn(),
    matchProfiles: vi.fn(),
  },
}));

const mockedApi = vi.mocked(apiClient);

const SAMPLE_SCHEMA: TargetSchema = {
  id: 'schema-1',
  name: 'Orders Schema',
  fields: [{ path: 'order.id', type: 'string', required: true, default: null }],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const FILE_A: UploadedSourceFile = {
  upload_id: 'upload-a',
  filename: 'orders.xlsx',
  sheets: [{ name: 'Orders', row_count: 2 }],
};

const PREVIEW_ORDERS: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Orders',
  header_row: 1,
  headers: ['OrderID'],
  raw_rows: [
    { row_number: 1, cells: ['OrderID'] },
    { row_number: 2, cells: ['ORD-1'] },
  ],
  total_rows: 1,
};

describe('JSON Compare & Top-Shell Tool Switcher (#19)', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    sessionStorage.clear();
    document.documentElement.removeAttribute('data-theme');
    mockedApi.listSchemas.mockResolvedValue([SAMPLE_SCHEMA]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet.mockResolvedValue(PREVIEW_ORDERS);
    mockedApi.matchProfiles.mockResolvedValue([]);
  });

  it('switches tools via the top-shell Tool Switcher, toggles workflow nav visibility, preserves in-memory session state, and never writes JSON Compare inputs to Web Storage', async () => {
    const user = userEvent.setup();
    render(<App />);

    await screen.findByDisplayValue('Orders Schema');

    // Tool switcher defaults to Excel → JSON with 4-step nav & Next Step visible
    const switcher = screen.getByRole('group', { name: /tool switcher/i });
    const excelBtn = within(switcher).getByRole('button', { name: /excel → json/i });
    const compareBtn = within(switcher).getByRole('button', { name: /json compare/i });

    expect(excelBtn).toHaveAttribute('aria-pressed', 'true');
    expect(compareBtn).toHaveAttribute('aria-pressed', 'false');
    expect(screen.getByRole('navigation', { name: /workflow steps/i })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: /next step/i })).toBeInTheDocument();

    // Advance to Step 2 and upload an Excel Source File so Excel workspace holds session state
    await user.click(screen.getByRole('button', { name: /next step/i }));
    const xlsxInput = screen.getByLabelText(/upload \.xlsx source files/i);
    await user.upload(
      xlsxInput,
      new File(['xlsx'], 'orders.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
    );
    await screen.findByText('orders.xlsx');

    // Switch to JSON Compare -> 4-step nav and Next Step hide, brand & theme toggle remain
    await user.click(compareBtn);
    expect(compareBtn).toHaveAttribute('aria-pressed', 'true');
    expect(excelBtn).toHaveAttribute('aria-pressed', 'false');
    expect(screen.queryByRole('navigation', { name: /workflow steps/i })).not.toBeInTheDocument();
    expect(screen.queryByRole('button', { name: /next step/i })).not.toBeInTheDocument();
    expect(screen.getByText('Wrangler')).toBeInTheDocument();
    expect(screen.getByRole('button', { name: /switch to dark theme/i })).toBeInTheDocument();

    // Enter JSON into Baseline JSON and Comparison JSON
    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    await user.click(baselineBox);
    await user.paste('{"secret":"baseline-in-memory"}');
    await user.click(comparisonBox);
    await user.paste('{"secret":"comparison-in-memory"}');

    // Ephemeral invariant: JSON Compare inputs must never touch localStorage or sessionStorage
    expect(localStorage.length).toBe(1);
    expect(localStorage.getItem('wrangler-theme')).toBe('light');
    expect(sessionStorage.length).toBe(0);

    // Switch back to Excel → JSON -> Step 2 and uploaded orders.xlsx remain preserved
    await user.click(excelBtn);
    expect(screen.getByRole('navigation', { name: /workflow steps/i })).toBeInTheDocument();
    expect(screen.getByText('orders.xlsx')).toBeInTheDocument();
    expect(screen.getByRole('checkbox', { name: /include orders from orders\.xlsx/i })).toBeChecked();

    // Switch back to JSON Compare -> Baseline & Comparison JSON remain preserved
    await user.click(compareBtn);
    expect(screen.getByLabelText(/baseline json/i)).toHaveValue('{"secret":"baseline-in-memory"}');
    expect(screen.getByLabelText(/comparison json/i)).toHaveValue('{"secret":"comparison-in-memory"}');
  });

  it('shows inline syntax error banners on invalid JSON and supports Format, Minify, Sort Keys, and Swap A ↔ B', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    const baselinePane = screen.getByTestId('baseline-editor-pane');
    const comparisonPane = screen.getByTestId('comparison-editor-pane');

    // Invalid JSON shows inline syntax error banner inside the offending pane only
    await user.click(baselineBox);
    await user.paste('{"b": 1,');

    const alert = within(baselinePane).getByRole('alert');
    expect(alert).toHaveTextContent(/syntax error|invalid json/i);
    expect(within(comparisonPane).queryByRole('alert')).not.toBeInTheDocument();

    // Format/Minify/Sort Keys are disabled while invalid
    expect(within(baselinePane).getByRole('button', { name: /format/i })).toBeDisabled();
    expect(within(baselinePane).getByRole('button', { name: /minify/i })).toBeDisabled();
    expect(within(baselinePane).getByRole('button', { name: /sort keys/i })).toBeDisabled();

    // Fixing syntax clears the error banner
    await user.clear(baselineBox);
    await user.click(baselineBox);
    await user.paste('{"z":1,"a":{"d":4,"c":3}}');
    expect(within(baselinePane).queryByRole('alert')).not.toBeInTheDocument();

    // Format pretty-prints with 2-space indentation
    await user.click(within(baselinePane).getByRole('button', { name: /format/i }));
    expect(baselineBox).toHaveValue('{\n  "z": 1,\n  "a": {\n    "d": 4,\n    "c": 3\n  }\n}');

    // Sort Keys sorts object keys recursively alphabetically
    await user.click(within(baselinePane).getByRole('button', { name: /sort keys/i }));
    expect(baselineBox).toHaveValue('{\n  "a": {\n    "c": 3,\n    "d": 4\n  },\n  "z": 1\n}');

    // Minify compacts into single-line JSON
    await user.click(within(baselinePane).getByRole('button', { name: /minify/i }));
    expect(baselineBox).toHaveValue('{"a":{"c":3,"d":4},"z":1}');

    // Populate Comparison JSON and Swap A ↔ B
    await user.click(comparisonBox);
    await user.paste('{"onlyInB":true}');
    await user.click(screen.getByRole('button', { name: /swap a ↔ b/i }));

    expect(baselineBox).toHaveValue('{"onlyInB":true}');
    expect(comparisonBox).toHaveValue('{"a":{"c":3,"d":4},"z":1}');
  });

  it('loads .json files via upload and drag-and-drop (FileReader) and rejects files over 20 MB without overwriting valid data', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    const baselinePane = screen.getByTestId('baseline-editor-pane');
    const comparisonPane = screen.getByTestId('comparison-editor-pane');

    // Upload a .json file into Baseline JSON via file input
    const baselineFileInput = within(baselinePane).getByLabelText(/upload baseline \.json file/i);
    const baselineFile = new File(['[{"id":"A1"}]'], 'baseline-orders.json', {
      type: 'application/json',
    });
    await user.upload(baselineFileInput, baselineFile);

    await waitFor(() => {
      expect(baselineBox).toHaveValue('[{"id":"A1"}]');
    });
    expect(within(baselinePane).getByText('baseline-orders.json')).toBeInTheDocument();

    // Drag and drop a .json file onto Comparison JSON pane
    const comparisonFile = new File(['[{"id":"B1"}]'], 'comparison-orders.json', {
      type: 'application/json',
    });
    fireEvent.dragOver(comparisonPane);
    fireEvent.drop(comparisonPane, {
      dataTransfer: { files: [comparisonFile] },
    });

    await waitFor(() => {
      expect(comparisonBox).toHaveValue('[{"id":"B1"}]');
    });
    expect(within(comparisonPane).getByText('comparison-orders.json')).toBeInTheDocument();

    // Reject oversized file (> 20 MB) cleanly without overwriting existing valid text
    const oversizedFile = new File(['{}'], 'too-big.json', { type: 'application/json' });
    Object.defineProperty(oversizedFile, 'size', { value: 21 * 1024 * 1024 });
    await user.upload(baselineFileInput, oversizedFile);

    const alert = await within(baselinePane).findByRole('alert');
    expect(alert).toHaveTextContent(/20 MB/i);
    expect(baselineBox).toHaveValue('[{"id":"A1"}]');
  });

  it('displays "Data is identical" when key-order-insensitive, detects key-order diffs when toggled off, and enforces strict types & nested array order', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    const ignoreKeyOrderCheckbox = screen.getByRole('checkbox', { name: /ignore key order/i });

    expect(ignoreKeyOrderCheckbox).toBeChecked();

    // 1. Key-order-only difference is identical by default
    await user.click(baselineBox);
    await user.paste('{"b":2,"a":{"y":10,"x":20}}');
    await user.click(comparisonBox);
    await user.paste('{"a":{"x":20,"y":10},"b":2}');

    const summary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(summary).getByText('Data is identical')).toBeInTheDocument();
    expect(within(summary).getByText(/1\s+same/i)).toBeInTheDocument();

    // 2. Turning off Ignore key order surfaces key-order diffs
    await user.click(ignoreKeyOrderCheckbox);
    expect(ignoreKeyOrderCheckbox).not.toBeChecked();
    expect(within(summary).queryByText('Data is identical')).not.toBeInTheDocument();
    expect(within(summary).getByText(/1\s+changed/i)).toBeInTheDocument();

    // Turn Ignore key order back on -> returns to Data is identical
    await user.click(ignoreKeyOrderCheckbox);
    expect(within(summary).getByText('Data is identical')).toBeInTheDocument();

    // 3. Strict JSON types ("100" vs 100), null vs missing, and order-sensitive nested arrays
    await user.clear(baselineBox);
    await user.click(baselineBox);
    await user.paste('{"amount":"100","note":null,"tags":["a","b"]}');

    await user.clear(comparisonBox);
    await user.click(comparisonBox);
    await user.paste('{"amount":100,"tags":["b","a"]}');

    const strictSummary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(strictSummary).queryByText('Data is identical')).not.toBeInTheDocument();
    expect(within(strictSummary).getByText(/1\s+changed/i)).toBeInTheDocument();

    const results = screen.getByRole('region', { name: /diff results/i });
    expect(within(results).getByText('amount')).toBeInTheDocument();
    expect(within(results).getByText('"100"')).toBeInTheDocument();
    expect(within(results).getByText('100')).toBeInTheDocument();
    expect(within(results).getByText('note')).toBeInTheDocument();
    expect(within(results).getByText('tags[0]')).toBeInTheDocument();
    expect(within(results).getByText('tags[1]')).toBeInTheDocument();
  });

  it('computes Same/Changed/Added/Removed counters and filters records with All | Changes Only | Identical', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);

    await user.click(baselineBox);
    await user.paste(
      JSON.stringify([
        { id: 'REC-1', status: 'ok' },
        { id: 'REC-2', status: 'pending' },
      ]),
    );
    await user.click(comparisonBox);
    await user.paste(
      JSON.stringify([
        { id: 'REC-1', status: 'ok' },
        { id: 'REC-2', status: 'shipped' },
        { id: 'REC-3', status: 'new' },
      ]),
    );

    const summary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(summary).getByText(/1\s+same/i)).toBeInTheDocument();
    expect(within(summary).getByText(/1\s+changed/i)).toBeInTheDocument();
    expect(within(summary).getByText(/1\s+added/i)).toBeInTheDocument();
    expect(within(summary).getByText(/0\s+removed/i)).toBeInTheDocument();

    const filterGroup = within(summary).getByRole('group', { name: /filter diff records/i });
    const allBtn = within(filterGroup).getByRole('button', { name: /^all/i });
    const changesBtn = within(filterGroup).getByRole('button', { name: /changes only/i });
    const identicalBtn = within(filterGroup).getByRole('button', { name: /^identical/i });

    expect(allBtn).toHaveAttribute('aria-pressed', 'true');

    const results = screen.getByRole('region', { name: /diff results/i });
    expect(within(results).getByText('[0]')).toBeInTheDocument();
    expect(within(results).getByText('[1]')).toBeInTheDocument();
    expect(within(results).getByText('[2]')).toBeInTheDocument();

    // Filter: Changes Only -> hides identical record [0]
    await user.click(changesBtn);
    expect(changesBtn).toHaveAttribute('aria-pressed', 'true');
    expect(within(results).queryByText('[0]')).not.toBeInTheDocument();
    expect(within(results).getByText('[1]')).toBeInTheDocument();
    expect(within(results).getByText('[2]')).toBeInTheDocument();

    // Filter: Identical -> shows only identical record [0]
    await user.click(identicalBtn);
    expect(identicalBtn).toHaveAttribute('aria-pressed', 'true');
    expect(within(results).getByText('[0]')).toBeInTheDocument();
    expect(within(results).queryByText('[1]')).not.toBeInTheDocument();
    expect(within(results).queryByText('[2]')).not.toBeInTheDocument();

    // Filter: All -> shows all 3 records again
    await user.click(allBtn);
    expect(within(results).getByText('[0]')).toBeInTheDocument();
    expect(within(results).getByText('[1]')).toBeInTheDocument();
    expect(within(results).getByText('[2]')).toBeInTheDocument();
  });

  it('safely isolates prototype-pollution keys (__proto__, constructor, prototype), renders XSS payloads as text, and enforces the 64-level recursion depth guard', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    const baselinePane = screen.getByTestId('baseline-editor-pane');

    // 1. Prototype pollution + Object.prototype method-shadowing keys + XSS-like string
    const protoPayload =
      '{"__proto__":{"polluted":"yes"},"constructor":{"prototype":{"hacked":true}},"prototype":{"p":1},"hasOwnProperty":"shadow","xss":"<img src=x onerror=alert(1)>"}';
    await user.click(baselineBox);
    await user.paste(protoPayload);
    await user.click(comparisonBox);
    await user.paste('{"xss":"<img src=x onerror=alert(1)>"}');

    // Object.prototype must remain completely unpolluted
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    expect(({} as Record<string, unknown>).hacked).toBeUndefined();

    // Differences for __proto__, constructor, prototype, hasOwnProperty are surfaced as removed (not masked by Object.prototype)
    const results = screen.getByRole('region', { name: /diff results/i });
    expect(within(results).getByText('__proto__')).toBeInTheDocument();
    expect(within(results).getByText('constructor')).toBeInTheDocument();
    expect(within(results).getByText('prototype')).toBeInTheDocument();
    expect(within(results).getByText('hasOwnProperty')).toBeInTheDocument();

    // Sort Keys on Baseline with __proto__ must also keep Object.prototype clean and retain __proto__ safely
    await user.click(within(baselinePane).getByRole('button', { name: /sort keys/i }));
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    expect(baselineBox).toHaveValue(
      '{\n  "__proto__": {\n    "polluted": "yes"\n  },\n  "constructor": {\n    "prototype": {\n      "hacked": true\n    }\n  },\n  "hasOwnProperty": "shadow",\n  "prototype": {\n    "p": 1\n  },\n  "xss": "<img src=x onerror=alert(1)>"\n}',
    );

    // 2. Deeply nested payloads (> 64 levels) stop safely with a clear depth alert and never crash
    const buildNested = (depth: number, leaf: unknown): unknown => {
      let current: unknown = leaf;
      for (let i = 0; i < depth; i += 1) {
        current = { n: current };
      }
      return current;
    };
    const deepA = JSON.stringify(buildNested(70, 'a'));
    const deepB = JSON.stringify(buildNested(70, 'b'));

    await user.clear(baselineBox);
    await user.click(baselineBox);
    await user.paste(deepA);

    await user.clear(comparisonBox);
    await user.click(comparisonBox);
    await user.paste(deepB);

    const summary = screen.getByRole('region', { name: /comparison summary/i });
    const depthAlert = within(summary).getByRole('alert');
    expect(depthAlert).toHaveTextContent(/64 levels/i);
    expect(within(summary).queryByText('Data is identical')).not.toBeInTheDocument();

    // Clicking Sort Keys on > 64-level JSON displays an inline depth error without crashing or losing input
    await user.click(within(baselinePane).getByRole('button', { name: /sort keys/i }));
    const editorDepthAlert = within(baselinePane).getByRole('alert');
    expect(editorDepthAlert).toHaveTextContent(/64 levels/i);
    expect(baselineBox).toHaveValue(deepA);
  });
});

describe('JSON Compare: Compare Key sorting, matching & wrapper array paths (#20)', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    sessionStorage.clear();
    document.documentElement.removeAttribute('data-theme');
    mockedApi.listSchemas.mockResolvedValue([SAMPLE_SCHEMA]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet.mockResolvedValue(PREVIEW_ORDERS);
    mockedApi.matchProfiles.mockResolvedValue([]);
  });

  it('auto-discovers Compare Keys safely, aligns shuffled identical lists into "Data is identical", sorts naturally/numerically ASC & DESC with null/missing at bottom, and toggles Match records by key', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);

    const baselinePayload = JSON.stringify([
      { order: { id: 'ORD-10' }, amount: 100, active: true },
      { order: { id: 'ORD-2' }, amount: 20, active: false },
      { order: { id: 'ORD-1' }, amount: 5, active: true },
      { order: { id: null }, amount: null, active: false },
    ]);
    const comparisonPayload = JSON.stringify([
      { active: false, amount: 20, order: { id: 'ORD-2' } },
      { active: false, amount: null, order: { id: null } },
      { active: true, amount: 5, order: { id: 'ORD-1' } },
      { active: true, amount: 100, order: { id: 'ORD-10' } },
    ]);

    await user.click(baselineBox);
    await user.paste(baselinePayload);
    await user.click(comparisonBox);
    await user.paste(comparisonPayload);

    // Unsorted shuffled lists show positional differences initially
    const summary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(summary).queryByText('Data is identical')).not.toBeInTheDocument();

    // Compare Key dropdown auto-discovers leaf dot-paths (including nested order.id, amount, active)
    const compareKeySelect = screen.getByLabelText(/compare key/i);
    const optionValues = within(compareKeySelect)
      .getAllByRole('option')
      .map((opt) => (opt as HTMLOptionElement).value);
    expect(optionValues).toContain('order.id');
    expect(optionValues).toContain('amount');
    expect(optionValues).toContain('active');

    // Match records by key is enabled by default
    const matchByKeyCheckbox = screen.getByRole('checkbox', { name: /match records by key/i });
    expect(matchByKeyCheckbox).toBeChecked();

    // Selecting Compare Key "order.id" sorts both arrays naturally (ORD-1 < ORD-2 < ORD-10, null at bottom) and aligns -> Data is identical
    await user.selectOptions(compareKeySelect, 'order.id');
    expect(within(summary).getByText('Data is identical')).toBeInTheDocument();

    const results = screen.getByRole('region', { name: /diff results/i });
    const getDisplayedKeys = () =>
      Array.from(results.querySelectorAll('[data-testid="diff-record-key"]')).map(
        (el) => el.textContent,
      );

    expect(getDisplayedKeys()).toEqual(['ORD-1', 'ORD-2', 'ORD-10', '(missing key) #1']);

    // Switching sort direction to DESC reverses ORD-10 -> ORD-2 -> ORD-1 while keeping null/missing at the bottom
    await user.click(screen.getByRole('button', { name: /^desc$/i }));
    expect(getDisplayedKeys()).toEqual(['ORD-10', 'ORD-2', 'ORD-1', '(missing key) #1']);

    // Sorting numerically by "amount" DESC orders 100 -> 20 -> 5 with null still at the bottom
    await user.selectOptions(compareKeySelect, 'amount');
    expect(getDisplayedKeys()).toEqual(['100', '20', '5', '(missing key) #1']);

    // Switching back to ASC orders 5 -> 20 -> 100 with null still at the bottom
    await user.click(screen.getByRole('button', { name: /^asc$/i }));
    expect(getDisplayedKeys()).toEqual(['5', '20', '100', '(missing key) #1']);

    // Sorting by boolean "active" ASC orders false < true; DESC orders true > false
    await user.selectOptions(compareKeySelect, 'active');
    expect(getDisplayedKeys()).toEqual(['false #1', 'false #2', 'true #1', 'true #2']);
    await user.click(screen.getByRole('button', { name: /^desc$/i }));
    expect(getDisplayedKeys()).toEqual(['true #1', 'true #2', 'false #1', 'false #2']);

    // Toggling "Match records by key" OFF falls back to positional index matching ([0], [1], ...)
    await user.selectOptions(compareKeySelect, 'order.id');
    await user.click(matchByKeyCheckbox);
    expect(matchByKeyCheckbox).not.toBeChecked();
    expect(getDisplayedKeys()).toEqual(['[0]', '[1]', '[2]', '[3]']);

    // With an inserted record in Comparison, Match by key aligns without cascading false diffs, while Match by index cascades
    await user.clear(baselineBox);
    await user.click(baselineBox);
    await user.paste(JSON.stringify([{ id: 'A', v: 1 }, { id: 'C', v: 3 }]));
    await user.clear(comparisonBox);
    await user.click(comparisonBox);
    await user.paste(JSON.stringify([{ id: 'A', v: 1 }, { id: 'B', v: 2 }, { id: 'C', v: 3 }]));

    await user.click(screen.getByRole('button', { name: /^asc$/i }));
    await user.selectOptions(compareKeySelect, 'id');
    const updatedSummary = screen.getByRole('region', { name: /comparison summary/i });
    // Match by key is currently OFF -> positional [0] identical, [1] changed (C->B), [2] added (C)
    expect(within(updatedSummary).getByText(/1\s+same/i)).toBeInTheDocument();
    expect(within(updatedSummary).getByText(/1\s+changed/i)).toBeInTheDocument();
    expect(within(updatedSummary).getByText(/1\s+added/i)).toBeInTheDocument();

    // Turn Match records by key back ON -> A same, B added, C same (0 changed!)
    await user.click(matchByKeyCheckbox);
    expect(within(updatedSummary).getByText(/2\s+same/i)).toBeInTheDocument();
    expect(within(updatedSummary).getByText(/0\s+changed/i)).toBeInTheDocument();
    expect(within(updatedSummary).getByText(/1\s+added/i)).toBeInTheDocument();
  });

  it('never drops duplicate or missing Compare Keys, shows warning badges/counts, pairs duplicates by occurrence order, and groups missing keys at the bottom', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);

    await user.click(baselineBox);
    await user.paste(
      JSON.stringify([
        { id: 'ORD-1041', qty: 1 },
        { note: 'no-id' },
        { id: 'ORD-1041', qty: 2 },
        { id: null, note: 'null-id' },
        { id: 'ORD-1040', qty: 10 },
      ]),
    );
    await user.click(comparisonBox);
    await user.paste(
      JSON.stringify([
        { id: 'ORD-1040', qty: 10 },
        { id: 'ORD-1041', qty: 1 },
        { id: 'ORD-1041', qty: 99 },
        { id: 'ORD-1041', qty: 3 },
        { note: 'no-id' },
      ]),
    );

    const compareKeySelect = screen.getByLabelText(/compare key/i);
    await user.selectOptions(compareKeySelect, 'id');

    const summary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(summary).getByText(/1\s+duplicate key/i)).toBeInTheDocument();
    expect(within(summary).getByText(/2\s+missing keys/i)).toBeInTheDocument();
    expect(within(summary).getByText(/3\s+same/i)).toBeInTheDocument();
    expect(within(summary).getByText(/1\s+changed/i)).toBeInTheDocument();
    expect(within(summary).getByText(/1\s+added/i)).toBeInTheDocument();
    expect(within(summary).getByText(/1\s+removed/i)).toBeInTheDocument();

    const results = screen.getByRole('region', { name: /diff results/i });
    const displayedKeys = Array.from(
      results.querySelectorAll('[data-testid="diff-record-key"]'),
    ).map((el) => el.textContent);

    expect(displayedKeys).toEqual([
      'ORD-1040',
      'ORD-1041 #1',
      'ORD-1041 #2',
      'ORD-1041 #3',
      '(missing key) #1',
      '(missing key) #2',
    ]);

    expect(within(results).getAllByText('DUPLICATE KEY')).toHaveLength(3);
    expect(within(results).getAllByText('MISSING KEY')).toHaveLength(2);
  });

  it('rewrites both Baseline JSON and Comparison JSON editors via Apply Sort to Editors in sorted and optionally key-ordered form', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    const applySortBtn = screen.getByRole('button', { name: /apply sort to editors/i });

    expect(applySortBtn).toBeDisabled();

    await user.click(baselineBox);
    await user.paste('[{"z":1,"id":"ORD-10"},{"z":2,"id":"ORD-2"}]');
    await user.click(comparisonBox);
    await user.paste('[{"id":"ORD-2","z":2},{"id":"ORD-10","z":1}]');

    expect(applySortBtn).toBeEnabled();

    await user.selectOptions(screen.getByLabelText(/compare key/i), 'id');
    await user.click(applySortBtn);

    // Ignore key order is ON by default -> both arrays sorted by id ASC AND object keys sorted alphabetically
    expect(baselineBox).toHaveValue(
      JSON.stringify(
        [
          { id: 'ORD-2', z: 2 },
          { id: 'ORD-10', z: 1 },
        ],
        null,
        2,
      ),
    );
    expect(comparisonBox).toHaveValue(
      JSON.stringify(
        [
          { id: 'ORD-2', z: 2 },
          { id: 'ORD-10', z: 1 },
        ],
        null,
        2,
      ),
    );

    // With Ignore key order OFF, Apply Sort to Editors sorts array items DESC while preserving original object key order
    await user.click(screen.getByRole('checkbox', { name: /ignore key order/i }));
    await user.clear(baselineBox);
    await user.click(baselineBox);
    await user.paste('[{"z":2,"id":"ORD-2"},{"z":1,"id":"ORD-10"}]');

    await user.selectOptions(screen.getByLabelText(/compare key/i), 'id');
    await user.click(screen.getByRole('button', { name: /^desc$/i }));
    await user.click(applySortBtn);

    expect(baselineBox).toHaveValue(
      JSON.stringify(
        [
          { z: 1, id: 'ORD-10' },
          { z: 2, id: 'ORD-2' },
        ],
        null,
        2,
      ),
    );
    expect(comparisonBox).toHaveValue(
      JSON.stringify(
        [
          { id: 'ORD-10', z: 1 },
          { id: 'ORD-2', z: 2 },
        ],
        null,
        2,
      ),
    );
  });

  it('surfaces nested array path selector for wrapper objects, guards Compare Key & Array Path discovery against __proto__/constructor/prototype, and preserves wrapper fields on Apply Sort to Editors', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);

    const wrapperBaseline =
      '{"meta":{"env":"prod"},"__proto__":{"evil":[1]},"constructor":{"bad":[2]},"prototype":{"trap":[3]},"customers":[{"cid":"C-2"}],"data":{"orders":[{"z":1,"order":{"id":"ORD-10"},"__proto__":{"polluted":true},"constructor":{"hack":1},"prototype":{"p":1}},{"z":2,"order":{"id":"ORD-2"}}]}}';
    const wrapperComparison =
      '{"meta":{"env":"staging"},"__proto__":{"evil":[1]},"constructor":{"bad":[2]},"prototype":{"trap":[3]},"customers":[{"cid":"C-2"}],"data":{"orders":[{"order":{"id":"ORD-2"},"z":2},{"order":{"id":"ORD-10"},"z":1,"__proto__":{"polluted":true},"constructor":{"hack":1},"prototype":{"p":1}}]}}';

    await user.click(baselineBox);
    await user.paste(wrapperBaseline);
    await user.click(comparisonBox);
    await user.paste(wrapperComparison);

    // Array Path selector surfaces nested array paths without __proto__/constructor/prototype
    const arrayPathSelect = screen.getByLabelText(/array path/i);
    const arrayPathOptions = within(arrayPathSelect)
      .getAllByRole('option')
      .map((opt) => (opt as HTMLOptionElement).value);
    expect(arrayPathOptions).toEqual(['', 'customers', 'data.orders']);

    // Default is Root object (direct) -> meta.env diff surfaces
    const summary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(summary).queryByText('Data is identical')).not.toBeInTheDocument();
    expect(within(screen.getByRole('region', { name: /diff results/i })).getByText('meta.env')).toBeInTheDocument();

    // Selecting nested array path "data.orders" discovers Compare Keys safely and hides __proto__/constructor/prototype
    await user.selectOptions(arrayPathSelect, 'data.orders');
    const compareKeySelect = screen.getByLabelText(/compare key/i);
    const compareKeyOptions = within(compareKeySelect)
      .getAllByRole('option')
      .map((opt) => (opt as HTMLOptionElement).value);
    expect(compareKeyOptions).toContain('order.id');
    expect(compareKeyOptions).toContain('z');
    expect(compareKeyOptions.some((k) => k.includes('__proto__') || k.includes('constructor') || k.includes('prototype'))).toBe(false);

    // Selecting "order.id" sorts & matches data.orders -> Data is identical
    await user.selectOptions(compareKeySelect, 'order.id');
    expect(within(summary).getByText('Data is identical')).toBeInTheDocument();
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();

    // Apply Sort to Editors preserves wrapper metadata and customers while sorting data.orders
    await user.click(screen.getByRole('button', { name: /apply sort to editors/i }));
    const parsedAfterApply = JSON.parse((baselineBox as HTMLTextAreaElement).value) as {
      meta: { env: string };
      customers: { cid: string }[];
      data: { orders: { order: { id: string } }[] };
    };
    expect(parsedAfterApply.meta).toEqual({ env: 'prod' });
    expect(parsedAfterApply.customers).toEqual([{ cid: 'C-2' }]);
    expect(parsedAfterApply.data.orders.map((o) => o.order.id)).toEqual(['ORD-2', 'ORD-10']);

    // Switching back to Root object (direct) resumes comparing the root wrapper object
    await user.selectOptions(arrayPathSelect, '');
    expect(within(summary).queryByText('Data is identical')).not.toBeInTheDocument();
    expect(within(screen.getByRole('region', { name: /diff results/i })).getByText('meta.env')).toBeInTheDocument();
  });

  it('handles mixed-type natural sorting (ASC/DESC with null always bottom), treats 0/false/"" as valid keys, and prevents "100" vs 100 key collisions', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);

    const mixedBaseline = JSON.stringify([
      { k: 'ORD-10' },
      { k: null },
      { k: 100 },
      { k: false },
      { k: 'ORD-2' },
      { k: 0 },
      { k: '' },
      { k: '100' },
      { k: true },
      { k: 2 },
    ]);
    const mixedComparison = JSON.stringify([
      { k: 2 },
      { k: true },
      { k: '100' },
      { k: '' },
      { k: 0 },
      { k: 'ORD-2' },
      { k: false },
      { k: 100 },
      { k: null },
      { k: 'ORD-10' },
    ]);

    await user.click(baselineBox);
    await user.paste(mixedBaseline);
    await user.click(comparisonBox);
    await user.paste(mixedComparison);

    await user.selectOptions(screen.getByLabelText(/compare key/i), 'k');

    const summary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(summary).getByText('Data is identical')).toBeInTheDocument();
    // Only null is a missing key; 0, false, and "" are valid non-missing keys
    expect(within(summary).getByText(/1\s+missing key/i)).toBeInTheDocument();
    expect(within(summary).queryByText(/duplicate key/i)).not.toBeInTheDocument();

    const results = screen.getByRole('region', { name: /diff results/i });
    const getDisplayedKeys = () =>
      Array.from(results.querySelectorAll('[data-testid="diff-record-key"]')).map(
        (el) => el.textContent,
      );

    // ASC: booleans (false < true) -> numbers (0 < 2 < 100) -> strings ("" < "100" < "ORD-2" < "ORD-10") -> null bottom
    expect(getDisplayedKeys()).toEqual([
      'false',
      'true',
      '0',
      '2',
      '100',
      '""',
      '"100"',
      'ORD-2',
      'ORD-10',
      '(missing key) #1',
    ]);

    // DESC: strings ("ORD-10" > "ORD-2" > "100" > "") -> numbers (100 > 2 > 0) -> booleans (true > false) -> null STILL bottom
    await user.click(screen.getByRole('button', { name: /^desc$/i }));
    expect(getDisplayedKeys()).toEqual([
      'ORD-10',
      'ORD-2',
      '"100"',
      '""',
      '100',
      '2',
      '0',
      'true',
      'false',
      '(missing key) #1',
    ]);
  });
});

describe('JSON Compare: Paginated Record Diff Table, Sorted Side-by-Side JSON & Exports (#22)', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    sessionStorage.clear();
    document.documentElement.removeAttribute('data-theme');
    mockedApi.listSchemas.mockResolvedValue([SAMPLE_SCHEMA]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet.mockResolvedValue(PREVIEW_ORDERS);
    mockedApi.matchProfiles.mockResolvedValue([]);
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  function readBlobText(blob: Blob): Promise<string> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result ?? ''));
      reader.onerror = () => reject(reader.error ?? new Error('Failed to read blob'));
      reader.readAsText(blob);
    });
  }

  it('paginates Record Diff Table at 50 records per page and resets to page 1 on filter, sort, and input changes', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineItems = Array.from({ length: 120 }, (_, idx) => ({
      id: `REC-${String(idx + 1).padStart(3, '0')}`,
      val: idx,
    }));
    const comparisonItems = baselineItems.map((item, idx) =>
      idx % 2 === 0 ? item : { ...item, val: idx + 1000 },
    );

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    await user.click(baselineBox);
    await user.paste(JSON.stringify(baselineItems));
    await user.click(comparisonBox);
    await user.paste(JSON.stringify(comparisonItems));

    const results = screen.getByRole('region', { name: /diff results/i });
    const getDisplayedKeys = () =>
      Array.from(results.querySelectorAll('[data-testid="diff-record-key"]')).map(
        (el) => el.textContent,
      );

    // Page 1 shows 50 records ([0]..[49]) of 120
    expect(within(results).getByText('Rows 1–50 of 120')).toBeInTheDocument();
    expect(within(results).getByText('Page 1 / 3')).toBeInTheDocument();
    expect(within(results).getByRole('button', { name: /^prev$/i })).toBeDisabled();
    expect(within(results).getByRole('button', { name: /^next$/i })).toBeEnabled();
    expect(getDisplayedKeys()).toHaveLength(50);
    expect(getDisplayedKeys()[0]).toBe('[0]');
    expect(getDisplayedKeys()[49]).toBe('[49]');

    // Page 2 shows [50]..[99]
    await user.click(within(results).getByRole('button', { name: /^next$/i }));
    expect(within(results).getByText('Rows 51–100 of 120')).toBeInTheDocument();
    expect(within(results).getByText('Page 2 / 3')).toBeInTheDocument();
    expect(within(results).getByRole('button', { name: /^prev$/i })).toBeEnabled();
    expect(within(results).getByRole('button', { name: /^next$/i })).toBeEnabled();
    expect(getDisplayedKeys()[0]).toBe('[50]');
    expect(getDisplayedKeys()[49]).toBe('[99]');

    // Page 3 shows remaining 20 records ([100]..[119])
    await user.click(within(results).getByRole('button', { name: /^next$/i }));
    expect(within(results).getByText('Rows 101–120 of 120')).toBeInTheDocument();
    expect(within(results).getByText('Page 3 / 3')).toBeInTheDocument();
    expect(within(results).getByRole('button', { name: /^next$/i })).toBeDisabled();
    expect(getDisplayedKeys()).toHaveLength(20);
    expect(getDisplayedKeys()[0]).toBe('[100]');
    expect(getDisplayedKeys()[19]).toBe('[119]');

    // Prev returns to Page 2
    await user.click(within(results).getByRole('button', { name: /^prev$/i }));
    expect(within(results).getByText('Page 2 / 3')).toBeInTheDocument();

    // Filter change (Changes Only -> 60 changed records) resets to Page 1
    const summary = screen.getByRole('region', { name: /comparison summary/i });
    await user.click(within(summary).getByRole('button', { name: /changes only/i }));
    expect(within(results).getByText('Rows 1–50 of 60')).toBeInTheDocument();
    expect(within(results).getByText('Page 1 / 2')).toBeInTheDocument();

    // Go back to All -> Page 2, then Compare Key change resets to Page 1
    await user.click(within(summary).getByRole('button', { name: /^all$/i }));
    await user.click(within(results).getByRole('button', { name: /^next$/i }));
    expect(within(results).getByText('Page 2 / 3')).toBeInTheDocument();

    await user.selectOptions(screen.getByLabelText(/compare key/i), 'id');
    expect(within(results).getByText('Page 1 / 3')).toBeInTheDocument();
    expect(getDisplayedKeys()[0]).toBe('REC-001');

    // Go to Page 2, then sort direction change resets to Page 1
    await user.click(within(results).getByRole('button', { name: /^next$/i }));
    expect(within(results).getByText('Page 2 / 3')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: /^desc$/i }));
    expect(within(results).getByText('Page 1 / 3')).toBeInTheDocument();
    expect(getDisplayedKeys()[0]).toBe('REC-120');

    // Go to Page 2, then transforming/editing input without clearing resets to Page 1
    await user.click(within(results).getByRole('button', { name: /^next$/i }));
    expect(within(results).getByText('Page 2 / 3')).toBeInTheDocument();
    await user.click(
      within(screen.getByTestId('comparison-editor-pane')).getByRole('button', { name: /minify/i }),
    );
    expect(within(results).getByText('Page 1 / 3')).toBeInTheDocument();

    // Go to Page 2, then replacing input via clear + paste resets to Page 1
    await user.click(within(results).getByRole('button', { name: /^next$/i }));
    expect(within(results).getByText('Page 2 / 3')).toBeInTheDocument();
    await user.clear(comparisonBox);
    await user.click(comparisonBox);
    await user.paste(JSON.stringify(comparisonItems.slice(0, 80)));
    const updatedResults = screen.getByRole('region', { name: /diff results/i });
    expect(within(updatedResults).getByText('Rows 1–50 of 120')).toBeInTheDocument();
    expect(within(updatedResults).getByText('Page 1 / 3')).toBeInTheDocument();
  });

  it('toggles between Record Diff Table and Sorted Side-by-Side JSON with syntax-highlighted sorted payloads and XSS-safe rendering', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);

    await user.click(baselineBox);
    await user.paste(
      JSON.stringify([
        { z: 10, id: 'ORD-10', note: '<img src=x onerror=alert(1)>' },
        { z: 2, id: 'ORD-2', note: 'ok' },
      ]),
    );
    await user.click(comparisonBox);
    await user.paste(
      JSON.stringify([
        { id: 'ORD-2', note: 'ok', z: 2 },
        { id: 'ORD-10', note: '<img src=x onerror=alert(1)>', z: 10 },
      ]),
    );

    await user.selectOptions(screen.getByLabelText(/compare key/i), 'id');

    const results = screen.getByRole('region', { name: /diff results/i });
    const tableToggle = within(results).getByRole('button', { name: /record diff table/i });
    const sideBySideToggle = within(results).getByRole('button', {
      name: /sorted side-by-side json/i,
    });

    expect(tableToggle).toHaveAttribute('aria-pressed', 'true');
    expect(sideBySideToggle).toHaveAttribute('aria-pressed', 'false');
    expect(within(results).getByRole('table', { name: /record diff table/i })).toBeInTheDocument();

    // Switch to Sorted Side-by-Side JSON
    await user.click(sideBySideToggle);
    expect(sideBySideToggle).toHaveAttribute('aria-pressed', 'true');
    expect(tableToggle).toHaveAttribute('aria-pressed', 'false');
    expect(
      within(results).queryByRole('table', { name: /record diff table/i }),
    ).not.toBeInTheDocument();

    const baselineRegion = within(results).getByRole('region', { name: /sorted baseline json/i });
    const comparisonRegion = within(results).getByRole('region', {
      name: /sorted comparison json/i,
    });

    const baselinePre = within(baselineRegion).getByTestId('sorted-baseline-json');
    const comparisonPre = within(comparisonRegion).getByTestId('sorted-comparison-json');

    // Both panes show sorted order (ORD-2 before ORD-10) and sorted object keys
    const expectedSorted = JSON.stringify(
      [
        { id: 'ORD-2', note: 'ok', z: 2 },
        { id: 'ORD-10', note: '<img src=x onerror=alert(1)>', z: 10 },
      ],
      null,
      2,
    );
    expect(baselinePre.textContent).toBe(expectedSorted);
    expect(comparisonPre.textContent).toBe(expectedSorted);

    // Syntax-highlighted spans exist and XSS strings are never injected as HTML elements
    expect(baselinePre.querySelectorAll('span').length).toBeGreaterThan(5);
    expect(baselinePre.querySelector('img')).toBeNull();

    // Switching direction to DESC updates the side-by-side JSON live
    await user.click(screen.getByRole('button', { name: /^desc$/i }));
    const baselineTextAfterDesc = within(results).getByTestId('sorted-baseline-json').textContent ?? '';
    expect(baselineTextAfterDesc.indexOf('ORD-10')).toBeLessThan(
      baselineTextAfterDesc.indexOf('ORD-2'),
    );

    // Switch back to Record Diff Table cleanly
    await user.click(tableToggle);
    expect(within(results).getByRole('table', { name: /record diff table/i })).toBeInTheDocument();
  });

  it('gracefully truncates oversized Sorted Side-by-Side JSON DOM previews with an inline notice', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const largeRecords = Array.from({ length: 600 }, (_, idx) => ({
      id: `ITEM-${String(idx + 1).padStart(4, '0')}`,
      description: 'Large payload line to verify graceful preview truncation in DOM rendering',
    }));
    const largePayload = JSON.stringify(largeRecords);

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    await user.click(baselineBox);
    await user.paste(largePayload);
    await user.click(comparisonBox);
    await user.paste(largePayload);

    const results = screen.getByRole('region', { name: /diff results/i });
    await user.click(within(results).getByRole('button', { name: /sorted side-by-side json/i }));

    const baselineRegion = within(results).getByRole('region', { name: /sorted baseline json/i });
    const comparisonRegion = within(results).getByRole('region', {
      name: /sorted comparison json/i,
    });

    const baselineNotice = within(baselineRegion).getByRole('status');
    const comparisonNotice = within(comparisonRegion).getByRole('status');
    expect(baselineNotice).toHaveTextContent(/preview truncated/i);
    expect(comparisonNotice).toHaveTextContent(/preview truncated/i);

    const baselinePreText = within(baselineRegion).getByTestId('sorted-baseline-json').textContent ?? '';
    expect(baselinePreText.length).toBeGreaterThan(0);
    expect(baselinePreText.length).toBeLessThanOrEqual(50_000);
  });

  it('copies and downloads full Diff Report JSON and downloads Sorted Baseline/Comparison JSON with sanitized filenames and URL.revokeObjectURL cleanup', async () => {
    const capturedBlobs: Blob[] = [];
    const capturedDownloads: { download: string; href: string }[] = [];
    let urlCounter = 0;

    const createObjectURL = vi.fn((blob: Blob) => {
      capturedBlobs.push(blob);
      urlCounter += 1;
      return `blob:mock-compare-${urlCounter}`;
    });
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', {
      ...URL,
      createObjectURL,
      revokeObjectURL,
    });
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
      this: HTMLAnchorElement,
    ) {
      capturedDownloads.push({ download: this.download, href: this.href });
    });
    const writeText = vi.spyOn(navigator.clipboard, 'writeText').mockResolvedValue(undefined);

    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    // Upload files with unsafe characters / traversal segments to verify filename sanitization
    const baselineRecords = Array.from({ length: 65 }, (_, idx) => ({
      z: 65 - idx,
      id: `ORD-${65 - idx}`,
      status: idx === 0 ? 'old' : 'ok',
    }));
    const comparisonRecords = Array.from({ length: 65 }, (_, idx) => ({
      id: `ORD-${idx + 1}`,
      status: idx === 64 ? 'updated' : 'ok',
      z: idx + 1,
    }));

    const baselinePane = screen.getByTestId('baseline-editor-pane');
    const comparisonPane = screen.getByTestId('comparison-editor-pane');
    await user.upload(
      within(baselinePane).getByLabelText(/upload baseline \.json file/i),
      new File([JSON.stringify(baselineRecords)], '../../Vendor Orders (2026)!.json', {
        type: 'application/json',
      }),
    );
    await user.upload(
      within(comparisonPane).getByLabelText(/upload comparison \.json file/i),
      new File([JSON.stringify(comparisonRecords)], 'Comparison <v2>.json', {
        type: 'application/json',
      }),
    );

    await waitFor(() => {
      expect(screen.getByLabelText(/compare key/i)).toBeEnabled();
    });
    await user.selectOptions(screen.getByLabelText(/compare key/i), 'id');

    // Filter to Changes Only (1 record) — exports must still carry the full comparison dataset
    const summary = screen.getByRole('region', { name: /comparison summary/i });
    await user.click(within(summary).getByRole('button', { name: /changes only/i }));

    const results = screen.getByRole('region', { name: /diff results/i });

    // 1. Copy Diff Report JSON
    await user.click(within(results).getByRole('button', { name: /copy diff report json/i }));
    await waitFor(() => {
      expect(writeText).toHaveBeenCalledTimes(1);
    });
    expect(within(results).getByText(/copied!/i)).toBeInTheDocument();

    const copiedReport = JSON.parse(writeText.mock.calls[0][0]) as {
      isIdentical: boolean;
      baselineFilename: string | null;
      comparisonFilename: string | null;
      options: { sortField: string; sortDirection: string; matchByKey: boolean; ignoreKeyOrder: boolean };
      summary: { totalRecords: number; identical: number; changed: number; added: number; removed: number };
      records: { key: string; status: string; fieldDiffs: { path: string; before: unknown; after: unknown }[] }[];
    };
    expect(copiedReport.isIdentical).toBe(false);
    expect(copiedReport.baselineFilename).toBe('../../Vendor Orders (2026)!.json');
    expect(copiedReport.comparisonFilename).toBe('Comparison <v2>.json');
    expect(copiedReport.options.sortField).toBe('id');
    expect(copiedReport.summary.totalRecords).toBe(65);
    expect(copiedReport.summary.identical).toBe(64);
    expect(copiedReport.summary.changed).toBe(1);
    expect(copiedReport.records).toHaveLength(65);
    expect(copiedReport.records.find((r) => r.key === 'ORD-65')?.fieldDiffs[0]).toMatchObject({
      path: 'status',
      before: 'old',
      after: 'updated',
    });

    // 2. Download Diff Report JSON -> sanitized filename + URL.revokeObjectURL
    await user.click(within(results).getByRole('button', { name: /download diff report json/i }));
    expect(createObjectURL).toHaveBeenCalledTimes(1);
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:mock-compare-1');
    expect(capturedDownloads[0].download).toBe('vendor-orders-2026-vs-comparison-v2-diff-report.json');
    const downloadedReport = JSON.parse(await readBlobText(capturedBlobs[0])) as { records: unknown[] };
    expect(downloadedReport.records).toHaveLength(65);

    // 3. Download Sorted Baseline JSON -> full sorted payload + sanitized filename + URL.revokeObjectURL
    await user.click(
      within(results).getByRole('button', { name: /download sorted baseline json/i }),
    );
    expect(createObjectURL).toHaveBeenCalledTimes(2);
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:mock-compare-2');
    expect(capturedDownloads[1].download).toBe('vendor-orders-2026-sorted-baseline.json');
    const downloadedBaseline = JSON.parse(await readBlobText(capturedBlobs[1])) as { id: string }[];
    expect(downloadedBaseline).toHaveLength(65);
    expect(downloadedBaseline[0].id).toBe('ORD-1');
    expect(downloadedBaseline[64].id).toBe('ORD-65');

    // 4. Download Sorted Comparison JSON -> full sorted payload + sanitized filename + URL.revokeObjectURL
    await user.click(
      within(results).getByRole('button', { name: /download sorted comparison json/i }),
    );
    expect(createObjectURL).toHaveBeenCalledTimes(3);
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:mock-compare-3');
    expect(capturedDownloads[2].download).toBe('comparison-v2-sorted-comparison.json');
    const downloadedComparison = JSON.parse(await readBlobText(capturedBlobs[2])) as { id: string }[];
    expect(downloadedComparison).toHaveLength(65);
    expect(downloadedComparison[0].id).toBe('ORD-1');
  });

  it('exports full untruncated Sorted Baseline JSON even when DOM preview is truncated and falls back to safe default filenames when pasted', async () => {
    const capturedBlobs: Blob[] = [];
    const capturedDownloads: string[] = [];
    let urlCounter = 0;

    vi.stubGlobal('URL', {
      ...URL,
      createObjectURL: vi.fn((blob: Blob) => {
        capturedBlobs.push(blob);
        urlCounter += 1;
        return `blob:mock-large-${urlCounter}`;
      }),
      revokeObjectURL: vi.fn(),
    });
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
      this: HTMLAnchorElement,
    ) {
      capturedDownloads.push(this.download);
    });

    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const largeRecords = Array.from({ length: 600 }, (_, idx) => ({
      id: `ITEM-${String(idx + 1).padStart(4, '0')}`,
      description: 'Large payload line to verify full export alongside truncated DOM preview',
    }));
    const largePayload = JSON.stringify(largeRecords);

    await user.click(screen.getByLabelText(/baseline json/i));
    await user.paste(largePayload);
    await user.click(screen.getByLabelText(/comparison json/i));
    await user.paste(largePayload);

    const results = screen.getByRole('region', { name: /diff results/i });
    await user.click(within(results).getByRole('button', { name: /sorted side-by-side json/i }));
    expect(
      within(within(results).getByRole('region', { name: /sorted baseline json/i })).getByRole(
        'status',
      ),
    ).toHaveTextContent(/preview truncated/i);

    await user.click(
      within(results).getByRole('button', { name: /download sorted baseline json/i }),
    );
    expect(capturedDownloads[0]).toBe('baseline-sorted.json');
    const fullExported = JSON.parse(await readBlobText(capturedBlobs[0])) as { id: string }[];
    expect(fullExported).toHaveLength(600);
    expect(fullExported[599].id).toBe('ITEM-0600');
  });

  it('surfaces an accessible alert when clipboard copy fails and always revokes object URLs even if download click fails', async () => {
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', {
      ...URL,
      createObjectURL: vi.fn(() => 'blob:mock-fail-cleanup'),
      revokeObjectURL,
    });
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {
      throw new Error('Blocked download');
    });
    vi.spyOn(navigator.clipboard, 'writeText').mockRejectedValue(
      new Error('Clipboard permission denied'),
    );

    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    await user.click(screen.getByLabelText(/baseline json/i));
    await user.paste('{"a":1}');
    await user.click(screen.getByLabelText(/comparison json/i));
    await user.paste('{"a":2}');

    const results = screen.getByRole('region', { name: /diff results/i });
    await user.click(within(results).getByRole('button', { name: /copy diff report json/i }));
    expect(await within(results).findByRole('alert')).toHaveTextContent(
      /clipboard permission denied/i,
    );

    await user.click(within(results).getByRole('button', { name: /download sorted baseline json/i }));
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:mock-fail-cleanup');
    expect(await within(results).findByRole('alert')).toHaveTextContent(/blocked download/i);
  });
});

const HANDOFF_SCHEMA_PRIMARY: TargetSchema = {
  id: 'schema-1',
  name: 'Orders Schema',
  fields: [
    { path: 'order.id', type: 'string', required: true, default: null },
    { path: 'order.amount', type: 'number', required: true, default: null },
  ],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const HANDOFF_SCHEMA_SECONDARY: TargetSchema = {
  id: 'schema-2',
  name: 'Unified Orders',
  fields: [
    { path: 'order.id', type: 'string', required: true, default: null },
    { path: 'order.amount', type: 'number', required: true, default: null },
  ],
  created_at: '2026-12-02T00:00:00Z',
  updated_at: '2026-12-02T00:00:00Z',
};

const HANDOFF_PREVIEW_ORDERS: SheetPreview = {
  upload_id: 'upload-a',
  sheet: 'Orders',
  header_row: 1,
  headers: ['OrderID', 'Total'],
  raw_rows: [
    { row_number: 1, cells: ['OrderID', 'Total'] },
    { row_number: 2, cells: ['ORD-1', '100'] },
    { row_number: 3, cells: ['ORD-2', 'bad'] },
  ],
  total_rows: 2,
};

const HANDOFF_PREVIEW_RESPONSE: TransformPreviewResponse = {
  records: [
    { order: { id: 'ORD-1', amount: 100 } },
    { order: { id: 'ORD-2', amount: null } },
  ],
  row_meta: [
    {
      table_id: 'upload-a::Orders',
      upload_id: 'upload-a',
      source_file: 'orders.xlsx',
      sheet: 'Orders',
      row_number: 2,
      is_valid: true,
      errors: [],
    },
    {
      table_id: 'upload-a::Orders',
      upload_id: 'upload-a',
      source_file: 'orders.xlsx',
      sheet: 'Orders',
      row_number: 3,
      is_valid: false,
      errors: [
        {
          table_id: 'upload-a::Orders',
          upload_id: 'upload-a',
          source_file: 'orders.xlsx',
          sheet: 'Orders',
          row_number: 3,
          target_path: 'order.amount',
          message: "Could not coerce 'bad' to number.",
          raw_value: 'bad',
        },
      ],
    },
  ],
  total_rows: 2,
  valid_rows: 1,
  invalid_rows: 1,
  filtered_total: 2,
  page: 1,
  page_size: 25,
  errors: [
    {
      table_id: 'upload-a::Orders',
      upload_id: 'upload-a',
      source_file: 'orders.xlsx',
      sheet: 'Orders',
      row_number: 3,
      target_path: 'order.amount',
      message: "Could not coerce 'bad' to number.",
      raw_value: 'bad',
    },
  ],
  field_error_summary: {
    'order.amount': {
      count: 1,
      sample_raw_value: 'bad',
      sample_message: "Could not coerce 'bad' to number.",
    },
  },
};

describe('Excel Step 4 → JSON Compare handoff (#21)', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    sessionStorage.clear();
    document.documentElement.removeAttribute('data-theme');
    mockedApi.listSchemas.mockResolvedValue([HANDOFF_SCHEMA_PRIMARY, HANDOFF_SCHEMA_SECONDARY]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet.mockResolvedValue(HANDOFF_PREVIEW_ORDERS);
    mockedApi.matchProfiles.mockResolvedValue([]);
    mockedApi.listProfiles.mockResolvedValue([]);
    mockedApi.previewTransform.mockResolvedValue(HANDOFF_PREVIEW_RESPONSE);
    mockedApi.exportTransform.mockImplementation(async (req) => {
      const records =
        req.mode === 'skip_invalid'
          ? [{ order: { id: 'ORD-1', amount: 100 } }]
          : HANDOFF_PREVIEW_RESPONSE.records;
      return {
        jsonText: JSON.stringify(records, null, 2),
        totalRecords: records.length,
        skippedRows: req.mode === 'skip_invalid' ? 1 : 0,
        ignoredRows: 0,
      };
    });
  });

  async function setupWorkflowThroughStep4(
    user: ReturnType<typeof userEvent.setup>,
    options?: { selectSecondarySchema?: boolean; configureStep3Mapping?: boolean },
  ) {
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');

    if (options?.selectSecondarySchema) {
      await user.click(screen.getByRole('button', { name: /^unified orders/i }));
      await screen.findByDisplayValue('Unified Orders');
    }

    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    const xlsxInput = screen.getByLabelText(/upload \.xlsx source files/i);
    await user.upload(
      xlsxInput,
      new File(['xlsx'], 'orders.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
    );
    await screen.findByText('orders.xlsx');

    if (options?.configureStep3Mapping) {
      await user.click(screen.getByRole('button', { name: /3\.\s*map fields/i }));
      await user.selectOptions(screen.getByLabelText(/source column 1 for order\.id/i), 'OrderID');
      await user.selectOptions(screen.getByLabelText(/casing for order\.id/i), 'upper');
    }

    await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
  }

  it('smart-defaults to Baseline JSON (A) when empty, Comparison JSON (B) when A has data, forwards active export mode, and runs Compare Key diff', async () => {
    const user = userEvent.setup();
    await setupWorkflowThroughStep4(user);
    await screen.findByText('ORD-1');

    // First handoff: Baseline JSON (A) is empty -> smart default populates A with fallback mode
    const sendBtn = screen.getByRole('button', { name: /^send to json compare$/i });
    expect(sendBtn).toBeEnabled();
    expect(sendBtn).toHaveTextContent('→ A');

    await user.click(sendBtn);

    await waitFor(() => {
      expect(mockedApi.exportTransform).toHaveBeenCalledWith(
        expect.objectContaining({
          schema_id: 'schema-1',
          mode: 'fallback',
        }),
      );
    });

    const switcher = screen.getByRole('group', { name: /tool switcher/i });
    expect(within(switcher).getByRole('button', { name: /json compare/i })).toHaveAttribute(
      'aria-pressed',
      'true',
    );
    expect(screen.queryByRole('navigation', { name: /workflow steps/i })).not.toBeInTheDocument();

    const expectedFallbackJson = JSON.stringify(HANDOFF_PREVIEW_RESPONSE.records, null, 2);
    expect(screen.getByLabelText(/baseline json/i)).toHaveValue(expectedFallbackJson);
    expect(screen.getByLabelText(/comparison json/i)).toHaveValue('');
    expect(within(screen.getByTestId('baseline-editor-pane')).getByText('orders-schema.json')).toBeInTheDocument();

    // Return to Excel → JSON Step 4, switch export mode to skip_invalid -> smart default now populates B
    await user.click(within(switcher).getByRole('button', { name: /excel → json/i }));
    await screen.findByText('ORD-1');
    await user.click(screen.getByRole('button', { name: /skip invalid rows/i }));

    const sendBtnSecond = screen.getByRole('button', { name: /^send to json compare$/i });
    expect(sendBtnSecond).toHaveTextContent('→ B');

    await user.click(sendBtnSecond);

    await waitFor(() => {
      expect(mockedApi.exportTransform).toHaveBeenLastCalledWith(
        expect.objectContaining({
          schema_id: 'schema-1',
          mode: 'skip_invalid',
        }),
      );
    });

    const expectedSkipInvalidJson = JSON.stringify([{ order: { id: 'ORD-1', amount: 100 } }], null, 2);
    expect(screen.getByLabelText(/baseline json/i)).toHaveValue(expectedFallbackJson);
    expect(screen.getByLabelText(/comparison json/i)).toHaveValue(expectedSkipInvalidJson);

    // JSON Compare immediately diffs both exports via Compare Key
    await user.selectOptions(screen.getByLabelText(/compare key/i), 'order.id');
    const summary = screen.getByRole('region', { name: /comparison summary/i });
    expect(within(summary).getByText(/1\s+same/i)).toBeInTheDocument();
    expect(within(summary).getByText(/1\s+removed/i)).toBeInTheDocument();
  });

  it('treats whitespace-only Baseline JSON as empty for smart default and supports explicit Baseline (A) and Comparison (B) buttons', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');

    // Put whitespace-only text in Baseline JSON first
    await user.click(screen.getByRole('button', { name: /json compare/i }));
    await user.click(screen.getByLabelText(/baseline json/i));
    await user.paste('   \n  ');

    // Complete Steps 1-4 in Excel → JSON
    await user.click(screen.getByRole('button', { name: /excel → json/i }));
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    await user.upload(
      screen.getByLabelText(/upload \.xlsx source files/i),
      new File(['xlsx'], 'orders.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
    );
    await screen.findByText('orders.xlsx');
    await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
    await screen.findByText('ORD-1');

    // Explicit Comparison (B) loads directly into Comparison JSON (B) even when A is empty/whitespace
    const explicitB = screen.getByRole('button', { name: /send directly to comparison \(b\)/i });
    await user.click(explicitB);

    await waitFor(() => {
      expect(screen.getByLabelText(/comparison json/i)).toHaveValue(
        JSON.stringify(HANDOFF_PREVIEW_RESPONSE.records, null, 2),
      );
    });
    expect(screen.getByLabelText(/baseline json/i)).toHaveValue('   \n  ');

    // Return to Step 4: smart default still targets A because A is whitespace-only
    await user.click(screen.getByRole('button', { name: /excel → json/i }));
    await screen.findByText('ORD-1');
    expect(screen.getByRole('button', { name: /^send to json compare$/i })).toHaveTextContent('→ A');

    // Smart default populates A (leaving B intact)
    await user.click(screen.getByRole('button', { name: /^send to json compare$/i }));
    await waitFor(() => {
      expect(screen.getByLabelText(/baseline json/i)).toHaveValue(
        JSON.stringify(HANDOFF_PREVIEW_RESPONSE.records, null, 2),
      );
    });

    // Return to Step 4 in skip_invalid mode and explicitly overwrite Baseline (A) instead of B
    await user.click(screen.getByRole('button', { name: /excel → json/i }));
    await screen.findByText('ORD-1');
    await user.click(screen.getByRole('button', { name: /skip invalid rows/i }));
    await user.click(screen.getByRole('button', { name: /send directly to baseline \(a\)/i }));

    await waitFor(() => {
      expect(screen.getByLabelText(/baseline json/i)).toHaveValue(
        JSON.stringify([{ order: { id: 'ORD-1', amount: 100 } }], null, 2),
      );
    });
    expect(screen.getByLabelText(/comparison json/i)).toHaveValue(
      JSON.stringify(HANDOFF_PREVIEW_RESPONSE.records, null, 2),
    );
  });

  it('disables Send to JSON Compare controls when totalRows === 0 or while exportingAction !== null, and surfaces export errors cleanly', async () => {
    // 1. totalRows === 0 disables all Send to JSON Compare controls
    mockedApi.previewTransform.mockResolvedValueOnce({
      records: [],
      row_meta: [],
      total_rows: 0,
      valid_rows: 0,
      invalid_rows: 0,
      filtered_total: 0,
      page: 1,
      page_size: 25,
      errors: [],
      field_error_summary: {},
    });

    const user = userEvent.setup();
    await setupWorkflowThroughStep4(user);
    await screen.findByText(/no output records produced/i);

    expect(screen.getByRole('button', { name: /^send to json compare$/i })).toBeDisabled();
    expect(screen.getByRole('button', { name: /send directly to baseline \(a\)/i })).toBeDisabled();
    expect(
      screen.getByRole('button', { name: /send directly to comparison \(b\)/i }),
    ).toBeDisabled();

    // 2. When totalRows > 0 and exportTransform is pending, all export/compare controls are disabled; errors stay in Step 4
    mockedApi.previewTransform.mockResolvedValue(HANDOFF_PREVIEW_RESPONSE);
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    await user.click(screen.getByRole('button', { name: /4\.\s*preview & export/i }));
    await screen.findByText('ORD-1');

    let rejectExport!: (reason?: unknown) => void;
    mockedApi.exportTransform.mockImplementationOnce(
      () =>
        new Promise((_resolve, reject) => {
          rejectExport = reject;
        }),
    );

    const sendBtn = screen.getByRole('button', { name: /^send to json compare$/i });
    await user.click(sendBtn);

    expect(sendBtn).toBeDisabled();
    expect(screen.getByRole('button', { name: /send directly to baseline \(a\)/i })).toBeDisabled();
    expect(
      screen.getByRole('button', { name: /send directly to comparison \(b\)/i }),
    ).toBeDisabled();
    expect(screen.getByRole('button', { name: /copy to clipboard/i })).toBeDisabled();
    expect(screen.getByRole('button', { name: /download \.json/i })).toBeDisabled();

    rejectExport(new Error('Export service unavailable'));

    const alert = await screen.findByRole('alert');
    expect(alert).toHaveTextContent(/export service unavailable/i);
    expect(
      within(screen.getByRole('group', { name: /tool switcher/i })).getByRole('button', {
        name: /excel → json/i,
      }),
    ).toHaveAttribute('aria-pressed', 'true');
    expect(sendBtn).toBeEnabled();
  });

  it('preserves full Step 1–4 Excel state (Target Schema, Source Files, Field Mappings, and Step 4 settings) when returning from JSON Compare after handoff', async () => {
    const user = userEvent.setup();
    await setupWorkflowThroughStep4(user, {
      selectSecondarySchema: true,
      configureStep3Mapping: true,
    });
    await screen.findByText('ORD-1');

    // Configure Step 4 settings before handoff
    await user.click(screen.getByRole('button', { name: /skip invalid rows/i }));
    await user.click(screen.getByRole('button', { name: /^minified$/i }));
    await user.click(screen.getByRole('button', { name: /invalid rows only/i }));

    await user.click(screen.getByRole('button', { name: /^send to json compare$/i }));
    await waitFor(() => {
      expect(screen.getByLabelText(/baseline json/i)).toHaveValue(
        JSON.stringify([{ order: { id: 'ORD-1', amount: 100 } }], null, 2),
      );
    });
    expect(
      within(screen.getByTestId('baseline-editor-pane')).getByText('unified-orders.json'),
    ).toBeInTheDocument();

    // Return to Excel → JSON via Tool Switcher
    const switcher = screen.getByRole('group', { name: /tool switcher/i });
    await user.click(within(switcher).getByRole('button', { name: /excel → json/i }));

    // Step 4 settings remain preserved
    expect(screen.getByRole('button', { name: /skip invalid rows/i })).toHaveAttribute(
      'aria-pressed',
      'true',
    );
    expect(screen.getByRole('button', { name: /^minified$/i })).toHaveAttribute(
      'aria-pressed',
      'true',
    );
    expect(screen.getByRole('button', { name: /invalid rows only/i })).toHaveAttribute(
      'aria-pressed',
      'true',
    );

    // Step 3 Field Mappings remain preserved
    await user.click(screen.getByRole('button', { name: /3\.\s*map fields/i }));
    expect(screen.getByLabelText(/source column 1 for order\.id/i)).toHaveValue('OrderID');
    expect(screen.getByLabelText(/casing for order\.id/i)).toHaveValue('upper');

    // Step 2 Source Files and checked Source Tables remain preserved
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));
    expect(screen.getByText('orders.xlsx')).toBeInTheDocument();
    expect(screen.getByRole('checkbox', { name: /include orders from orders\.xlsx/i })).toBeChecked();

    // Step 1 selected Target Schema remains preserved
    await user.click(screen.getByRole('button', { name: /1\.\s*target schema/i }));
    expect(screen.getByDisplayValue('Unified Orders')).toBeInTheDocument();
  });
});

describe('JSON Compare: Security & resilience guards', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    sessionStorage.clear();
    document.documentElement.removeAttribute('data-theme');
    mockedApi.listSchemas.mockResolvedValue([SAMPLE_SCHEMA]);
    mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
    mockedApi.previewSheet.mockResolvedValue(PREVIEW_ORDERS);
    mockedApi.matchProfiles.mockResolvedValue([]);
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  it('rejects drag-and-dropped non-.json files (.html, .txt, .js, empty-MIME .exe/.bin) and spoofed MIME types without overwriting valid JSON', async () => {
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const baselinePane = screen.getByTestId('baseline-editor-pane');
    const existingPayload = '[{"id":"KEEP-ME"}]';
    fireEvent.change(baselineBox, { target: { value: existingPayload } });

    const rejectedFiles = [
      new File(['<script>alert(1)</script>'], 'evil.html', { type: 'text/html' }),
      new File(['plain text'], 'notes.txt', { type: 'text/plain' }),
      new File(['console.log(1)'], 'script.js', { type: 'application/javascript' }),
      new File(['MZ'], 'payload.exe', { type: '' }),
      new File(['\x00\x01'], 'firmware.bin', { type: '' }),
      new File(['<html></html>'], 'spoofed.json', { type: 'text/html' }),
    ];

    for (const badFile of rejectedFiles) {
      fireEvent.dragOver(baselinePane);
      fireEvent.drop(baselinePane, {
        dataTransfer: { files: [badFile] },
      });

      const alert = await within(baselinePane).findByRole('alert');
      expect(alert).toHaveTextContent(new RegExp(`unsupported file "${badFile.name}"`, 'i'));
      expect(baselineBox).toHaveValue(existingPayload);
    }

    // Legitimate .json drop with empty MIME type (common on desktop OS drag-and-drop) still succeeds
    const validEmptyMimeJson = new File(['[{"id":"DROPPED-OK"}]'], 'dropped-valid.json', {
      type: '',
    });
    fireEvent.dragOver(baselinePane);
    fireEvent.drop(baselinePane, {
      dataTransfer: { files: [validEmptyMimeJson] },
    });

    await waitFor(() => {
      expect(baselineBox).toHaveValue('[{"id":"DROPPED-OK"}]');
    });
    expect(within(baselinePane).queryByRole('alert')).not.toBeInTheDocument();
  });

  it('caps rendered fieldDiffs at MAX_VISIBLE_FIELD_DIFFS (100) with incremental expansion while keeping full Diff Report exports', async () => {
    const writeText = vi.spyOn(navigator.clipboard, 'writeText').mockResolvedValue(undefined);
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineRecord: Record<string, string> = {};
    const comparisonRecord: Record<string, string> = {};
    for (let i = 1; i <= 250; i += 1) {
      const key = `field_${String(i).padStart(3, '0')}`;
      baselineRecord[key] = `before-${i}`;
      comparisonRecord[key] = `after-${i}`;
    }

    fireEvent.change(screen.getByLabelText(/baseline json/i), {
      target: { value: JSON.stringify(baselineRecord) },
    });
    fireEvent.change(screen.getByLabelText(/comparison json/i), {
      target: { value: JSON.stringify(comparisonRecord) },
    });

    const results = screen.getByRole('region', { name: /diff results/i });
    expect(MAX_VISIBLE_FIELD_DIFFS).toBe(100);
    expect(within(results).getByText('250 differences')).toBeInTheDocument();
    expect(within(results).getAllByRole('listitem')).toHaveLength(100);

    const notice = within(results).getByRole('status');
    expect(notice).toHaveTextContent(/showing 100 of 250 field differences/i);
    expect(notice).toHaveTextContent(/download diff report json for the full list/i);

    // Full Diff Report export preserves all 250 fieldDiffs even while DOM shows 100
    await user.click(within(results).getByRole('button', { name: /copy diff report json/i }));
    await waitFor(() => {
      expect(writeText).toHaveBeenCalledTimes(1);
    });
    const report = JSON.parse(writeText.mock.calls[0][0]) as {
      records: { fieldDiffs: unknown[] }[];
    };
    expect(report.records[0].fieldDiffs).toHaveLength(250);

    // Expand incrementally: 100 -> 200 -> 250
    await user.click(within(results).getByRole('button', { name: /show next 100/i }));
    expect(within(results).getAllByRole('listitem')).toHaveLength(200);
    expect(within(results).getByRole('status')).toHaveTextContent(
      /showing 200 of 250 field differences/i,
    );

    await user.click(within(results).getByRole('button', { name: /show next 50/i }));
    expect(within(results).getAllByRole('listitem')).toHaveLength(250);
    expect(within(results).queryByRole('status')).not.toBeInTheDocument();
  });

  it('caps discovered Compare Keys and Wrapper Array Paths at MAX_DISCOVERED_PATHS (500)', async () => {
    const wideBaselineObj: Record<string, number> = {};
    const wideComparisonObj: Record<string, number> = {};
    const wideWrapperA: Record<string, number[]> = {};
    const wideWrapperB: Record<string, number[]> = {};
    for (let i = 1; i <= 600; i += 1) {
      wideBaselineObj[`key_${String(i).padStart(3, '0')}`] = i;
      wideComparisonObj[`other_${String(i).padStart(3, '0')}`] = i;
      wideWrapperA[`arrA_${String(i).padStart(3, '0')}`] = [i];
      wideWrapperB[`arrB_${String(i).padStart(3, '0')}`] = [i];
    }

    expect(MAX_DISCOVERED_PATHS).toBe(500);
    expect(discoverCompareKeys([wideBaselineObj], [wideComparisonObj])).toHaveLength(500);
    expect(discoverWrapperArrayPaths(wideWrapperA, wideWrapperB)).toHaveLength(500);

    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    fireEvent.change(screen.getByLabelText(/baseline json/i), {
      target: { value: JSON.stringify([wideBaselineObj]) },
    });
    fireEvent.change(screen.getByLabelText(/comparison json/i), {
      target: { value: JSON.stringify([wideBaselineObj]) },
    });

    const compareKeySelect = screen.getByLabelText(/compare key/i);
    // 1 default "None (original order)" option + 500 capped discovered keys
    expect(within(compareKeySelect).getAllByRole('option')).toHaveLength(501);
  });

  it('handles RangeError and MAX_JSON_FILE_BYTES limits gracefully across parsing, sorting, diffing, editors, preview, and exports', async () => {
    // 1. Oversized raw input (> MAX_JSON_FILE_BYTES) fails gracefully at parseJsonInput
    const oversizedInput = `[${' '.repeat(MAX_JSON_FILE_BYTES)}]`;
    expect(parseJsonInput(oversizedInput)).toEqual({
      status: 'invalid',
      error: 'Input exceeds the 20 MB maximum size limit.',
    });

    const origStringify = JSON.stringify;
    const rangeErrorSentinel = '__TRIGGER_RANGE_ERR__';
    const oversizedSentinel = '__TRIGGER_OVERSIZED__';

    vi.spyOn(JSON, 'stringify').mockImplementation(
      (...args: Parameters<typeof JSON.stringify>) => {
        const serialized = origStringify(...args);
        if (typeof serialized === 'string') {
          if (serialized.includes(rangeErrorSentinel)) {
            throw new RangeError('Invalid string length');
          }
          if (serialized.includes(oversizedSentinel)) {
            return 'x'.repeat(MAX_JSON_FILE_BYTES + 1);
          }
        }
        return serialized;
      },
    );

    // 2. Pure helpers handle RangeError / MAX_JSON_FILE_BYTES without crashing
    expect(() => formatJsonText(`{"v":"${rangeErrorSentinel}"}`)).toThrow(
      /browser serialization limits/i,
    );
    expect(() => formatJsonText(`{"v":"${oversizedSentinel}"}`)).toThrow(/20 MB/i);
    expect(() => formatDiffValue({ v: rangeErrorSentinel })).not.toThrow();
    expect(compareSortValues({ v: rangeErrorSentinel }, { v: 'ok' }, 'asc')).toBeTypeOf('number');
    expect(() =>
      compareArraysByKey(
        [{ id: rangeErrorSentinel, v: 1 }],
        [{ id: rangeErrorSentinel, v: 2 }],
        'id',
        'asc',
        () => ({ fieldDiffs: [], depthExceeded: false }),
      ),
    ).not.toThrow();

    // 3. UI workflows (Format, Apply Sort to Editors, Sorted Side-by-Side JSON, Exports) surface alerts cleanly
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));

    const baselineBox = screen.getByLabelText(/baseline json/i);
    const comparisonBox = screen.getByLabelText(/comparison json/i);
    const baselinePane = screen.getByTestId('baseline-editor-pane');

    const rangeBaselinePayload = `[{"id":"1","tag":"${rangeErrorSentinel}"}]`;
    const comparisonPayload = '[{"id":"1","tag":"ok"}]';
    fireEvent.change(baselineBox, { target: { value: rangeBaselinePayload } });
    fireEvent.change(comparisonBox, { target: { value: comparisonPayload } });

    // Format failure surfaces inline alert and preserves editor text
    await user.click(within(baselinePane).getByRole('button', { name: /^format/i }));
    expect(await within(baselinePane).findByRole('alert')).toHaveTextContent(
      /browser serialization limits/i,
    );
    expect(baselineBox).toHaveValue(rangeBaselinePayload);

    // Apply Sort to Editors failure surfaces inline alert and preserves both editors
    await user.click(screen.getByRole('button', { name: /apply sort to editors/i }));
    expect(await within(baselinePane).findByRole('alert')).toHaveTextContent(
      /browser serialization limits/i,
    );
    expect(baselineBox).toHaveValue(rangeBaselinePayload);
    expect(comparisonBox).toHaveValue(comparisonPayload);

    // Sorted Side-by-Side JSON catches RangeError per pane without crashing
    const results = screen.getByRole('region', { name: /diff results/i });
    await user.click(within(results).getByRole('button', { name: /sorted side-by-side json/i }));
    const sortedBaselineRegion = within(results).getByRole('region', {
      name: /sorted baseline json/i,
    });
    expect(within(sortedBaselineRegion).getByText('Preview unavailable')).toBeInTheDocument();
    expect(within(sortedBaselineRegion).getByRole('alert')).toHaveTextContent(
      /browser serialization limits/i,
    );

    // Switch back to Record Diff Table so export alerts are isolated in Diff Results
    await user.click(within(results).getByRole('button', { name: /record diff table/i }));

    // Export actions surface accessible alert in Diff Results on RangeError
    await user.click(within(results).getByRole('button', { name: /download sorted baseline json/i }));
    expect(await within(results).findByRole('alert')).toHaveTextContent(
      /sorted json payload exceeds browser serialization limits/i,
    );

    await user.click(within(results).getByRole('button', { name: /copy diff report json/i }));
    expect(await within(results).findByRole('alert')).toHaveTextContent(
      /diff report json exceeds browser serialization limits/i,
    );

    // Oversized sorted editor payload (> MAX_JSON_FILE_BYTES) shows actionable alert on Apply Sort to Editors
    const oversizedBaselinePayload = `[{"id":"1","tag":"${oversizedSentinel}"}]`;
    fireEvent.change(baselineBox, { target: { value: oversizedBaselinePayload } });
    await user.click(screen.getByRole('button', { name: /apply sort to editors/i }));
    expect(await within(baselinePane).findByRole('alert')).toHaveTextContent(/20 MB/i);
    expect(baselineBox).toHaveValue(oversizedBaselinePayload);
  });

  it('bounds serializeSortedPayloadPreview by char budget and depth without full JSON.stringify, checks undefined in serializeSortedPayload, and skips serialization when depthExceeded', async () => {
    const {
      MAX_JSON_PREVIEW_CHARS,
      serializeSortedPayload,
      serializeSortedPayloadPreview,
    } = await import('../utils/jsonCompareExport');
    const { renderHook, act } = await import('@testing-library/react');
    const { useJsonCompareDerived } = await import('../hooks/useJsonCompareDerived');

    expect(() => serializeSortedPayload(undefined)).toThrow(/unable to serialize/i);

    // 0. Exact parity with JSON.stringify(payload, null, 2) on normal payloads
    const paritySamples: unknown[] = [
      [],
      {},
      { emptyObj: {}, emptyArr: [], onlyUndef: undefined },
      [undefined, null, true, false, 0, -0, Number.NaN, Number.POSITIVE_INFINITY, 'hello\n"world"'],
      { a: { b: [1, { c: 'x', d: undefined }] }, z: 42 },
    ];
    for (const sample of paritySamples) {
      const res = serializeSortedPayloadPreview(sample);
      expect(res.error).toBeNull();
      expect(res.truncated).toBe(false);
      expect(res.text).toBe(JSON.stringify(sample, null, 2));
    }

    // 1. Bounded streaming stops around MAX_JSON_PREVIEW_CHARS without calling JSON.stringify on root array
    const stringifySpy = vi.spyOn(JSON, 'stringify');
    const hugeItems = Array.from({ length: 5000 }, (_, i) => ({
      id: `REC-${i}`,
      payload: '0123456789abcdef'.repeat(4),
    }));
    const largePreview = serializeSortedPayloadPreview(hugeItems);
    expect(largePreview.error).toBeNull();
    expect(largePreview.truncated).toBe(true);
    expect(largePreview.text.length).toBeLessThanOrEqual(MAX_JSON_PREVIEW_CHARS + 1);
    expect(stringifySpy).not.toHaveBeenCalledWith(hugeItems, null, 2);

    // 2. Massive single string is safely sliced before serialization
    const hugeSingleString = { big: 'A'.repeat(MAX_JSON_PREVIEW_CHARS * 4) };
    const singleStringPreview = serializeSortedPayloadPreview(hugeSingleString);
    expect(singleStringPreview.error).toBeNull();
    expect(singleStringPreview.truncated).toBe(true);
    expect(singleStringPreview.text.length).toBeLessThanOrEqual(MAX_JSON_PREVIEW_CHARS + 1);

    // 3. Enforces MAX_JSON_DEPTH cleanly in serializeSortedPayloadPreview
    let deepObj: unknown = 'leaf';
    for (let i = 0; i < 80; i += 1) {
      deepObj = { nested: deepObj };
    }
    const deepPreview = serializeSortedPayloadPreview(deepObj);
    expect(deepPreview.error).toBeNull();
    expect(deepPreview.truncated).toBe(true);
    expect(deepPreview.text).toContain('Max depth');

    // 4. useJsonCompareDerived skips serialization entirely when depthExceeded is true
    stringifySpy.mockClear();
    const deepText = JSON.stringify(deepObj);
    stringifySpy.mockClear();
    const { result } = renderHook(() =>
      useJsonCompareDerived({
        baselineText: deepText,
        comparisonText: deepText,
        baselineActionError: null,
        comparisonActionError: null,
        arrayPath: null,
        sortField: '',
        sortDirection: 'asc',
        matchByKey: true,
        ignoreKeyOrder: true,
        filterMode: 'all',
        resultsView: 'json',
        pageState: 1,
      }),
    );
    expect(result.current.compareResult?.depthExceeded).toBe(true);
    expect(result.current.sortedBaselineText).toBe('');
    expect(result.current.sortedBaselineError).toMatch(/maximum nesting depth/i);
    expect(result.current.sortedComparisonError).toMatch(/maximum nesting depth/i);
    expect(stringifySpy).not.toHaveBeenCalled();

    // Ensure UI renders the depth alert in Sorted Side-by-Side JSON cleanly
    stringifySpy.mockRestore();
    const user = userEvent.setup();
    render(<App />);
    await screen.findByDisplayValue('Orders Schema');
    await user.click(screen.getByRole('button', { name: /json compare/i }));
    fireEvent.change(screen.getByLabelText(/baseline json/i), { target: { value: deepText } });
    fireEvent.change(screen.getByLabelText(/comparison json/i), { target: { value: deepText } });
    const resultsRegion = screen.getByRole('region', { name: /diff results/i });
    await user.click(within(resultsRegion).getByRole('button', { name: /sorted side-by-side json/i }));
    const sortedBaselineRegion = within(resultsRegion).getByRole('region', {
      name: /sorted baseline json/i,
    });
    expect(within(sortedBaselineRegion).getByRole('alert')).toHaveTextContent(/64 levels/i);

    // Silence unused act import lint if any
    expect(typeof act).toBe('function');
  });

  it('memoizes hook return objects in useJsonCompareEditors, useJsonCompareExports, and useJsonCompareState', async () => {
    const { renderHook, act } = await import('@testing-library/react');
    const { useJsonCompareEditors } = await import('../hooks/useJsonCompareEditors');
    const { useJsonCompareExports } = await import('../hooks/useJsonCompareExports');
    const { useJsonCompareState } = await import('../hooks/useJsonCompareState');

    const editorsHook = renderHook(() => useJsonCompareEditors());
    const firstEditorsRef = editorsHook.result.current;
    editorsHook.rerender();
    expect(editorsHook.result.current).toBe(firstEditorsRef);

    const compareOptions = {
      arrayPath: null,
      sortField: '',
      sortDirection: 'asc' as const,
      matchByKey: true,
      ignoreKeyOrder: true,
    };
    const exportsHook = renderHook(() =>
      useJsonCompareExports({
        compareResult: null,
        compareOptions,
        baselineFilename: null,
        comparisonFilename: null,
      }),
    );
    const firstExportsRef = exportsHook.result.current;
    exportsHook.rerender();
    expect(exportsHook.result.current).toBe(firstExportsRef);

    const stateHook = renderHook(() => useJsonCompareState());
    const firstStateRef = stateHook.result.current;
    const firstLoadFn = firstStateRef.loadPayloadForTarget;
    stateHook.rerender();
    expect(stateHook.result.current).toBe(firstStateRef);

    act(() => {
      stateHook.result.current.editors.onUpdateText('baseline', '{"a":1}');
    });
    // loadPayloadForTarget must remain referentially stable even after editor text changes
    expect(stateHook.result.current.loadPayloadForTarget).toBe(firstLoadFn);

    act(() => {
      stateHook.result.current.results.onFilterModeChange('changes');
    });
    // Changing filterMode must NOT invalidate controls or editors slice references
    const afterFilterEditors = stateHook.result.current.editors;
    const afterFilterControls = stateHook.result.current.controls;
    act(() => {
      stateHook.result.current.results.onFilterModeChange('all');
    });
    expect(stateHook.result.current.editors).toBe(afterFilterEditors);
    expect(stateHook.result.current.controls).toBe(afterFilterControls);
  });
});

function setupCompareApiMocks() {
  vi.clearAllMocks();
  localStorage.clear();
  sessionStorage.clear();
  document.documentElement.removeAttribute('data-theme');
  mockedApi.listSchemas.mockResolvedValue([SAMPLE_SCHEMA]);
  mockedApi.uploadSourceFile.mockResolvedValue(FILE_A);
  mockedApi.previewSheet.mockResolvedValue(PREVIEW_ORDERS);
  mockedApi.matchProfiles.mockResolvedValue([]);
}

async function openJsonCompareWithPayloads(baselineJson: string, comparisonJson: string) {
  const user = userEvent.setup();
  render(<App />);
  await screen.findByDisplayValue('Orders Schema');
  await user.click(screen.getByRole('button', { name: /json compare/i }));
  fireEvent.change(screen.getByLabelText(/baseline json/i), {
    target: { value: baselineJson },
  });
  fireEvent.change(screen.getByLabelText(/comparison json/i), {
    target: { value: comparisonJson },
  });
  return user;
}

describe('JSON Compare: Workspace non-shrinking scroll layout (#29)', () => {
  beforeEach(setupCompareApiMocks);

  it('prevents top-level workspace sections from shrinking or clipping when Diff Results render', async () => {
    const base = Array.from({ length: 60 }, (_, idx) => ({ id: `REC-${idx + 1}`, val: idx }));
    const comp = base.map((item, idx) => (idx % 3 === 0 ? { ...item, val: idx + 100 } : item));
    const user = await openJsonCompareWithPayloads(JSON.stringify(base), JSON.stringify(comp));

    const workspaceMain = screen.getByRole('main');
    expect(workspaceMain).toHaveClass('flex', 'min-h-0', 'flex-1', 'flex-col', 'overflow-y-auto');

    const controlsSection = screen.getByRole('region', { name: /json compare controls/i });
    const editorGrid = screen.getByTestId('baseline-editor-pane').parentElement!;
    const summarySection = screen.getByRole('region', { name: /comparison summary/i });
    const resultsSection = screen.getByRole('region', { name: /diff results/i });

    expect(editorGrid).toContainElement(screen.getByTestId('comparison-editor-pane'));
    expect(Array.from(workspaceMain.children)).toEqual([
      controlsSection,
      editorGrid,
      summarySection,
      resultsSection,
    ]);
    for (const section of Array.from(workspaceMain.children)) {
      expect(section).toHaveClass('shrink-0');
    }

    expect(screen.getByLabelText(/baseline json/i)).toHaveClass('min-h-[220px]');
    expect(screen.getByLabelText(/comparison json/i)).toHaveClass('min-h-[220px]');
    expect(within(resultsSection).getByText('Rows 1–50 of 60')).toBeInTheDocument();

    await user.click(within(resultsSection).getByRole('button', { name: /sorted side-by-side json/i }));
    expect(within(resultsSection).getByRole('region', { name: /sorted baseline json/i })).toBeInTheDocument();
    expect(within(resultsSection).getByRole('region', { name: /sorted comparison json/i })).toBeInTheDocument();
    expect(resultsSection).toHaveClass('shrink-0');
  });
});

describe('JSON Compare: Bounded scroll & sticky header on Record Diff Table (#30)', () => {
  beforeEach(setupCompareApiMocks);

  it('wraps Record Diff Table in max-h-[540px] overflow-auto with a sticky header and keeps controls & pagination outside', async () => {
    const base = Array.from({ length: 120 }, (_, idx) => ({ id: `REC-${idx + 1}`, val: idx }));
    const comp = base.map((item, idx) => (idx % 2 === 0 ? { ...item, val: idx + 500 } : item));
    const user = await openJsonCompareWithPayloads(JSON.stringify(base), JSON.stringify(comp));

    const results = screen.getByRole('region', { name: /diff results/i });
    const table = within(results).getByRole('table', { name: /record diff table/i });
    const scrollContainer = table.parentElement!;
    expect(scrollContainer).toHaveClass('max-h-[540px]', 'overflow-auto');

    const thead = table.querySelector('thead')!;
    expect(thead).toHaveClass('sticky', 'top-0', 'z-10');
    expect(thead.style.backgroundColor).toBe('var(--ms-surface-subtle)');
    expect(within(thead).getByRole('columnheader', { name: /compare key/i })).toBeInTheDocument();
    expect(within(thead).getByRole('columnheader', { name: /^status$/i })).toBeInTheDocument();
    expect(within(thead).getByRole('columnheader', { name: /field changes/i })).toBeInTheDocument();
    expect(table.querySelectorAll('[data-testid="diff-record-key"]')).toHaveLength(50);

    const prevBtn = within(results).getByRole('button', { name: /^prev$/i });
    const nextBtn = within(results).getByRole('button', { name: /^next$/i });
    expect(scrollContainer).not.toContainElement(within(results).getByRole('group', { name: /results view/i }));
    expect(scrollContainer).not.toContainElement(within(results).getByRole('button', { name: /download diff report json/i }));
    expect(scrollContainer).not.toContainElement(within(results).getByText('Rows 1–50 of 120'));
    expect(scrollContainer).not.toContainElement(prevBtn);
    expect(scrollContainer).not.toContainElement(nextBtn);

    await user.click(nextBtn);
    expect(within(results).getByText('Rows 51–100 of 120')).toBeInTheDocument();
    await user.click(prevBtn);
    expect(within(results).getByText('Rows 1–50 of 120')).toBeInTheDocument();
  });
});

describe('JSON Compare: Expanded field diffs inside Record Diff Table (#30)', () => {
  beforeEach(setupCompareApiMocks);

  it('keeps expanded Show next 100 field diffs accessible inside the bounded scroll container', async () => {
    const baseObj: Record<string, string> = {};
    const compObj: Record<string, string> = {};
    for (let i = 1; i <= 150; i += 1) {
      baseObj[`k_${i}`] = `old_${i}`;
      compObj[`k_${i}`] = `new_${i}`;
    }
    const user = await openJsonCompareWithPayloads(JSON.stringify(baseObj), JSON.stringify(compObj));

    const results = screen.getByRole('region', { name: /diff results/i });
    const table = within(results).getByRole('table', { name: /record diff table/i });
    const scrollContainer = table.parentElement!;

    expect(scrollContainer).toHaveClass('max-h-[540px]', 'overflow-auto');
    expect(within(table).getAllByRole('listitem')).toHaveLength(100);

    await user.click(within(table).getByRole('button', { name: /show next 50/i }));
    expect(within(table).getAllByRole('listitem')).toHaveLength(150);
    expect(scrollContainer).not.toContainElement(within(results).getByText('Rows 1–1 of 1'));
  });
});

describe('JSON Compare: Long field path and value wrapping (#31)', () => {
  beforeEach(setupCompareApiMocks);

  it('wraps long dot-paths and before/after values inside Field Changes while preserving overflow-auto fallback', async () => {
    const longBefore = 'https://example.com/very/long/unbroken/baseline/endpoint/1234567890abcdef';
    const longAfter = 'https://example.com/very/long/unbroken/comparison/endpoint/fedcba0987654321';
    const longPath =
      'organization.international.billing.wire_transfer_instruction_configuration_identifier';

    const base = [{ id: 'ORD-1', organization: { international: { billing: { wire_transfer_instruction_configuration_identifier: longBefore } } } }];
    const comp = [{ id: 'ORD-1', organization: { international: { billing: { wire_transfer_instruction_configuration_identifier: longAfter } } } }];
    await openJsonCompareWithPayloads(JSON.stringify(base), JSON.stringify(comp));

    const results = screen.getByRole('region', { name: /diff results/i });
    const table = within(results).getByRole('table', { name: /record diff table/i });
    expect(table.parentElement).toHaveClass('overflow-auto');

    const item = within(table).getByRole('listitem');
    expect(item.closest('td')).toHaveClass('min-w-0');
    expect(item).toHaveClass('min-w-0', 'flex-wrap');
    expect(item.closest('div')).toHaveClass('min-w-0');

    expect(within(item).getByText(longPath)).toHaveClass('min-w-0', 'break-all');
    expect(within(item).getByText(`"${longBefore}"`)).toHaveClass('min-w-0', 'break-all');
    expect(within(item).getByText(`"${longAfter}"`)).toHaveClass('min-w-0', 'break-all');
  });
});
