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
  id: 'schema-1',
  name: 'Regional Catalog',
  fields: [
    { path: 'region', type: 'string', required: false, default: null },
    { path: 'category', type: 'string', required: false, default: null },
    { path: 'sku', type: 'string', required: true, default: null },
  ],
  created_at: '2026-12-03T00:00:00Z',
  updated_at: '2026-12-03T00:00:00Z',
};

const WORKBOOK: UploadedSourceFile = {
  upload_id: 'upload-merged',
  filename: 'regional_catalog.xlsx',
  sheets: [
    { name: 'Catalog', row_count: 6 },
    { name: 'Archive', row_count: 3 },
  ],
};

const REGION_A2_A3: MergedRegion = {
  id: 'A2:A3',
  min_row: 2,
  max_row: 3,
  min_col: 1,
  max_col: 1,
  direction: 'vertical',
  anchor_value: 'EMEA',
  column_header: 'Region',
};

const REGION_B2_B3: MergedRegion = {
  id: 'B2:B3',
  min_row: 2,
  max_row: 3,
  min_col: 2,
  max_col: 2,
  direction: 'vertical',
  anchor_value: 'Audio',
  column_header: 'Category',
};

const REGION_A4_A5: MergedRegion = {
  id: 'A4:A5',
  min_row: 4,
  max_row: 5,
  min_col: 1,
  max_col: 1,
  direction: 'vertical',
  anchor_value: 'APAC',
  column_header: 'Region',
};

const REGION_A6_C6: MergedRegion = {
  id: 'A6:C6',
  min_row: 6,
  max_row: 6,
  min_col: 1,
  max_col: 3,
  direction: 'horizontal',
  anchor_value: '--- END OF SECTION ---',
  column_header: 'Region',
};

const PREVIEW_CATALOG: SheetPreview = {
  upload_id: 'upload-merged',
  sheet: 'Catalog',
  header_row: 1,
  headers: ['Region', 'Category', 'SKU'],
  raw_rows: [
    { row_number: 1, cells: ['Region', 'Category', 'SKU'] },
    { row_number: 2, cells: ['EMEA', 'Audio', 'SKU-1'] },
    { row_number: 3, cells: [null, null, 'SKU-2'] },
    { row_number: 4, cells: ['APAC', 'Video', 'SKU-3'] },
    { row_number: 5, cells: [null, 'Video', 'SKU-4'] },
    { row_number: 6, cells: ['--- END OF SECTION ---', null, null] },
  ],
  total_rows: 5,
  total_sheet_rows: 6,
  page: 1,
  page_size: 50,
  merged_regions: [REGION_A2_A3, REGION_B2_B3, REGION_A4_A5, REGION_A6_C6],
};

const PREVIEW_ARCHIVE: SheetPreview = {
  upload_id: 'upload-merged',
  sheet: 'Archive',
  header_row: 1,
  headers: ['Region', 'SKU'],
  raw_rows: [
    { row_number: 1, cells: ['Region', 'SKU'] },
    { row_number: 2, cells: ['LATAM', 'OLD-1'] },
    { row_number: 3, cells: [null, 'OLD-2'] },
  ],
  total_rows: 2,
  total_sheet_rows: 3,
  page: 1,
  page_size: 50,
  merged_regions: [
    {
      id: 'A2:A3',
      min_row: 2,
      max_row: 3,
      min_col: 1,
      max_col: 1,
      direction: 'vertical',
      anchor_value: 'LATAM',
      column_header: 'Region',
    },
  ],
};

describe('Merge Fill Rules confirmation workflow, overrides & Step 2 gating (#13)', () => {
  beforeEach(() => {
    vi.resetAllMocks();
    localStorage.clear();
    mockedApi.listSchemas.mockResolvedValue([SCHEMA]);
    mockedApi.matchProfiles.mockResolvedValue([]);
  });

  async function uploadWorkbookInStep2(user: ReturnType<typeof userEvent.setup>) {
    render(<App />);
    await screen.findByDisplayValue('Regional Catalog');
    await user.click(screen.getByRole('button', { name: /2\.\s*upload & tables/i }));

    const fileInput = screen.getByLabelText(/upload \.xlsx source files/i);
    const file = new File(['xlsx'], 'regional_catalog.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await user.upload(fileInput, file);
    await screen.findByTestId('merge-confirmation-banner');
  }

  it('displays amber Merge Fill Rule banner distinguishing vertical/horizontal merges, gates Next Step across selected Source Tables with left-rail count badges, and visually distinguishes confirmed filled cells with zero server round-trips', async () => {
    mockedApi.uploadSourceFile.mockResolvedValueOnce(WORKBOOK);
    mockedApi.previewSheet
      .mockResolvedValueOnce(PREVIEW_CATALOG)
      .mockResolvedValueOnce(PREVIEW_ARCHIVE);

    const user = userEvent.setup();
    await uploadWorkbookInStep2(user);

    const banner = screen.getByTestId('merge-confirmation-banner');
    expect(banner.style.backgroundColor).toBe('var(--ms-warning-soft)');
    expect(banner).toHaveTextContent(/4 unconfirmed merged regions/i);
    expect(banner).toHaveTextContent(/3 vertical, 1 horizontal/i);

    // Distinct Vertical & Horizontal policy control groups
    const verticalGroup = within(banner).getByRole('group', { name: /vertical merged cells policy/i });
    const horizontalGroup = within(banner).getByRole('group', { name: /horizontal merged cells policy/i });
    expect(within(verticalGroup).getByRole('button', { name: /fill down/i })).toBeInTheDocument();
    expect(within(verticalGroup).getByRole('button', { name: /keep blank/i })).toBeInTheDocument();
    expect(within(horizontalGroup).getByRole('button', { name: /ignore row/i })).toBeInTheDocument();
    expect(within(horizontalGroup).getByRole('button', { name: /fill across/i })).toBeInTheDocument();
    expect(within(horizontalGroup).getByRole('button', { name: /keep blank/i })).toBeInTheDocument();

    // Left rail displays unconfirmed count badge (4) on Catalog and Next Step is gated
    expect(screen.getByTitle('4 unconfirmed merged region(s)')).toHaveTextContent('4');
    const nextStepBtn = screen.getByRole('button', { name: /next step/i });
    expect(nextStepBtn).toBeDisabled();

    const previewCallsBeforeConfirm = mockedApi.previewSheet.mock.calls.length;

    // Confirm vertical merges as Fill down
    await user.click(within(verticalGroup).getByRole('button', { name: /fill down/i }));

    // Zero-latency client-side evaluation: no extra previewSheet call
    expect(mockedApi.previewSheet).toHaveBeenCalledTimes(previewCallsBeforeConfirm);

    // Non-anchor filled cell is visually distinct (italic, primary-soft) from anchor cell (normal, V badge)
    const filledCells = screen.getAllByTitle('EMEA · Merged A2:A3 (fill)');
    expect(filledCells).toHaveLength(2);
    const [anchorCell, followerCell] = filledCells;
    expect(anchorCell).toHaveStyle({ fontStyle: 'normal' });
    expect(within(anchorCell).getByText('V')).toBeInTheDocument();

    expect(followerCell).toHaveTextContent('EMEA');
    expect(followerCell.style.backgroundColor).toBe('var(--ms-primary-soft)');
    expect(followerCell.style.fontStyle).toBe('italic');
    expect(within(followerCell).queryByText('V')).not.toBeInTheDocument();

    // Banner & left-rail badge now reflect only 1 remaining unconfirmed horizontal region; Next Step still disabled
    expect(banner).toHaveTextContent(/1 unconfirmed merged region/i);
    expect(banner).toHaveTextContent(/1 horizontal/i);
    expect(screen.getByTitle('1 unconfirmed merged region(s)')).toHaveTextContent('1');
    expect(nextStepBtn).toBeDisabled();

    // Confirm horizontal merges as Ignore row -> Catalog fully confirmed, Next Step unlocks
    await user.click(within(horizontalGroup).getByRole('button', { name: /ignore row/i }));

    expect(banner.style.backgroundColor).toBe('var(--ms-success-soft)');
    expect(banner).toHaveTextContent(/merge fill rules confirmed/i);
    expect(screen.queryByTitle(/unconfirmed merged region\(s\)/)).not.toBeInTheDocument();
    expect(nextStepBtn).toBeEnabled();

    // Row 6 horizontal banner is marked ignored in preview
    const row6Cell = screen.getByTitle('--- END OF SECTION --- · Merged A6:C6 (ignore_row)');
    const row6 = row6Cell.closest('tr');
    expect(row6).toHaveAttribute('data-ignored-row', 'true');
    expect(within(row6!).getByText('Banner')).toBeInTheDocument();

    // Selecting a second Source Table with unconfirmed merges re-gates Next Step until confirmed
    const archiveCheckbox = screen.getByRole('checkbox', {
      name: /include archive from regional_catalog\.xlsx/i,
    });
    await user.click(archiveCheckbox);

    await waitFor(() => {
      expect(screen.getByTitle('1 unconfirmed merged region(s)')).toHaveTextContent('1');
    });
    expect(nextStepBtn).toBeDisabled();

    // Confirm Archive vertical merges as Keep blank -> Next Step unlocks again
    const archiveBanner = screen.getByTestId('merge-confirmation-banner');
    await user.click(within(archiveBanner).getByRole('button', { name: /keep blank/i }));

    expect(nextStepBtn).toBeEnabled();
    expect(screen.queryByTitle(/unconfirmed merged region\(s\)/)).not.toBeInTheDocument();
  });

  it('applies per-column and per-region override precedence in Step 2 preview with zero latency', async () => {
    mockedApi.uploadSourceFile.mockResolvedValueOnce(WORKBOOK);
    mockedApi.previewSheet.mockResolvedValueOnce(PREVIEW_CATALOG);

    const user = userEvent.setup();
    await uploadWorkbookInStep2(user);

    const banner = screen.getByTestId('merge-confirmation-banner');
    const verticalGroup = within(banner).getByRole('group', { name: /vertical merged cells policy/i });
    const horizontalGroup = within(banner).getByRole('group', { name: /horizontal merged cells policy/i });

    // Confirm defaults: vertical=fill, horizontal=keep_blank
    await user.click(within(verticalGroup).getByRole('button', { name: /fill down/i }));
    await user.click(within(horizontalGroup).getByRole('button', { name: /keep blank/i }));

    const previewCallsAfterDefaults = mockedApi.previewSheet.mock.calls.length;

    // Expand Overrides panel
    await user.click(within(banner).getByRole('button', { name: /overrides/i }));

    // Per-column override: set Region -> keep_blank (overrides vertical default for A2:A3 and A4:A5)
    const regionColSelect = within(banner).getByLabelText(/merge fill rule for column region/i);
    await user.selectOptions(regionColSelect, 'keep_blank');

    // A2:A3 follower is now blank (keep_blank), while B2:B3 (Category) stays filled from default
    expect(screen.getByTitle('(empty) · Merged A2:A3 (keep_blank)')).toHaveTextContent('—');
    expect(screen.getAllByTitle('Audio · Merged B2:B3 (fill)')).toHaveLength(2);

    // Per-region override: set A4:A5 -> fill (overrides Region column override)
    const regionA4A5Select = within(banner).getByLabelText(/override merge region a4:a5/i);
    await user.selectOptions(regionA4A5Select, 'fill');

    // A4:A5 follower cell is filled in italic primary-soft while A2:A3 remains blank
    const apacCells = screen.getAllByTitle('APAC · Merged A4:A5 (fill)');
    expect(apacCells).toHaveLength(2);
    expect(apacCells[1].style.backgroundColor).toBe('var(--ms-primary-soft)');
    expect(apacCells[1].style.fontStyle).toBe('italic');
    expect(screen.getByTitle('(empty) · Merged A2:A3 (keep_blank)')).toHaveTextContent('—');

    // Per-region override on horizontal merge A6:C6 -> ignore_row
    const regionA6C6Select = within(banner).getByLabelText(/override merge region a6:c6/i);
    await user.selectOptions(regionA6C6Select, 'ignore_row');
    expect(
      screen.getByTitle('--- END OF SECTION --- · Merged A6:C6 (ignore_row)').closest('tr'),
    ).toHaveAttribute('data-ignored-row', 'true');

    // Zero additional server preview calls
    expect(mockedApi.previewSheet).toHaveBeenCalledTimes(previewCallsAfterDefaults);
  });

  it('passes confirmed Merge Fill Rules into Step 3 live Row 1 preview and renders the merged sample value', async () => {
    mockedApi.uploadSourceFile.mockResolvedValueOnce(WORKBOOK);
    mockedApi.previewSheet.mockResolvedValueOnce(PREVIEW_CATALOG);

    const step3PreviewResponse: TransformPreviewResponse = {
      records: [{ region: 'EMEA', category: 'Audio', sku: 'SKU-1' }],
      total_rows: 4,
      valid_rows: 4,
      invalid_rows: 0,
      ignored_count: 1,
      ignored_rows: [],
      page: 1,
      page_size: 1,
      errors: [],
      field_error_summary: {},
    };
    mockedApi.previewTransform.mockResolvedValue(step3PreviewResponse);

    const user = userEvent.setup();
    await uploadWorkbookInStep2(user);

    const banner = screen.getByTestId('merge-confirmation-banner');
    await user.click(
      within(within(banner).getByRole('group', { name: /vertical merged cells policy/i })).getByRole(
        'button',
        { name: /fill down/i },
      ),
    );
    await user.click(
      within(within(banner).getByRole('group', { name: /horizontal merged cells policy/i })).getByRole(
        'button',
        { name: /ignore row/i },
      ),
    );

    // Advance to Step 3 via unlocked Next Step button
    const nextStepBtn = screen.getByRole('button', { name: /next step/i });
    expect(nextStepBtn).toBeEnabled();
    await user.click(nextStepBtn);

    // Verify Step 3 calls previewTransform with the confirmed merge_rules
    await waitFor(() => {
      expect(mockedApi.previewTransform).toHaveBeenCalledWith(
        expect.objectContaining({
          schema_id: 'schema-1',
          page: 1,
          page_size: 1,
          tables: [
            expect.objectContaining({
              upload_id: 'upload-merged',
              sheet: 'Catalog',
              merge_rules: {
                default_vertical: 'fill',
                default_horizontal: 'ignore_row',
                column_overrides: {},
                region_overrides: {},
              },
            }),
          ],
        }),
      );
    });

    // Live Row 1 sample preview displays the merged/filled region value
    expect(await screen.findByText('EMEA')).toBeInTheDocument();
  });

  it('guards resolveMergeAction and MergeConfirmationBanner against prototype-chain lookups and dangerous override keys', async () => {
    const { resolveMergeAction, sanitizeMergeOverrides } = await import('../utils/tableCleanup');
    const { MergeConfirmationBanner } = await import('../components/MergeConfirmationBanner');

    const rulesWithEmptyOverrides = {
      default_vertical: 'fill' as const,
      default_horizontal: 'ignore_row' as const,
      column_overrides: {},
      region_overrides: {},
    };

    // Prototype-chain keys like toString / valueOf / constructor / __proto__ / prototype must NOT hit Object.prototype
    expect(
      resolveMergeAction(
        {
          id: 'toString',
          min_row: 2,
          max_row: 3,
          min_col: 1,
          max_col: 1,
          direction: 'vertical',
          anchor_value: 'X',
          column_header: 'valueOf',
        },
        rulesWithEmptyOverrides,
      ),
    ).toBe('fill');

    // Even if parsed JSON creates own __proto__/constructor/prototype keys, they must be ignored
    const craftedRules = {
      default_vertical: 'keep_blank' as const,
      default_horizontal: 'ignore_row' as const,
      column_overrides: JSON.parse('{"__proto__":"fill","constructor":"fill","prototype":"fill","SafeCol":"fill"}'),
      region_overrides: JSON.parse('{"__proto__":"fill","constructor":"fill","prototype":"fill","A2:A3":"fill"}'),
    };

    expect(
      resolveMergeAction(
        {
          id: '__proto__',
          min_row: 2,
          max_row: 3,
          min_col: 1,
          max_col: 1,
          direction: 'vertical',
          anchor_value: 'X',
          column_header: 'constructor',
        },
        craftedRules,
      ),
    ).toBe('keep_blank');

    expect(
      resolveMergeAction(
        {
          id: 'prototype',
          min_row: 2,
          max_row: 3,
          min_col: 1,
          max_col: 1,
          direction: 'vertical',
          anchor_value: 'X',
          column_header: 'prototype',
        },
        craftedRules,
      ),
    ).toBe('keep_blank');

    expect(
      resolveMergeAction(
        {
          id: 'A2:A3',
          min_row: 2,
          max_row: 3,
          min_col: 1,
          max_col: 1,
          direction: 'vertical',
          anchor_value: 'X',
          column_header: 'SafeCol',
        },
        craftedRules,
      ),
    ).toBe('fill');

    const sanitized = sanitizeMergeOverrides(craftedRules.column_overrides);
    expect(Object.keys(sanitized)).toEqual(['SafeCol']);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();

    // MergeConfirmationBanner safely renders regions with prototype/dangerous keys without throwing or emitting dangerous overrides
    const onChange = vi.fn();
    const user = userEvent.setup();
    render(
      <MergeConfirmationBanner
        mergedRegions={[
          {
            id: 'constructor',
            min_row: 2,
            max_row: 3,
            min_col: 1,
            max_col: 1,
            direction: 'vertical',
            anchor_value: 'Val',
            column_header: '__proto__',
          },
          {
            id: 'toString',
            min_row: 4,
            max_row: 5,
            min_col: 2,
            max_col: 2,
            direction: 'vertical',
            anchor_value: 'Val2',
            column_header: 'toString',
          },
        ]}
        mergeRules={rulesWithEmptyOverrides}
        onChange={onChange}
      />,
    );

    await user.click(screen.getByRole('button', { name: /overrides/i }));
    expect(screen.queryByLabelText(/merge fill rule for column __proto__/i)).not.toBeInTheDocument();
    const toStringColSelect = screen.getByLabelText(/merge fill rule for column tostring/i) as HTMLSelectElement;
    expect(toStringColSelect.value).toBe('inherit');
    const constructorRegionSelect = screen.getByLabelText(/override merge region constructor/i) as HTMLSelectElement;
    expect(constructorRegionSelect.value).toBe('inherit');
    expect(constructorRegionSelect).toBeDisabled();
    expect(onChange).not.toHaveBeenCalled();
  });

  it('validates actions at runtime in updateMergeOverrides, extracts safe headers via getMergedColumnHeaders, and memoizes Step 2 cleanup hooks', async () => {
    const { getMergedColumnHeaders, updateMergeOverrides } = await import('../utils/tableCleanup');
    const typeSafeAction = 'invalid_action' as unknown as 'fill';
    const nextOverrides = updateMergeOverrides({ Region: 'fill' }, 'Category', typeSafeAction);
    expect(nextOverrides).toEqual({ Region: 'fill' });

    const headers = getMergedColumnHeaders([
      REGION_A2_A3,
      REGION_A4_A5,
      REGION_B2_B3,
      { ...REGION_A2_A3, id: 'C2:C3', column_header: '__proto__' },
      { ...REGION_A2_A3, id: 'D2:D3', column_header: '' },
    ]);
    expect(headers).toEqual(['Region', 'Category']);

    const { renderHook } = await import('@testing-library/react');
    const { useTableCleanupRules } = await import('../hooks/useTableCleanupRules');
    const { useStep2ProfileAutoMatch } = await import('../hooks/useStep2ProfileAutoMatch');

    const noopUpdateTable = vi.fn();
    const noopHeaderChange = vi.fn();
    const noopMergeChange = vi.fn();
    const emptyRegions: MergedRegion[] = [];

    const cleanupHook = renderHook(() =>
      useTableCleanupRules({
        focusedTableId: null,
        focusedTable: null,
        preview: null,
        mergedRegions: emptyRegions,
        maxColumns: 0,
        updateFocusedTable: noopUpdateTable,
        onHeaderRowChange: noopHeaderChange,
      }),
    );
    const firstCleanupRef = cleanupHook.result.current;
    cleanupHook.rerender();
    expect(cleanupHook.result.current).toBe(firstCleanupRef);

    const autoMatchHook = renderHook(() =>
      useStep2ProfileAutoMatch({
        selectedSchemaId: null,
        focusedTableId: null,
        isFocusedTableSelected: false,
        previewHeaders: null,
        updateFocusedTable: noopUpdateTable,
        onMergeRulesChange: noopMergeChange,
      }),
    );
    const firstAutoMatchRef = autoMatchHook.result.current;
    autoMatchHook.rerender();
    expect(autoMatchHook.result.current).toBe(firstAutoMatchRef);
  });
});

