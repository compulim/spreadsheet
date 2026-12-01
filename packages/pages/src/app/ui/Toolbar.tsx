import {
  BoldIcon,
  CircleSlashIcon,
  DownloadIcon,
  FileDirectoryOpenFillIcon,
  FileZipIcon,
  ImageIcon,
  ItalicIcon,
  ListUnorderedIcon,
  NumberIcon,
  RedoIcon,
  SplitViewIcon,
  StrikethroughIcon,
  TableIcon,
  TypographyIcon,
  UndoIcon
} from '@primer/octicons-react';
import { ActionBar, ActionList, ActionMenu, SegmentedControl, Text, TextInput, ToggleSwitch } from '@primer/react';
import type { RefObject } from 'react';
import { HIGHLIGHTS } from '../highlights.ts';
import { parseHighlight } from '../highlight.ts';
import type { CellAlign, CellNumberFormat } from '@compulim/spreadsheet';
import { MarkerIcon, UnderlineIcon } from './icons.tsx';

type CellStyle = 'bold' | 'italic' | 'underline' | 'strikethrough';
type BorderPreset = 'left' | 'right' | 'top' | 'bottom' | 'outside' | 'all' | 'none';

type ToolbarState = {
  align: CellAlign | undefined;
  allowedValues: boolean;
  canRedo: boolean;
  canUndo: boolean;
  format: CellNumberFormat | undefined;
  freezePanes: boolean;
  highlight: string | undefined;
  merged: boolean;
  nameBox: string;
  status: string;
  styles: Record<CellStyle, boolean>;
  valueBox: string;
};

type ToolbarActions = {
  editAllowedValues(): void;
  merge(): void;
  open(): void;
  print(): void;
  redo(): void;
  /** Saves the current sheet, `multiple` to save in "multiple CSV files" format (in a ZIP file). */
  saveCSV(multiple: boolean): void;
  /** Saves all sheets in a ZIP file, `multiple` to save in "multiple CSV files" format. */
  saveZip(multiple: boolean): void;
  setAlign(align: CellAlign | undefined): void;
  setBorder(preset: BorderPreset): void;
  setFormat(format: CellNumberFormat | undefined): void;
  setFreezePanes(freezePanes: boolean): void;
  setHighlight(name: string | undefined): void;
  toggleStyle(style: CellStyle): void;
  undo(): void;
  unformat(): void;
};

/** Segments of the alignment control, the first segment is the default (type-based) alignment. */
const ALIGNS = [
  { align: undefined, label: 'Auto', description: 'Align by value type' },
  { align: 'left', label: 'Left', description: 'Align left (Ctrl+L)' },
  { align: 'center', label: 'Center', description: 'Align center (Ctrl+E)' },
  { align: 'right', label: 'Right', description: 'Align right (Ctrl+R)' }
] as const;

const FORMATS: readonly { format: CellNumberFormat | undefined; label: string; description?: string }[] = [
  { format: undefined, label: 'General' },
  { format: 'currency', label: 'Currency', description: 'Accounting' },
  { format: 'percent', label: 'Percentage', description: '1 is 100%' },
  { format: 'date', label: 'Date', description: 'Unix epoch in milliseconds' },
  { format: 'datetime', label: 'Date and time', description: 'Unix epoch in milliseconds' },
  { format: 'duration', label: 'Duration', description: 'Milliseconds' }
];

/** Segments of the marker control, the first segment removes the highlight. */
const MARKERS = [
  { name: undefined, label: 'No highlight', icon: CircleSlashIcon },
  ...HIGHLIGHTS.map(({ label, value }) => {
    const { background, color } = parseHighlight(value) ?? {};

    return { name: value, label, icon: <MarkerIcon background={background} color={color} /> };
  })
];

const BORDERS: readonly { preset: BorderPreset; label: string }[] = [
  { preset: 'left', label: 'Left' },
  { preset: 'right', label: 'Right' },
  { preset: 'top', label: 'Top' },
  { preset: 'bottom', label: 'Bottom' },
  { preset: 'outside', label: 'Surround' },
  { preset: 'all', label: 'Surround and inside' },
  { preset: 'none', label: 'Unset surround and inside' }
];

/**
 * `returnFocusRef` is where focus goes after a menu closes, i.e. the grid.
 */
function Toolbar({
  actions,
  returnFocusRef,
  state
}: {
  actions: ToolbarActions;
  returnFocusRef: RefObject<HTMLElement>;
  state: ToolbarState;
}) {
  const formatLabel = FORMATS.find(({ format }) => format === state.format)?.label ?? 'General';

  return (
    <div className="toolbar">
      <div className="toolbar__row">
        <ActionBar aria-label="Commands" className="toolbar__action-bar" flush size="small">
          <ActionBar.Group>
            <ActionBar.IconButton
              aria-label="Open…"
              description="Open a CSV file (as a new sheet) or a ZIP file of CSV files (as a workbook)"
              icon={FileDirectoryOpenFillIcon}
              onClick={actions.open}
            />
            <ActionBar.Menu
              aria-label="Save sheet"
              icon={DownloadIcon}
              items={[
                { label: 'As CSV file (values only)', onClick: () => actions.saveCSV(false) },
                {
                  label:
                    'As multiple CSV files (values, formattings, borders, merged cells, allowed values and column widths) in a ZIP file',
                  onClick: () => actions.saveCSV(true)
                }
              ]}
              returnFocusRef={returnFocusRef}
              size="small"
            />
            <ActionBar.Menu
              aria-label="Save workbook"
              icon={FileZipIcon}
              items={[
                { label: 'As CSV files (values only) in a ZIP file', onClick: () => actions.saveZip(false) },
                {
                  label:
                    'As multiple CSV files (values, formattings, borders, merged cells, allowed values and column widths) in a ZIP file',
                  onClick: () => actions.saveZip(true)
                }
              ]}
              returnFocusRef={returnFocusRef}
              size="small"
            />
            <ActionBar.IconButton
              aria-label="Print selected cells"
              description="Save the selected cells as a PNG image for printing"
              icon={ImageIcon}
              onClick={actions.print}
            />
          </ActionBar.Group>
          <ActionBar.Divider />
          <ActionBar.Group>
            <ActionBar.IconButton
              aria-label="Undo"
              description="Undo (Ctrl+Z)"
              disabled={!state.canUndo}
              icon={UndoIcon}
              onClick={actions.undo}
            />
            <ActionBar.IconButton
              aria-label="Redo"
              description="Redo (Ctrl+Y)"
              disabled={!state.canRedo}
              icon={RedoIcon}
              onClick={actions.redo}
            />
          </ActionBar.Group>
          <ActionBar.Divider />
          <ActionBar.Group>
            <ActionBar.IconButton
              aria-label="Bold"
              aria-pressed={state.styles.bold}
              description="Bold (Ctrl+B)"
              icon={BoldIcon}
              onClick={() => actions.toggleStyle('bold')}
            />
            <ActionBar.IconButton
              aria-label="Italic"
              aria-pressed={state.styles.italic}
              description="Italic (Ctrl+I)"
              icon={ItalicIcon}
              onClick={() => actions.toggleStyle('italic')}
            />
            <ActionBar.IconButton
              aria-label="Underline"
              aria-pressed={state.styles.underline}
              description="Underline (Ctrl+U)"
              icon={UnderlineIcon}
              onClick={() => actions.toggleStyle('underline')}
            />
            <ActionBar.IconButton
              aria-label="Strikethrough"
              aria-pressed={state.styles.strikethrough}
              icon={StrikethroughIcon}
              onClick={() => actions.toggleStyle('strikethrough')}
            />
          </ActionBar.Group>
          <ActionBar.Divider />
          <ActionBar.Group>
            <ActionBar.Menu
              aria-label="Border"
              icon={TableIcon}
              items={BORDERS.map(({ preset, label }) => ({ label, onClick: () => actions.setBorder(preset) }))}
              returnFocusRef={returnFocusRef}
              // ActionBar.Menu does not inherit the size of ActionBar, a taller button makes every item overflow.
              size="small"
            />
            <ActionBar.IconButton
              aria-label="Merge"
              aria-pressed={state.merged}
              description="Merge the selected cells of each row, click again to unmerge (Ctrl+M)"
              icon={SplitViewIcon}
              onClick={actions.merge}
            />
            <ActionBar.IconButton
              aria-label="Allowed values…"
              aria-pressed={state.allowedValues}
              description="Restrict the selected cells to a list of values, picked from a dropdown"
              icon={ListUnorderedIcon}
              onClick={actions.editAllowedValues}
            />
            <ActionBar.IconButton
              aria-label="Unformat"
              description="Remove all formatting"
              icon={TypographyIcon}
              onClick={actions.unformat}
            />
          </ActionBar.Group>
        </ActionBar>
        <SegmentedControl
          aria-label="Alignment"
          onChange={index => actions.setAlign(ALIGNS[index]!.align)}
          size="small"
        >
          {ALIGNS.map(({ align, description, label }) => (
            <SegmentedControl.Button key={label} selected={align === state.align} title={description}>
              {label}
            </SegmentedControl.Button>
          ))}
        </SegmentedControl>
        <SegmentedControl
          aria-label="Highlight"
          onChange={index => actions.setHighlight(MARKERS[index]!.name)}
          size="small"
        >
          {MARKERS.map(({ icon, label, name }) => (
            <SegmentedControl.IconButton
              aria-label={label}
              icon={icon}
              key={label}
              selected={name === state.highlight}
            />
          ))}
        </SegmentedControl>
        <ActionMenu>
          <ActionMenu.Button aria-label={`Number format: ${formatLabel}`} leadingVisual={NumberIcon} size="small">
            {formatLabel}
          </ActionMenu.Button>
          <ActionMenu.Overlay returnFocusRef={returnFocusRef} width="auto">
            <ActionList selectionVariant="single">
              {FORMATS.map(({ description, format, label }) => (
                <ActionList.Item
                  key={label}
                  onSelect={() => actions.setFormat(format)}
                  selected={format === state.format}
                >
                  {label}
                  {description && <ActionList.Description variant="block">{description}</ActionList.Description>}
                </ActionList.Item>
              ))}
            </ActionList>
          </ActionMenu.Overlay>
        </ActionMenu>
        <div className="toolbar__freeze-panes" title="Freeze header rows and columns, and protect them from changes">
          <Text id="freeze-panes-label" size="small" weight="semibold">
            Freeze panes
          </Text>
          <ToggleSwitch
            aria-labelledby="freeze-panes-label"
            checked={state.freezePanes}
            onChange={actions.setFreezePanes}
            size="small"
          />
        </div>
      </div>
      <div className="toolbar__row">
        <TextInput
          aria-label="Selected cells"
          className="toolbar__name-box"
          readOnly
          size="small"
          value={state.nameBox}
        />
        <TextInput
          aria-label="Value of active cell"
          block
          className="toolbar__value-box"
          readOnly
          size="small"
          value={state.valueBox}
        />
        <Text className="toolbar__status" role="status" size="small">
          {state.status}
        </Text>
      </div>
    </div>
  );
}

export {
  type BorderPreset,
  type CellAlign,
  type CellNumberFormat,
  type CellStyle,
  Toolbar,
  type ToolbarActions,
  type ToolbarState
};
