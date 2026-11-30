import { useEffect, useRef } from 'react';
import type { Spreadsheet } from '@compulim/spreadsheet';

type SheetBarTab = {
  name: string;
  spreadsheet: Spreadsheet;
};

function SheetBar({
  activeSpreadsheet,
  canAdd,
  onActivate,
  onAdd,
  onDelete,
  onRename,
  tabs
}: {
  activeSpreadsheet: Spreadsheet | undefined;
  canAdd: boolean;
  onActivate: (spreadsheet: Spreadsheet) => void;
  onAdd: () => void;
  onDelete: (spreadsheet: Spreadsheet) => void;
  onRename: (spreadsheet: Spreadsheet) => void;
  tabs: readonly SheetBarTab[];
}) {
  const tabListRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    tabListRef.current
      ?.querySelector('[aria-selected="true"]')
      ?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }, [activeSpreadsheet, tabs.length]);

  return (
    <div className="sheet-bar">
      <button
        aria-label="Add sheet"
        className="sheet-bar__add"
        disabled={!canAdd}
        onClick={onAdd}
        title="Add sheet"
        type="button"
      >
        +
      </button>
      <div aria-label="Sheets" className="sheet-bar__tabs" ref={tabListRef} role="tablist">
        {tabs.map(({ name, spreadsheet }) => (
          <div
            aria-selected={spreadsheet === activeSpreadsheet}
            className="sheet-tab"
            key={name}
            onClick={() => onActivate(spreadsheet)}
            onDoubleClick={() => onRename(spreadsheet)}
            role="tab"
            title="Click to select, double-click to rename"
          >
            <span>{name}</span>
            {tabs.length > 1 && (
              <button
                aria-label={`Delete sheet ${name}`}
                className="sheet-tab__close"
                onClick={event => {
                  event.stopPropagation();
                  onDelete(spreadsheet);
                }}
                title={`Delete "${name}"`}
                type="button"
              >
                ×
              </button>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

export { SheetBar, type SheetBarTab };
