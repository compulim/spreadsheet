import { createContext, useContext, useMemo, useRef } from 'react';
import type { ReactNode } from 'react';
import type { Spreadsheet, SpreadsheetJSON } from '@compulim/spreadsheet';

type WorkbookContextValue = {
  /** Returns the saved JSON of the spreadsheet, or the JSON of the spreadsheet itself if never saved. */
  getSpreadsheetJSON: (spreadsheet: Spreadsheet) => SpreadsheetJSON;
  /** Saves the JSON of the spreadsheet. */
  setSpreadsheetJSON: (spreadsheet: Spreadsheet, json: SpreadsheetJSON) => void;
  /** Writes all saved JSON back to their spreadsheets. */
  flush: () => void;
};

const WorkbookContext = createContext<WorkbookContextValue | undefined>(undefined);

/** Keeps the JSON of every spreadsheet, saved by spreadsheet views when they are unmounted. */
function WorkbookProvider({ children }: { readonly children?: ReactNode | undefined }) {
  const jsonsRef = useRef<Map<Spreadsheet, SpreadsheetJSON>>(new Map());

  const value = useMemo<WorkbookContextValue>(
    () => ({
      flush: () => {
        for (const [spreadsheet, json] of jsonsRef.current) {
          spreadsheet.edit(edit => edit.loadJSON(json));
        }

        jsonsRef.current.clear();
      },
      getSpreadsheetJSON: spreadsheet => jsonsRef.current.get(spreadsheet) ?? spreadsheet.toJSON(),
      setSpreadsheetJSON: (spreadsheet, json) => void jsonsRef.current.set(spreadsheet, json)
    }),
    []
  );

  return <WorkbookContext.Provider value={value}>{children}</WorkbookContext.Provider>;
}

function useWorkbookContext(): WorkbookContextValue {
  const context = useContext(WorkbookContext);

  if (!context) {
    throw new Error('useWorkbookContext() must be used inside <WorkbookProvider>.');
  }

  return context;
}

export { useWorkbookContext, WorkbookProvider, type WorkbookContextValue };
