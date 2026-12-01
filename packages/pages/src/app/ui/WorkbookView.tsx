import { PageLayout } from '@primer/react';
import { useCallback, useEffect, useRef, useState } from 'react';
import type { ChangeEvent } from 'react';
import { download } from '../download.ts';
import { MAX_SPREADSHEETS } from '../workbook/constants.ts';
import { Workbook } from '../workbook/Workbook.ts';
import { SheetBar } from './SheetBar.tsx';
import { useWorkbookContext } from './WorkbookProvider.tsx';
import { SpreadsheetView } from './SpreadsheetView.tsx';
import type { Spreadsheet } from '@compulim/spreadsheet';

const spreadsheetKeys = new WeakMap<Spreadsheet, number>();
let nextSpreadsheetKey = 0;

/** Returns a unique key of the spreadsheet, for remounting `SpreadsheetView`. */
function getSpreadsheetKey(spreadsheet: Spreadsheet): number {
  let key = spreadsheetKeys.get(spreadsheet);

  if (key === undefined) {
    spreadsheetKeys.set(spreadsheet, (key = nextSpreadsheetKey++));
  }

  return key;
}

function createWorkbook() {
  const workbook = new Workbook();

  workbook.addSpreadsheet();

  return workbook;
}

/** A workbook, showing its active spreadsheet with toolbar, and a sheet bar to switch between spreadsheets. */
function WorkbookView() {
  const [workbook, setWorkbookState] = useState(createWorkbook);
  const [activeSpreadsheet, setActiveSpreadsheet] = useState<Spreadsheet | undefined>(() => workbook.spreadsheets[0]);
  /** Bumped when spreadsheets of the workbook are added, removed or renamed. */
  const [tabsRevision, setTabsRevision] = useState(0);

  const { flush } = useWorkbookContext();
  const activeSpreadsheetRef = useRef(activeSpreadsheet);
  const fileInputRef = useRef<HTMLInputElement>(null);

  activeSpreadsheetRef.current = activeSpreadsheet;

  useEffect(() => {
    const handleChange = () => setTabsRevision(revision => revision + 1);

    workbook.addEventListener('spreadsheetadd', handleChange);
    workbook.addEventListener('spreadsheetremove', handleChange);
    workbook.addEventListener('spreadsheetrename', handleChange);

    // Expose for scripting from the browser console, e.g. `app.workbook.spreadsheets[0].edit(edit => edit.setValues(0, 0, [['Hello']]))`.
    Object.assign(globalThis, { app: { workbook } });

    return () => {
      workbook.removeEventListener('spreadsheetadd', handleChange);
      workbook.removeEventListener('spreadsheetremove', handleChange);
      workbook.removeEventListener('spreadsheetrename', handleChange);
    };
  }, [workbook]);

  const replaceWorkbook = useCallback((nextWorkbook: Workbook) => {
    if (!nextWorkbook.spreadsheets.length) {
      nextWorkbook.addSpreadsheet();
    }

    setWorkbookState(nextWorkbook);
    setActiveSpreadsheet(nextWorkbook.spreadsheets[0]);
  }, []);

  const handleOpen = useCallback(() => fileInputRef.current?.click(), []);

  const handleSaveZip = useCallback(
    async (multiple: boolean) => {
      flush();

      try {
        download(
          new Blob([(await workbook.toZip({ multiple })) as BlobPart], { type: 'application/zip' }),
          'workbook.zip'
        );
      } catch (error) {
        alert(`Failed to save workbook: ${(error as Error).message}`);
      }
    },
    [flush, workbook]
  );

  const handleFileChange = useCallback(
    async (event: ChangeEvent<HTMLInputElement>) => {
      const fileInput = event.currentTarget;
      const file = fileInput.files?.[0];

      fileInput.value = '';

      if (!file) {
        return;
      }

      try {
        if (/\.zip$/i.test(file.name) || file.type === 'application/zip') {
          if (!confirm('Opening a ZIP file replaces all sheets in the current workbook. Continue?')) {
            return;
          }

          replaceWorkbook(await Workbook.fromZip(await file.arrayBuffer()));
        } else {
          if (workbook.spreadsheets.length >= MAX_SPREADSHEETS) {
            alert(`A workbook cannot have more than ${MAX_SPREADSHEETS} sheets.`);

            return;
          }

          const name = workbook.getUniqueSpreadsheetName(file.name.replace(/\.csv$/i, ''));
          const text = await file.text();
          const spreadsheet = workbook.addSpreadsheet(name);

          spreadsheet.edit(edit => edit.loadCSV(text));
          setActiveSpreadsheet(spreadsheet);
        }
      } catch (error) {
        alert(`Failed to open "${file.name}": ${(error as Error).message}`);
      }
    },
    [replaceWorkbook, workbook]
  );

  const handleAddSheet = useCallback(() => {
    if (workbook.spreadsheets.length < MAX_SPREADSHEETS) {
      setActiveSpreadsheet(workbook.addSpreadsheet());
    }
  }, [workbook]);

  const handleDeleteSheet = useCallback(
    (spreadsheet: Spreadsheet) => {
      if (
        workbook.spreadsheets.length <= 1 ||
        !confirm(`Delete sheet "${workbook.getSpreadsheetName(spreadsheet)}"?`)
      ) {
        return;
      }

      const index = workbook.indexOf(spreadsheet);

      workbook.removeSpreadsheet(spreadsheet);

      if (activeSpreadsheetRef.current === spreadsheet) {
        setActiveSpreadsheet(workbook.spreadsheets[Math.min(index, workbook.spreadsheets.length - 1)]!);
      }
    },
    [workbook]
  );

  const handleRenameSheet = useCallback(
    (spreadsheet: Spreadsheet) => {
      const name = prompt('Rename sheet', workbook.getSpreadsheetName(spreadsheet));

      if (name === null) {
        return;
      }

      try {
        workbook.renameSpreadsheet(spreadsheet, name.trim());
      } catch (error) {
        alert((error as Error).message);
      }
    },
    [workbook]
  );

  // Re-computed on every render, `tabsRevision` is bumped when spreadsheets are added, removed or renamed.
  void tabsRevision;

  const tabs = workbook.spreadsheets.map(spreadsheet => ({
    name: workbook.getSpreadsheetName(spreadsheet)!,
    spreadsheet
  }));

  return (
    <>
      <input
        accept=".csv,.zip,text/csv,application/zip"
        hidden
        onChange={handleFileChange}
        ref={fileInputRef}
        type="file"
      />
      <PageLayout className="app__layout" columnGap="none" containerWidth="full" padding="none" rowGap="none">
        <PageLayout.Content className="app__content" padding="none" width="full">
          <SpreadsheetView
            // Remounts on switching spreadsheet, to save the previous spreadsheet and load the next one.
            key={activeSpreadsheet && getSpreadsheetKey(activeSpreadsheet)}
            onOpen={handleOpen}
            onSaveZip={handleSaveZip}
            workbook={workbook}
            spreadsheet={activeSpreadsheet}
          />
        </PageLayout.Content>
        <PageLayout.Footer className="app__footer" divider="line" padding="none">
          <SheetBar
            activeSpreadsheet={activeSpreadsheet}
            canAdd={tabs.length < MAX_SPREADSHEETS}
            onActivate={setActiveSpreadsheet}
            onAdd={handleAddSheet}
            onDelete={handleDeleteSheet}
            onRename={handleRenameSheet}
            tabs={tabs}
          />
        </PageLayout.Footer>
      </PageLayout>
    </>
  );
}

export { WorkbookView };
