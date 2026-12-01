import { Spreadsheet, type SpreadsheetCSVFiles } from '../index.ts';

const spreadsheet = new Spreadsheet();

const values: string = spreadsheet.toCSV();
const valuesWithFalse: string = spreadsheet.toCSV({ multiple: false });
const files: SpreadsheetCSVFiles = spreadsheet.toCSV({ multiple: true });
const filesOrValues: string | SpreadsheetCSVFiles = spreadsheet.toCSV({ multiple: Math.random() > 0.5 });

// @ts-expect-error Type 'SpreadsheetCSVFiles' is not assignable to type 'string'.
const filesAsString: string = spreadsheet.toCSV({ multiple: true });

const fromValues: Spreadsheet = Spreadsheet.fromCSV('a,b');
const fromFiles: Spreadsheet = Spreadsheet.fromCSV({ values: 'a,b', borders: 'top' });

// @ts-expect-error Type 'number' is not assignable to type 'string'.
Spreadsheet.fromCSV({ values: 1 });

const fromFilesWithMerges: Spreadsheet = Spreadsheet.fromCSV({ values: 'a,b', merges: '2x1,-' });
const merges: string = files.merges;

const fromFilesWithColumnWidths: Spreadsheet = Spreadsheet.fromCSV({ values: 'a,b', columnWidths: '100,50' });

// @ts-expect-error Property 'values' is missing in type '{ borders: string; }'
Spreadsheet.fromCSV({ borders: 'top' });

export {
  files,
  filesAsString,
  filesOrValues,
  fromFiles,
  fromFilesWithColumnWidths,
  fromFilesWithMerges,
  fromValues,
  merges,
  values,
  valuesWithFalse
};
