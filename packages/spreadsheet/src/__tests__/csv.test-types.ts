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

export { files, filesAsString, filesOrValues, fromFiles, fromValues, values, valuesWithFalse };
