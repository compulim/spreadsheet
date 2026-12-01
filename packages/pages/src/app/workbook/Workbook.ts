import { createZip, readZip } from '../zip.ts';
import { SpreadsheetInputEvent, Spreadsheet } from '@compulim/spreadsheet';
import { SpreadsheetEvent } from './SpreadsheetEvent.ts';
import { MAX_SPREADSHEET_NAME_LENGTH, MAX_SPREADSHEETS } from './constants.ts';
import { groupCSVFiles, toCSVZipEntries } from './private/csvZipEntries.ts';
import { sanitizeSpreadsheetName, validateSpreadsheetName } from './private/spreadsheetName.ts';

/**
 * A workbook with up to 50 spreadsheets, created by the workbook.
 *
 * Re-dispatches `beforeinput` and `input` (`SpreadsheetInputEvent`) from all of its spreadsheets, and dispatches
 * `spreadsheetadd`, `spreadsheetremove` and `spreadsheetrename` (`SpreadsheetEvent`).
 */
class Workbook extends EventTarget {
  #spreadsheets: Spreadsheet[] = [];

  #names: Map<Spreadsheet, string> = new Map();

  #handleInput = (event: Event): void => {
    // Canceling the re-dispatched `beforeinput` event cancels the transaction of the spreadsheet.
    this.dispatchEvent(new SpreadsheetInputEvent(event.type, event as SpreadsheetInputEvent)) || event.preventDefault();
  };

  get spreadsheets(): Spreadsheet[] {
    return [...this.#spreadsheets];
  }

  indexOf(spreadsheet: Spreadsheet): number {
    return this.#spreadsheets.indexOf(spreadsheet);
  }

  /**
   * Finds a spreadsheet by name (case-insensitive) or by index.
   */
  getSpreadsheet(nameOrIndex: string | number): Spreadsheet | undefined {
    if (typeof nameOrIndex === 'number') {
      return this.#spreadsheets[nameOrIndex];
    }

    const lowerName = nameOrIndex.toLowerCase();

    return this.#spreadsheets.find(spreadsheet => this.#names.get(spreadsheet)?.toLowerCase() === lowerName);
  }

  /**
   * Returns the name of a spreadsheet in this workbook, or `undefined` if it does not belong to this workbook.
   */
  getSpreadsheetName(spreadsheet: Spreadsheet): string | undefined {
    return this.#names.get(spreadsheet);
  }

  #assertName(name: string, except?: Spreadsheet): void {
    const error = validateSpreadsheetName(name);

    if (error) {
      throw new TypeError(error);
    }

    const existing = this.getSpreadsheet(name);

    if (existing && existing !== except) {
      throw new TypeError(`A sheet named "${name}" already exists.`);
    }
  }

  /**
   * Renames a spreadsheet. Dispatches `spreadsheetrename` if changed.
   */
  renameSpreadsheet(spreadsheet: Spreadsheet, name: string): void {
    const previousName = this.#names.get(spreadsheet);

    if (previousName === undefined) {
      throw new RangeError('Spreadsheet not found.');
    } else if (name === previousName) {
      return;
    }

    this.#assertName(name, spreadsheet);
    this.#names.set(spreadsheet, name);

    this.dispatchEvent(
      new SpreadsheetEvent('spreadsheetrename', { spreadsheet, index: this.indexOf(spreadsheet), previousName })
    );
  }

  /**
   * Returns an unused name, based on `base`.
   */
  getUniqueSpreadsheetName(base?: string): string {
    if (base === undefined) {
      for (let index = this.#spreadsheets.length + 1; ; index++) {
        if (!this.getSpreadsheet(`Sheet${index}`)) {
          return `Sheet${index}`;
        }
      }
    }

    const name = sanitizeSpreadsheetName(base);

    if (!this.getSpreadsheet(name)) {
      return name;
    }

    for (let index = 2; ; index++) {
      const suffix = ` (${index})`;
      const candidate = name.slice(0, MAX_SPREADSHEET_NAME_LENGTH - suffix.length) + suffix;

      if (!this.getSpreadsheet(candidate)) {
        return candidate;
      }
    }
  }

  /**
   * Adds a new spreadsheet.
   *
   * @param name Name of the spreadsheet, default to an unused name.
   * @param index Position of the spreadsheet, default to the end.
   */
  addSpreadsheet(
    name: string = this.getUniqueSpreadsheetName(),
    index: number = this.#spreadsheets.length
  ): Spreadsheet {
    if (this.#spreadsheets.length >= MAX_SPREADSHEETS) {
      throw new RangeError(`A workbook cannot have more than ${MAX_SPREADSHEETS} sheets.`);
    }

    this.#assertName(name);

    index = Math.max(0, Math.min(index, this.#spreadsheets.length));

    const spreadsheet = new Spreadsheet();

    this.#names.set(spreadsheet, name);
    this.#spreadsheets.splice(index, 0, spreadsheet);
    spreadsheet.addEventListener('beforeinput', this.#handleInput);
    spreadsheet.addEventListener('input', this.#handleInput);

    this.dispatchEvent(new SpreadsheetEvent('spreadsheetadd', { spreadsheet, index }));

    return spreadsheet;
  }

  /**
   * Removes a spreadsheet.
   */
  removeSpreadsheet(spreadsheetOrIndex: Spreadsheet | number): Spreadsheet {
    const index =
      typeof spreadsheetOrIndex === 'number' ? spreadsheetOrIndex : this.#spreadsheets.indexOf(spreadsheetOrIndex);
    const spreadsheet = this.#spreadsheets[index];

    if (!spreadsheet) {
      throw new RangeError('Spreadsheet not found.');
    }

    this.#spreadsheets.splice(index, 1);
    this.#names.delete(spreadsheet);
    spreadsheet.removeEventListener('beforeinput', this.#handleInput);
    spreadsheet.removeEventListener('input', this.#handleInput);

    this.dispatchEvent(new SpreadsheetEvent('spreadsheetremove', { spreadsheet, index }));

    return spreadsheet;
  }

  /**
   * Saves all spreadsheets as CSV files (named `<sheet name>.csv`) into a ZIP file.
   *
   * With `{ multiple: true }`, also saves formattings, borders, merged cells, allowed values and column widths of each
   * spreadsheet as `<sheet name>.formattings.csv`, `<sheet name>.borders.csv`, `<sheet name>.merges.csv`,
   * `<sheet name>.allowedValues.csv` and `<sheet name>.columnWidths.csv`.
   */
  async toZip({ multiple = false }: { multiple?: boolean | undefined } = {}): Promise<Uint8Array> {
    return createZip(
      this.#spreadsheets.flatMap(spreadsheet => toCSVZipEntries(this.#names.get(spreadsheet)!, spreadsheet, multiple))
    );
  }

  /**
   * Loads a workbook from a ZIP file containing CSV files, one spreadsheet per CSV file (in the order stored in the ZIP).
   * `<name>.formattings.csv`, `<name>.borders.csv`, `<name>.merges.csv`, `<name>.allowedValues.csv` and
   * `<name>.columnWidths.csv` next to `<name>.csv` are loaded into the same spreadsheet.
   */
  static async fromZip(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
    const decoder = new TextDecoder();
    const workbook = new Workbook();
    const files: { fileName: string; text: string }[] = [];

    for (const { name, data: content } of await readZip(data)) {
      const fileName = name.split('/').pop() || '';

      if (!/\.csv$/i.test(fileName) || name.startsWith('__MACOSX/') || fileName.startsWith('._')) {
        continue;
      }

      files.push({ fileName, text: decoder.decode(content) });
    }

    for (const { name, csv } of groupCSVFiles(files)) {
      if (workbook.#spreadsheets.length >= MAX_SPREADSHEETS) {
        break;
      }

      workbook.addSpreadsheet(workbook.getUniqueSpreadsheetName(name)).edit(edit => edit.loadCSV(csv));
    }

    return workbook;
  }
}

export { Workbook };
