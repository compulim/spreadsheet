import { createZip, readZip } from '../zip.ts';
import { SpreadsheetChangeEvent, Spreadsheet } from '@compulim/spreadsheet';
import { WorksheetEvent } from './WorksheetEvent.ts';
import { MAX_WORKSHEET_NAME_LENGTH, MAX_WORKSHEETS } from './constants.ts';
import { sanitizeWorksheetName, validateWorksheetName } from './private/worksheetName.ts';

/**
 * A workbook with up to 50 worksheets, created by the workbook.
 *
 * Re-dispatches `change` (`SpreadsheetChangeEvent`) from all of its worksheets, and dispatches
 * `worksheetadd`, `worksheetremove` and `worksheetrename` (`WorksheetEvent`).
 */
class Workbook extends EventTarget {
  #worksheets: Spreadsheet[] = [];

  #names: Map<Spreadsheet, string> = new Map();

  #handleChange = (event: Event): void => {
    // Canceling the re-dispatched event cancels the transaction of the worksheet.
    this.dispatchEvent(new SpreadsheetChangeEvent('change', event as SpreadsheetChangeEvent)) || event.preventDefault();
  };

  get worksheets(): Spreadsheet[] {
    return [...this.#worksheets];
  }

  indexOf(worksheet: Spreadsheet): number {
    return this.#worksheets.indexOf(worksheet);
  }

  /**
   * Finds a worksheet by name (case-insensitive) or by index.
   */
  getWorksheet(nameOrIndex: string | number): Spreadsheet | undefined {
    if (typeof nameOrIndex === 'number') {
      return this.#worksheets[nameOrIndex];
    }

    const lowerName = nameOrIndex.toLowerCase();

    return this.#worksheets.find(worksheet => this.#names.get(worksheet)?.toLowerCase() === lowerName);
  }

  /**
   * Returns the name of a worksheet in this workbook, or `undefined` if it does not belong to this workbook.
   */
  getWorksheetName(worksheet: Spreadsheet): string | undefined {
    return this.#names.get(worksheet);
  }

  #assertName(name: string, except?: Spreadsheet): void {
    const error = validateWorksheetName(name);

    if (error) {
      throw new TypeError(error);
    }

    const existing = this.getWorksheet(name);

    if (existing && existing !== except) {
      throw new TypeError(`A sheet named "${name}" already exists.`);
    }
  }

  /**
   * Renames a worksheet. Dispatches `worksheetrename` if changed.
   */
  renameWorksheet(worksheet: Spreadsheet, name: string): void {
    const previousName = this.#names.get(worksheet);

    if (previousName === undefined) {
      throw new RangeError('Worksheet not found.');
    } else if (name === previousName) {
      return;
    }

    this.#assertName(name, worksheet);
    this.#names.set(worksheet, name);

    this.dispatchEvent(
      new WorksheetEvent('worksheetrename', { worksheet, index: this.indexOf(worksheet), previousName })
    );
  }

  /**
   * Returns an unused name, based on `base`.
   */
  getUniqueWorksheetName(base?: string): string {
    if (base === undefined) {
      for (let index = this.#worksheets.length + 1; ; index++) {
        if (!this.getWorksheet(`Sheet${index}`)) {
          return `Sheet${index}`;
        }
      }
    }

    const name = sanitizeWorksheetName(base);

    if (!this.getWorksheet(name)) {
      return name;
    }

    for (let index = 2; ; index++) {
      const suffix = ` (${index})`;
      const candidate = name.slice(0, MAX_WORKSHEET_NAME_LENGTH - suffix.length) + suffix;

      if (!this.getWorksheet(candidate)) {
        return candidate;
      }
    }
  }

  /**
   * Adds a new worksheet.
   *
   * @param name Name of the worksheet, default to an unused name.
   * @param index Position of the worksheet, default to the end.
   */
  addWorksheet(name: string = this.getUniqueWorksheetName(), index: number = this.#worksheets.length): Spreadsheet {
    if (this.#worksheets.length >= MAX_WORKSHEETS) {
      throw new RangeError(`A workbook cannot have more than ${MAX_WORKSHEETS} sheets.`);
    }

    this.#assertName(name);

    index = Math.max(0, Math.min(index, this.#worksheets.length));

    const worksheet = new Spreadsheet();

    this.#names.set(worksheet, name);
    this.#worksheets.splice(index, 0, worksheet);
    worksheet.addEventListener('change', this.#handleChange);

    this.dispatchEvent(new WorksheetEvent('worksheetadd', { worksheet, index }));

    return worksheet;
  }

  /**
   * Removes a worksheet.
   */
  removeWorksheet(worksheetOrIndex: Spreadsheet | number): Spreadsheet {
    const index = typeof worksheetOrIndex === 'number' ? worksheetOrIndex : this.#worksheets.indexOf(worksheetOrIndex);
    const worksheet = this.#worksheets[index];

    if (!worksheet) {
      throw new RangeError('Worksheet not found.');
    }

    this.#worksheets.splice(index, 1);
    this.#names.delete(worksheet);
    worksheet.removeEventListener('change', this.#handleChange);

    this.dispatchEvent(new WorksheetEvent('worksheetremove', { worksheet, index }));

    return worksheet;
  }

  /**
   * Saves all worksheets as CSV files (named `<sheet name>.csv`) into a ZIP file.
   */
  async toZip(): Promise<Uint8Array> {
    const encoder = new TextEncoder();

    return createZip(
      this.#worksheets.map(worksheet => ({
        name: `${this.#names.get(worksheet)}.csv`,
        // Byte order mark so Excel recognizes the CSV file as UTF-8.
        data: encoder.encode(`\ufeff${worksheet.toCSV()}`)
      }))
    );
  }

  /**
   * Loads a workbook from a ZIP file containing CSV files, one worksheet per CSV file (in the order stored in the ZIP).
   */
  static async fromZip(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
    const decoder = new TextDecoder();
    const workbook = new Workbook();

    for (const { name, data: content } of await readZip(data)) {
      const fileName = name.split('/').pop() || '';

      if (!/\.csv$/i.test(fileName) || name.startsWith('__MACOSX/') || fileName.startsWith('._')) {
        continue;
      }

      if (workbook.#worksheets.length >= MAX_WORKSHEETS) {
        break;
      }

      workbook
        .addWorksheet(workbook.getUniqueWorksheetName(fileName.replace(/\.csv$/i, '')))
        .edit(edit => edit.loadCSV(decoder.decode(content)));
    }

    return workbook;
  }
}

export { Workbook };
