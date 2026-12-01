import type { Spreadsheet, SpreadsheetCSVFiles, SpreadsheetCSVFilesInput } from '@compulim/spreadsheet';
import type { ZipEntry } from '../../zip.ts';

/** Files saved next to `<sheet name>.csv` in "multiple CSV files" format, e.g. `<sheet name>.borders.csv`. */
const COMPANION_FILE_NAMES = ['formattings', 'borders', 'merges', 'allowedValues', 'columnWidths'] as const;

const COMPANION_FILE_PATTERN = new RegExp(`^(.*)\\.(${COMPANION_FILE_NAMES.join('|')})\\.csv$`, 'iu');

/**
 * Returns the ZIP entries of a spreadsheet: `<name>.csv` with values and, if `multiple`, `<name>.formattings.csv`,
 * `<name>.borders.csv`, `<name>.merges.csv`, `<name>.allowedValues.csv` and `<name>.columnWidths.csv`.
 */
function toCSVZipEntries(name: string, spreadsheet: Spreadsheet, multiple: boolean = false): ZipEntry[] {
  const encoder = new TextEncoder();
  // Byte order mark so Excel recognizes the CSV file as UTF-8.
  const encode = (text: string) => encoder.encode(`\ufeff${text}`);

  if (!multiple) {
    return [{ name: `${name}.csv`, data: encode(spreadsheet.toCSV()) }];
  }

  const files = spreadsheet.toCSV({ multiple: true });

  return [
    { name: `${name}.csv`, data: encode(files.values) },
    ...COMPANION_FILE_NAMES.map(fileName => ({ name: `${name}.${fileName}.csv`, data: encode(files[fileName]) }))
  ];
}

/**
 * Groups CSV files (in the order given) into spreadsheets: `<name>.csv` is the values and, if any,
 * `<name>.formattings.csv`, `<name>.borders.csv`, `<name>.merges.csv`, `<name>.allowedValues.csv` and
 * `<name>.columnWidths.csv` (case-insensitive) are loaded into the same spreadsheet. A companion file without `<name>.csv` is a spreadsheet on its own.
 */
function groupCSVFiles(
  files: readonly { fileName: string; text: string }[]
): { name: string; csv: SpreadsheetCSVFilesInput }[] {
  const lowerFileNames = new Set(files.map(({ fileName }) => fileName.toLowerCase()));
  const groups: { name: string; csv: Pick<SpreadsheetCSVFiles, 'values'> & Partial<SpreadsheetCSVFiles> }[] = [];
  const companions: { name: string; companion: (typeof COMPANION_FILE_NAMES)[number]; text: string }[] = [];

  for (const { fileName, text } of files) {
    const match = COMPANION_FILE_PATTERN.exec(fileName);

    if (match && lowerFileNames.has(`${match[1]!}.csv`.toLowerCase())) {
      const lowerCompanion = match[2]!.toLowerCase();

      companions.push({
        name: match[1]!,
        companion: COMPANION_FILE_NAMES.find(name => name.toLowerCase() === lowerCompanion)!,
        text
      });
    } else {
      groups.push({ name: fileName.replace(/\.csv$/iu, ''), csv: { values: text } });
    }
  }

  for (const { name, companion, text } of companions) {
    const lowerName = name.toLowerCase();
    const group = groups.find(group => group.name.toLowerCase() === lowerName && group.csv[companion] === undefined);

    group ? (group.csv[companion] = text) : groups.push({ name: `${name}.${companion}`, csv: { values: text } });
  }

  return groups;
}

export { groupCSVFiles, toCSVZipEntries };
