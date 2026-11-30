import type { CellValue } from '@compulim/spreadsheet';

const NUMBER_PATTERN = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/;

/**
 * Converts a text typed by the user into a cell value, same as typing into a cell.
 * Numbers become `number`, `TRUE`/`FALSE` (case-insensitive) become `boolean`, everything else is kept as `string`.
 */
function inferValue(text: string): CellValue {
  const trimmed = text.trim();

  if (NUMBER_PATTERN.test(trimmed)) {
    const number = Number(trimmed);

    if (Number.isFinite(number)) {
      return number;
    }
  }

  const upper = trimmed.toUpperCase();

  return upper === 'TRUE' ? true : upper === 'FALSE' ? false : text;
}

export { inferValue };
