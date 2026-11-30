import type { Spreadsheet } from '@compulim/spreadsheet';

class SpreadsheetEvent extends Event {
  readonly spreadsheet: Spreadsheet;
  readonly index: number;
  readonly previousName: string | undefined;

  constructor(
    type: string,
    { spreadsheet, index, previousName }: { spreadsheet: Spreadsheet; index: number; previousName?: string }
  ) {
    super(type);

    this.spreadsheet = spreadsheet;
    this.index = index;
    this.previousName = previousName;
  }
}

export { SpreadsheetEvent };
