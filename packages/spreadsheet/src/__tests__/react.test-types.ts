import type { ComponentProps } from 'react';
import '../react.ts';

type SpreadsheetAppProps = ComponentProps<'spreadsheet-app'>;

const emptyProps: SpreadsheetAppProps = {};

const fullProps: SpreadsheetAppProps = {
  className: 'spreadsheet',
  locked: 'locked',
  'locked-column-count': '1',
  'locked-row-count': '2'
};

const unlockedProps: SpreadsheetAppProps = {
  locked: undefined,
  'locked-column-count': undefined,
  'locked-row-count': undefined
};

const lockedBooleanProps: SpreadsheetAppProps = {
  // @ts-expect-error Type 'true' is not assignable to type '"locked"'.
  locked: true
};

const lockedColumnCountNumberProps: SpreadsheetAppProps = {
  // @ts-expect-error Type 'number' is not assignable to type 'string'.
  'locked-column-count': 1
};

const lockedRowCountNumberProps: SpreadsheetAppProps = {
  // @ts-expect-error Type 'number' is not assignable to type 'string'.
  'locked-row-count': 2
};

const unknownProps: SpreadsheetAppProps = {
  // @ts-expect-error Object literal may only specify known properties, and ''unknown-attribute'' does not exist in type
  'unknown-attribute': 'value'
};

export {
  emptyProps,
  fullProps,
  lockedBooleanProps,
  lockedColumnCountNumberProps,
  lockedRowCountNumberProps,
  unknownProps,
  unlockedProps
};
