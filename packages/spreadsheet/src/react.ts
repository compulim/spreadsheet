import type { DetailedHTMLProps, HTMLAttributes } from 'react';

type SpreadsheetAppHTMLProps = DetailedHTMLProps<HTMLAttributes<HTMLElement>, HTMLElement> & {
  locked?: 'locked' | undefined;
  'locked-column-count'?: string | undefined;
  'locked-row-count'?: string | undefined;
};

declare module 'react' {
  // eslint-disable-next-line @typescript-eslint/no-namespace
  namespace JSX {
    interface IntrinsicElements {
      'spreadsheet-app': SpreadsheetAppHTMLProps;
    }
  }
}

export {};
