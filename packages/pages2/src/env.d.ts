import { type SpreadsheetApp } from '@compulim/spreadsheet';
import type * as React from 'react';

declare global {
  const IS_DEVELOPMENT: boolean;

  namespace React {
    namespace JSX {
      interface IntrinsicElements {
        'spreadsheet-app': React.DetailedHTMLProps<React.HTMLAttributes<SpreadsheetApp>, SpreadsheetApp> & {
          style?: React.CSSProperties;
        };
      }
    }
  }
}

export {};
