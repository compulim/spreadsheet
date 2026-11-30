import { SpreadsheetApp } from '@compulim/spreadsheet';
import { memo, useEffect, useRef } from 'react';

const App = memo(() => {
  const spreadsheetAppRef = useRef<SpreadsheetApp>(null);

  useEffect(() => {
    const { current: spreadsheetApp } = spreadsheetAppRef;

    spreadsheetApp?.spreadsheet.edit(transaction => {
      transaction.setValue(1, 1, 'Hello, World!');
      transaction.setValue(1, 2, 'Aloha!');
      transaction.setFormattings(1, 1, [[{ bold: true }]], 1, 1);
      transaction.setFormattings(1, 2, [[{ italic: true, highlight: { background: '#f76666', color: '#000' } }]], 1, 1);
    });

    console.log(spreadsheetApp?.spreadsheet.toJSON());
  }, [spreadsheetAppRef]);

  return (
    <div>
      <p>Hello, World!</p>
      <spreadsheet-app ref={spreadsheetAppRef} style={{ width: 500, height: 500 }}></spreadsheet-app>
    </div>
  );
});

App.displayName = 'App';

export default App;
