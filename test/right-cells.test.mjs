// Does an edit change the right cells and leave the ones around it alone?
// Runs the bridge's and the pane's own code against a small sheet kept in memory.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import { normalizeActions } from '../broker/server.mjs';

const source = fs.readFileSync(new URL('../taskpane.js', import.meta.url), 'utf8');
const letter = (index) => String.fromCharCode(65 + index);

// `onWrite(cells)` runs after each write, for the things Excel does by itself.
function book(initial, { onWrite = () => {}, readOnly = [] } = {}) {
  const cells = { ...initial };
  const range = (row, column, rows, columns) => {
    const grid = (read) => Array.from({ length: rows }, (_, r) => Array.from({ length: columns }, (_, c) => read(`${letter(column + c)}${row + r + 1}`)));
    const write = (matrix) => {
      assert.equal(matrix.length, rows); matrix.forEach((line) => assert.equal(line.length, columns));
      matrix.forEach((line, r) => line.forEach((value, c) => {
        const at = `${letter(column + c)}${row + r + 1}`;
        if (value === null || readOnly.includes(at)) return; // Excel: null leaves the cell alone.
        if (value === '') delete cells[at]; else cells[at] = value;
      }));
      onWrite(cells);
    };
    return {
      row, column, rows, columns, rowIndex: row, columnIndex: column, rowCount: rows, columnCount: columns, worksheet: sheet, load() {},
      address: `Sheet1!${letter(column)}${row + 1}${rows * columns > 1 ? `:${letter(column + columns - 1)}${row + rows}` : ''}`,
      get formulas() { return grid((at) => cells[at] ?? ''); }, set formulas(matrix) { write(matrix); },
      get values() { return grid((at) => (String(cells[at] ?? '').startsWith('=') && !cells.asText ? 1 : cells[at] ?? '')); }, set values(matrix) { write(matrix); },
      get numberFormat() { return grid(() => 'General'); }, set numberFormat(_) {},
      getCell: (r, c) => range(row + r, column + c, 1, 1),
      getBoundingRect: (other) => range(row, column, other.row + other.rows - row, other.column + other.columns - column),
    };
  };
  const sheet = {
    id: 'sheet-1', name: 'Sheet1', load() {},
    getCell(row, column) { assert.ok(row >= 0 && column >= 0 && row <= 1048575 && column <= 16383); return range(row, column, 1, 1); },
    getRange(address) {
      const [, c1, r1, c2 = c1, r2 = r1] = address.replaceAll('$', '').match(/^([A-Z])(\d+)(?::([A-Z])(\d+))?$/);
      const column = c1.charCodeAt(0) - 65, row = r1 - 1;
      return range(row, column, r2 - row, c2.charCodeAt(0) - 64 - column);
    },
  };
  const context = { workbook: { worksheets: { getItem: () => sheet, getActiveWorksheet: () => sheet } }, sync: async () => {} };
  const sandbox = {
    window: { location: { origin: 'https://localhost:8788' } },
    document: { querySelector: () => null, getElementById: () => ({ addEventListener() {} }) },
    Office: { onReady() {}, context: { requirements: { isSetSupported: () => true } } }, Excel: { run: async (work) => work(context) },
    crypto: { getRandomValues: (bytes) => bytes.fill(1) }, Uint8Array, Blob, AbortController, setTimeout, clearTimeout,
  };
  vm.createContext(sandbox); vm.runInContext(source, sandbox);
  vm.runInContext('addMessage = () => {}; saveChatHistory = () => {}; setStatus = () => {};', sandbox);
  return {
    cells, undo: () => sandbox.undoLast(),
    // The whole way: what the gateway returned -> bridge -> pane.
    async apply(actions, { selection = 'Sheet1!A1', formula_refs = 'sheet' } = {}) {
      const ready = normalizeActions({ actions, formula_refs }, { selection: { address: selection } });
      return (await sandbox.runWorkbookActions({ actions: JSON.parse(JSON.stringify(ready)) })).join('\n');
    },
  };
}
const costs = { A1: 'Item', B1: 'Rent', C1: 'Fees', D1: 'Costs', A2: 'x', B2: 100, C2: 10, D2: 30, A3: 'y', B3: 200, C3: 20, D3: 60 };
const withNet = { ...costs, E1: 'Net', E2: '=B2+C2-D2', E3: '=B3+C3-D3' };

test('a formula column names the cells the model named', async () => {
  const b = book(costs);
  const said = await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!E1', values: [['Net'], ['=B2+C2-D2'], ['=B3+C3-D3']], allow_overwrite: false }]);
  assert.deepEqual(b.cells, withNet);
  assert.match(said, /Checked: the cells are as sent, and nothing nearby changed/);
});

test('a reply from an older gateway adapter still counts from A1', async () => {
  const b = book(costs);
  await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!G10', values: [['Total'], ['=A1']] }], { formula_refs: null });
  assert.equal(b.cells.G11, '=G10');
});

test('one changed cell leaves the formula beside it alone and says so', async () => {
  const b = book(withNet);
  const said = await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!D2', values: [[35]], allow_overwrite: true }]);
  assert.deepEqual(b.cells, { ...withNet, D2: 35 });
  assert.match(said, /the 2 formulas nearby did not change/);
});

test('short rows and null leave the cells beside them alone, and so does Undo', async () => {
  for (const values of [[['Costs', 'Net'], [35], [65]], [['Costs', 'Net'], [35, null], [65, null]]]) {
    const b = book(withNet);
    await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!D1', values, allow_overwrite: true }]);
    assert.deepEqual(b.cells, { ...withNet, D2: 35, D3: 65 });
    await b.undo();
    assert.deepEqual(b.cells, withNet);
  }
});

test('an empty string still clears a cell', async () => {
  const b = book(withNet);
  await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!D2', values: [['']], allow_overwrite: true }]);
  assert.equal('D2' in b.cells, false);
});

test('allow_overwrite false writes nothing over filled cells and stops there', async () => {
  const b = book(withNet);
  const said = await b.apply([
    { type: 'write_cells', start_cell: 'Sheet1!D2', values: [[35, 999]], allow_overwrite: false },
    { type: 'write_cells', start_cell: 'Sheet1!A9', values: [['built on it']], allow_overwrite: false },
  ]);
  assert.deepEqual(b.cells, withNet);
  assert.match(said, /Nothing was written to Sheet1!D2:E2: E2 already holds a formula/);
  assert.match(said, /The step after it did not run either/);
});

test('without a word on overwriting, values may change but a formula may not become a value', async () => {
  const value = book(withNet);
  await value.apply([{ type: 'write_cells', start_cell: 'Sheet1!D2', values: [[35]] }]);
  assert.equal(value.cells.D2, 35);
  const formula = book(withNet);
  assert.match(await formula.apply([{ type: 'write_cells', start_cell: 'Sheet1!E2', values: [[80]] }]), /E2 already holds a formula/);
  assert.deepEqual(formula.cells, withNet);
  const corrected = book(withNet);
  await corrected.apply([{ type: 'write_cells', start_cell: 'Sheet1!E2', values: [['=B2-D2']] }]);
  assert.equal(corrected.cells.E2, '=B2-D2');
});

test('a formula replaced on request is named, and Undo brings it back', async () => {
  const b = book(withNet);
  const said = await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!E2', values: [[80]], allow_overwrite: true }]);
  assert.match(said, /Replaced the formula in E2\. Undo brings it back/);
  await b.undo();
  assert.deepEqual(b.cells, withNet);
});

test('writing the same content again is not an overwrite', async () => {
  const b = book(withNet);
  await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!E1', values: [['Net'], ['=B2+C2-D2'], ['=B3+C3-D3'], ['=SUM(E2:E3)']], allow_overwrite: false }]);
  assert.equal(b.cells.E4, '=SUM(E2:E3)');
});

test('with several cells selected, only as many are written as were sent', async () => {
  const b = book(withNet);
  await b.apply([{ type: 'write_cells', values: [[35]], allow_overwrite: true }], { selection: 'Sheet1!D2:E3' });
  assert.deepEqual(b.cells, { ...withNet, D2: 35 });
});

test('the check speaks up when something else changed or a cell did not take the write', async () => {
  const fill = { type: 'write_cells', start_cell: 'Sheet1!D2', values: [[35]], allow_overwrite: true };
  const autofill = book(withNet, { onWrite: (cells) => { cells.E3 = '=B3'; } });
  assert.match(await autofill.apply([fill]), /Warning: formulas next to this edit changed: E3/);
  const spill = book(withNet, { onWrite: (cells) => { cells.D4 = 7; } });
  assert.match(await spill.apply([fill]), /Note: values next to this edit changed too: D4/);
  const merged = book(withNet, { readOnly: ['D3'] });
  assert.match(await merged.apply([{ ...fill, values: [[35], [65]] }]), /Warning: D3 did not end up as sent/);
  const text = book({ ...costs });
  Object.defineProperty(text.cells, 'asText', { value: true });
  assert.match(await text.apply([{ type: 'write_cells', start_cell: 'Sheet1!E2', values: [['=B2']], allow_overwrite: false }]), /Warning: E2 is formatted as text/);
});

test('what Excel tidies up by itself is not reported as wrong', async () => {
  const b = book(costs, { onWrite: (cells) => { if (cells.E2) { cells.E2 = '=SUM(B2:C2)-$D$2'; cells.F2 = 5; cells.G2 = 46387; } } });
  const said = await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!E2', values: [['=sum(b2:c2) - $d$2', '5', '12/31/2026']], allow_overwrite: false }]);
  assert.match(said, /Checked: the cells are as sent/);
});

test('every row the tool accepts reaches the sheet', async () => {
  const b = book({});
  await b.apply([{ type: 'write_cells', start_cell: 'Sheet1!A1', values: Array.from({ length: 300 }, (_, row) => [row + 1]), allow_overwrite: false }]);
  assert.equal(b.cells.A300, 300);
});
