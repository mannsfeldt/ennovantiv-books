// In-memory store with made-up sample data, same interface as GraphStore.
// Lets you try the app (?demo) without Microsoft sign-in. Nothing is saved.
import { parseTable, rowAddress } from './store-graph.js?v=2026120702';

const today = new Date();
const serial = (d) => Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 864e5);
const daysAgo = (n) => { const d = new Date(today); d.setDate(d.getDate() - n); return serial(d); };

const HEAD = {
  Tasks: ['Date', 'Project', 'Hours', 'Task', 'Worker', 'Billable', 'Invoiced', 'Paid', 'Short'],
  Expenses: ['Date', 'Vendor', 'Description', 'Category', 'Amount', 'Tax', 'Business', 'Reimburse', 'Paid', 'Scan', 'Billable', 'Bus Total', 'Bus Tax', 'Project'],
  Mileage: ['Date', 'km', 'Destination', 'Reason For Trip', 'EV', 'PD AM', 'PD Noon', 'PD PM', 'PD Inc', 'PD PA', 'PD Paid'],
  Invoices: ['Date', 'Client', 'Number', 'Amount', 'Tax', 'Due Date', 'Paid', 'Days', 'Interest', 'Overdue'],
  Disbursements: ['Date', 'Client', 'Project', 'Description', 'Vendor', 'Cost', 'Markup', 'Markup  $', 'Billable', 'Invoiced', 'Paid'],
  Projects: ['Name', 'ProjectID', 'Client', 'ClientID', 'Status', 'Type', 'Prime', 'Rate', 'Fee', '%Comp', 'Notes', 'Hours', 'This Invoice', 'Billed', 'Total', 'Remaining', 'Overage', 'Total Hours', 'Short', 'Carryover'],
  Clients: ['Name', 'Contact', 'email', 'Phone', 'Address', 'Notes', 'Short'],
  Workers: ['Name', 'email', 'Address', 'Phone', 'Start Date', 'Hours'],
  Categories: ['CRA Categories', 'Total', 'Bus Total', 'Examples'],
  Status: ['Status'],
  Table12: ['Type'],
  ChangeLog: ['When', 'Who', 'Action', 'Where', 'Detail'],
};
const SHEET = { Tasks: 'Time', Categories: 'Expenses', Status: 'Projects', Table12: 'Projects' };
const RANGES = {
  'Mileage!Q22:R26': [['Breakfast', 29.05], ['Lunch', 29.6], ['Dinner', 60.75], ['Incedental', 17.5], ['Private Acc', 50]],
  'Mileage!T7:V8': [[0.73, 'First', 5000], [0.67, 'After', '']],
};
const effTax = r => (r[5] === '' || r[5] == null || String(r[5]).startsWith('=')) ? r[4] * 13 / 113 : Number(r[5]) || 0;

function seed() {
  const W = 'Demo User';
  return {
    Clients: [
      ['Internal', 'Demo User', 'demo@example.com', '555-0100', '100 Main St, Anytown, ON A1A 1A1', '', 'INT'],
      ['Northwind Utilities', 'Pat Lee', 'ap@northwind.example', '555-0101', '200 Grid Rd, Hamilton, ON L8L 1A1', 'PO# 4471', 'NW'],
      ['Contoso Health', 'Sam Diaz', 'billing@contoso.example', '555-0102', '9 Care Way, London, ON N6A 1A1', '', 'CH'],
    ],
    Workers: [[W, 'demo@example.com', '', '', 45000, 0], ['Alex Helper', 'alex@example.com', '', '', 45500, 0]],
    Projects: [
      ['Internal', 'INT-001', 'Internal', 'None', 'Active', 'Internal', W, '', ''],
      ['Training', 'INT-002', 'Internal', 'None', 'Active', 'Internal', W, '', ''],
      ['Substation Upgrade', 'NW-001', 'Northwind Utilities', '2026-0101-10', 'Active', 'Hourly', W, 195, ''],
      ['Feeder Study', 'NW-002', 'Northwind Utilities', '2026-0144-10', 'Active', 'Fixed Fee', W, 200, 12000],
      ['Hospital Generator', 'CH-001', 'Contoso Health', 'PO-7781', 'Active*', 'Fixed Fee', W, 210, 18000],
      ['Arc Flash Review', 'CH-002', 'Contoso Health', '', 'Opportunity', 'Fixed Fee', W, 200, 9000],
    ],
    Status: ['Active', 'Active*', 'Opportunity', 'Lost', 'Hold', 'Archive'].map(x => [x]),
    Table12: ['Internal', 'Retainer', 'Hourly', 'Fixed Fee'].map(x => [x]),
    Categories: ['Home Office Expenses', 'Motor Vehicle Expenses', 'Business Taxes, Licenses, Dues', 'Office Expenses', 'Supplies', 'Meals and Entertainment', 'Travel', 'Telephone and Utilities', 'Training and Education'].map(c => [c, 0, 0, '']),
    Tasks: [
      [daysAgo(85), 'Substation Upgrade', 12, 'Site survey and existing conditions', W, true, true, true],
      [daysAgo(78), 'Substation Upgrade', 8, 'Preliminary single line diagram', W, true, true, true],
      [daysAgo(40), 'Feeder Study', 6, 'Load flow model', W, true, true, false],
      [daysAgo(12), 'Substation Upgrade', 3.5, 'Single line diagram revisions', W, true, false, false],
      [daysAgo(9), 'Feeder Study', 5, 'Short circuit study', W, true, false, false],
      [daysAgo(6), 'Hospital Generator', 4, 'Site visit and ATS review', W, true, false, false],
      [daysAgo(5), 'Internal', 1.5, 'Bookkeeping', 'Alex Helper', false, false, false],
      [daysAgo(2), 'Substation Upgrade', 2, 'Protection coordination', W, true, false, false],
      [daysAgo(1), 'Feeder Study', 3, 'Report writing', W, true, false, false],
      [daysAgo(52), 'Arc Flash Review', 4, 'Proposal and site walk', W, false, false, false],
      [daysAgo(33), 'Arc Flash Review', 2.5, 'Scope clarifications', W, false, false, false],
    ].map(r => [...r, '']),
    Expenses: [
      [daysAgo(20), 'Staples', 'Printer paper', 'Office Expenses', 22.6, '', 1, true, false, true, false, 0, 0, ''],
      [daysAgo(8), 'Esso', 'Fuel', 'Motor Vehicle Expenses', 80, '', 1, true, false, true, false, 0, 0, ''],
      [daysAgo(15), 'Rogers', 'Internet', 'Telephone and Utilities', 90.39, '', 0.5, true, false, false, false, 0, 0, ''],
      [daysAgo(6), 'Hilton', 'Hotel, generator inspection', 'Travel', 189.5, '', 1, true, false, true, false, 0, 0, 'Hospital Generator'],
      [daysAgo(3), 'IEEE', 'Membership', 'Business Taxes, Licenses, Dues', 254.25, 0, 1, false, true, false, false, 0, 0, ''],
    ],
    Mileage: [
      [daysAgo(12), 84, 'Northwind Substation', 'Site visit', true, false, true, false, false, false, false],
      [daysAgo(6), 132, 'Contoso Health', 'Generator inspection', true, true, true, true, true, false, false],
    ],
    Invoices: [
      [daysAgo(70), 'Northwind Utilities', 'NW2607', 4407, 0, 0, daysAgo(48), 0, '', ''],
      [daysAgo(38), 'Northwind Utilities', 'NW2608', 1356, 0, 0, '', 0, '', ''],
    ],
    Disbursements: [
      [daysAgo(10), 'Contoso Health', 'Hospital Generator', 'Permit drawings print', 'PrintCo', 150, 0.1, 0, 0, false, false],
    ],
  };
}

export class DemoStore {
  static files = new Map();   // workbooks made by "copy" (the new-year setup), by file name
  constructor(cfg, schema) { this.cfg = cfg; this.schema = schema; this.tables = {}; this.data = seed(); }
  // ?as=Name&email=… lets the tests (and a demo) sign in as someone else
  async init() {
    const q = new URLSearchParams(location.search);
    return { name: q.get('as') || 'Demo User', email: (q.get('email') || 'demo@example.com').toLowerCase() };
  }
  login() {} logout() { location.href = location.pathname; }
  // 'demo://2027' opens a second, empty-ish demo workbook so switching can be tried
  async openFile(url = '') {
    if (/fail/.test(url)) throw new Error('Demo: that workbook cannot be opened');
    if (url.startsWith('demo://file/')) {            // a workbook made by the new-year setup
      const name = decodeURIComponent(url.slice('demo://file/'.length)), f = DemoStore.files.get(name);
      if (!f) throw new Error('Demo: that workbook cannot be opened');
      this.data = f.data; this.tables = {};
      this.file = { name, webUrl: url, driveId: 'demo', itemId: 'demo-file-' + name };
      this.cfg = { ...this.cfg, companyName: 'Your Company Inc.', taxNumber: '000000000-RT0001', allowedUsers: [] };
      return this.file;
    }
    const year = (/(20\d\d)/.exec(url) || [])[1];
    const other = year && year !== '2026' && year !== String(new Date().getFullYear());
    this.data = seed();                 // the demo's ChangeLog table does not exist until Settings adds it
    this.tables = {};
    if (other) for (const t of ['Tasks', 'Expenses', 'Mileage', 'Invoices', 'Disbursements']) this.data[t] = [];
    this.file = { name: `Bookkeeping ${year || '2026'} DEMO.xlsx`, webUrl: '#', driveId: 'demo', itemId: 'demo-' + (year || '2026') };
    // Pretend we are the company itself
    this.cfg = { ...this.cfg, companyName: 'Your Company Inc.', taxNumber: '000000000-RT0001', allowedUsers: [] };
    return this.file;
  }

  recalc() {
    const d = this.data;
    for (const r of d.Tasks) r[8] = d.Clients.find(c => c[0] === (d.Projects.find(p => p[0] === r[1]) || [])[2])?.[6] || '';
    for (const r of d.Expenses) { r[11] = r[4] * r[6]; r[12] = effTax(r) * r[6]; }
    for (const r of d.Invoices) { r[4] = r[3] * 13 / 113; r[5] = r[0] + 30; r[7] = (r[6] ? r[6] : serial(today)) - r[0]; }
    for (const r of d.Disbursements) { r[7] = r[5] * r[6]; r[8] = r[5] + r[7]; }
    d.Projects = d.Projects.map(p => {
      const [name, , , , , type, , rate, fee] = p;
      const rt = Number(rate) || 0, f = Number(fee) || 0;
      const tasks = d.Tasks.filter(t => t[1] === name && t[5]);
      const hrs = tasks.filter(t => !t[6]).reduce((s, t) => s + t[2], 0);
      const billedH = tasks.filter(t => t[6]).reduce((s, t) => s + t[2], 0);
      const billed = f ? Math.min(billedH * rt, f) : billedH * rt;
      const total = hrs * rt + billed;
      const comp = type === 'Fixed Fee' ? Math.min(1, f ? total / f : 0) : '';
      const thisInv = comp === 1 ? f - billed : hrs * rt;
      const remaining = type === 'Fixed Fee' && comp < 1 ? f - billed - thisInv : 0;
      const totalH = d.Tasks.filter(t => t[1] === name).reduce((s, t) => s + t[2], 0);
      const overage = type === 'Fixed Fee' ? Math.max(billedH * rt - f, 0) : 0;   // hours billed beyond the fee
      return [...p.slice(0, 9), comp, p[10] ?? '', hrs, thisInv, billed, total, remaining, overage, totalH, '', p[19] ?? ''];
    });
    for (const w of d.Workers) w[5] = d.Tasks.filter(t => t[4] === w[0]).reduce((s, t) => s + t[2], 0);
  }

  async loadTable(name) {
    this.recalc();
    // Expenses[Tax] holds the formula (or a custom amount); show its result like Excel does
    const out = r => HEAD[name].map((_, i) => (name === 'Expenses' && i === 5 ? effTax(r) : r[i] ?? ''));
    const t = parseTable(`${SHEET[name] || name}!A1:A1`, [HEAD[name], ...this.data[name].map(out)]);
    this.tables[name] = t;
    return t;
  }
  async loadAll(names) { for (const n of names) await this.loadTable(n); }

  // Re-read the tables whose formulas read the one that just changed (Projects reads Time).
  async refreshDependents(changed) {
    for (const [name, s] of Object.entries(this.schema)) if (s?.dependsOn?.includes(changed) && this.tables[name]) await this.loadTable(name);
  }
  // Same contract as GraphStore: a row with nothing typed into it (formula columns don't count)
  isBlank(name, row) {
    const comp = this.schema[name]?.computed || [];
    return HEAD[name].every((h, i) => comp.includes(h) || row._raw[i] === '' || row._raw[i] == null);
  }
  async addRow(name, obj) {
    const rowsNow = this.data[name];
    if (rowsNow.length === 1 && this.isBlank(name, { _raw: HEAD[name].map((_, i) => rowsNow[0][i] ?? '') })) {
      HEAD[name].forEach((h, i) => { if (h in obj && obj[h] !== null) rowsNow[0][i] = obj[h]; });   // fill the blank row Excel leaves
      await this.loadTable(name);
      await this.refreshDependents(name);
      const t = this.tables[name];
      return { sheet: t.sheet, row: t.startRow + 1, address: `${t.sheet}!${rowAddress(t, t.startRow + 1)} (demo)` };
    }
    this.data[name].push(HEAD[name].map(h => (h in obj && obj[h] !== null ? obj[h] : '')));
    const old = this.tables[name], rowNum = this.data[name].length + 1;   // same contract as GraphStore.addRow
    const out = { sheet: old.sheet, row: rowNum, address: `${old.sheet}!${rowAddress(old, rowNum)} (demo)` };
    try { await this.loadTable(name); await this.refreshDependents(name); } catch (e) { out.unverified = e.message || String(e); }
    return out;
  }
  async updateRow(name, row, changes) {
    const r = this.data[name][row._i];
    HEAD[name].forEach((h, i) => { if (h in changes) r[i] = changes[h]; });
    const t = await this.loadTable(name);
    await this.refreshDependents(name);
    return { address: `${t.sheet}!${rowAddress(t, row._row)} (demo)` };
  }
  async deleteRow(name, row) {
    this.data[name].splice(row._i, 1);
    const t = await this.loadTable(name);
    await this.refreshDependents(name);
    return { address: `${t.sheet}!${rowAddress(t, row._row)} (demo)` };
  }
  // Same contract as GraphStore.setRows, including the "rows moved" check.
  async setRows(name, items, onProgress) {
    const computed = this.schema[name]?.computed || [];
    const fresh = await this.loadTable(name);
    for (const { row } of items) {
      const live = fresh.rows[row._i];
      const same = live && fresh.headers.every((h, i) => computed.includes(h) || String(live._raw[i]) === String(row._raw[i]));
      if (!same) throw new Error(`Row ${row._row} of "${fresh.sheet}" changed in Excel since this list was loaded (rows may have been sorted, added or deleted). Nothing was written. Press ↻ and try again.`);
    }
    for (const { row, values } of items) for (const [h, v] of Object.entries(values)) this.data[name][row._i][HEAD[name].indexOf(h)] = v;
    onProgress?.(items.length);
    await this.loadTable(name);
    await this.refreshDependents(name);
  }
  setCells(name, header, items, onProgress) { return this.setRows(name, items.map(({ row, value }) => ({ row, values: { [header]: value } })), onProgress); }
  setColumn(name, rowsToSet, header, value, onProgress) { return this.setRows(name, rowsToSet.map(row => ({ row, values: { [header]: value } })), onProgress); }
  setColumns(name, rowsToSet, values, onProgress) { return this.setRows(name, rowsToSet.map(row => ({ row, values })), onProgress); }
  async addColumn(name, header) {
    if (HEAD[name].includes(header)) return;
    HEAD[name].push(header);
    this.data[name].forEach(r => { r.length = HEAD[name].length - 1; r.push(''); });
    await this.loadTable(name);
  }
  async createTable(name, sheet, headers) {
    HEAD[name] = headers; SHEET[name] = sheet; this.data[name] = [];
    return this.loadTable(name);
  }
  // ---- starting a new year ----
  async copyFile(newName) {
    if (newName === this.file.name || DemoStore.files.has(newName)) throw Object.assign(new Error(`A file named "${newName}" already exists in that folder.`), { exists: true });
    DemoStore.files.set(newName, { data: structuredClone(this.data) });
    return { id: 'demo-file-' + newName, name: newName, webUrl: 'demo://file/' + encodeURIComponent(newName), parentReference: { driveId: 'demo', id: 'folder' } };
  }
  async openItem(item) {
    const f = DemoStore.files.get(item.name);
    if (!f) throw new Error('Demo: that workbook cannot be opened');
    const s = new DemoStore(this.cfg, this.schema);
    s.data = f.data; s.tables = {};
    s.file = { name: item.name, webUrl: item.webUrl, driveId: 'demo', itemId: item.id };
    return s;
  }
  openByUrl(url) {
    const name = decodeURIComponent(String(url).replace('demo://file/', ''));
    return this.openItem({ id: 'demo-file-' + name, name, webUrl: url });
  }
  async clearTable(name, { expectItemId } = {}) {
    if (!expectItemId || this.file.itemId !== expectItemId) throw new Error('Refusing to empty a table: this is not the workbook that was just created.');
    if (globalThis.__demoFault === 'clearTable') { globalThis.__demoFault = ''; throw new Error('Demo: the connection dropped'); }   // lets a test interrupt the setup
    const t = await this.loadTable(name);
    if (t.rows.every(r => this.isBlank(name, r))) return 0;
    this.data[name] = [HEAD[name].map(() => '')];
    await this.loadTable(name);
    return t.rows.length;
  }
  async addRows(name, rowsToAdd) { this.data[name].push(...rowsToAdd.map(r => [...r])); }
  async readRange(ref) { return RANGES[ref] || []; }
  async uploadFile(blob, fileName) { return { name: fileName, webUrl: URL.createObjectURL(blob) }; }
}
