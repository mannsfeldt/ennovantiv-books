// Invoicing round: fresh figures after logging time, record and print in one step,
// PDF file names, reprinting a past invoice, and the time detail's hourly-only option.
import { test, assert, equal, until, sleep } from './harness.js';
import { withApp } from './app.test.js';

const CLIENT = 'Northwind Utilities';
const addTracking = async app => { await app.store.addColumn('Tasks', 'Invoice'); await app.store.addColumn('Disbursements', 'Invoice'); };
async function preview(app, client = CLIENT, date) {
  await app.go('/dashboard'); await app.go('/invoices');
  const s = app.$('#ic'); s.value = client; s.dispatchEvent(new app.win.Event('change')); await sleep(30);
  if (date) { app.$('#idate').value = date; app.$('#idate').dispatchEvent(new app.win.Event('change')); await sleep(30); }
  return app.$('#invprev');
}
async function confirmChecklist(app) {
  const dlg = await until(() => app.$('dialog.modal'), 6000, 'the checklist');
  dlg.querySelectorAll('input[type=checkbox][required]').forEach(c => { c.checked = true; });
  dlg.querySelector('button[value=ok]').click();
  await app.idle(); await sleep(60);
}
async function recordAndPrint(app, client = CLIENT, date) {
  await preview(app, client, date);
  app.$('#recprint').click();
  await confirmChecklist(app);
}
const daysAgoSerial = n => { const d = new Date(); d.setDate(d.getDate() - n); return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 864e5); };
const text = html => { const d = document.createElement('div'); d.innerHTML = html; return d.textContent.replace(/\s+/g, ' ').trim(); };

// ---- the figures on an invoice are current as soon as time is logged (Jack's hours) ----
test('fresh: time logged on a fixed-fee project shows on the invoice straight away, without a refresh', withApp('/time', async app => {
  const before = text((await preview(app)).innerHTML);
  assert(/\$1,600\.00/.test(before), 'Feeder Study starts at $1,600.00 this invoice');
  await app.go('/time');
  app.set('Project', 'Feeder Study'); app.set('Hours', '10'); app.set('Task', 'Pushed to finish'); app.set('Worker', 'Alex Helper');
  await app.save();
  const after = text((await preview(app)).innerHTML);
  assert(/\$3,600\.00/.test(after), `Feeder Study now $3,600.00 this invoice (8 h + 10 h at $200), whoever logged it: ${after.slice(0, 400)}`);
}));

test('fresh: the dashboard\'s "ready to invoice" includes time logged a moment ago', withApp('/time', async app => {
  app.set('Project', 'Substation Upgrade'); app.set('Hours', '4'); app.set('Task', 'More'); await app.save();
  await app.go('/dashboard');
  assert(/\$4,457\.50/.test(app.$('.stat.accent').textContent), app.$('.stat.accent').textContent);   // $3,677.50 + 4 h × $195
}));

// ---- record and print in one step ----
test('one step: "Record & print" records the invoice, marks its time, and prints that same invoice', withApp('/dashboard', async app => {
  await addTracking(app);
  await recordAndPrint(app);
  const inv = app.rows('Invoices').find(r => r.Number === 'NW2612');      // December's billing day
  assert(inv, 'the invoice is recorded');
  equal(app.printed, 1, 'printed once');
  assert(text(app.printedHTML).includes(app.win.Number(inv.Amount).toLocaleString('en-CA', { style: 'currency', currency: 'CAD' })), 'the PDF shows the recorded amount');
  assert(app.rows('Tasks').filter(r => r.Invoice === inv.Number && r.Invoiced === true).length > 0, 'its time is marked invoiced, with the number');
}));

test('names: the invoice PDF is called "Ennovantiv Invoice <number>"', withApp('/dashboard', async app => {
  await addTracking(app);
  await recordAndPrint(app);
  assert(/^Ennovantiv Invoice NW\d{4}$/.test(app.printedTitle), app.printedTitle);
  equal(app.doc.title, 'Ennovantiv Books', 'the tab title is put back after printing');
}));

test('names: time detail and expense report PDFs are named the same way', withApp('/dashboard', async app => {
  await addTracking(app);
  await recordAndPrint(app);
  const number = app.printedTitle.split(' ').pop();
  await app.go(`/invoice/${number}`);
  app.$('#ptd').click(); await sleep(60);
  equal(app.printedTitle, `Ennovantiv Time Detail ${number}`);
  await app.go('/report'); await until(() => app.$('#r-print'), 5000, 'the report');
  app.$('#r-print').click(); await sleep(60);
  assert(/^Ennovantiv Expense Report Demo User \d{4}-\d\d-\d\d$/.test(app.printedTitle), app.printedTitle);
}));

// ---- reprint a past invoice ----
test('reprint: a past invoice prints exactly as it did, even after more has been billed on its projects since', withApp('/dashboard', async app => {
  await addTracking(app);
  await recordAndPrint(app);
  const original = app.printedHTML, number = app.printedTitle.split(' ').pop();
  // since then: 20 more hours on Feeder Study, billed on a later invoice
  await app.store.addRow('Tasks', { Date: daysAgoSerial(0), Project: 'Feeder Study', Hours: 20, Task: 'later work', Worker: 'Demo User', Billable: true, Invoiced: false, Paid: false });
  await recordAndPrint(app, CLIENT, '2027-01-04');
  assert(app.rows('Invoices').some(r => r.Number === 'NW2701'), 'the later invoice exists');
  await app.go(`/invoice/${number}`);
  app.$('#pinv').click(); await sleep(60);
  equal(app.printedTitle, `Ennovantiv Invoice ${number}`);
  equal(text(app.printedHTML), text(original), 'same lines, same previously billed, same totals');
}));

test('reprint: says so if the rebuilt invoice does not match the recorded amount', withApp('/dashboard', async app => {
  await addTracking(app);
  await recordAndPrint(app);
  const number = app.printedTitle.split(' ').pop();
  const i = app.rows('Invoices').findIndex(r => r.Number === number);
  await app.poke('Invoices', i, 'Amount', 1);               // the recorded amount was changed by hand
  await app.go(`/invoice/${number}`);
  assert(/does not match/i.test(app.$('#view').textContent), 'a warning on the invoice page');
}));

test('reprint: an invoice recorded before invoice tracking cannot be rebuilt, and says why', withApp('/dashboard', async app => {
  await addTracking(app);
  await app.go('/invoice/NW2607');
  assert(!app.$('#pinv'), 'no reprint button');
  assert(/before invoice tracking/i.test(app.$('#view').textContent));
}));

// ---- time detail: hourly projects only ----
test('time detail: "hourly projects only" leaves out fixed-fee projects, on screen and in the PDF', withApp('/dashboard', async app => {
  await addTracking(app);
  await recordAndPrint(app);
  const number = app.printedTitle.split(' ').pop();
  await app.go(`/invoice/${number}`);
  const detail = () => text(app.$('#tdprev').innerHTML);
  assert(/Feeder Study/.test(detail()) && /Substation Upgrade/.test(detail()), 'both projects to start with');
  const box = app.$('#hourlyonly'); box.checked = true; box.dispatchEvent(new app.win.Event('change')); await sleep(60);
  assert(!/Feeder Study/.test(detail()) && /Substation Upgrade/.test(detail()), 'the fixed-fee project is gone');
  app.$('#ptd').click(); await sleep(60);
  assert(!/Feeder Study/.test(text(app.printedHTML)), 'and from the PDF');
  assert(/Total hours\s*5\.5\b/.test(text(app.printedHTML)), `the total counts only hourly time: ${text(app.printedHTML).slice(-80)}`);
  await app.go('/dashboard'); await app.go(`/invoice/${number}`);
  assert(app.$('#hourlyonly').checked, 'the choice is remembered');
}));

// ---- the invoice page: invoice preview, logos, and choosing whose time to show ----
const imagesLoaded = async (app, root) => {
  const imgs = [...root.querySelectorAll('img')];
  await until(() => imgs.every(i => i.complete), 5000, 'images to finish loading');
  return imgs.every(i => i.naturalWidth > 0);
};
async function invoiceWithTwoPeople(app) {
  await addTracking(app);
  await app.store.addRow('Tasks', { Date: daysAgoSerial(3), Project: 'Substation Upgrade', Hours: 4, Task: 'Field check (Alex)', Worker: 'Alex Helper', Billable: true, Invoiced: false, Paid: false });
  await app.store.loadAll(['Projects', 'Tasks']);
  await recordAndPrint(app);
  const number = app.printedTitle.split(' ').pop();
  await app.go(`/invoice/${number}`);
  return number;
}
const timeDetail = app => text(app.$('#tdprev').innerHTML);

test('detail page: shows the invoice itself as well as its time detail', withApp('/dashboard', async app => {
  await invoiceWithTwoPeople(app);
  const inv = app.$('#invprev-detail .invoice');
  assert(inv && /Invoice/.test(inv.querySelector('h1').textContent), 'an invoice preview');
  assert(/Amount due/.test(text(inv.innerHTML)), 'with its totals');
  assert(/Time detail/.test(app.$('#tdprev .invoice h1').textContent), 'and the time detail preview');
}));

test('detail page: the logos still show after ticking "hourly projects only"', withApp('/dashboard', async app => {
  await invoiceWithTwoPeople(app);
  assert(await imagesLoaded(app, app.$('#view')), 'logos load at first');
  const box = app.$('#hourlyonly'); box.checked = true; box.dispatchEvent(new app.win.Event('change')); await sleep(80);
  assert(await imagesLoaded(app, app.$('#view')), 'and still load after the change');
}));

test('detail page: tick the people whose time to include; the preview, the hours and the PDF follow', withApp('/dashboard', async app => {
  await invoiceWithTwoPeople(app);
  const boxes = app.$$('input[name=tdworker]');
  equal(boxes.map(b => b.value).sort(), ['Alex Helper', 'Demo User'], 'one box per person with time on this invoice');
  assert(boxes.every(b => b.checked), 'everyone is included to start with');
  assert(/Alex Helper/.test(timeDetail(app)) && /Demo User/.test(timeDetail(app)));
  const alex = boxes.find(b => b.value === 'Alex Helper'); alex.checked = false; alex.dispatchEvent(new app.win.Event('change')); await sleep(60);
  assert(!/Alex Helper/.test(timeDetail(app)) && /Demo User/.test(timeDetail(app)), 'Alex\'s time is left out');
  assert(/Total hours\s*13\.5\b/.test(timeDetail(app)), `total without Alex's 4 h: ${timeDetail(app).slice(-60)}`);
  app.$('#ptd').click(); await sleep(60);
  assert(!/Alex Helper/.test(text(app.printedHTML)), 'and from the PDF');
}));

test('detail page: with nobody ticked there is nothing to print, and it says so', withApp('/dashboard', async app => {
  await invoiceWithTwoPeople(app);
  for (const b of app.$$('input[name=tdworker]')) { b.checked = false; b.dispatchEvent(new app.win.Event('change')); }
  await sleep(60);
  assert(app.$('#ptd').disabled, 'print is disabled');
  assert(/tick at least one person/i.test(app.$('#view').textContent));
}));

test('detail page: "hourly projects only" and the people boxes work together', withApp('/dashboard', async app => {
  await invoiceWithTwoPeople(app);
  const box = app.$('#hourlyonly'); box.checked = true; box.dispatchEvent(new app.win.Event('change')); await sleep(60);
  const alex = app.$$('input[name=tdworker]').find(b => b.value === 'Alex Helper'); alex.checked = false; alex.dispatchEvent(new app.win.Event('change')); await sleep(60);
  assert(!/Feeder Study/.test(timeDetail(app)) && !/Alex Helper/.test(timeDetail(app)), 'neither fixed-fee projects nor Alex');
  assert(/Total hours\s*5\.5\b/.test(timeDetail(app)), timeDetail(app).slice(-60));
}));
