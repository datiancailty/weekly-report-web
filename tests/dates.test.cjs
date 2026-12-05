// Run with Node 22+ and jsdom 26 available on NODE_PATH.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const {JSDOM} = require('jsdom');

const root = path.resolve(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
const training = '继续对新入职员工按计划进行培训。';

function editor(t, now = '2024-12-29T00:00:00Z') {
  const {window} = new JSDOM(html, {runScripts: 'outside-only'});
  t.after(() => window.close());
  window.scrollTo = () => {};
  window.confirm = () => true;
  const clock = Date.parse(now), NativeDate = window.Date;
  window.Date = class extends NativeDate {
    constructor(...args) { super(...(args.length ? args : [clock])); }
    static now() { return clock; }
  };
  // Run the real browser scripts in the page's loading order.
  for (const [, filename] of html.matchAll(/<script src="([^"?]+)/g)) {
    window.eval(fs.readFileSync(path.join(root, filename), 'utf8'));
  }
  const get = id => window.document.getElementById(id);
  const select = selector => window.document.querySelector(selector);
  const change = (id, value) => {
    get(id).value = value;
    get(id).dispatchEvent(new window.Event('change', {bubbles: true}));
  };
  const choose = (year, issue) => { get('reportYear').value = year; change('reportIssue', issue); };
  return {window, get, select, change, choose};
}

function periodError(window, year, issue) {
  try { window.ReportDates.period(year, issue); }
  catch (err) { return err.message; }
  assert.fail(`Expected ${year}/${issue} to be invalid`);
}

test('Sunday near New Year initializes to the ISO week-year of the report', async t => {
  const {get} = editor(t);
  await Promise.resolve();
  assert.equal(get('reportYear').value, '2025');
  assert.equal(get('reportIssue').value, '1');
  assert.equal(get('reportPeriod').value, '2024年12月29日 ～ 2025年1月4日');
  assert.equal(get('signDate').value, '2025-01-04');
});

test('browser period API and direct Word export report identical validation errors', async t => {
  const {window} = editor(t);
  for (const [year, issue] of [[2025, 53], [2025, 0], [2025, 1.5], [1999, 1], [2100, 1], [2025, '1e1']]) {
    const message = periodError(window, year, issue);
    const sameError = err => err.message === message;
    await assert.rejects(window.ReportBrowser.request('/api/export', {year, issue}), sameError);
    await assert.rejects(window.ReportWord.exportDocx(null, {year, issue}), sameError);
  }
  const p = await window.ReportBrowser.request('/api/period', {year: '2028', issue: '53'});
  assert.equal(p.start, '2028-12-24');
  assert.equal(p.end, '2028-12-30');
  await assert.rejects(window.ReportWord.exportDocx(null, {year: 2028, issue: 53}), /DOCX ZIP/);
});

test('invalid issue removes stale dates and prevents either Word export or rollover', async t => {
  const {window, get, select, choose, change} = editor(t);
  choose(2025, 52);
  get('reportIssue').value = '53';
  get('reportIssue').dispatchEvent(new window.Event('input', {bubbles: true}));
  assert.equal(get('reportPeriod').value, '', 'invalid input must not show the previous range before blur');
  change('reportIssue', '53');
  await Promise.resolve();
  assert.equal(get('reportPeriod').value, '');
  assert.equal(get('signDate').value, '');
  assert.doesNotMatch(get('pageSubtitle').textContent, /2025年/);
  assert.equal(get('reportIssue').max, '52');
  let requests = 0;
  const request = window.ReportBrowser.request;
  window.ReportBrowser.request = (...args) => { if (args[0] === '/api/export') requests++; return request(...args); };
  get('previewBtn').click();
  get('bottomPreview').click();
  select('.new-report').click();
  assert.equal(requests, 0);
  assert.equal(get('reportIssue').value, '53');
});

test('confirmed next report clears prior-period content; cancel leaves it untouched', async t => {
  const {window, get, select, choose} = editor(t);
  choose(2020, 52);
  window.ReportBrowser.bindPrevious({station: '测试', compressor_ids: ['AA', 'BB', 'CC']});
  window.setImportSource({filename: 'old.docx', sha256: '0'.repeat(64)});
  const imageInput = get('imageInput');
  Object.defineProperty(imageInput, 'files', {value: [{type: 'image/png', size: 10}]});
  window.FileReader = class { readAsDataURL() { this.result = 'data:image/png;base64,AAAA'; this.onload(); } };
  imageInput.dispatchEvent(new window.Event('change'));
  get('workText').value = 'OLD_BODY';
  get('rawWorkText').value = 'OLD_RAW';
  get('nextWork').value = 'OLD_PLAN';
  get('imageCaption').value = 'OLD_CAPTION';
  get('promptText').value = 'OLD_PROMPT_WITH_RAW';
  get('reportPrefix').value = '123';
  get('preparedBy').value = 'OLD_SIGNER';
  get('leakFound').value = '5';
  select('.compressor-row .total').value = '222';
  select('.calc-prev-total').value = '111';
  select('.rate').value = '99';

  let message;
  window.confirm = text => { message = text; return false; };
  select('.new-report').click();
  assert.match(message, /2021.*第\s*1\s*期/);
  assert.match(message, /清空.*下载草稿/);
  assert.equal(get('reportYear').value, '2020');
  assert.equal(get('reportIssue').value, '52');
  assert.equal(get('workText').value, 'OLD_BODY');
  assert.equal(window.collectData().image_data, 'data:image/png;base64,AAAA');
  window.confirm = () => true;
  select('.new-report').click();
  assert.equal(get('reportYear').value, '2021');
  assert.equal(get('reportIssue').value, '1');
  assert.equal(get('signDate').value, '2021-01-02');
  assert.equal(window.collectData().time_offset.period_end, '2021-01-02T07:00:00.000Z');
  for (const id of ['workText', 'rawWorkText', 'imageCaption', 'preparedBy', 'leakFound']) assert.equal(get(id).value, '', id);
  assert.equal(get('reportPrefix').value,'08020');
  assert.doesNotMatch(get('promptText').value, /OLD_/);
  assert.doesNotMatch(get('importSource').textContent, /old\.docx/);
  assert.equal(get('nextWork').value, training);
  assert.equal(select('.compressor-row .total').value, '');
  assert.equal(select('.calc-prev-total').value, '');
  assert.equal(select('.rate').value, '100');
  assert.equal(window.collectData().image_data, '');
  assert.equal(window.collectData().import_source, null);
  assert.equal(window.ReportBrowser.station(), '测试');
  assert.equal(window.ReportBrowser.unit('机组01'), 'AA');
  assert.doesNotMatch(select('#preview-9 .preview-body').textContent, /OLD_/);
});

test('rollover follows 52-issue years and leaves the last supported year unchanged', async t => {
  const {window, get, select, choose} = editor(t);
  choose(2025, 52);
  select('.new-report').click();
  assert.equal(get('reportYear').value, '2026');
  assert.equal(get('reportIssue').value, '1');
  choose(2099, 53);
  let confirmations = 0;
  window.confirm = () => { confirmations++; return true; };
  get('workText').value = 'KEEP';
  select('.new-report').click();
  assert.equal(confirmations, 0);
  assert.equal(get('reportYear').value, '2099');
  assert.equal(get('reportIssue').value, '53');
  assert.equal(get('workText').value, 'KEEP');
});

test('manual dates update the linked period and signature without clearing work', t => {
 const {get,choose,change}=editor(t);
 choose(2025,2);
 get('workText').value='KEEP';
 change('reportDate','2025-01-18');
 assert.equal(get('reportIssue').value,'3');
 assert.equal(get('signDate').value,'2025-01-18');
 assert.equal(get('workText').value,'KEEP');
 change('reportIssue','4');
 assert.equal(get('reportDate').value,'2025-01-25');
 assert.equal(get('workText').value,'KEEP');
});

test('updatePeriod(false) shows a restored period without rewriting saved fields', async t => {
  const {window, get, select} = editor(t);
  get('reportYear').value = '2021';
  get('reportIssue').value = '1';
  get('signDate').value = '2021-01-05';
  select('.air-current').value = '80';
  get('airA').value = '84';
  get('workText').value = 'SAVED';
  await window.updatePeriod(false);
  assert.equal(get('reportPeriod').value, '2020年12月27日 ～ 2021年1月2日');
  assert.equal(get('signDate').value, '2021-01-05');
  assert.equal(get('airA').value, '84');
  assert.equal(get('workText').value, 'SAVED');
});

test('validated previous import applies the next period across a year boundary', t => {
  const {window, get} = editor(t);
  const previous = {period: {year: 2020, issue: 52}};
  get('workText').value = 'OLD';
  const next = window.ReportBrowser.applyNextPeriodFromPrevious(previous);
  assert.equal(next.year, 2021);
  assert.equal(next.issue, 1);
  assert.equal(get('reportPeriod').value, '2020年12月27日 ～ 2021年1月2日');
  assert.equal(get('signDate').value, '2021-01-02');
  assert.equal(get('workText').value, '');
  assert.equal(window.collectData().time_offset.period_end, '2021-01-02T07:00:00.000Z');
  get('signDate').value = '2021-01-10';
  window.ReportBrowser.applyNextPeriodFromPrevious(previous);
  assert.equal(get('signDate').value, '2021-01-10');
  assert.throws(() => window.ReportBrowser.applyNextPeriodFromPrevious({period: {year: 2025, issue: 53}}), /52/);
  assert.throws(() => window.ReportBrowser.applyNextPeriodFromPrevious({period: {year: 2099, issue: 53}}), /2099/);
  assert.equal(get('reportYear').value, '2021');
});

test('manual year edits immediately invalidate stale dates before confirmation', t => {
  const {window, get, choose, change} = editor(t);
  choose(2020, 52);
  get('reportYear').value = '2025';
  get('reportYear').dispatchEvent(new window.Event('input', {bubbles: true}));
  assert.equal(get('reportPeriod').value, '');
  assert.equal(get('reportIssue').max, '52');
  window.confirm = () => false;
  change('reportIssue', '52');
  assert.equal(get('reportYear').value, '2025');
  assert.equal(get('signDate').value, '2025-12-27');
});

 test('Saturday ownership covers three year boundaries and recognizes old ISO labels',t=>{
 const {window}=editor(t), d=window.ReportDates;
 for(const [y,n,end] of [[2026,52,'2027-01-02'],[2027,52,'2028-01-01'],[2028,53,'2029-01-06']]){
  assert.equal(d.issueCount(y),n);
  assert.equal(d.nextPeriod(y,n).end,end);
  assert.equal(d.nextPeriod(y,n).issue,1);
 }
 const lines=['（2026年12月27日～2027年1月2日）'];
 assert.equal(d.sourcePeriod(2026,53,lines).legacyNumber,true);
 assert.equal(d.sourcePeriod(2027,1,lines).end,'2027-01-02');
 assert.throws(()=>d.sourcePeriod(2026,52,lines),/期号不符/);
 });
