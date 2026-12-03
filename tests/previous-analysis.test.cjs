const {test} = require('node:test');
const assert = require('node:assert/strict');
require('../legacy.js');

if (process.env.LEGACY_QA_DOC) test('approved binary DOC provides all four drain periods', () => {
  global.window = global;
  require('../browser.js');
  const bytes = require('node:fs').readFileSync(process.env.LEGACY_QA_DOC);
  const {previous_analysis: {leak, drain}, analysis} = ReportLegacy.importData(bytes);
  assert.equal(leak.totals.length, 6);
  for (const measures of [drain.liquid, drain.dust]) {
    assert.equal(measures.length, 4);
    assert.ok(measures.some(value => typeof value === 'number'));
  }
  assert.match(analysis.join('\n'), /历年排污量：液体 .*粉尘 /);
});

test('previous analysis distinguishes blank, zero and unknown without scavenging digits', () => {
  const result = ReportLegacy.previousAnalysis({
    leakLines: ['本周发现漏点０处，处理正常 起，待处理X起。'],
    leakTotals: ['', '0', '未知3', '4', '5', '6'],
    leakDetails: [['2026-01-02', '', '已完成']],
    drainLines: ['本周，测试站进行排污作业0次。'],
    drainDetails: [['测试段', '测试站', '', '测试描述']],
    liquid: ['m³', '液体０ m³', '液体3.125', '液体1-2 m³'],
    dust: ['0 kg', '粉尘 kg', '粉尘2.25 kg', '3 m³'],
  });
  assert.deepEqual(result.previous_analysis.leak.counts, [0, '', null]);
  assert.deepEqual(result.previous_analysis.leak.totals, ['', 0, null, 4, 5, 6]);
  assert.equal(result.previous_analysis.drain.count, 0);
  assert.deepEqual(result.previous_analysis.drain.liquid, ['', 0, 3.125, null]);
  assert.deepEqual(result.previous_analysis.drain.dust, [0, '', 2.25, null]);
  const display = result.analysis.join('\n');
  assert.match(display, /周累计：发现 （空白），处理 0/);
  assert.match(display, /月累计：发现 （未知），处理 4/);
  assert.match(display, /测试描述/);
  assert.match(display, /历年排污量：液体 （未知），粉尘 （未知）/);
});

test('missing or ambiguous summary does not become blank or zero', () => {
  const {previous_analysis: data} = ReportLegacy.previousAnalysis({
    drainLines: ['本周进行排污作业0次。', '本周进行排污作业1次。'],
  });
  assert.deepEqual(data.leak.counts, [null, null, null]);
  assert.equal(data.drain.count, null);
  assert.deepEqual(data.drain.liquid, [null, null, null, null]);
});

test('DOCX import reads details and independent values from the merged tables', async () => {
  const {chromium} = require('playwright');
  const {pathToFileURL} = require('node:url');
  const browser = await chromium.launch();
  try {
    const page = await browser.newPage();
    await page.goto(pathToFileURL(require('node:path').join(__dirname, '../index.html')).href);
    const data = await page.evaluate(async () => {
      for (const raw of ['1e3','-1','未知3']) {
        let error;
        try { await ReportBrowser.request('/api/export',{year:2026,issue:30,drain_year_liquid:raw}); } catch(e) { error=e.message; }
        if(!error?.includes('排污量')) throw new Error('未拦截无效排污量');
      }
      const {blob} = await ReportBrowser.request('/api/export', {
        year: 2026, issue: 30, compressors: [], compressor_fault: {},
        leak_found: 0, leak_done: '', leak_pending: 'X',
        leak_week_found: '', leak_week_done: 0, leak_month_found: '未知3',
        leak_detail: {status: '测试漏点'}, drain_count: '',
        drain_detail: {segment: '测试段', description: '测试排污'},
        drain_week_liquid: 0, drain_month_liquid: '', drain_year_liquid: '17.25', drain_history_liquid: 12,
      });
      return (await ReportWord.importPrevious(await blob.arrayBuffer(), 'test.docx')).previous_analysis;
    });
    assert.deepEqual(data.leak.counts, [0, '', null]);
    assert.deepEqual(data.leak.totals.slice(0, 3), ['', 0, null]);
    assert.deepEqual(data.leak.details, [['', '测试漏点', '']]);
    assert.equal(data.drain.count, '');
    assert.deepEqual(data.drain.liquid, [0, '', 17, 12]);
    assert.equal(data.drain.details[0][3], '测试排污');
  } finally {
    await browser.close();
  }
});
