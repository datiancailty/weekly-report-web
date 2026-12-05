// Run with Node's test runner and Playwright installed (see README).
const assert = require('node:assert/strict');
const { readFile } = require('node:fs/promises');
const { execFileSync } = require('node:child_process');
const { createServer } = require('node:http');
const path = require('node:path');
const { after, before, test } = require('node:test');
const { chromium } = require('playwright');

const root = path.resolve(__dirname, '..');
const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css' };
const server = createServer(async (req, res) => {
  const { pathname } = new URL(req.url, 'http://localhost');
  const file = path.join(root, pathname === '/' ? 'index.html' : pathname);
  try {
    res.setHeader('Content-Type', `${types[path.extname(file)] || 'text/plain'}; charset=utf-8`);
    res.end(await readFile(file));
  } catch {
    res.writeHead(404).end();
  }
});
let browser, url;
before(async () => {
  await new Promise((resolve, reject) => server.listen(0, '127.0.0.1', resolve).once('error', reject));
  url = `http://127.0.0.1:${server.address().port}`;
  browser = await chromium.launch();
});
after(async () => {
  await browser?.close();
  if (server.listening) await new Promise(resolve => server.close(resolve));
});

function browserTest(name, exercise) {
  test(name, async () => {
    const page = await browser.newPage();
    try {
      const errors = [];
      page.on('pageerror', error => errors.push(error.message));
      page.setDefaultTimeout(1800);
      await page.clock.setFixedTime(new Date('2026-08-22T06:00:00Z'));
      await page.goto(url);
      await exercise(page);
      assert.deepEqual(errors, []);
    } finally {
      await page.close();
    }
  });
}
browserTest('template layout keeps correction controls horizontal and tables locally scrollable', async page => {
  for (const width of [1440, 390]) {
    await page.setViewportSize({width,height:900});
    const layout=await page.evaluate(()=>{
      const panel=document.querySelector('#compressorCalcPanel');
      panel.closest('.page').classList.add('active');
      panel.hidden=false;
      const correction=panel.querySelector('.runtime-correction');
      correction.open=true;
      const boxes=[...correction.querySelectorAll('summary,input')].map(x=>x.getBoundingClientRect());
      const last=boxes.at(-1);
      const reachable=last.right<=panel.getBoundingClientRect().left+panel.scrollWidth;
      const noPageOverflow=document.documentElement.scrollWidth<=innerWidth;
      panel.closest('.page').classList.remove('active');
      document.querySelector('#page-station').classList.add('active');
      const drain=document.querySelector('#drainCard .table-scroll');
      return {horizontal:boxes.every((box,i)=>box.width>0&&(!i||box.left>=boxes[i-1].right)&&Math.abs(box.y+box.height/2-boxes[0].y-boxes[0].height/2)<5),reachable,local:noPageOverflow&&drain.clientWidth>0&&drain.clientWidth<=innerWidth&&document.documentElement.scrollWidth<=innerWidth};
    });
    assert.deepEqual(layout,{horizontal:true,reachable:true,local:true},`viewport ${width}`);
  }
  assert.deepEqual(await page.locator('#compressorFaultCard th').allTextContents(),['站场','机组','日期/时间','故障停机原因','处理办法及结果','备注']);
  assert.equal(await page.locator('.leak-preview tr:last-child td').first().getAttribute('colspan'),'4');
  assert.equal(await page.locator('.leak-preview tr:first-child th:nth-child(5)').getAttribute('colspan'),'2');
  assert.equal(await page.locator('#drainCard .word-grid tr').count(),7);
});

browserTest('four generator overrides feed preview and Word without changing raw readings or diesel offset', async page => {
  page.on('dialog',dialog=>dialog.accept());
  const actual=await page.evaluate(async()=>{
    const set=(selector,value)=>{const field=document.querySelector(selector);field.value=value;field.dispatchEvent(new Event('input',{bubbles:true}));};
    for(const [i,week,total] of [[1,'10','1001'],[2,'0','1002'],[3,'30','1003'],[4,'12.5','1004.6']]){
      set(`#gen-week-override-${i}`,week);set(`#gen-official-total-override-${i}`,total);
    }
    const preview=[...document.querySelectorAll('#preview-5 .table-scroll:first-child tbody tr')].map(r=>[r.cells[2].textContent,r.cells[3].textContent]);
    const {blob}=await ReportBrowser.request('/api/export',collectData());
    const zip=await JSZip.loadAsync(await blob.arrayBuffer());
    const doc=new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'),'application/xml');
    const rows=[...doc.getElementsByTagNameNS('*','tbl')[7].getElementsByTagNameNS('*','tr')];
    const word=rows.slice(2,6).map(r=>[...r.getElementsByTagNameNS('*','tc')].slice(2,4).map(c=>[...c.getElementsByTagNameNS('*','t')].map(t=>t.textContent).join('')));
    set('#diesel-gen-prev','50');set('#diesel-gen-current','60');
    set('#gen-week-override-4','');set('#gen-official-total-override-4','');
    return {preview,word,auto:collectGeneratorCalculation().at(-1)};
  });
  const expected=[['10','1001'],['0','1002'],['30','1003'],['12.5','1004.6']];
  assert.deepEqual(actual.preview,expected);
  assert.deepEqual(actual.word,expected);
  assert.deepEqual(actual.auto,{unit:'柴油发电机',previous_total:'50',current_total:'60',offset:'0',projected_total:'60',week_run:'10.0',official_total:'60.0'});
});

browserTest('stop forms fit desktop at default zoom and station workbenches preserve inputs', async page => {
  for(const width of [1440,1280,1024]){
    await page.setViewportSize({width,height:900});
    const fit=await page.evaluate(()=>{
      showPage('compressor');
      document.querySelector('#preview-1').classList.remove('collapsed');
      return ['.stop-form-grid','.compressor-fault-grid','.normal-stop-preview','.compressor-fault-preview'].map(selector=>{const x=document.querySelector(selector);return x&&[x.clientWidth,x.scrollWidth,x.parentElement.clientWidth,x.parentElement.scrollWidth];});
    });
    assert.ok(fit.every(v=>v&&v[0]>0&&v[1]<=v[0]+1&&v[3]<=v[2]+1),`viewport ${width}: ${JSON.stringify(fit)}`);
  }
  await page.evaluate(()=>showPage('station'));
  await page.locator('#coordination').fill('测试协调事项');
  assert.match(await page.locator('#preview-3').textContent(),/测试协调事项/);
  assert.equal(await page.locator('#leakCard thead th[colspan="2"]').count(),3);
  await page.locator('#leakTotalMode').selectOption('manual');
  await page.locator('#leakTotal0').fill('16');
  assert.equal(await page.locator('.leak-preview tr:last-child td:nth-child(2)').textContent(),'16');
  await page.locator('#leakTotalMode').selectOption('auto');
  assert.equal(await page.locator('#leakTotal0').isVisible(),false);
});

browserTest('all six pages fit the viewport and leak/drain columns retain their mappings', async page => {
  for(const width of [390,1024,1440]){
    await page.setViewportSize({width,height:900});
    const issues=await page.evaluate(()=>[...document.querySelectorAll('.nav-item[data-page]')].flatMap(nav=>{
      showPage(nav.dataset.page);
      const section=document.querySelector('.page.active');
      section.querySelectorAll('.output-preview').forEach(x=>x.classList.remove('collapsed'));
      section.querySelectorAll('details').forEach(x=>x.open=true);
      return document.documentElement.scrollWidth>innerWidth?[nav.dataset.page]:[];
    }));
    assert.deepEqual(issues,[],`viewport ${width}`);
  }
  await page.evaluate(()=>showPage('station'));
  assert.deepEqual(await page.locator('.leak-auto-total').allTextContents(),Array(6).fill('—'));
  for(const width of [390,1024,1440]){
    await page.setViewportSize({width,height:900});
    const checks=await page.evaluate(()=>[...document.querySelectorAll('.drain-period-table')].map(table=>{
      const [,head,liquid,dust]=table.rows;
      const second=[liquid.cells[0],...dust.cells];
      return getComputedStyle(table).tableLayout==='fixed' && [...head.cells].every((cell,i)=>{
        const h=cell.getBoundingClientRect();
        return h.width>0 && [liquid.cells[i],second[i]].every(td=>{
          const r=td.getBoundingClientRect();return Math.abs(h.left-r.left)<1&&Math.abs(h.right-r.right)<1;
        });
      });
    }));
    assert.deepEqual(checks,[true,true],`viewport ${width}`);
  }
  await page.locator('#drainStation1').fill('第一行测试站');
  assert.equal(await page.locator('.drain-preview tr:nth-child(2) td:nth-child(3)').textContent(),'第一行测试站');
  assert.equal(await page.locator('#drainStation2Manual').inputValue(),'');
  await page.locator('#drainDescription2').fill('第二行测试');
  assert.match(await page.locator('.drain-preview tr:nth-child(3)').textContent(),/第二行测试/);
  const exportRow=()=>page.evaluate(async()=>{
    const {blob}=await ReportBrowser.request('/api/export',collectData());
    const zip=await JSZip.loadAsync(await blob.arrayBuffer());
    const xml=new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'),'application/xml');
    const rows=xml.getElementsByTagNameNS('*','tbl')[4].getElementsByTagNameNS('*','tr');
    if(rows[1].getElementsByTagNameNS('*','tc')[2].textContent!=='第一行测试站')throw new Error('First drainage station did not export');
    return [...rows[2].getElementsByTagNameNS('*','tc')].map(cell=>cell.textContent);
  });
  const station=page.locator('.drain-preview tr:nth-child(3) td:nth-child(3)');
  assert.equal(await station.textContent(),'');
  assert.deepEqual(await exportRow(),['2','','','','第二行测试']);
  await page.locator('#drainStation2Manual').fill('测试场站');
  assert.equal(await station.textContent(),'测试场站');
  assert.deepEqual(await exportRow(),['2','','测试场站','','第二行测试']);
});

browserTest('default blank master exports without selecting any file', async page => {
  const summary = await page.evaluate(async () => {
    const {blob, filename} = await window.ReportBrowser.request('/api/export', {year: 2026, issue: 30, compressors: [], compressor_fault: {}});
    const zip = await window.JSZip.loadAsync(await blob.arrayBuffer());
    const doc = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
    const tables = doc.getElementsByTagNameNS('*', 'tbl');
    return {filename, tables: tables.length, drainRows: tables[4].getElementsByTagNameNS('*', 'tr').length};
  });
  assert.match(summary.filename, /第30期/);
  assert.equal(summary.tables, 13);
  assert.equal(summary.drainRows, 7);
  assert.match(await page.locator('#templateStatus').textContent(), /已就绪：内置空白母版/);
});

browserTest('Word download and notification share the fixed prefix and current period', async page => {
  for (const [issue, date] of [[48,'20261128'],[49,'20261205']]) {
    await page.evaluate(issue=>{ReportBrowser.selectPeriod(ReportDates.period(2026,issue)); ReportBrowser.updatePeriod();},issue);
    const expected=`08020 WKC3站第${issue}期生产运行周报${date}.docx`;
    const download=page.waitForEvent('download');
    await page.locator('#previewBtn').click();
    assert.equal((await download).suggestedFilename(),expected);
    assert.ok(await page.getByText(`已生成 ${expected}`,{exact:true}).isVisible());
  }
});
browserTest('section nine keeps manually edited meeting notes separate from GPT and exports both headings', async page => {
  assert.equal(await page.locator('#meetingWork').inputValue(), '1、本周无更新。');
  assert.match(await page.locator('#promptText').inputValue(), /不整理例会纪要/);
  await page.locator('#meetingWork').evaluate(el => { el.value = '1、手填测试。'; el.dispatchEvent(new Event('input', {bubbles:true})); });
  await page.locator('#workText').evaluate(el => { el.value = '二、各专业重点工作完成情况：\n1、专业测试。'; el.dispatchEvent(new Event('input', {bubbles:true})); });
  const expected = '一、例会纪要相关工作执行情况：\n1、手填测试。\n二、各专业重点工作完成情况：\n1、专业测试。';
  assert.equal(await page.locator('#preview-9 pre').textContent(), expected);
  const download = page.waitForEvent('download');
  await page.locator('#previewBtn').click();
  const doc = await readFile(await (await download).path());
  const actual = await page.evaluate(async bytes => {
    const zip = await window.JSZip.loadAsync(Uint8Array.from(bytes));
    const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
    const cell = xml.getElementsByTagNameNS('*','tbl')[11].getElementsByTagNameNS('*','tr')[1].getElementsByTagNameNS('*','tc')[1];
    return [...cell.getElementsByTagNameNS('*','p')].map(p => [...p.getElementsByTagNameNS('*','t')].map(t=>t.textContent).join('')).filter(Boolean).join('\n');
  }, [...doc]);
  assert.equal(actual, expected);
});

browserTest('old section nine drafts split into two fields and new drafts preserve a cleared meeting section', async page => {
  const values = {reportYear:'2026',reportIssue:'30',workText:'一、例会纪要相关工作执行情况：\n1、原纪要。\n二、各专业重点工作完成情况：\n1、原专业。'};
  const restore = values => page.locator('#webDraft').setInputFiles({name:'draft.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify({format:'weekly-report-web-v2',values}))});
  await restore(values);
  await page.waitForFunction(() => document.querySelector('#workText').value === '1、原专业。');
  assert.equal(await page.locator('#meetingWork').inputValue(), '1、原纪要。');
  await restore({...values,meetingWork:'',workText:'1、新专业。'});
  await page.waitForFunction(() => document.querySelector('#workText').value === '1、新专业。');
  assert.equal(await page.locator('#meetingWork').inputValue(), '');
});

browserTest('editable equipment defaults update all linked previews without blur', async page => {
  assert.equal(await page.locator('#stationName').inputValue(), 'WKC3');
  assert.equal(await page.locator('#legacyProblem').inputValue(), '站场存在的需整改问题已汇总EAM');
  assert.equal(await page.getByText('最终以WPS Word为准').count(), 0);
  await nav(page,'compressor');
  assert.equal(await page.locator('#compressorStationName').inputValue(), 'WKC3');
  await page.locator('#compressorStationName').fill('TestStation');
  assert.equal(await page.locator('#stationName').inputValue(), 'TestStation');
  await page.locator('#preview-1 .preview-toggle').click();
  await page.locator('#unitName1').fill('TEST-A');
  assert.match(await page.locator('#preview-1').innerText(), /TestStation.*TEST-A/s);
  assert.match(await page.locator('.unit-block').first().innerText(), /TEST-A/);
  assert.equal(await page.locator('#compressorFaultUnit option').first().textContent(), 'TEST-A');
  await page.locator('#unitName1').fill('');
  assert.equal(await page.locator('#preview-1 table').first().locator('tbody tr').first().locator('td').nth(1).textContent(), '');
});

browserTest('renamed equipment and stop records keep their positions in exported Word', async page => {
  await nav(page, 'compressor');
  await page.locator('#unitName2').fill('TEST-B');
  await page.locator('.unit-block').nth(1).locator('input[placeholder="停机原因"]').fill('normal test');
  await page.locator('#compressorFaultUnit').selectOption('机组02');
  await page.locator('textarea[placeholder="请输入故障描述"]').fill('fault test');
  assert.match(await page.locator('#preview-1').textContent(), /TEST-B.*normal test.*TEST-B.*fault test/s);
  page.on('dialog', dialog => dialog.accept());
  const download = page.waitForEvent('download');
  await page.locator('#previewBtn').click();
  const bytes = await readFile(await (await download).path());
  const tables = await page.evaluate(async bytes => {
    const zip = await window.JSZip.loadAsync(Uint8Array.from(bytes));
    const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
    return Array.from(xml.getElementsByTagNameNS('*','tbl'), el => el.textContent);
  }, [...bytes]);
  assert.equal(tables.length, 13);
  assert.match(tables[0], /WKC3.*TEST-B/s);
  assert.match(tables[1], /TEST-B.*normal test/s);
  assert.match(tables[2], /TEST-B.*fault test/s);
});

browserTest('invalid equipment labels stay editable but cannot produce a non-importable report', async page => {
  const results = await page.evaluate(async () => {
    const results=[];
    for(const [station, unit] of [['','CC401'],['WKC3',''],['WKC3','CC402'],['WKC3','CC/401']]){
      document.querySelector('#stationName').value=station;
      document.querySelector('#unitName1').value=unit;
      try { await window.ReportBrowser.request('/api/export',{year:2026,issue:30,compressors:[]});results.push('exported'); }
      catch(e){results.push(e.message);}
    }
    return results;
  });
  assert.equal(results.filter(x=>x==='exported').length,0);
});

browserTest('renamed Word carries compressor totals into the next period with the same default template', async page => {
  let rejectTemplate=false;
  page.on('dialog', dialog => rejectTemplate && dialog.message().includes('与内置母版不同') ? dialog.dismiss() : dialog.accept());
  const bytes = await page.evaluate(async () => {
    document.querySelector('#stationName').value='WKC3站站';
    document.querySelector('#unitName2').value='TEST-B';
    const {blob}=await window.ReportBrowser.request('/api/export',{year:2026,issue:34,compressors:[{unit:'机组01',total:'100'},{unit:'机组02',total:'200'},{unit:'机组03',total:'300'}]});
    return [...new Uint8Array(await blob.arrayBuffer())];
  });
  const parsedStation=await page.evaluate(async bytes=>(await window.ReportWord.importPrevious(Uint8Array.from(bytes).buffer,'review.docx')).station,bytes);
  assert.equal(parsedStation,'WKC3');
  const previous={name:'review.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(bytes)};
  await page.locator('#reportIssue').fill('35');
  await page.locator('#reportIssue').press('Tab');
  await nav(page, 'compressor');
  await page.locator('#unitName2').fill('WRONG-B');
  await nav(page, 'basic');
  await page.locator('#previousReportInput').setInputFiles(previous);
  await page.getByText(/导入失败：当前填写的站场或机组编号与上一期不一致/).waitFor();
  assert.deepEqual(await page.locator('.calc-prev-total').evaluateAll(a=>a.map(e=>e.value)),['','','']);
  await nav(page, 'compressor');
  await page.locator('#unitName2').fill('TEST-B');
  await nav(page, 'basic');
  await page.locator('#previousReportInput').setInputFiles(previous);
  await page.waitForFunction(()=>document.querySelector('#importSource').textContent.includes('review.docx'));
  assert.deepEqual(await page.locator('.calc-prev-total').evaluateAll(a=>a.map(e=>e.value)),['100','200','300']);
  assert.equal(await page.locator('#unitName2').inputValue(),'TEST-B');
  assert.match(await page.evaluate(async ()=>(await window.ReportBrowser.request('/api/export',{year:2026,issue:35,compressors:[]})).filename), /第35期/);
  await page.reload();
  await page.locator('#reportIssue').fill('35');
  await page.locator('#reportIssue').press('Tab');
  await page.locator('#previousReportInput').setInputFiles(previous);
  await page.waitForFunction(()=>document.querySelector('#importSource').textContent.includes('review.docx'));
  assert.equal(await page.locator('#unitName2').inputValue(),'TEST-B');
  rejectTemplate=true;
  await assert.rejects(page.evaluate(()=>window.ReportBrowser.request('/api/export',{year:2026,issue:35,compressors:[]})), /已取消导出/);
  rejectTemplate=false;
  assert.match(await page.evaluate(async ()=>(await window.ReportBrowser.request('/api/export',{year:2026,issue:35,compressors:[]})).filename), /第35期/);
});

const nav = (page, section) => page.locator(`[data-page="${section}"]`).click();
const values = locator => locator.evaluateAll(fields => fields.map(field => field.value));
async function fill(scope, data) {
  for (const [selector, value] of Object.entries(data)) await scope.locator(selector).fill(value);
}
const firstCompressor = '.compressor-row[data-unit="机组01"]';
const firstCompCalc = '.compressor-calc-row[data-unit="机组01"]';
const firstGen = '.generator-table tr[data-unit="1#燃气发电机"]';
const firstGenCalc = '.generator-calc-row[data-unit="1#燃气发电机"]';
const airA = '.air-calc-row[data-unit="A"]';

browserTest('formal export rejects negative hours and rounded generator totals above 170', async page => {
  const result = await page.evaluate(async () => {
    const compressors=[...document.querySelectorAll('.compressor-row .run')];
    const generators=[...document.querySelectorAll('.gen-hours')];
    const set=(fields,values)=>fields.forEach((field,i)=>field.value=values[i]??'');
    const checks=[];
    set(compressors,['-5']);checks.push(checkCompressors());
    set(compressors,['170','170','170']);checks.push(checkCompressors());
    set(compressors,['170.01']);checks.push(checkCompressors());
    set(generators,['175','-10']);checks.push(updateGen());
    set(generators,['42.5','42.5','42.5','42.5']);checks.push(updateGen());
    set(generators,['42.5','42.5','42','42']);checks.push(updateGen());
    set(generators,['169.98','.06']);checks.push(updateGen());
    set(generators,['1e1']);checks.push(updateGen());
    set(generators,['0']);checks.push(updateGen());
    let error;
    try {await ReportWord.exportDocx(new ArrayBuffer(0),{...collectData(),compressors:[],generators:[{week:'-0.01'}]});} catch(e){error=e.message;}
    return {checks,error};
  });
  assert.deepEqual(result.checks,[false,true,false,false,false,true,false,false,true]);
  assert.match(result.error,/非负/);
});

browserTest('late draft and clipboard reads cannot overwrite a new report', async page => {
  const state = await page.evaluate(async () => {
    const year = el('reportYear').value, issue = el('reportIssue').value;
    const file = new File(['{}'], 'test.json');
    let finishDraft, finishPaste;
    file.text = () => new Promise(resolve => { finishDraft = resolve; });
    Object.defineProperty(navigator, 'clipboard', { value: {readText: () => new Promise(resolve => { finishPaste = resolve; })} });
    window.confirm = () => true;
    const dt = new DataTransfer();dt.items.add(file);
    const input = el('webDraft');input.files=dt.files;input.dispatchEvent(new Event('change'));
    el('pasteAiResult').click();document.querySelector('.new-report').click();
    const next = el('reportIssue').value;
    finishDraft(JSON.stringify({format:'weekly-report-web-v1',values:{reportYear:year,reportIssue:issue,workText:'旧草稿'}}));
    finishPaste('旧剪贴板');
    await new Promise(resolve => setTimeout(resolve,25));
    return [next,el('reportIssue').value,el('workText').value];
  });
  assert.deepEqual(state,[state[0],state[0],'']);
});

browserTest('removing a compressor input invalidates only outputs that depend on it', async page => {
  await nav(page, 'compressor');
  await page.locator('#toggleCompressorCalc').click();
  const calc = page.locator(firstCompCalc), row = page.locator(firstCompressor);
  await fill(calc, { '.calc-prev-total': '100', '.calc-prev-fault': '25', '.calc-current-total': '290' });
  assert.deepEqual(await values(row.locator('.run,.total,.since-fault')), ['190', '290', '215']);
  assert.match(await page.locator('#compressorValidation').innerText(), /超过 170 h/);
  await calc.locator('.calc-prev-fault').fill('');
  assert.deepEqual(await values(row.locator('.run,.total,.since-fault')), ['190', '290', '']);
  await calc.locator('.calc-prev-total').fill('');
  assert.deepEqual(await values(row.locator('.run,.total,.since-fault')), ['', '290', '']);
  assert.match(await page.locator('#compressorValidation').innerText(), /符合要求/);
  await calc.locator('.calc-current-total').fill('');
  assert.deepEqual(await values(row.locator('.run,.total,.since-fault')), ['', '', '']);
  assert.equal(await page.locator('#preview-1 tbody tr').first().locator('td').nth(6).textContent(), '');
});

browserTest('editing a runtime calculation does not redraw unrelated official values', async page => {
  // Seed the official values through the actual browser draft restore path.
  const draft = await page.evaluate(() => {
    // Re-create the removed selectors to build the original positional keys.
    const slots = [...document.querySelectorAll('.air-prev')].map(field => {
      const slot = document.createElement('select');
      field.before(slot);
      return slot;
    });
    const fields = [...document.querySelectorAll('main input:not([type=file]):not([data-unit-name],[data-station-mirror]),main select,main textarea:not(#promptText)')].filter(field=>field.id!=='reportDate'&&!field.hasAttribute('data-draft-named'));
    slots.forEach(slot => slot.remove());
    const data = {};
    const put = (selector, value) => {
      const field = document.querySelector(selector);
      data[field.id || `${field.tagName}:${fields.indexOf(field)}`] = value;
    };
    put('#reportYear', document.querySelector('#reportYear').value);
    put('#reportIssue', document.querySelector('#reportIssue').value);
    put('#airA', '808');
    put('.generator-table tr[data-unit="1#燃气发电机"] .gen-hours', '33');
    put('.generator-table tr[data-unit="1#燃气发电机"] .gen-total', '999');
    return {format: 'weekly-report-web-v1', values: data};
  });
  await page.locator('#webDraft').setInputFiles({name: 'synthetic-draft.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(draft))});
  await page.locator('#toast').filter({hasText: '草稿已恢复'}).waitFor({state: 'visible'});
  await nav(page, 'runtime');
  await page.locator('#toggleAirCalc').click();
  const otherAir = page.locator('.air-calc-row[data-unit="B"]');
  await otherAir.locator('.air-status').selectOption('备用');
  await otherAir.locator('.air-current').fill('22');
  assert.equal(await page.locator('#airB').inputValue(), '22');
  assert.equal(await page.locator('#airA').inputValue(), '808');
  assert.deepEqual(await values(page.locator(firstGen).locator('.gen-hours,.gen-total')), ['33', '999']);
  assert.match(await page.locator('#genTotal').innerText(), /33 h/);
  const ownAir = page.locator(airA);
  await ownAir.locator('.air-status').selectOption('备用');
  await ownAir.locator('.air-current').fill('900');
  assert.equal(await page.locator('#airA').inputValue(), '900');
  await ownAir.locator('.air-current').fill('');
  assert.equal(await page.locator('#airA').inputValue(), '');
  assert.equal(await page.locator('#airB').inputValue(), '22');
  assert.doesNotMatch(await page.locator('#preview-4 .preview-body').textContent(), /900/);
});

browserTest('removing a generator input invalidates only its dependent outputs and updates the sum', async page => {
  await nav(page, 'runtime');
  await page.locator('#toggleGeneratorCalc').click();
  const calc = page.locator(firstGenCalc), row = page.locator(firstGen);
  await fill(calc, { '.gen-prev': '90', '.gen-current': '120' });
  assert.deepEqual(await values(row.locator('.gen-hours,.gen-total')), ['30', '120']);
  await calc.locator('.gen-prev').fill('');
  assert.deepEqual(await values(row.locator('.gen-hours,.gen-total')), ['', '120']);
  assert.equal(await page.locator('#genTotal').innerText(), '0 h');
  assert.equal(await page.locator('#preview-5 tbody tr').first().locator('td').nth(2).textContent(), '');
  await calc.locator('.gen-current').fill('');
  assert.deepEqual(await values(row.locator('.gen-hours,.gen-total')), ['', '']);
});

browserTest('runtime clear buttons leave fixed rows, status and other cards intact', async page => {
  await nav(page, 'compressor');
  await page.locator('#toggleCompressorCalc').click();
  await fill(page.locator(firstCompCalc), { '.calc-prev-total': '100', '.calc-prev-fault': '25', '.calc-current-total': '290' });
  await fill(page.locator(firstCompressor), { '.fault': '2', '.reason': 'synthetic reason' });
  await page.locator(firstCompressor).locator('select').selectOption('运行');
  await page.locator('.unit-block input[placeholder="停机原因"]').first().fill('separate detail');
  const comp = page.locator('.compressor-table').locator('..').locator('..');
  await comp.getByRole('button', {name: '清空填写及计算值', exact: true}).click();
  assert.equal(await comp.locator('.compressor-row').count(), 3);
  assert.equal(await page.locator(firstCompressor).locator('select').inputValue(), '运行');
  assert.equal(await page.locator(firstCompressor).locator('[disabled]').inputValue(), '168');
  assert.deepEqual(await values(page.locator(firstCompressor).locator('input:not([disabled],[data-unit-name])')), Array(6).fill(''));
  assert.equal(await page.locator('#unitName1').inputValue(), 'CC401');
  assert.deepEqual(await values(page.locator(firstCompCalc).locator('input:not(.calc-offset)')), Array(9).fill(''));
  assert.match(await page.locator('#compressorValidation').innerText(), /符合要求/);
  assert.equal(await page.locator('.unit-block input[placeholder="停机原因"]').first().inputValue(), 'separate detail');

  await nav(page, 'runtime');
  const air = page.locator('#airCompressorCard'), gen = page.locator('#generatorCard');
  const diesel = gen.locator('tr[data-unit="柴油发电机"]');
  await page.locator('#toggleAirCalc').click();
  await page.locator(airA).locator('.air-status').selectOption('备用');
  await fill(page.locator(airA), { '.air-prev': '10', '.air-current': '12' });
  await page.locator('#toggleGeneratorCalc').click();
  await fill(page.locator(firstGenCalc), { '.gen-prev': '5', '.gen-current': '15' });
  await fill(diesel, { '.gen-hours': '200', '.gen-total': '300', '[placeholder="可不填"]': 'synthetic reason' });
  await page.locator('#generatorFaultCard tbody input:not([type])').first().fill('separate fault');
  assert.match(await page.locator('#genRemain').innerText(), /210 h，超过 170 h/);
  await air.getByRole('button', {name: '清空填写及计算值', exact: true}).click();
  assert.equal(await page.locator(airA).locator('.air-status').inputValue(), '备用');
  assert.deepEqual(await values(air.locator('input:not(.air-offset)')), Array(12).fill(''));
  assert.equal(await diesel.locator('.gen-hours').inputValue(), '200');
  await gen.getByRole('button', {name: '清空填写及计算值', exact: true}).click();
  assert.equal(await gen.locator('tbody tr').count(), 4);
  assert.equal(await page.locator('#generatorFaultCard tbody tr').count(), 4);
  assert.equal(await page.locator('#generatorFaultCard tbody input:not([type])').first().inputValue(), 'separate fault');
  assert.ok((await values(gen.locator('input:not(.gen-offset)'))).every(value => value === ''));
  assert.equal(await page.locator('#genTotal').innerText(), '0 h');
  assert.equal(await page.locator('#genRemain').innerText(), 'Word 逐行取整合计 0 h（上限 170 h）');
  assert.ok((await page.locator('#preview-5 tbody tr td:nth-child(3)').allTextContents()).every(value => value === ''));
  // Other calculation inputs and a refreshed time offset must not resurrect cleared results.
  await page.locator(airA).locator('.air-current').fill('1');
  await nav(page, 'compressor');
  await page.locator('#refreshTimeOffset').click();
  assert.equal(await page.locator(firstCompressor).locator('.total').inputValue(), '');
  assert.ok((await values(gen.locator('input:not(.gen-offset)'))).every(value => value === ''));
  const collected = await page.evaluate(() => collectData());
  assert.equal(collected.compressors[0].run, '');
  assert.ok(collected.generators.every(row => row.week === '' && row.total === ''));
});

browserTest('leak zero action updates counters and preview without changing detail', async page => {
  await nav(page, 'station');
  const leak = page.locator('#leakCard');
  const fields = await leak.locator('tbody tr:first-child input').all();
  const drain = page.locator('#drainCount');
  await drain.fill('18');
  await fields[0].fill('2026-08-12');
  await fields[1].fill('synthetic leak');
  await fields[2].fill('synthetic result');
  for (const field of fields.slice(3)) await field.fill('42');
  await fill(leak, { '#leakFound': '1', '#leakDone': '2', '#leakPending': '3' });
  await leak.getByRole('button', {name: '一键全 0'}).click();
  assert.deepEqual(await values(leak.locator('tbody tr:first-child input')), ['2026-08-12', 'synthetic leak', 'synthetic result', ...Array(6).fill('0')]);
  assert.deepEqual(await values(leak.locator('.sentence-editor input')), ['0', '0', '0']);
  assert.equal(await drain.inputValue(), '18');
  assert.match(await page.locator('#preview-2 .preview-body').textContent(), /发现漏点0处，处理完成0处，待处理0处/);
  assert.match(await page.locator('#preview-2 .preview-body').textContent(), /synthetic result/);
});

browserTest('old drafts convert only seconds readings and preserve subsequent positional fields', async page => {
  const draft = await page.evaluate(html => {
    const document = new DOMParser().parseFromString(html, 'text/html');
    document.querySelector('#reportYear').value='2026';
    document.querySelector('#reportIssue').value='34';
    for (const row of document.querySelectorAll('.air-calc-row')) {
      const unit = row.querySelector('.air-unit');
      row.querySelector('.air-status').value = '备用';
      unit.value = row.dataset.unit === 'A' ? 'second' : 'hour';
      row.querySelector('.air-prev').value = '100';
      row.querySelector('.air-current').value = row.dataset.unit === 'A' ? '401401' : '112';
    }
    document.querySelector('.gen-current').value = '83';
    const fields = document.querySelectorAll('main input:not([type=file]):not([data-unit-name],[data-station-mirror]),main select,main textarea:not(#promptText)');
    const values = Object.fromEntries([...fields].map((field,i) => [field.id || `${field.tagName}:${i}`,field.value]));
    return {format:'weekly-report-web-v2',values:{...values,reportYear:'2026',reportIssue:'34'}};
  }, execFileSync('git',['show','v1.2.4:index.html'],{cwd:root,encoding:'utf8'}));
  await page.reload();
  await page.locator('#webDraft').setInputFiles({name:'old-draft.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(draft))});
  await page.waitForFunction(() => document.querySelector('.gen-current').value === '83');
  assert.deepEqual(await values(page.locator('.air-prev')), ['100','100']);
  assert.deepEqual(await values(page.locator('.air-current')), [String(401401 / 3600),'112']);
  assert.deepEqual(await values(page.locator('.air-projected')), ['11.5','12']);
  assert.equal(await page.locator('#airCalcPanel select').count(), 2);
  const downloadPromise = page.waitForEvent('download');
  await page.evaluate(() => ReportBrowser.saveDraft(''));
  const saved = JSON.parse(await readFile(await (await downloadPromise).path(), 'utf8'));
  await page.reload();
  await page.locator('#webDraft').setInputFiles({name:'new-draft.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(saved))});
  await page.waitForFunction(() => document.querySelector('.gen-current').value === '83');
  assert.deepEqual(await values(page.locator('.air-current')), [String(401401 / 3600),'112']);
  assert.equal(await page.locator('.gen-current').first().inputValue(), '83');
});

browserTest('air standby separates weekly increase from cumulative hours', async page => {
  await nav(page, 'runtime');
  await page.locator('#toggleAirCalc').click();
  const row = page.locator('.air-calc-row[data-unit="B"]');
  await row.locator('.air-status').selectOption('备用');
  await fill(row, {'.air-prev':'100', '.air-current':'112'});
  assert.equal(await row.locator('.air-projected').inputValue(), '12');
  assert.equal(await row.locator('.air-total').inputValue(), '112');
  await row.locator('.air-status').selectOption('运行');
  const offset=Number(await row.locator('.air-offset').inputValue());
  assert.ok(offset>0);
  assert.ok(Math.abs(Number(await row.locator('.air-projected').inputValue())-(12+offset))<0.011);
  await row.locator('.air-status').selectOption('备用');
  await row.locator('.air-current').fill('111.5');
  assert.equal(await row.locator('.air-projected').inputValue(), '11.5');
  await row.locator('.air-prev').fill('');
  assert.equal(await row.locator('.air-projected').inputValue(), '');
  await row.locator('.air-prev').fill('113');
  assert.equal(await row.locator('.air-total').inputValue(), '');
  assert.match(await page.locator('#airReadingsError').textContent(), /低于上次累计/);
});

browserTest('air rounded Word baseline does not falsely reject a higher reading', async page => {
  const result=await page.evaluate(async()=>{
    const year=2026, issue=34;
    const {blob}=await ReportBrowser.request('/api/export',{year,issue,compressors:[],air_b:'113'});
    const previous=await ReportWord.importPrevious(await blob.arrayBuffer(),'synthetic.docx');
    const input={previous_total:previous.air_b,current_total:'112.7'};
    const hours=ReportWord.airHours(input.previous_total,input.current_total,0,true);
    const next=await ReportBrowser.request('/api/export',{year,issue:35,compressors:[],air_b:'113',air_calculation:[input],import_source:previous.import_source});
    return {prior:previous.air_b,hours,filename:next.filename};
  });
  assert.equal(result.prior,'113');
  assert.equal(result.hours.added,null);
  assert.match(result.hours.note,/取整/);
  assert.match(result.filename,/第35期/);
});

browserTest('temperature preview and Word validation use the same decimal values', async page => {
  await nav(page, 'stats');
  await fill(page, {'#tempHigh':'16.67','#tempLow':'16.88'});
  await assert.rejects(page.evaluate(()=>ReportBrowser.request('/api/export',{year:2026,issue:34,compressors:[],temp_high:'16.67',temp_low:'16.88'})),/最高值.*最低值/);
  await page.locator('#tempHigh').fill('16.88');
  const expected='本周地温检测的最高值：16.88℃\n本周地温检测的最低值：16.88℃';
  assert.equal(await page.locator('#preview-6 tbody td').nth(1).textContent(),expected);
  assert.equal(await page.locator('#temperatureError').textContent(),'');
  const exported=await page.evaluate(async()=>{
    const {blob}=await ReportBrowser.request('/api/export',{year:2026,issue:34,compressors:[],temp_high:'16.88',temp_low:'16.88'});
    const zip=await JSZip.loadAsync(await blob.arrayBuffer());
    const xml=new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'),'application/xml');
    const cell=xml.getElementsByTagNameNS('*','tbl')[9].getElementsByTagNameNS('*','tr')[1].getElementsByTagNameNS('*','tc')[1];
    return [...cell.getElementsByTagNameNS('*','p')].map(p=>p.textContent).join('\n');
  });
  assert.equal(exported,expected);
});

browserTest('drain zero action updates count, measures and preview without changing detail', async page => {
  await nav(page, 'station');
  const drain = page.locator('#drainCard');
  await fill(drain, { '#drainCount': '8', '#drainSegment': 'synthetic segment', '#drainDate': '2026-08-15', '#drainDescription': 'synthetic description' });
  for (const field of await drain.locator('.drain-grid input[data-zero]').all()) await field.fill('7.5');
  await page.locator('#leakFound').fill('15');
  await drain.getByRole('button', {name: '一键全 0'}).click();
  assert.deepEqual(await values(drain.locator('#drainSegment,#drainDate,#drainDescription')), ['synthetic segment', '2026-08-15', 'synthetic description']);
  assert.deepEqual(await values(drain.locator('#drainCount,.drain-grid input[data-zero]')), Array(9).fill('0'));
  assert.equal(await page.locator('#leakFound').inputValue(), '15');
  assert.match(await page.locator('#preview-2 .preview-body').textContent(), /排污作业0次/);
  assert.match(await page.locator('#preview-2 .preview-body').textContent(), /synthetic segment/);
  assert.equal(await drain.locator('tbody tr').count(), 7);
  assert.equal(await page.locator('.drain-preview tr').count(), 3);
  assert.equal(await page.locator('#preview-2 .drain-period-table tr').first().locator('th').getAttribute('colspan'), '5');
});

browserTest('unsupported add/carry actions are gone and each fixed stop row still supports clearing', async page => {
  await nav(page, 'compressor');
  assert.equal(await page.getByRole('button', {name: /添加记录/}).count(), 0);
  const rows = page.locator('.unit-block');
  assert.equal(await rows.count(), 3);
  assert.equal(await page.locator('.normal-stop-preview tr').count(), 8);
  for (const row of await rows.all()) assert.equal(await row.locator('.mini-row').count(), 1);
  await rows.nth(1).locator('.stop-date').fill('2026-08-12');
  await rows.nth(1).getByRole('button', {name: '一键全空', exact: true}).click();
  assert.deepEqual(await values(rows.nth(1).locator('input')), Array(4).fill(''));
  await nav(page, 'station');
  assert.equal(await page.getByRole('button', {name: '沿用上一期', exact: true}).count(), 0);
  assert.equal(await page.locator('#drainCard .drain-grid input[data-zero]').count(), 8);
});

if(process.env.LEGACY_QA_DOC) browserTest('private legacy sample imports locally and fills by equipment', async page => {
  const file=await readFile(process.env.LEGACY_QA_DOC);
  const expected=await page.evaluate(bytes=>window.ReportLegacy.importData(Uint8Array.from(bytes)),Array.from(file));
  page.on('dialog',dialog=>dialog.accept());
  await page.locator('#previousReportInput').setInputFiles({name:'previous.doc',mimeType:'application/msword',buffer:file});
  await page.waitForFunction(()=>document.getElementById('importSource').textContent.includes('已读取'));
  assert.deepEqual(await page.locator('.calc-prev-total').evaluateAll(nodes=>nodes.map(n=>n.value)),expected.compressors.map(x=>x.total));
  assert.deepEqual(await page.locator('.calc-prev-fault').evaluateAll(nodes=>nodes.map(n=>n.value)),expected.compressors.map(x=>x.since_fault));
  assert.deepEqual(await page.locator('.air-prev').evaluateAll(nodes=>nodes.map(n=>n.value)),[expected.air_a,expected.air_b]);
  assert.deepEqual(await page.locator('.gen-prev').evaluateAll(nodes=>nodes.map(n=>n.value)),expected.generators.slice(0,3).map(x=>x.total));
  assert.equal(await page.locator('#previousAnalysis').textContent(),expected.analysis.join('\n'));
});

if(process.env.QA48_DOC) browserTest('48 to 49 preserves leak totals, manual drain and normalized stop date in download', async page=>{
 page.on('dialog',d=>d.accept());
 await page.locator('#previousReportInput').setInputFiles(process.env.QA48_DOC);
 await page.waitForFunction(()=>document.querySelector('#reportIssue').value==='49' && document.querySelector('#importSource').textContent.includes('已读取'));
 assert.deepEqual((await values(page.locator('#leakCard tbody tr:first-child input'))).slice(-2),['6','6']);
 const manual=['#drainWeekLiquid','#drainWeekDust','#drainMonthLiquid','#drainMonthDust'];
 for(const id of manual)assert.equal(await page.locator(id).inputValue(),'');
 await nav(page,'station'); await page.locator(manual[0]).fill('0');
 await nav(page,'compressor'); const date=page.locator('.stop-date').first();
 await date.fill('2026/11/5'); await date.press('Tab');
 assert.equal(await date.inputValue(),'2026.11.05');
 assert.match(await page.locator('#preview-1').textContent(),/2026\.11\.05/);
 const pending=page.waitForEvent('download'); await page.locator('#previewBtn').click();
 const bytes=await readFile(await (await pending).path());
 const result=await page.evaluate(async bytes=>{
  const zip=await JSZip.loadAsync(Uint8Array.from(bytes));
  const doc=new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'),'application/xml');
  const tables=[...doc.getElementsByTagNameNS('*','tbl')];
  const rows=i=>[...tables[i].getElementsByTagNameNS('*','tr')].map(r=>[...r.getElementsByTagNameNS('*','tc')].map(c=>[...c.getElementsByTagNameNS('*','t')].map(t=>t.textContent).join('')));
  return {leak:rows(3).slice(-2).map(r=>r.slice(-2)),drain:rows(4).slice(-2),date:rows(1).flat().includes('2026.11.05'),tables:tables.length};
 },Array.from(bytes));
 assert.deepEqual(result.leak,[['6','6'],['6','6']]);
 assert.ok(result.date);assert.equal(result.tables,13);
 assert.deepEqual(result.drain[0].slice(1,3),['0 m³','']);
 assert.deepEqual(result.drain[1].slice(1,3),['','']);
});

browserTest('runtime overrides revert to automatic; diesel decimals round-trip; sewage resets', async page => {
 await nav(page,'compressor');
 await page.locator('#toggleCompressorCalc').click();
 const calc=page.locator(firstCompCalc);
 await fill(calc,{'.calc-prev-total':'100','.calc-current-total':'267.4'});
 await calc.locator('summary').click();
 await calc.locator('[data-correct=".calc-week"]').fill('168');
 assert.equal(await calc.locator('.calc-week').inputValue(),'168');
 await calc.locator('[data-correct=".calc-week"]').fill('');
 assert.equal(await calc.locator('.calc-week').inputValue(),'167');
 await nav(page,'runtime');
 await page.locator('#toggleAirCalc').click();
 const air=page.locator(airA);
 await air.locator('summary').click();
 await air.locator('[data-correct]').fill('42');
 assert.equal(await page.locator('#airA').inputValue(),'42');
 await page.locator('#toggleGeneratorCalc').click();
 const diesel=page.locator('.generator-calc-row[data-unit="柴油发电机"]');
 await fill(diesel,{'.gen-prev':'100','.gen-current':'112.5'});
 assert.equal(await diesel.locator('.gen-offset').inputValue(),'0');
 assert.equal(await diesel.locator('.gen-week').inputValue(),'12.5');
 page.on('dialog',dialog=>dialog.accept());
 const result=await page.evaluate(async()=>{
  const payload=collectData(); payload.drain_count='9';
  const {blob}=await ReportBrowser.request('/api/export',payload);
  const parsed=await ReportWord.importPrevious(await blob.arrayBuffer(),'synthetic.docx');
  document.querySelector('#drainCount').value='8';
  applyImportedPrevious(parsed);
  return {diesel:parsed.generators.find(r=>r.unit==='柴油发电机').total, drain:collectData().drain_count, override:document.querySelector('#air-total-override-1').value};
 });
 assert.equal(String(result.diesel),'112.5');
 assert.equal(result.drain,'');
 assert.equal(result.override,'');
});
