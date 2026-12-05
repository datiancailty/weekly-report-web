const pageMeta={basic:['基本信息','生产运行周报',''],compressor:['压缩机组','1　压缩机组运行情况','布哈拉周六12:00补时 · 累计时间自动计算'],station:['检漏、排污与协调','2–3　检漏排污分析与协调事项','全部固定表格均会输出'],runtime:['空压机与发电机','4–5　空压机及燃气发电机组','空压机与1#/2#/3#燃气发电机累计时间自动计算'],stats:['检测与设备统计','6–8　检测、完好率与遗留问题','设备完好率默认 100%'],work:['重点工作与附件','9–10　重点工作安排','整段粘贴、智能整理及现场图片']};
const navItems=[...document.querySelectorAll('.nav-item')];
let imageData='';
let importedSource=null;
let timeOffsetHours=0;
let bukharaTimeData=null;
let fixedPrompt='';
function el(id){return document.getElementById(id)}
function showPage(name){document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));el('page-'+name).classList.add('active');navItems.forEach(n=>n.classList.toggle('active',n.dataset.page===name));const m=pageMeta[name];el('crumb').textContent=m[0];el('pageTitle').textContent=m[1];el('pageSubtitle').textContent=m[2];window.scrollTo({top:0,behavior:'smooth'})}
navItems.forEach(n=>n.addEventListener('click',()=>showPage(n.dataset.page)));document.querySelectorAll('.go').forEach(b=>b.addEventListener('click',()=>showPage(b.dataset.go)));
function toast(msg){const box=el('toast');box.textContent=msg;box.classList.add('show');clearTimeout(window.toastTimer);window.toastTimer=setTimeout(()=>box.classList.remove('show'),2600)}
async function api(path,payload){return window.ReportBrowser.request(path,payload)}
function num(v){const n=Number(v);return Number.isFinite(n)?n:0}
function hasNumber(v){return String(v??'').trim()!==''&&Number.isFinite(Number(v))}
function fmt(v){return Number.isFinite(Number(v))?String(Number(Number(v).toFixed(2))):''}
function inputValues(container){return [...container.querySelectorAll('input')].map(x=>x.value)}

const {requireActivePeriod,samePeriod,selectPeriod}=window.ReportBrowser;
function updatePeriod(resetSign=true){
 fixedPrompt ||= el('promptText').value;
 return window.ReportBrowser.updatePeriod(resetSign);
}
function showPeriod(data,message=''){
 pageMeta.basic[1]=data?`${data.year} 年第 ${data.issue} 期周报`:'生产运行周报';
 pageMeta.basic[2]=data?.label??message;
 if(el('page-basic').classList.contains('active')){
  el('pageTitle').textContent=pageMeta.basic[1];
  el('pageSubtitle').textContent=pageMeta.basic[2];
 }
}
document.querySelectorAll('.all-clear').forEach(b=>b.addEventListener('click',()=>{const card=b.closest('.card');card.querySelectorAll('input:not([disabled]),textarea').forEach(i=>i.value='');renderPreviews();toast('已清空填写内容；固定表格仍会输出')}));
document.querySelectorAll('.zero-action').forEach(b=>b.addEventListener('click',()=>{b.closest('.card').querySelectorAll('input[data-zero]:enabled:not([readonly])').forEach(i=>i.value='0');renderPreviews();toast('本项统计数值已设为 0，明细保持不变')}));
document.querySelectorAll('.unit-block .skip-btn').forEach(b=>b.addEventListener('click',()=>{b.closest('.unit-block').querySelectorAll('input').forEach(i=>i.value='');renderPreviews();toast(b.closest('.unit-title').querySelector('b').textContent+' 已留空；Word 中仍保留固定行')}));

function checkCompressors(){
 const {error}=window.ReportWord.checkHours([...document.querySelectorAll('.compressor-row .run')].map(field=>field.value),'compressor'),box=el('compressorValidation');
 box.className=`validation ${error?'error':'ok'}`;
 box.innerHTML='<span></span><div><b></b><small></small></div>';
 box.querySelector('span').textContent=error?'!':'✓';
 box.querySelector('b').textContent=error?'压缩机时长校验未通过':'单台时间符合要求';
 box.querySelector('small').textContent=error||'各机组本周运行时间均不超过 170 h。';
 return !error;
}
function formatBukhara(iso){return new Intl.DateTimeFormat('zh-CN',{timeZone:'Asia/Samarkand',month:'numeric',day:'numeric',hour:'2-digit',minute:'2-digit',hour12:false}).format(new Date(iso))}
// Imported/restored official values without a current reading are not calculation outputs.
function usesRuntimeCalculation(row,current){
 if(hasNumber(current))row.dataset.calcActive='true';
 return row.dataset.calcActive==='true';
}
function runtimeOutput(calcField,officialField,value,active){
 calcField.value=value;
 if(active)officialField.value=value;
}
// A blank override selects automatic calculation; zero is an explicit override.
function settledHours(automatic, override='', digits=0){
 const chosen=override!==''?override:automatic;
 if(chosen===null||chosen==='')return '';
 const scale=10**digits;
 return String(Math.round(Number(chosen)*scale)/scale);
}
function correctedOutput(row,field,official,automatic,active){
 const override=row.querySelector(`[data-correct="${field}"]`).value;
 runtimeOutput(row.querySelector(field),official,settledHours(automatic,override),active||override!=='');
}
function recalcCompressors(row){
 for(const calc of row?[row]:document.querySelectorAll('.compressor-calc-row')){
  const table=document.querySelector(`.compressor-row[data-unit="${calc.dataset.unit}"]`);
  const offset=table.querySelector('select').value==='运行'?timeOffsetHours:0;
  const current=calc.querySelector('.calc-current-total').value;
  const previous=calc.querySelector('.calc-prev-total').value;
  const previousFault=calc.querySelector('.calc-prev-fault').value;
  const active=usesRuntimeCalculation(calc,current);
  const projected=hasNumber(current)?num(current)+offset:null;
  const week=projected!==null&&hasNumber(previous)?projected-num(previous):null;
  const since=week!==null&&hasNumber(previousFault)?num(previousFault)+week:null;
  calc.querySelector('.calc-offset').value=fmt(offset);
  correctedOutput(calc,'.calc-projected',table.querySelector('.total'),projected,active);
  correctedOutput(calc,'.calc-week',table.querySelector('.run'),week,active);
  correctedOutput(calc,'.calc-current-fault',table.querySelector('.since-fault'),since,active);
 }
 checkCompressors();
 if(!row)renderPreviews();
}
function recalcAirCompressors(row){
 for(const calc of row?[row]:document.querySelectorAll('.air-calc-row')){
  const offset=calc.querySelector('.air-status').value==='运行'?timeOffsetHours:0;
  const raw=calc.querySelector('.air-current').value;
  const active=usesRuntimeCalculation(calc,raw);
  const prior=calc.querySelector('.air-prev').value;
  const hours=window.ReportWord.airHours(prior,raw,offset,Boolean(importedSource));
  calc.querySelector('.air-offset').value=fmt(offset);
  calc.querySelector('.air-projected').value=hours.added===null?'':fmt(hours.added);
  correctedOutput(calc,'.air-total',el(calc.dataset.unit==='A'?'airA':'airB'),hours.total,active);
 }
 if(!row)renderPreviews();
}
function recalcGenerators(row){
 for(const calc of row?[row]:document.querySelectorAll('.generator-calc-row')){
  const table=document.querySelector(`.generator-table tr[data-unit="${calc.dataset.unit}"]`);
  const diesel=calc.dataset.unit==='柴油发电机';
  const offset=!diesel&&table.querySelector('select').value==='运行'?timeOffsetHours:0;
  const current=calc.querySelector('.gen-current').value;
  const previous=calc.querySelector('.gen-prev').value;
  const active=usesRuntimeCalculation(calc,current);
  const projected=hasNumber(current)?num(current)+offset:null;
  const week=projected!==null&&hasNumber(previous)?(diesel?settledHours(projected-num(previous),'',1):fmt(projected-num(previous))):'';
  const total=settledHours(projected,'',diesel?1:0);
  calc.querySelector('.gen-offset').value=fmt(offset);
  calc.querySelector('.gen-projected').value=projected===null?'':fmt(projected);
  for(const [field,target,automatic] of [['.gen-week','.gen-hours',week],['.gen-official-total','.gen-total',total]]){
   const override=calc.querySelector(`[data-correct="${field}"]`).value;
   const value=override===''?automatic:settledHours(null,override,diesel?1:field==='.gen-week'?2:0);
   runtimeOutput(calc.querySelector(field),table.querySelector(target),diesel&&value!==''?Number(value).toFixed(1):value,active||override!=='');
  }
 }
 updateGen();
 if(!row)renderPreviews();
}
function applyTimeSnapshot(data){
 bukharaTimeData=data;timeOffsetHours=data?.remaining_hours??0;
 el('timeOffsetValue').textContent=data?`${fmt(timeOffsetHours)} h`:'未锁定';
 el('timeOffsetDetail').textContent=!data?'草稿没有可恢复的补时基准，保留已存数值。重新读取时间后才会使用新补时。':data.outside?`锁定时间不在所选期次的统计区间，不做自动补时。请输入该期截止（布哈拉 ${formatBukhara(data.period_end)}）的实际读数。`:`已锁定：布哈拉 ${formatBukhara(data.now)} → ${formatBukhara(data.period_end)}；仅运行设备补时。`;
}
function selectedReportPeriod(){return window.ReportDates.period(num(el('reportYear').value),num(el('reportIssue').value))}
function recalcRuntime(){recalcCompressors();recalcAirCompressors();recalcGenerators()}
function syncPeriodTime(){
 const p=selectedReportPeriod();
 if(bukharaTimeData&&bukharaTimeData.year===p.year&&bukharaTimeData.issue===p.issue)return;
 applyTimeSnapshot(window.ReportDates.offset(bukharaTimeData?new Date(bukharaTimeData.now):new Date(),p));recalcRuntime();
}
function refreshTimeOffset(){try{applyTimeSnapshot(window.ReportDates.offset(new Date(),selectedReportPeriod()));recalcRuntime()}catch(err){toast('布哈拉时间读取失败：'+err.message)}}
const runtimeGroups=['compressor','air','generator'];
function runtimeRows(){
 return runtimeGroups.flatMap(group=>[...document.querySelectorAll(`.${group}-calc-row`)].map(row=>[`${group}:${row.dataset.unit}`,row]));
}
function runtimeDerivedRows(){return runtimeRows().filter(([,row])=>row.dataset.calcActive==='true').map(([key])=>key)}
function restoreRuntimeDerivedRows(saved){
 const keys=new Set(Array.isArray(saved)?saved:[]);
 for(const [key,row] of runtimeRows()){
  if(keys.has(key))row.dataset.calcActive='true';else delete row.dataset.calcActive;
 }
}
function restoreDraftState(snapshot,source,derivedRows){
 resetWorkClipboard();
 applyTimeSnapshot(snapshot);setImportSource(source);
 restoreRuntimeDerivedRows(derivedRows);el('previousReportInput').value='';
 for(const row of document.querySelectorAll('.air-calc-row')){
  if(snapshot&&row.dataset.calcActive==='true')recalcAirCompressors(row);
  else {
   // Older drafts stored the cumulative value in this slot, not the weekly increase.
   const standby=row.querySelector('.air-status').value==='备用';
   const result=window.ReportWord.airHours(row.querySelector('.air-prev').value,row.querySelector('.air-current').value,standby?0:timeOffsetHours,Boolean(source));
   row.querySelector('.air-projected').value=result.added===null||(!snapshot&&!standby)?'':fmt(result.added);
  }
 }
 updateGen();checkCompressors();
}
function bindCalcToggle(buttonId,panelId,label){el(buttonId).addEventListener('click',e=>{const panel=el(panelId),opening=panel.hidden;panel.hidden=!opening;e.currentTarget.textContent=opening?`收起${label}⌃`:`展开${label}⌄`})}
bindCalcToggle('toggleCompressorCalc','compressorCalcPanel','《累计时间计算》');bindCalcToggle('toggleAirCalc','airCalcPanel','累计时间计算');bindCalcToggle('toggleGeneratorCalc','generatorCalcPanel','《累计时间计算》');el('refreshTimeOffset').addEventListener('click',refreshTimeOffset);
function bindRuntimeCalculation(rowSelector,currentSelector,recalc){
 document.querySelectorAll(rowSelector).forEach(row=>{
  row.addEventListener('input',e=>{
   if(!e.target.matches('input:not([readonly]), select'))return;
   if(e.target.matches('[data-correct]')||e.target.matches(currentSelector))row.dataset.calcActive='true';
   recalc(row);
  });
 });
}
bindRuntimeCalculation('.compressor-calc-row','.calc-current-total',recalcCompressors);
bindRuntimeCalculation('.air-calc-row','.air-current',recalcAirCompressors);
bindRuntimeCalculation('.generator-calc-row','.gen-current',recalcGenerators);
function bindRuntimeStatus(officialSelector,calcSelector,recalc){
 document.querySelectorAll(officialSelector).forEach(select=>{
  const calc=document.querySelector(`${calcSelector}[data-unit="${select.closest('tr').dataset.unit}"]`);
  if(calc)select.addEventListener('input',()=>recalc(calc));
 });
}
bindRuntimeStatus('.compressor-row select','.compressor-calc-row',recalcCompressors);
bindRuntimeStatus('.generator-table select','.generator-calc-row',recalcGenerators);
document.querySelectorAll('.runtime-clear').forEach(button=>button.addEventListener('click',()=>{
 const card=button.closest('.card');
 card.querySelectorAll('input:enabled:not(.calc-offset,.air-offset,.gen-offset,[data-unit-name])').forEach(input=>input.value='');
 card.querySelectorAll('[data-calc-active]').forEach(row=>delete row.dataset.calcActive);
 if(card.querySelector('#compressorValidation'))checkCompressors();
 if(card.querySelector('#genTotal'))updateGen();
 renderPreviews();
 toast('已清空本表的填写和计算值；保留固定行、状态及补时');
}));
function updateGen(){
 const {error,total,wordTotal}=window.ReportWord.checkHours([...document.querySelectorAll('.gen-hours')].map(field=>field.value),'generator');
 el('genTotal').textContent=`${total} h`;
 const remain=el('genRemain');
 remain.textContent=error||`Word 逐行取整合计 ${wordTotal} h（上限 170 h）`;
 remain.style.color=error?'#c24331':'#25825e';
 return !error;
}
document.querySelectorAll('.gen-hours').forEach(i=>i.addEventListener('input',updateGen));

el('unlockRates').addEventListener('click',e=>{const fields=[...document.querySelectorAll('.rate')],unlock=fields[0].disabled;fields.forEach(i=>i.disabled=!unlock);e.currentTarget.textContent=unlock?'✓ 完成修改':'✎ 手动修改';toast(unlock?'完好率已解锁，可手动修改':'已锁定当前完好率')});
const imageInput=el('imageInput'),imagePreview=el('imagePreview'),uploadPlaceholder=el('uploadPlaceholder');imageInput.addEventListener('change',()=>{const file=imageInput.files[0];if(!file)return;if(!/^image\/(png|jpeg)$/.test(file.type)){imageInput.value='';toast('请选择 PNG 或 JPEG 图片');return}if(file.size>8*1024*1024){imageInput.value='';toast('图片请控制在 8MB 以内');return}const reader=new FileReader();reader.onload=()=>{if(imageInput.files[0]!==file)return;imageData=reader.result;imagePreview.src=imageData;imagePreview.style.display='block';uploadPlaceholder.style.display='none';toast('图片已加入本机预览')};reader.onerror=()=>toast('图片读取失败');reader.readAsDataURL(file)});

document.querySelectorAll('.subtabs button').forEach((b,index)=>b.addEventListener('click',()=>{document.querySelectorAll('.subtabs button').forEach(x=>x.classList.remove('active'));b.classList.add('active');const targets=['leakCard','drainCard','coordinationCard'];el(targets[index]).scrollIntoView({behavior:'smooth',block:'start'})}));

function optionalRuntimeNumber(value){return value.trim()}
function collectCompressorRows(){return [...document.querySelectorAll('.compressor-row')].map(r=>({unit:r.dataset.unit,status:r.querySelector('select').value,fault:optionalRuntimeNumber(r.querySelector('.fault').value),plan:optionalRuntimeNumber(r.querySelector('.plan').value),run:optionalRuntimeNumber(r.querySelector('.run').value),total:r.querySelector('.total').value,since_fault:r.querySelector('.since-fault').value,reason:r.querySelector('.reason').value}))}
function collectCompressorCalculation(){return [...document.querySelectorAll('.compressor-calc-row')].map(r=>({unit:r.dataset.unit,previous_total:r.querySelector('.calc-prev-total').value,current_total:r.querySelector('.calc-current-total').value,offset:r.querySelector('.calc-offset').value,projected_total:r.querySelector('.calc-projected').value,week_run:r.querySelector('.calc-week').value,previous_since_fault:r.querySelector('.calc-prev-fault').value,current_since_fault:r.querySelector('.calc-current-fault').value}))}
function collectAirCalculation(){return [...document.querySelectorAll('.air-calc-row')].map(r=>({unit:r.dataset.unit,status:r.querySelector('.air-status').value,previous_total:r.querySelector('.air-prev').value,current_total:r.querySelector('.air-current').value,offset:r.querySelector('.air-offset').value,projected_total:r.querySelector('.air-projected').value,total:r.querySelector('.air-total').value}))}
function collectGeneratorCalculation(){return [...document.querySelectorAll('.generator-calc-row')].map(r=>({unit:r.dataset.unit,previous_total:r.querySelector('.gen-prev').value,current_total:r.querySelector('.gen-current').value,offset:r.querySelector('.gen-offset').value,projected_total:r.querySelector('.gen-projected').value,week_run:r.querySelector('.gen-week').value,official_total:r.querySelector('.gen-official-total').value}))}
function collectNormalStops(){const out={};document.querySelectorAll('.unit-block').forEach(block=>{const unit=block.dataset.webUnit;const v=inputValues(block);out[unit]=[{date:window.ReportWord.stopDate(v[0]),stop:v[1]||'',start:v[2]||'',reason:v[3]||''}]});return out}
function collectGeneratorRows(){return [...document.querySelectorAll('.generator-table tbody tr')].map(r=>{const inputs=[...r.querySelectorAll('input')];return{unit:r.querySelector('b').textContent.replace(/\s+/g,''),status:r.querySelector('select').value,week:optionalRuntimeNumber(inputs[0].value),total:inputs[1].value,reason:inputs[2].value}})}
function collectGeneratorFaults(){const out={};document.querySelectorAll('#generatorFaultCard tbody tr').forEach(r=>{const v=inputValues(r);out[r.dataset.unit]={datetime:v[0],reason:v[1],result:v[2],remark:v[3]}});return out}
function collectData(){
 const leakInputs=[...document.querySelector('#leakCard .report-table tbody tr').querySelectorAll('input')];
 const cfCard=el('compressorFaultCard');const cfSelect=cfCard.querySelector('select');const cfInputs=[...cfCard.querySelectorAll('input,textarea')];
 return{station:window.ReportBrowser.station(),year:num(el('reportYear').value),issue:num(el('reportIssue').value),prepared_by:el('preparedBy').value,signed_by:el('signedBy').value,sign_date:el('signDate').value,
 compressors:collectCompressorRows(),compressor_calculation:collectCompressorCalculation(),time_offset:bukharaTimeData,normal_stops:collectNormalStops(),compressor_fault:{unit:cfSelect.value,datetime:cfInputs[0].value,reason:cfInputs[1].value,result:cfInputs[2].value,remark:cfInputs[3].value},
 leak_total_override:el('leakTotalMode').value==='manual'?Array.from({length:6},(_,i)=>el('leakTotal'+i).value):undefined,leak_found:el('leakFound').value,leak_done:el('leakDone').value,leak_pending:el('leakPending').value,leak_detail:{date:leakInputs[0].value,status:leakInputs[1].value,result:leakInputs[2].value},leak_week_found:leakInputs[3].value,leak_week_done:leakInputs[4].value,leak_month_found:leakInputs[5].value,leak_month_done:leakInputs[6].value,leak_year_found:leakInputs[7].value,leak_year_done:leakInputs[8].value,
 drain_count:el('drainCount').value,drain_detail:{segment:el('drainSegment').value,date:el('drainDate').value,description:el('drainDescription').value},drain_detail2:{segment:el('drainSegment2').value,date:el('drainDate2').value,description:el('drainDescription2').value},drain_week_liquid:el('drainWeekLiquid').value,drain_month_liquid:el('drainMonthLiquid').value,drain_year_liquid:el('drainYearLiquid').value,drain_history_liquid:el('drainHistoryLiquid').value,drain_week_dust:el('drainWeekDust').value,drain_month_dust:el('drainMonthDust').value,drain_year_dust:el('drainYearDust').value,drain_history_dust:el('drainHistoryDust').value,coordination:el('coordination').value,
 air_a:el('airA').value,air_b:el('airB').value,air_calculation:collectAirCalculation(),generators:collectGeneratorRows(),generator_calculation:collectGeneratorCalculation(),generator_faults:collectGeneratorFaults(),temp_high:el('tempHigh').value,temp_low:el('tempLow').value,rates:[...document.querySelectorAll('.rate')].map(x=>num(x.value)),legacy_problem:el('legacyProblem').value,raw_work_text:el('rawWorkText').value,work_text:['一、例会纪要相关工作执行情况：',el('meetingWork').value.trim(),'二、各专业重点工作完成情况：',professionalWork(el('workText').value)].filter(Boolean).join('\n'),next_work:window.ReportBrowser.withTraining(el('nextWork').value),image_data:imageData,image_caption:el('imageCaption').value,import_source:importedSource};
}


el('clearWork').addEventListener('click',()=>{el('rawWorkText').value='';el('workText').value='';renderPreviews()});function deriveNextWork(){
 const source=([el('meetingWork').value.trim()==='1、本周无更新。'?'':el('meetingWork').value.trim(),el('workText').value.trim()].filter(Boolean).join('\n')||el('rawWorkText').value.trim());
 if(!source){toast('请先填写本周原始记录或整理后正文');return}
 const latest=new Map();
 const cleanLine=line=>line.replace(/^\s*(?:\d+|[一二三四五六七八九十]+)[、.．)）]\s*/,'').replace(/^\s*[①②③④⑤⑥⑦⑧⑨⑩]\s*/,'').trim();
 const taskKey=line=>{const s=cleanLine(line).replace(/^(继续|例行|按计划|组织员工开展)\s*/,'');const groups=[['corrosion','腐蚀明显的钢结构'],['aircool-bearing','空冷器电机轴承'],['support-base','管道支撑'],['pump-design','消防泵改造'],['cable-cover','电缆桥架盖板'],['explosion-box','防爆接线'],['tail-gas','尾气温度'],['air-condition','空调'],['village-water','生活水处理系统'],['training','新入职员工']];const hit=groups.find(([key,word])=>s.includes(word));return hit?hit[0]:s.replace(/[，,；;：:].*?(已完成|未完成|待[^。；]*)[。；;]?\s*$/,'').replace(/[。；;]$/,'').trim()};
 source.split(/\r?\n/).map(cleanLine).filter(line=>line&&line.length>4&&!/^一、|^二、|^三、|^无[。；;]?$/.test(line)).forEach(line=>{
  const completed=/(已完成|恢复正常|无异常|已提交|已完成。)/.test(line);
  const unfinished=/(未完成|待明日|待申请|待整改|继续)/.test(line)&&!completed;
  if(completed||unfinished)latest.set(taskKey(line),{line,unfinished});
 });
 const candidates=[...latest.values()].filter(x=>x.unfinished).map(x=>x.line.replace(/[，,]\s*(未完成|待明日.*?)[。；;]?$/,'。').replace(/。+$/,'。'));
 const order=['压缩机','空压机','发电机','消防泵','自用气','排污','防腐','电缆','倒班村','空调','生活水','培训','会议'];
 candidates.sort((a,b)=>{const rank=x=>{const i=order.findIndex(k=>x.includes(k));return i<0?99:i};return rank(a)-rank(b)});
 const training='继续对新入职员工按计划进行培训。';
 const withoutTraining=candidates.filter(x=>!x.includes('新入职员工')&&!x.includes('培训'));
 withoutTraining.push(training);
 el('nextWork').value=window.ReportBrowser.withTraining([...new Set(withoutTraining)].join('\n'));renderPreviews();toast(`已生成${withoutTraining.length}项下周安排，请人工核对`)
}
el('deriveNextWork').addEventListener('click',deriveNextWork);
el('clearNextWork').addEventListener('click',()=>{el('nextWork').value=window.ReportBrowser.withTraining('');renderPreviews()});
function copyTextNow(text){const area=document.createElement('textarea');area.value=text;area.setAttribute('readonly','');area.style.cssText='position:fixed;left:-9999px;top:0;opacity:0';document.body.appendChild(area);area.focus();area.select();area.setSelectionRange(0,area.value.length);let copied=false;try{copied=document.execCommand('copy')}finally{area.remove()}return copied}
function professionalWork(text){return text.trim().replace(/^(?:#{1,6}[ \t]*)?二、各专业重点工作完成情况[：:]?\s*/, '')}
function completeWorkPrompt(raw){return `${(fixedPrompt||el('promptText').value).trim()}\n\n以下是待筛选整理的原始记录：\n${raw.trim()}`}
let workClipboardGeneration=0;
const copyWorkLabel='复制完整内容并打开免费网页版';
function resetWorkClipboard(){workClipboardGeneration++;el('promptText').value=fixedPrompt;el('freeWebBtn').textContent=copyWorkLabel;}
el('freeWebBtn').addEventListener('click',e=>{const text=el('rawWorkText').value.trim();if(!text){toast('请先把杂乱记录粘贴到“原始杂乱记录”');return}if(!window.confirm('ChatGPT 在外部网站。只有确认记录可以对外发送时，才继续并手动提交。是否复制整理提示与原始记录？'))return;const payload=completeWorkPrompt(text),btn=e.currentTarget,generation=workClipboardGeneration;btn.textContent='正在复制完整内容…';if(copyTextNow(payload)){window.open('https://chatgpt.com/','_blank','noopener,noreferrer');toast('Prompt＋原始记录已复制，请在免费网页版直接粘贴发送');btn.textContent='复制完整内容并打开免费网页版';return}Promise.resolve().then(()=>{if(generation===workClipboardGeneration)return navigator.clipboard.writeText(payload)}).then(()=>{if(generation!==workClipboardGeneration)return;window.open('https://chatgpt.com/','_blank','noopener,noreferrer');toast('Prompt＋原始记录已复制，请直接粘贴发送')}).catch(()=>{if(generation!==workClipboardGeneration)return;el('promptText').value=payload;el('promptText').closest('details').open=true;el('promptText').focus();el('promptText').select();toast('自动复制被浏览器拦截，完整内容已选中，请按⌘C')}).finally(()=>{if(generation===workClipboardGeneration)btn.textContent=copyWorkLabel})});
el('pasteAiResult').addEventListener('click',async()=>{const generation=workClipboardGeneration;try{const text=await navigator.clipboard.readText();if(generation!==workClipboardGeneration)return;if(!text.trim())throw new Error('剪贴板没有文字');el('workText').value=professionalWork(text);renderPreviews();toast('网页版整理结果已粘贴，请人工复核')}catch(err){if(generation===workClipboardGeneration)toast('无法读取剪贴板：'+err.message)}});

let previousImportEdit=0;
document.querySelector('main').addEventListener('input',e=>{if(e.target.type!=='file')previousImportEdit++});
el('previousReportInput').addEventListener('change',async e=>{
 const input=e.currentTarget,file=input.files[0];if(!file)return;
 const version=window.ReportBrowser.stateVersion(), edit=previousImportEdit;
 try{
  const result=await window.ReportWord.importPrevious(await window.ReportBrowser.readWord(file,true),file.name);
  if(input.files[0]!==file)return;
  if(version!==window.ReportBrowser.stateVersion()||edit!==previousImportEdit)throw new Error('表单绑定已变更，请重新选择上一期文件');
  if(!result.period)throw new Error('未识别到有效期次，请选择已填写的上一期周报');
  const target=window.ReportBrowser.activePeriod(), next=window.ReportDates.nextPeriod(result.period.year,result.period.issue);
  if(!samePeriod(target,next)&&!confirmPeriodReset(next)){input.value="";return}
  const replaced=[...document.querySelectorAll('#leakCard input,#drainCount,#drainYearLiquid,#drainYearDust,#drainHistoryLiquid,#drainHistoryDust,.compressor-row input:not([data-unit-name]),.compressor-calc-row input:not([readonly]),.air-calc-row input:not([readonly]),.generator-calc-row input:not([readonly]),.generator-table tr .gen-hours,.generator-table tr .gen-total')];
  if(replaced.some(f=>f.value!==''&&f.value!==f.defaultValue)&&!window.confirm('导入将替换可识别的设备累计、检漏及排污本年／历年值，并重新计算相关结果。是否继续？')){input.value='';return}
  window.ReportBrowser.bindPrevious(result);window.ReportBrowser.applyNextPeriodFromPrevious(result);applyImportedPrevious(result);toast('已读取上期周报，请核对回填和未识别项');
 }catch(err){if(input.files[0]===file){input.value='';toast('导入失败：'+err.message)}}
});

function setImportSource(source){
 importedSource=source;
 el('importSource').textContent=source?`已读取：${source.filename}（本机解析，指纹 ${source.sha256.slice(0,12)}…）`:'尚未导入';
}
function resetImportedSource(){setImportSource(null);el('previousAnalysis').textContent='';el('previousReportInput').value='';}

function applyImportedPrevious(d){
 setImportSource(d.import_source);
 for(const id of ['drainCount','drainSegment2','drainDate2','drainDescription2'])el(id).value='';
 document.querySelectorAll('[data-correct]').forEach(field=>field.value='');
 restoreRuntimeDerivedRows([]);
 document.querySelectorAll('.calc-current-total,.air-current,.gen-current,.compressor-row .run,.compressor-row .total,.compressor-row .since-fault,#airA,#airB,.gen-hours,.gen-total').forEach(field=>field.value='');
 const missing=[];
 const put=(field,value,label)=>{if(value==null||value===''){missing.push(label);return false}field.value=value;return true};
 document.querySelectorAll('.compressor-row').forEach(r=>{
  const unit=window.ReportBrowser.unit(r.dataset.unit), x=d.compressors?.find(item=>item.unit===unit);
  const calc=document.querySelector(`.compressor-calc-row[data-unit="${r.dataset.unit}"]`);
  put(calc.querySelector('.calc-prev-total'),x?.total,`${unit} 上次累计`);
  put(calc.querySelector('.calc-prev-fault'),x?.since_fault,`${unit} 上次距故障`);
 });
 for(const unit of ['A','B'])put(document.querySelector(`.air-calc-row[data-unit="${unit}"] .air-prev`),d[`air_${unit.toLowerCase()}`],`空压机 ${unit} 上次累计`);
 document.querySelectorAll('.generator-calc-row').forEach(calc=>{
  const id=calc.dataset.unit[0], x=d.generators?.find(item=>calc.dataset.unit==='柴油发电机'?item.unit.replace(/\s/g,'')==='柴油发电机':new RegExp(`^${id}[#＃]燃气发电机$`).test(item.unit.replace(/\s/g,'')));
  put(calc.querySelector('.gen-prev'),x?.total,calc.dataset.unit+' 上次累计');
 });
 const analysis=d.previous_analysis;
 const sameYear=String(d.period.labelYear??d.period.year)===el('reportYear').value;
 if(analysis){
  const fields=[...document.querySelectorAll('#leakCard tbody input')];
  const inherit=(field,v)=>{if(v!=null)field.value=String(v)};
  analysis.leak.counts.forEach((v,i)=>inherit(el(['leakFound','leakDone','leakPending'][i]),v));
  const detail=analysis.leak.detailRow;
  if(detail)detail.forEach((v,i)=>{
   if(i===0&&v){const date=window.ReportWord.stopDate(v.replace(/^([0-9]{4})年([0-9]{1,2})月([0-9]{1,2})日$/,'$1.$2.$3'));
    if(!date){missing.push('检漏发现日期');return} v=date.replaceAll('.','-');}
   inherit(fields[i],v);
  });
  else missing.push('检漏明细');
  const separate=analysis.leak.rowTotals.some((v,i)=>v!==analysis.leak.totals[i]);
  el('leakTotalMode').value=separate?'manual':'auto';
  analysis.leak.totals.forEach((v,i)=>{
   if(i>=4&&!sameYear)return;
   inherit(fields[i+3],analysis.leak.rowTotals[i]);
   inherit(el('leakTotal'+i),v);
  });
  for(const [key,values] of [['Liquid',analysis.drain.liquid],['Dust',analysis.drain.dust]]){
   if(sameYear)inherit(el('drainYear'+key),values[2]);
   inherit(el('drainHistory'+key),values[3]);
  }
 }
 el('previousAnalysis').textContent=d.analysis?.join('\n')||'未识别到上期检漏排污内容';
 if(!d.analysis?.length)missing.push('上期检漏排污');
 if(d.period.legacyNumber)el('importSource').textContent+='；旧期号已按封面周期换算';
 if(missing.length)el('importSource').textContent+='；未识别（未覆盖）：'+missing.join('、');
 recalcCompressors();recalcAirCompressors();recalcGenerators();renderPreviews();
}

function saveDraft(){try{requireActivePeriod();window.ReportBrowser.saveDraft(imageData,bukharaTimeData,importedSource,runtimeDerivedRows());toast('草稿已下载，请妥善保管')}catch(err){toast(err.message)}}
async function exportWord(button){
 let period;
 try{period=requireActivePeriod()}catch(err){showPage('basic');toast(err.message);return}
 const invalidStop=[...document.querySelectorAll('.stop-date')].find(f=>f.value.trim()&&!window.ReportWord.stopDate(f.value));
 if(invalidStop){showPage('compressor');invalidStop.focus();toast('启停日期无效，请输入 YYYY.MM.DD');return}
 const ground=window.ReportWord.temperature(el('tempHigh').value,el('tempLow').value);
 if(ground.error){showPage('stats');toast(ground.error);return}
 if(!checkCompressors()){showPage('compressor');toast(el('compressorValidation').querySelector('small').textContent);return}
 if(!updateGen()){showPage('runtime');toast(el('genRemain').textContent);return}
 button.classList.add('loading');button.textContent='正在按WPS校验模板生成…';
 try{
  const data=await api('/api/export',collectData());
  if(window.ReportBrowser.activePeriod()!==period)return;
  button.classList.add('download-ready');button.textContent='✓ 高保真文件已生成';toast(`已生成 ${data.filename}`);window.ReportBrowser.download(data.blob,data.filename);
 }catch(err){if(window.ReportBrowser.activePeriod()===period)toast('生成失败：'+err.message)}
 finally{button.classList.remove('loading');setTimeout(()=>{button.textContent=button.id==='bottomPreview'?'生成高保真 Word →':'生成高保真 Word'},2500)}
}
el('previewBtn').textContent='生成高保真 Word';el('bottomPreview').textContent='生成高保真 Word →';el('previewBtn').addEventListener('click',e=>exportWord(e.currentTarget));el('bottomPreview').addEventListener('click',e=>exportWord(e.currentTarget));document.querySelector('.top-actions .secondary').addEventListener('click',saveDraft);
function confirmPeriodReset(target){
 return window.confirm(`切换到 ${target.year} 年第 ${target.issue} 期（${target.label}）？\n\n确认后将清空当前填写内容、累计读数、签名和附件；取消可先下载草稿。站场、机组和已选模板保留，不自动带入上期数据。`);
}
function startPeriod(target){
 resetWorkClipboard();
 const keep=new Set(['reportYear','reportIssue','reportPeriod','stationName','compressorStationName','unitName1','unitName2','unitName3','webTemplate']);
 document.querySelectorAll('main input,main select,main textarea').forEach(field=>{
  if(keep.has(field.id))return;
  if(field.tagName==='SELECT')field.selectedIndex=Math.max(0,[...field.options].findIndex(option=>option.defaultSelected));
  else field.value=field.type==='file'?'':field.defaultValue;
 });
 el('promptText').value=fixedPrompt;
 el('nextWork').value=window.ReportBrowser.withTraining('');
 document.querySelectorAll('.rate').forEach(field=>field.disabled=true);
 el('unlockRates').textContent='✎ 手动修改';
 resetImportedSource();
 restoreRuntimeDerivedRows([]);
 imageData='';imagePreview.removeAttribute('src');imagePreview.style.display='none';uploadPlaceholder.style.display='';
 bukharaTimeData=null;selectPeriod(target);updatePeriod();checkCompressors();updateGen();renderPreviews();showPage('basic');
 toast(`已新建 ${target.year} 年第 ${target.issue} 期，未带入原周报内容`);
}
document.querySelector('.new-report').addEventListener('click',()=>{
 let target;
 try{const current=requireActivePeriod();target=window.ReportDates.nextPeriod(current.year,current.issue)}catch(err){showPage('basic');toast(err.message);return}
 if(confirmPeriodReset(target))startPeriod(target);
});

function esc(value){return String(value??'').replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]))}
function tableHtml(headers,rows){return `<div class="table-scroll"><table class="output-table"><thead><tr>${headers.map(x=>`<th>${esc(x)}</th>`).join('')}</tr></thead><tbody>${rows.map(row=>`<tr>${row.map(x=>`<td>${esc(x)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`}
const previewSpecs=[
 ['preview-1','#page-compressor > .card.table-card','1　压缩机组运行情况简析'],
 ['preview-2','#leakCard','2　检漏排污分析'],['preview-3','#drainCard + .card','3　需要协调解决的问题'],
 ['preview-4','#page-runtime > .card:first-of-type','4　本周空压机运行时间统计'],['preview-5','#page-runtime > .card.table-card','5　燃气发电机组'],
 ['preview-7','#page-stats > .card.table-card','7　本周设备完好率统计表'],
 ['preview-8','#legacyCard','8　遗留问题'],['preview-9','#page-work > .work-card','9　本周重点完成工作'],
 ['preview-10','#page-work .grid.two > .card:first-child','10　下周重点工作安排']
];
previewSpecs.forEach(([id,selector,title])=>{const target=document.querySelector(selector);if(!target)return;const box=document.createElement('article');box.className='card output-preview collapsed';box.id=id;box.innerHTML=`<div class="preview-title"><span>输出预览</span><h3>${title}</h3><button class="preview-toggle" type="button">展开预览⌄</button></div><div class="preview-body"></div>`;target.insertAdjacentElement('afterend',box)});
document.querySelectorAll('.preview-toggle').forEach(button=>button.addEventListener('click',()=>{const box=button.closest('.output-preview');box.classList.toggle('collapsed');button.textContent=box.classList.contains('collapsed')?'展开预览⌄':'收起预览⌃'}));

function wordStation(raw){const station=window.ReportWord.stationName(raw);return station?`${station}站`:'';}
function reportTable(rows,kind){return `<div class="table-scroll"><table class="output-table ${kind}"><tbody>${rows.join('')}</tbody></table></div>`;}
const reportRow=(cells,tag='td')=>`<tr>${cells.map(cell=>{const [text,span=1,down=1]=Array.isArray(cell)?cell:[cell];return `<${tag} colspan="${span}" rowspan="${down}">${esc(text)}</${tag}>`;}).join('')}</tr>`;
function normalStopPreview(stops,units){
 const headers=['日期','停机时间','启机时间','停机原因'];
 const group=unit=>['日期',[`${window.ReportBrowser.unit(unit)}机组`,3]];
 const record=(unit,i)=>['date','stop','start','reason'].map(key=>stops[unit]?.[i]?.[key]??'');
 return reportTable([reportRow([...group(units[0]),...group(units[1])],'th'),reportRow([...headers,...headers],'th'),...([0,1].map(i=>reportRow([...record(units[0],i),...record(units[1],i)]))),reportRow(group(units[2]),'th'),reportRow(headers,'th'),...[0,1].map(i=>reportRow(record(units[2],i)))],'normal-stop-preview');
}
function leakPreview(d){
 const counts=['week','month','year'].flatMap(period=>[d[`leak_${period}_found`],d[`leak_${period}_done`]]);
 const headers=['序号','发现日期','漏点及状态','处理时间、措施及结果'].map(text=>[text,1,2]);
 return reportTable([
  reportRow([...headers,['周累计',2],['月累计',2],[`${d.year}年累计`,2]],'th'),
  reportRow(['发现漏点','处理漏点','发现漏点','处理漏点','发现漏点','处理漏点'],'th'),
  reportRow([1,d.leak_detail.date,d.leak_detail.status,d.leak_detail.result,...counts]),
  reportRow([['合计',4],...(d.leak_total_override??counts)])
 ],'leak-preview');
}
function drainPreview(d){
 const station=wordStation(d.station), detail=d.drain_detail;
 const measures=(key,label,unit)=>['week','month','year','history'].map((period,i)=>[window.ReportWord.drainMeasure(d[`drain_${period}_${key}`],i?label:'',unit),i===3?1:2]);
 return reportTable([reportRow(['序号',['管 段',2],['场站',2],['作业日期',2],['作业位置及描述',2]],'th'),reportRow([1,[detail.segment,2],[(detail.date||detail.description)?station:'',2],[detail.date,2],[detail.description,2]]),reportRow([2,[d.drain_detail2.segment,2],[(d.drain_detail2.date||d.drain_detail2.description)?station:'',2],[d.drain_detail2.date,2],[d.drain_detail2.description,2]]),reportRow([['全线排污量统计，液体m³、粉尘kg',9]],'th'),reportRow([['管 段',2],['本周',2],['本月',2],['本年',2],'历年'],'th'),reportRow([[station,2,2],...measures('liquid','液体','m³')]),reportRow(measures('dust','粉尘','kg'))],'drain-preview');
}
function renderPreviews(){
 el('airReadingsError').textContent=[...document.querySelectorAll('.air-calc-row')].map(row=>{
  const result=window.ReportWord.airHours(row.querySelector('.air-prev').value,row.querySelector('.air-current').value,0,Boolean(importedSource));
  row.querySelector('.air-current').setCustomValidity(result.error);
  const message=result.error||result.note;
  return message&&`${row.dataset.unit} 机：${message}`;
 }).filter(Boolean).join('；');
 const d=collectData(),body=id=>document.querySelector(`#${id} .preview-body`);if(!body('preview-1'))return;
 body('preview-1').innerHTML=tableHtml(['站场','机组','状态','168h','故障','计划','本周','累计','距故障','不备用原因'],d.compressors.map(x=>[d.station,window.ReportBrowser.unit(x.unit),x.status,168,x.fault,x.plan,x.run,x.total,x.since_fault,x.reason]));

 el('compressorFaultStation').textContent=d.station;
 const fault=d.compressor_fault;
 const faultRow=[fault.datetime,fault.reason,fault.result,fault.remark].some(text=>text.trim())?[d.station,window.ReportBrowser.unit(fault.unit),fault.datetime,fault.reason,fault.result,fault.remark]:Array(6).fill('');
 body('preview-1').innerHTML+=`<h4>正常启停机统计</h4>${normalStopPreview(d.normal_stops,d.compressors.map(x=>x.unit))}<h4>故障停机统计</h4>${reportTable([reportRow(['站场','机组','日期/时间','故障停机原因','处理办法及结果','备注'],'th'),reportRow(faultRow)],'compressor-fault-preview')}`;
 body('preview-2').innerHTML=`<p>本周发现漏点${esc(window.ReportWord.rounded(d.leak_found))}处，处理完成${esc(window.ReportWord.rounded(d.leak_done))}处，待处理${esc(window.ReportWord.rounded(d.leak_pending))}处。</p>${leakPreview(d)}<h4>排污情况</h4><p>本周${esc(wordStation(d.station))}进行排污作业${esc(window.ReportWord.rounded(d.drain_count))}次。</p>${drainPreview(d)}`;
 const drainStation=wordStation(d.station);
 el('drainSentenceStation').textContent=drainStation;
 el('drainTotalsStation').textContent=drainStation;
 el('drainStation2').textContent=(d.drain_detail2.date||d.drain_detail2.description)?drainStation:'';
 document.querySelector('[data-drain-station]').value=(d.drain_detail.date||d.drain_detail.description)?drainStation:'';
 el('coordinationStation').textContent=wordStation(d.station);
 el('leakWorkYear').textContent=d.year?`${d.year}年累计`:'年累计';
 const manualTotals=d.leak_total_override!==undefined;
 const leakValues=['week','month','year'].flatMap(period=>[d[`leak_${period}_found`],d[`leak_${period}_done`]]);
 el('leakTotalFields').querySelectorAll('input').forEach((field,i)=>{field.hidden=!manualTotals;field.nextElementSibling.hidden=manualTotals;field.nextElementSibling.textContent=(leakValues[i]??'')||'—';});
 body('preview-3').innerHTML=tableHtml(['站场','需要协调解决的问题'],[[wordStation(d.station),d.coordination]]);
 body('preview-4').innerHTML=tableHtml(['站场','运行时间'],[[d.station,`空压机A机累计运行${d.air_a}小时；\n空压机B机累计运行${d.air_b}小时；`]]);
 body('preview-5').innerHTML=tableHtml(['燃气发电机','状态','本周h','总计h','故障原因'],d.generators.map(x=>[x.unit,x.status,x.unit==='柴油发电机'&&x.week!==''?Number(x.week).toFixed(1):x.week,x.total,x.reason]));
 const generatorFaults=Object.entries(d.generator_faults).map(([unit,x])=>[d.station,unit,x.datetime,x.reason,x.result,x.remark]);
 body('preview-5').innerHTML+=`<h4>发电机故障停机统计</h4>${tableHtml(['站场','机组','日期 / 时间','故障原因','处理办法及结果','备注'],generatorFaults)}`;
 const ground=window.ReportWord.temperature(d.temp_high,d.temp_low);
 el('temperatureError').textContent=ground.error;
 for(const id of ['tempHigh','tempLow'])el(id).setAttribute('aria-invalid',String(Boolean(ground.error)));
 body('preview-6').innerHTML=tableHtml(['站场','本周地温检测情况'],[[wordStation(d.station),ground.text]]);
 body('preview-7').innerHTML=tableHtml(['站场','压缩机组','电气','机械','通讯','计量','仪表自动化'],[[d.station,...d.rates.map(x=>x+'%')]]);
 body('preview-8').innerHTML=tableHtml(['站场','遗留问题'],[[d.station,d.legacy_problem]]);
 body('preview-9').innerHTML=`<pre>${esc(d.work_text)}</pre>`;body('preview-10').innerHTML=`<pre>${esc(d.next_work)}</pre>`;
}
document.querySelector('.content').addEventListener('input',renderPreviews);document.querySelector('.content').addEventListener('change',renderPreviews);

window.ReportBrowser.init({renderPreviews, onRestore:restoreDraftState, onImage:url=>{imageInput.value='';imageData=url;imagePreview.src=url;imagePreview.style.display=url?'block':'none';uploadPlaceholder.style.display=url?'none':'';}, updatePeriod, showPeriod, syncPeriodTime, confirmPeriodReset, startPeriod, refreshTimeOffset, toast});

for(const field of document.querySelectorAll('.stop-date'))field.addEventListener('change',()=>{const date=window.ReportWord.stopDate(field.value);if(date)field.value=date;});
