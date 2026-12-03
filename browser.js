'use strict';
(() => {
  const DAY=86400000, HOUR=3600000, BUKHARA=5*HOUR;
  const MIN_YEAR=2000, MAX_YEAR=2099;
  const el=id=>document.getElementById(id);
  const iso=d=>d.toISOString().slice(0,10);
  const cn=d=>`${d.getUTCFullYear()}年${d.getUTCMonth()+1}月${d.getUTCDate()}日`;
  function isoMonday(year) {
    const jan4=Date.UTC(year,0,4), day=new Date(jan4).getUTCDay();
    return jan4-((day+6)%7)*DAY;
  }
  function weekOne(year) {
    const jan1=Date.UTC(year,0,1);
    return jan1+((6-new Date(jan1).getUTCDay()+7)%7)*DAY;
  }
  function fromEnd(end){
    const date=new Date(end),year=date.getUTCFullYear();
    if(!Number.isFinite(end)||date.getUTCDay()!==6)throw new Error('报告日期必须为周六');
    return period(year,(end-weekOne(year))/(7*DAY)+1);
  }
  function sourcePeriod(year,issue,lines){
    const dates=lines.map(s=>s.normalize('NFKC').replace(/\s/g,'')).map(s=>/^\((\d{4})年(\d{1,2})月(\d{1,2})日[~～—–至-](\d{4})年(\d{1,2})月(\d{1,2})日\)$/.exec(s)).filter(Boolean);
    if(dates.length!==1)throw new Error('无法唯一识别往期封面统计周期');
    const [,ay,am,ad,by,bm,bd]=dates[0].map((x,i)=>i?Number(x):x);
    const end=Date.UTC(by,bm-1,bd), start=new Date(end-6*DAY), last=new Date(end);
    if(start.getUTCFullYear()!==ay||start.getUTCMonth()+1!==am||start.getUTCDate()!==ad||last.getUTCMonth()+1!==bm||last.getUTCDate()!==bd)throw new Error('往期统计周期日期不连续或无效');
    const target=fromEnd(end);
    year=/^xxxx$/i.test(year)?target.year:Number(year);issue=Number(issue);
    const old=Number.isInteger(issue)&&issue>=1&&issue<=(isoMonday(year+1)-isoMonday(year))/(7*DAY)&&isoMonday(year)+(7*(issue-1)+5)*DAY===end;
    if(target.year===year&&target.issue===issue)return target;
    if(old)return {...target,legacyNumber:true,labelYear:year};
    throw new Error('往期封面统计周期与期号不符，未导入');
  }
  const integer=value=>typeof value==='string'&&/^\d+$/.test(value.trim())?Number(value):value;
  function issueCount(year) {
    year=integer(year);
    if(!Number.isInteger(year)||year<MIN_YEAR||year>MAX_YEAR)throw new Error(`请选择 ${MIN_YEAR} 至 ${MAX_YEAR} 年`);
    return (weekOne(year+1)-weekOne(year))/(7*DAY);
  }
  function period(year,issue) {
    year=integer(year);issue=integer(issue);
    const count=issueCount(year);
    if(!Number.isInteger(issue)||issue<1||issue>count)throw new Error(`${year} 年只有 ${count} 期，请输入 1 至 ${count} 的整数`);
    const start=new Date(weekOne(year)+(7*(issue-1)-6)*DAY), end=new Date(+start+6*DAY);
    return {year,issue,start:iso(start),end:iso(end),label:`${cn(start)} ～ ${cn(end)}`,wordLabel:`（${cn(start)}～${cn(end)}）`};
  }
  function nextPeriod(year,issue) {
    const current=period(year,issue);
    if(current.issue<issueCount(current.year))return period(current.year,current.issue+1);
    if(current.year===MAX_YEAR)throw new Error(`已到 ${MAX_YEAR} 年最后一期，无法新建下一期`);
    return period(current.year+1,1);
  }
  function currentPeriod() {
    const today=new Date(Date.now()+BUKHARA);
    const day=Date.UTC(today.getUTCFullYear(),today.getUTCMonth(),today.getUTCDate());
    const sunday=day-today.getUTCDay()*DAY;
    try{return fromEnd(sunday+6*DAY)}catch{return null}
  }
  function offset(now=new Date(), selected=null) {
    const t=+now, shifted=new Date(t+BUKHARA), day=shifted.getUTCDay();
    let end=Date.UTC(shifted.getUTCFullYear(),shifted.getUTCMonth(),shifted.getUTCDate()+(6-day),12)-BUKHARA;
    if(selected)end=Date.parse(`${selected.end}T12:00:00+05:00`);
    else if(end<t)end+=7*DAY;
    const outside=t<end-7*DAY||t>end;
    return {now:now.toISOString(),period_start:new Date(end-7*DAY).toISOString(),period_end:new Date(end).toISOString(),remaining_hours:outside?0:(end-t)/HOUR,outside,year:selected?.year,issue:selected?.issue};
  }
  let periodCallbacks;
  let activePeriod=null, hiddenSignDate=null;
  function readPeriod(){return period(el('reportYear').value,el('reportIssue').value)}
  function samePeriod(a,b){return a?.year===b?.year&&a?.issue===b?.issue}
  function requireActivePeriod(){
   const selected=readPeriod();
   if(!samePeriod(selected,activePeriod))throw new Error('请先确认切换报告周期');
   return activePeriod;
  }
  function updateIssueLimit(){
   try{el('reportIssue').max=issueCount(el('reportYear').value)}
   catch{el('reportIssue').removeAttribute('max')}
  }
  function showPeriod(data,message=''){
   el('reportPeriod').value=data?.label??'';
   el('reportDate').value=data?.end??'';
   el('reportIssue').setCustomValidity(message);
   periodCallbacks.showPeriod(data,message);
  }
  function hidePeriod(message,hideSign=true){
   if(hideSign){hiddenSignDate??=el('signDate').value;el('signDate').value=''}
   showPeriod(null,message);
  }
  function showActivePeriod(){
   showPeriod(activePeriod);
   if(hiddenSignDate!==null){el('signDate').value=hiddenSignDate;hiddenSignDate=null}
  }
  function updatePeriod(resetSign=true){
   updateIssueLimit();
   let data;
   try{data=readPeriod()}catch(err){
    hidePeriod(err.message,resetSign!==false);periodCallbacks.toast(err.message);return;
   }
   activePeriod=data;
   hiddenSignDate=null;
   showPeriod(data);
   if(resetSign!==false){
    el('signDate').value=data.end;
    periodCallbacks.syncPeriodTime();
   }
  }
  function selectPeriod(data){el('reportYear').value=data.year;el('reportIssue').value=data.issue}
  function changePeriod(){
   let target;
   try{target=readPeriod()}catch{updatePeriod();return}
   if(!activePeriod){updatePeriod();return}
   if(!samePeriod(target,activePeriod)){updatePeriod();return}
   selectPeriod(activePeriod);
   updateIssueLimit();
   showActivePeriod();
  }
  function initPeriodControls(callbacks){
   periodCallbacks=callbacks;
   el('reportDate').addEventListener('change',()=>{
    const date=el('reportDate').value, ts=Date.parse(date+'T00:00:00Z');
    if(!Number.isFinite(ts)||new Date(ts).getUTCDay()!==6){showActivePeriod();callbacks.toast('报告日期请选择统计周期结束的周六');return}
    try{
     const target=fromEnd(ts);
     selectPeriod(target);updatePeriod();
    }catch(err){showActivePeriod();callbacks.toast(err.message)}
   });
   for(const id of ['reportYear','reportIssue']){
    el(id).addEventListener('change',changePeriod);
    el(id).addEventListener('input',()=>{
     updateIssueLimit();
     try{
      if(samePeriod(readPeriod(),activePeriod))showActivePeriod();
      else hidePeriod('请确认切换报告周期');
     }catch(err){hidePeriod(err.message)}
    });
   }
  }
  // The caller must validate the import and approve clearing the current report first.
  function applyNextPeriodFromPrevious(previous){
   const target=nextPeriod(previous?.period?.year,previous?.period?.issue);
   if(samePeriod(target,activePeriod)){
    selectPeriod(target);
    updateIssueLimit();
    showActivePeriod();
   } else periodCallbacks.startPeriod(target);
   return target;
  }
  let template=null, templateBinding=null, deviceBinding=null, templatePending=false, stateVersion=0;
  const genericUnits=['机组01','机组02','机组03'];
  const unitFields=()=>genericUnits.map((_,i)=>el(`unitName${i+1}`));
  const stationName=()=>safeName(el('stationName').value);
  const unitNames=()=>unitFields().map(field=>safeName(field.value,32));
  const TRAINING='继续对新入职员工按计划进行培训。';
  const prompt=`你是生产运行周报的文字整理员。根据用户提供的当期原始记录，只输出可以直接粘贴进 Word 的中文正文。只整理“二、各专业重点工作完成情况”的条目，不输出标题，不整理例会纪要。
1、处理……问题，简述措施和实际结果。
2、完成……工作，写明对象和结果。
固定整理要求：处理问题；完成xx工作。按以下顺序筛选、归类和排列：压缩机、空压机、发电机、其他现场设备、倒班村辅助设备、文职工作、参加什么会议。条目连续编号，不增加没有内容的分类。
排除闲聊、值班人数、重复记录、无异常的日常巡检等非重点。对跨日重复事项，核对最新状态；已经完成的只保留一次，不留到下周。仅对确有必要保留的本周进展如实标注未完成、待申请或待整改，不把计划写成成果。不得编造日期、设备编号、参数、处理措施或完成情况。用简短事实句，保留设备位号、单位和专有名词。不要输出解释、Markdown 或代码块。`;
  function withTraining(text) {
    const lines=String(text??'').split(/\r?\n/).map(x=>x.trim()).filter(x=>x&&x.replace(/^\d+[、.．]\s*/,'').replace(/[。；;]$/,'')!==TRAINING.slice(0,-1));
    return [...lines,TRAINING].join('\n');
  }
  function safeName(name,max=50) {
    return typeof name==='string'?name.trim().replace(/[\x00-\x1f\x7f]/g,'').slice(0,max):'';
  }
  function syncLabels(source) {
    const station=el('stationName'), mirror=el('compressorStationName');
    if(source?.target===mirror)station.value=mirror.value;else mirror.value=station.value;
    document.querySelectorAll('#page-compressor .compressor-row td:first-child,#generatorFaultCard tbody td:first-child').forEach(n=>n.textContent=stationName());
    unitNames().forEach((name,i)=>{
      const id=genericUnits[i];
      document.querySelector(`.compressor-calc-row[data-unit="${id}"] b`).textContent=name;
      el('compressorFaultUnit').options[i].textContent=name || `第 ${i+1} 台（未填写编号）`;
      document.querySelector(`.unit-block[data-web-unit="${id}"] .unit-title b`).textContent=name;
    });
  }
  function identity(info) {
    const station=window.ReportWord.stationName(safeName(info?.station));
    const units=Array.isArray(info?.compressor_ids)?info.compressor_ids.map(s=>safeName(s,32)):[];
    if(!station||units.length!==3||units.some(s=>!s)||new Set(units).size!==3)throw new Error('无法确认文件的站场及三台压缩机编号');
    return {station,compressor_ids:units};
  }
  function sameDevices(a,b) {
    return a.station===b.station&&a.compressor_ids.every((id,i)=>id===b.compressor_ids[i]);
  }
  function assertDevices(candidate) {
    if(deviceBinding&&!sameDevices(deviceBinding,candidate))throw new Error('站场或机组编号/顺序不匹配；原有读数未更改');
  }
  function formIdentity() {
    return {station:window.ReportWord.stationName(stationName()), compressor_ids:unitNames()};
  }
  function bindDevices(candidate, adoptDefaults=false) {
    if(adoptDefaults && !deviceBinding){
      const fields=[el('stationName'),...unitFields()];
      const names=[candidate.station,...candidate.compressor_ids];
      fields.forEach((field,i)=>{if(field.value===field.defaultValue)field.value=names[i];});
    }
    deviceBinding=candidate;
    syncLabels();
  }
  function bindPrevious(info) {
    if(templatePending)throw new Error('请等模板校验完成后再导入');
    const candidate=identity(info);
    if(!deviceBinding && !unboundReadings() && [el('stationName'),...unitFields()].every(field=>field.value===field.defaultValue))bindDevices(candidate,true);
    else {
      if(!sameDevices(formIdentity(),candidate))throw new Error('当前填写的站场或机组编号与上一期不一致');
      if(deviceBinding && !sameDevices(deviceBinding,candidate) && !window.confirm(`上一期报告的设备编号与原绑定不同，但与当前表单一致。请确认站场及三台机组的顺序对应同一批设备，再导入累计读数。`))throw new Error('已取消导入，原有读数未更改');
      bindDevices(candidate);
    }
    stateVersion++;
  }
  async function readWord(file, previous = false) {
    if(!file||!(previous?/\.docx?$/i:/\.docx$/i).test(file.name))throw new Error('请选择 .docx 文件；旧 .doc 请先在 WPS 转存');
    if(file.size>25*1024*1024)throw new Error('Word 文件请控制在 25 MB 以内');
    return file.arrayBuffer();
  }
  function download(blob,filename) {
    const url=URL.createObjectURL(blob), a=document.createElement('a');
    a.href=url; a.download=filename; document.body.append(a); a.click(); a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),60000);
  }
  function fields(){return [...document.querySelectorAll('main input:not([type=file]):not([data-unit-name],[data-station-mirror]),main select,main textarea:not(#promptText)'),...unitFields()];}
  // Reserve both removed unit-selector slots so v1/v2 positional keys stay stable.
  function eachDraftField(visit) {
    let i=0, airUnitKey;
    for(const field of fields()){
      if(field.id==='reportDate')continue;
      if(field.hasAttribute('data-draft-named')){visit(field,i);continue;}
      if(field.matches?.('.air-prev'))airUnitKey=`SELECT:${i++}`;
      visit(field,i++,field.matches?.('.air-current')?airUnitKey:undefined);
    }
  }
  function fieldKey(field,i){return field.id||`${field.tagName}:${i}`;}
  function saveDraft(image, time_offset, import_source, derived_rows) {
    const values={};
    eachDraftField((field,i)=>{values[fieldKey(field,i)]=field.value;});
    period(Number(values.reportYear),Number(values.reportIssue));
    download(new Blob([JSON.stringify({format:'weekly-report-web-v2',calendar:'saturday',values,image,time_offset,import_source,derived_rows,devices:deviceBinding,template_sha256:templateBinding?.sha256})],{type:'application/json;charset=utf-8'}),'周报草稿.json');
  }
  function goodImage(url){return typeof url==='string'&&/^data:image\/(?:png|jpeg);base64,[A-Za-z0-9+/]+=*$/.test(url)&&url.length<=12*1024*1024;}
  async function restore(file,callbacks,isCurrent) {
    if(file.size>14*1024*1024)throw new Error('草稿文件过大');
    const raw=await file.text();
    if(!isCurrent())return null;
    const draft=JSON.parse(raw);
    const legacy=draft?.format==='weekly-report-web-v1';
    if((!legacy&&draft?.format!=='weekly-report-web-v2')||!draft.values||typeof draft.values!=='object'||Array.isArray(draft.values))throw new Error('请选择本网页版下载的 JSON 草稿');
    if(templatePending)throw new Error('请等模板校验完成后再恢复草稿');
    const y=Number(draft.values.reportYear), n=Number(draft.values.reportIssue);
    let selected;
    if(draft.calendar==='saturday')selected=period(y,n);
    else {
      issueCount(y);
      if(!Number.isInteger(n)||n<1||n>(isoMonday(y+1)-isoMonday(y))/(7*DAY))throw new Error('旧草稿期次无效');
      selected=fromEnd(isoMonday(y)+(7*(n-1)+5)*DAY);
    }
    let savedDevices=draft.devices?identity(draft.devices):null;
    if(legacy&&draft.values.stationName&&Array.isArray(draft.unitNames)&&draft.unitNames.some((id,i)=>id!==genericUnits[i]))savedDevices=identity({station:draft.values.stationName,compressor_ids:draft.unitNames});
    const sha256=draft.template_sha256;
    if(sha256!==undefined&&(!savedDevices||typeof sha256!=='string'||!(/^[a-f0-9]{64}$/).test(sha256)))throw new Error('草稿中的模板指纹无效');
    let snapshot=null;
    if(draft.time_offset!=null){
      const {now,year,issue}=draft.time_offset;
      if(typeof now!=='string'||!Number.isFinite(Date.parse(now))||year!==y||issue!==n)throw new Error('草稿的补时时间与期次不匹配');
      snapshot=offset(new Date(now),selected);
    }
    const source=draft.import_source;
    if(source!=null&&(!safeName(source.filename,255)||typeof source.sha256!=='string'||!(/^[a-f0-9]{64}$/).test(source.sha256)||typeof source.imported_at!=='string'||!Number.isFinite(Date.parse(source.imported_at))))throw new Error('草稿的导入来源无效');
    const keep=template&&savedDevices&&templateBinding&&(sha256?sha256===templateBinding.sha256:sameDevices(savedDevices,templateBinding));
    stateVersion++;
    if(!keep){template=null;templateBinding=sha256?{sha256}:null;el('webTemplate').value='';el('templateStatus').textContent='请选择与草稿一致的原始 WPS 模板';}
    deviceBinding=savedDevices;
    eachDraftField((field,i,airUnitKey)=>{
      const key=fieldKey(field,i), legacyKey=field.id==='compressorFaultUnit'?`SELECT:${i}`:key;
      let val=Object.hasOwn(draft.values,key)?draft.values[key]:draft.values[legacyKey];
      if(airUnitKey && draft.values[airUnitKey]==='second' && typeof val==='string' && val.trim() && Number.isFinite(Number(val)))val=String(Number(val)/3600);
      if(!['reportPeriod','reportDate'].includes(field.id))field.value=typeof val==='string'&&val.length<=2000000?val:(field.tagName==='SELECT'?field.options[0]?.value??'':field.defaultValue);
    });
    if(!Object.hasOwn(draft.values,'meetingWork')){
      const old=el('workText').value;
      const firstHeading=/^[ \t]*(?:#{1,6}[ \t]*)?一、例会纪要相关工作执行情况[：:]?[ \t]*/m;
      const secondHeading=/^[ \t]*(?:#{1,6}[ \t]*)?二、各专业重点工作完成情况[：:]?[ \t]*/m;
      if(firstHeading.test(old)){
        const second=old.search(secondHeading);
        const first=second<0?old:old.slice(0,second);
        el('meetingWork').value=first.replace(firstHeading,'').trim();
        el('workText').value=second<0?'':old.slice(second).replace(secondHeading,'').trim();
      } else if(old.trim() && !secondHeading.test(old)) {
        // Untitled legacy text is ambiguous; preserve it without asserting no update.
        el('meetingWork').value='';
      }
    }
    if(savedDevices){
      if(!Object.hasOwn(draft.values,'unitName1'))unitFields().forEach((field,i)=>field.value=savedDevices.compressor_ids[i]);
      if(!Object.hasOwn(draft.values,'unitName1')&&!el('stationName').value)el('stationName').value=savedDevices.station;
    }
    for(const field of document.querySelectorAll('.stop-date')){const normalized=window.ReportWord.stopDate(field.value);if(normalized)field.value=normalized;}
    selectPeriod(selected);
    syncLabels();
    el('nextWork').value=withTraining(el('nextWork').value);
    callbacks.onImage(goodImage(draft.image)?draft.image:'');
    await callbacks.updatePeriod(false);callbacks.onRestore(snapshot,source??null,draft.derived_rows,legacy);callbacks.renderPreviews();
    return {legacy,ready:!!keep};
  }
  async function request(path,payload) {
    if(path==='/api/period')return period(payload.year,payload.issue);
    if(path==='/api/export'){
      period(payload.year,payload.issue);
      if(!templatePending && !template && window.ReportDefaultTemplate){
        const version=stateVersion;
        const bytes=Uint8Array.from(atob(window.ReportDefaultTemplate),c=>c.charCodeAt(0)).buffer;
        const candidate={...identity(await window.ReportWord.inspectTemplate(bytes)),sha256:Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),b=>b.toString(16).padStart(2,'0')).join('')};
        if(version!==stateVersion)throw new Error('模板状态已改变，请重新导出');
        if(templateBinding&&templateBinding.sha256!==candidate.sha256)throw new Error('请选择草稿原用的本机模板');
        if(!templateBinding && deviceBinding && !sameDevices(deviceBinding,candidate) && !window.confirm('已导入的设备与内置母版不同。使用内置母版时保留当前站场及机组编号，累计读数按原行顺序写入；如需使用本机母版，请取消并先选择模板。是否继续？'))throw new Error('已取消导出；可先选择本机 Word 模板');
        if(!deviceBinding && unboundReadings() && !window.confirm(`请确认已填读数属于 ${candidate.station}站（${candidate.compressor_ids.join('、')}）。`))throw new Error('已取消导出，原有内容未更改');
        if(!deviceBinding)bindDevices(candidate);
        template=bytes; templateBinding=candidate;
        el('templateStatus').textContent='已就绪：内置空白母版';
      }
      if(templatePending||!template)throw new Error('请先在「00 基本信息」选择并校验原 WPS .docx 模板');
      if(!deviceBinding||!templateBinding)throw new Error('请核对站场及机组与模板是否一致');
      const prefix=el('reportPrefix').value.trim();
      if(prefix&&!/^\d{1,8}$/.test(prefix))throw new Error('文件编号前缀只能填写 1 至 8 位数字');
      const labels=formIdentity();
      if(!sameDevices(labels,deviceBinding) && (payload.import_source || unboundReadings()) && !window.confirm('当前站场或机组编号与所绑定的文件不同。读数仍按原机组行顺序写入；确认使用当前名称导出？'))throw new Error('已取消导出，原有内容未更改');
      const out=await window.ReportWord.exportDocx(template,{...payload,station:labels.station,compressor_labels:labels.compressor_ids,next_work:withTraining(payload.next_work)});
      if(prefix)out.filename=`${prefix} ${out.filename.replace(/^\d{1,8}\s+/,'')}`;
      return out;
    }
    throw new Error('网页版不支持该操作');
  }
  function init(callbacks) {
    initPeriodControls(callbacks);
    const current=currentPeriod();
    for(let n=MIN_YEAR;n<=MAX_YEAR;n++)el('reportYear').add(new Option(`${n} 年`,n));
    el('reportYear').value=current?.year??'';el('reportIssue').value=current?.issue??'';
    el('promptText').value=prompt; el('nextWork').value=withTraining('');
    document.querySelectorAll('.unit-block').forEach((block,i)=>{block.dataset.webUnit=genericUnits[i];});
    [el('stationName'),el('compressorStationName'),...unitFields()].forEach(field=>{field.addEventListener('input',syncLabels);field.addEventListener('change',syncLabels);});
    syncLabels();

    el('webTemplate').addEventListener('change',async e=>{
      const input=e.currentTarget, status=el('templateStatus'), file=input.files[0];
      if(!file)return;
      const version=++stateVersion;
      templatePending=true; status.textContent='正在浏览器中校验…';
      try{
        const bytes=await readWord(file), info=await window.ReportWord.inspectTemplate(bytes);
        const sha256=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),b=>b.toString(16).padStart(2,'0')).join('');
        const candidate={...identity(info),sha256};
        if(input.files[0]!==file||version!==stateVersion)return;
        if(!templateBinding)assertDevices(candidate);
        if(templateBinding&&templateBinding.sha256!==candidate.sha256)throw new Error('与原模板指纹不一致。请选回原文件；如确需换模板，请保存草稿后开启新页面');
        if(!deviceBinding&&unboundReadings()&&!window.confirm(`已有填写内容，请确认读数确属 ${candidate.station}站（${candidate.compressor_ids.join('、')}）。是否绑定？`))throw new Error('已取消绑定，原有内容未更改');
        template=bytes;templateBinding=candidate;if(!deviceBinding)bindDevices(candidate,true);
        status.textContent=`已就绪：${file.name}`; callbacks.renderPreviews();
      }catch(err){if(input.files[0]===file&&version===stateVersion){input.value='';status.textContent=(template?'仍使用原模板；':'')+'未采用：'+err.message;callbacks.toast(err.message);}}
      finally{if(version===stateVersion)templatePending=false;}
    });
    let formEditVersion=0;
    document.querySelector('main').addEventListener('input',e=>{if(e.target.type!=='file')formEditVersion++;});
    el('webDraft').addEventListener('change',async e=>{
      const input=e.currentTarget, file=input.files[0]; if(!file)return;
      const version=stateVersion, editVersion=formEditVersion;
      const isCurrent=()=>input.files[0]===file&&stateVersion===version&&formEditVersion===editVersion;
      try{const d=await restore(file,callbacks,isCurrent); if(d)callbacks.toast(d.legacy?'旧草稿已恢复，数值原样保留；请核对补时与模板':`草稿已恢复${d.ready?'':'；请选择原 WPS 模板'}`);}
      catch(err){if(isCurrent())callbacks.toast('恢复失败：'+err.message);} finally{if(input.files[0]===file)input.value='';}
    });
    callbacks.updatePeriod(); callbacks.refreshTimeOffset(); callbacks.renderPreviews();
  }
  window.ReportDates={period,nextPeriod,issueCount,offset,sourcePeriod};
  function unboundReadings(){
    return [...document.querySelectorAll('#page-compressor input,#page-runtime input,#page-compressor textarea,#page-runtime textarea')].some(f=>!f.readOnly&&!f.matches('[data-unit-name],[data-station-mirror]')&&f.value!==f.defaultValue&&f.value!=='');
  }
  window.ReportBrowser={init,request,readWord,download,saveDraft,withTraining,bindPrevious,applyNextPeriodFromPrevious,updatePeriod,requireActivePeriod,samePeriod,selectPeriod,activePeriod:()=>activePeriod,stateVersion:()=>stateVersion,station:stationName,unit:id=>unitNames()[genericUnits.indexOf(id)]??id};
})();
