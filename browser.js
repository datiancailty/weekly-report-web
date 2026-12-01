'use strict';
(() => {
  const DAY=86400000, HOUR=3600000, BUKHARA=5*HOUR;
  const el=id=>document.getElementById(id);
  const iso=d=>d.toISOString().slice(0,10);
  const cn=d=>`${d.getUTCFullYear()}年${d.getUTCMonth()+1}月${d.getUTCDate()}日`;
  function weekOne(year) {
    const jan4=Date.UTC(year,0,4), day=new Date(jan4).getUTCDay();
    return jan4-((day+6)%7)*DAY;
  }
  function period(year,issue) {
    if(!Number.isInteger(year)||year<2000||year>2099||!Number.isInteger(issue)||issue<1||issue>(weekOne(year+1)-weekOne(year))/(7*DAY)) throw new Error('请输入有效的年份和期数');
    const start=new Date(weekOne(year)+(7*(issue-1)-1)*DAY), end=new Date(+start+6*DAY);
    return {year,issue,start:iso(start),end:iso(end),label:`${cn(start)} ～ ${cn(end)}`};
  }
  function offset(now=new Date()) {
    const t=+now, shifted=new Date(t+BUKHARA), day=shifted.getUTCDay();
    let end=Date.UTC(shifted.getUTCFullYear(),shifted.getUTCMonth(),shifted.getUTCDate()+(6-day),12)-BUKHARA;
    if(end<t)end+=7*DAY;
    return {now:now.toISOString(),period_start:new Date(end-7*DAY).toISOString(),period_end:new Date(end).toISOString(),remaining_hours:(end-t)/HOUR};
  }
  let template=null, stationName='';
  const genericUnits=['机组01','机组02','机组03'];
  let unitNames=[...genericUnits];
  const TRAINING='继续对新入职员工按计划进行培训。';
  const prompt=`你是生产运行周报的文字整理员。根据用户提供的当期原始记录，只输出可以直接粘贴进 Word 的中文正文。保留以下两部分：
一、例会纪要相关工作执行情况：
1、关于……工作：按记录如实写明执行进展；没有有效更新时写“1、本周无更新”。
二、各专业重点工作完成情况：
1、处理……问题，简述措施和实际结果。
2、完成……工作，写明对象和结果。
固定整理要求：处理问题；完成xx工作。按以下顺序筛选、归类和排列：压缩机、空压机、发电机、其他现场设备、倒班村辅助设备、文职工作、参加什么会议。各部分独立连续编号，不增加没有内容的分类。
排除闲聊、值班人数、重复记录、无异常的日常巡检等非重点。对跨日重复事项，核对最新状态；已经完成的只保留一次，不留到下周。仅对确有必要保留的本周进展如实标注未完成、待申请或待整改，不把计划写成成果。不得编造日期、设备编号、参数、处理措施或完成情况。用简短事实句，保留设备位号、单位和专有名词。不要输出解释、Markdown 或代码块。`;
  function withTraining(text) {
    const lines=String(text??'').split(/\r?\n/).map(x=>x.trim()).filter(x=>x&&x.replace(/^\d+[、.．]\s*/,'').replace(/[。；;]$/,'')!==TRAINING.slice(0,-1));
    return [...lines,TRAINING].join('\n');
  }
  function safeName(name,max=50) {
    return typeof name==='string'?name.trim().replace(/[\x00-\x1f\x7f]/g,'').slice(0,max):'';
  }
  function setStation(name) {
    stationName=safeName(name); el('stationName').value=stationName;
    document.querySelectorAll('#page-compressor .compressor-row td:first-child,#generatorFaultCard tbody td:first-child').forEach(n=>n.textContent=stationName||'站场');
  }
  function setUnits(names) {
    unitNames=genericUnits.map((id,i)=>safeName(names?.[i],32)||id);
    genericUnits.forEach((id,i)=>{
      for(const selector of [`.compressor-row[data-unit="${id}"] b`, `.compressor-calc-row[data-unit="${id}"] b`]){
        const label=document.querySelector(selector); if(label)label.textContent=unitNames[i];
      }
      const option=[...document.querySelectorAll('#page-compressor .compact-table:nth-child(2) select option')].find(o=>(o.dataset.key||o.value)===id);
      if(option){option.dataset.key=id;option.value=id;option.textContent=unitNames[i];}
      const label=document.querySelector(`.unit-block[data-web-unit="${id}"] .unit-title b`);
      if(label)label.textContent=unitNames[i];
    });
  }
  async function readWord(file) {
    if(!file||!/\.docx$/i.test(file.name))throw new Error('请选择 .docx 文件；旧 .doc 请先在 WPS 转存');
    if(file.size>25*1024*1024)throw new Error('Word 文件请控制在 25 MB 以内');
    return file.arrayBuffer();
  }
  function download(blob,filename) {
    const url=URL.createObjectURL(blob), a=document.createElement('a');
    a.href=url; a.download=filename; document.body.append(a); a.click(); a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),60000);
  }
  function fields(){return [...document.querySelectorAll('main input:not([type=file]),main select,main textarea:not(#promptText)')];}
  function fieldKey(field,i){return field.id||`${field.tagName}:${i}`;}
  function saveDraft(image) {
    const values=Object.fromEntries(fields().map((field,i)=>[fieldKey(field,i),field.value]));
    download(new Blob([JSON.stringify({format:'weekly-report-web-v1',values,unitNames,image})],{type:'application/json;charset=utf-8'}),'周报草稿.json');
  }
  function goodImage(url){return typeof url==='string'&&/^data:image\/(?:png|jpeg);base64,[A-Za-z0-9+/]+=*$/.test(url)&&url.length<=12*1024*1024;}
  async function restore(file,callbacks) {
    if(file.size>14*1024*1024)throw new Error('草稿文件过大');
    const draft=JSON.parse(await file.text());
    if(draft?.format!=='weekly-report-web-v1'||!draft.values||typeof draft.values!=='object')throw new Error('请选择本网页版下载的 JSON 草稿');
    fields().forEach((field,i)=>{
      const key=fieldKey(field,i), val=Object.hasOwn(draft.values,key)?draft.values[key]:undefined;
      if(typeof val==='string'&&val.length<=2000000)field.value=val;
    });
    setStation(el('stationName').value); setUnits(Array.isArray(draft.unitNames)?draft.unitNames:null);
    el('nextWork').value=withTraining(el('nextWork').value);
    callbacks.onImage(goodImage(draft.image)?draft.image:'');
    await callbacks.updatePeriod(false); callbacks.recalc(); callbacks.renderPreviews();
  }
  async function request(path,payload) {
    if(path==='/api/period')return period(payload.year,payload.issue);
    if(path==='/api/export'){
      if(!template)throw new Error('请先在「00 基本信息」选择原 WPS .docx 模板');
      const prefix=el('reportPrefix').value.trim();
      if(prefix&&!/^\d{1,8}$/.test(prefix))throw new Error('文件编号前缀只能填写 1 至 8 位数字');
      const out=await window.ReportWord.exportDocx(template,{...payload,station:stationName,compressors:payload.compressors.map((r,i)=>({...r,unit:unitNames[i]})),compressor_fault:{...payload.compressor_fault,unit:unitNames[genericUnits.indexOf(payload.compressor_fault.unit)]||payload.compressor_fault.unit},next_work:withTraining(payload.next_work)});
      if(prefix)out.filename=`${prefix} ${out.filename.replace(/^\d{1,8}\s+/,'')}`;
      return out;
    }
    throw new Error('网页版不支持该操作');
  }
  function init(callbacks) {
    const today=new Date(Date.now()+BUKHARA), y=today.getUTCFullYear();
    const day=Date.UTC(y,today.getUTCMonth(),today.getUTCDate()), next=day+(6-today.getUTCDay())*DAY;
    const year=new Date(next-2*DAY).getUTCFullYear(), issue=Math.floor((next-weekOne(year))/(7*DAY))+1;
    for(let n=2000;n<=2099;n++)el('reportYear').add(new Option(`${n} 年`,n));
    el('reportYear').value=year; el('reportIssue').value=issue;
    el('promptText').value=prompt; el('nextWork').value=withTraining('');
    document.querySelectorAll('.unit-block').forEach((block,i)=>{block.dataset.webUnit=genericUnits[i];});
    el('stationName').addEventListener('change',()=>{setStation(el('stationName').value);callbacks.renderPreviews();});

    el('webTemplate').addEventListener('change',async e=>{
      const input=e.currentTarget, status=el('templateStatus'), file=input.files[0];
      if(!file)return;
      template=null; status.textContent='正在浏览器中校验…';
      try{
        const bytes=await readWord(file), info=await window.ReportWord.inspectTemplate(bytes);
        if(input.files[0]!==file)return;
        template=bytes; if(info.station&&!stationName)setStation(info.station); if(info.compressor_ids)setUnits(info.compressor_ids);
        status.textContent=`已就绪：${file.name}`; callbacks.renderPreviews();
      }catch(err){if(input.files[0]===file){input.value='';status.textContent='模板不可用：'+err.message;callbacks.toast(err.message);}}
    });
    el('webDraft').addEventListener('change',async e=>{
      const input=e.currentTarget, file=input.files[0]; if(!file)return;
      try{await restore(file,callbacks); callbacks.toast('草稿已恢复；模板仍需手动选择');}
      catch(err){callbacks.toast('恢复失败：'+err.message);} finally{input.value='';}
    });
    callbacks.updatePeriod(); callbacks.refreshTimeOffset(); callbacks.renderPreviews();
  }
  window.ReportDates={period,offset};
  window.ReportBrowser={init,request,readWord,download,saveDraft,withTraining,setStation,setUnits,station:()=>stationName,unit:id=>unitNames[genericUnits.indexOf(id)]||id};
})();
