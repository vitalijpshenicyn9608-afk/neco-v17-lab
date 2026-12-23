/* NECO Broker POD: Xiamen spelling fix. Independent Broker POD updater. Existing booking transport is untouched. */
(function () {
'use strict';
const $ = id => document.getElementById(id);
const norm = v => String(v == null ? '' : v).trim().replace(/\s+/g,' ').toUpperCase();
const port = v => {
  const s = norm(v).replace(/\s/g,'');
  const aliases = {QINGDAO:['QINGDAO','ЦИНДАО'],NANSHA:['NANSHA','НАНЬША'],NINGBO:['NINGBO','НИНБО','НИНГБО'],SHANGHAI:['SHANGHAI','ШАНХАЙ'],TIANJIN:['TIANJIN','ТЯНЬЦЗИНЬ'],DALIAN:['DALIAN','ДАЛЯНЬ'],RIZHAO:['RIZHAO','ЖИЧЖАО'],LIANYUNGANG:['LIANYUNGANG','ЛЯНЬЮНЬГАН','ЛЯНЬЮНЬГАНЬ','ЛЯНЬЮНЬГАН','ЛЯНЬЮНЬГАНЬ','ЛЯНЬЮНЬГАНГ'],WUHAN:['WUHAN','УХАНЬ'],XIAMEN:['XIAMEN','СЯМЫНЬ','СЯМЭНЬ','СЯМЯНЬ']};
  return Object.keys(aliases).find(k => aliases[k].includes(s)) || s;
};
const containerType = v => norm(v).replace(/[\s'’′`“”"]/g,'');
const key = (b,p,t) => [norm(b),port(p),containerType(t)].join('|');
let current = null, preview = null, running = false;
function display(s, bad=false) { $('broker-status').textContent = s; $('broker-status').className = bad?'err':''; }
function parse() {
  const data = JSON.parse($('broker-paste').value);
  if (data.app !== 'NECO_BROKER_POD' || data.schema !== 1 || !Array.isArray(data.rows)) throw Error('Неверный формат файла Broker POD.');
  if (!data.sheet || !Array.isArray(data.rows) || data.rows.length > 20000) throw Error('Не указан лист или слишком много строк.');
  if (!['QINGDAO, NANSHA, OUTPORTS','TIANJIN, DALIAN','SHANGHAI, NINGBO','QINGDAO, NANSHA','SHANGHAI, NINGBO, OUTPORTS'].includes(data.sheet)) throw Error('Неизвестный лист.');
  for (const r of data.rows) {
    if (!r.booking || !r.pol || !r.type || !Number.isInteger(Number(r.qty)) || Number(r.qty)<1 || !['COC','SOC'].includes(norm(r.soc))) throw Error('Неполная или неверная запись Брокера: '+JSON.stringify(r));
  }
  return data;
}
// Accept plain codes and names with a code after a slash, e.g. "JING YE / 126JY".
// Never guess when one source field contains multiple different voyage codes.
function extractVoyage(raw) {
  const text = String(raw == null ? '' : raw).normalize('NFKC').toUpperCase();
  const codes = [...text.matchAll(/(?:^|[^A-Z0-9])([0-9]{2,4}[A-Z]{1,4})(?=$|[^A-Z0-9])/g)].map(m=>m[1]);
  const unique = [...new Set(codes)];
  return {code:unique.length === 1 ? unique[0] : '', ambiguous:unique.length > 1};
}
function groupVoyage(records) {
  const codes=[];
  for (const r of records) {
    const actual=extractVoyage(r.voyage);
    if (actual.ambiguous) return {code:'',why:'Несколько рейсов в фактическом поле Брокера'};
    const planned=extractVoyage(r.plannedVoyage);
    if (planned.ambiguous && !actual.code) return {code:'',why:'Несколько плановых рейсов Брокера'};
    const chosen=actual.code || planned.code;
    if(chosen) codes.push(chosen);
  }
  const unique=[...new Set(codes)];
  if(unique.length > 1) return {code:'',why:'Разные рейсы у строк одного букинга'};
  return {code:unique[0]||'',why:unique.length ? '' : 'Рейс и плановый рейс отсутствуют'};
}
function calc(data, values, first, formulas=[]) {
  const groups = new Map(), index = new Map(), result=[];
  const full = v => key(v[2],v[10],v[4])+'|'+Number(v[3]);
  const blank = (i,col) => !norm(values[i][col]) && !norm((formulas[i]||[])[col]);
  for (const r of data.rows) {
    const k=key(r.booking,r.pol,r.type);
    if(!groups.has(k)) groups.set(k,[]);
    groups.get(k).push(r);
  }
  values.forEach((v,i)=>{
    if(!norm(v[2])) return;
    if(!index.has(full(v))) index.set(full(v),[]);
    index.get(full(v)).push(first+i);
  });
  const chosen=new Map();
  if(data.schema===2 && Array.isArray(data.choices)) {
    for(const c of data.choices) if(c && typeof c.id==='string') chosen.set(c.id,Number(c.row));
  }
  const reviews=[], blocked=new Set(), seen=new Set(), offered=new Set();
  for(const [k,records] of groups) {
    if(records.some(r=>norm(r.soc)!=='COC')) continue;
    const cities=new Map(), keep=[];
    for(const r of records) {
      const city=norm(r.city);
      if(!city){keep.push(r);continue;}
      if(!cities.has(city)) cities.set(city,[]);
      cities.get(city).push(r);
    }
    for(const [city,list] of cities) {
      if(list.length===1){keep.push(list[0]);continue;}
      const id=JSON.stringify(['src',k,city,list.map(r=>[r.sourceRow,r.qty,r.voyage,r.plannedVoyage])]);
      const pick=list.filter(r=>Number(r.sourceRow)===chosen.get(id));
      if(pick.length===1){keep.push(pick[0]);continue;}
      blocked.add(k);
      const r=list[0];
      reviews.push({status:'choice',id,booking:r.booking,type:r.type,row:0,
        why:'Брокер · '+r.booking+' · '+r.pol+' · '+r.type+' · '+r.city,
        options:list.map(t=>({row:t.sourceRow,label:'Строка '+t.sourceRow+' · '+t.qty+' шт. · рейс '+(t.voyage||t.plannedVoyage||'—')}))});
    }
    if(!blocked.has(k)) groups.set(k,keep.sort((a,b)=>a.sourceRow-b.sourceRow));
  }
  for(let i=values.length-1;i>=0;i--) {
    const v=values[i], booking=norm(v[2]);
    if(!booking) continue;
    const k=key(booking,v[10],v[4]), records=groups.get(k);
    if(!records) continue;
    seen.add(k);
    if(blocked.has(k)){
      if(data.schema!==2) result.push({row:first+i,booking,type:containerType(v[4]),status:'SKIP',podReady:false,voyageReady:false,why:'Возможный дубль города в Брокере'});
      continue;
    }
    const podEligible=norm(v[6])==='PENDING' && blank(i,11);
    const voyageEligible=blank(i,7);
    const type=containerType(v[4]), exactRows=index.get(full(v));
    const item={row:first+i,booking,type,pol:port(v[10]),qty:Number(v[3]),city:'',voyage:'',
      podReady:false,voyageReady:false,status:'SKIP',why:'',podFilled:!blank(i,11)};
    if(records.some(r=>norm(r.soc)!=='COC')) {item.status='SOC';item.why='SOC или смешанные SOC/COC';}
    else if(records.reduce((n,r)=>n+Number(r.qty),0)!==item.qty) item.why='Количество не совпало';
    else if(exactRows.length>1 && exactRows.some(n=>blank(n-first,11)) && exactRows.some(n=>!blank(n-first,11))){
      if(item.row!==exactRows[0]) continue;
      item.status='CONFLICT';
      item.why='Дубль с заполненным и пустым POD. Проверьте строки Excel: '+exactRows.map(n=>{
        const t=values[n-first];
        return n+' ('+(t[11]||(!blank(n-first,11)?'формула':'пусто'))+', G: '+(t[6]||'—')+')';
      }).join(', ')+'. Вся группа оставлена без изменений.';
    }
    else if(!podEligible && !voyageEligible){
      if(data.schema!==2) continue;
      item.status=item.podFilled?'FILLED':'SKIP';
      item.why=item.podFilled?'POD уже заполнен':'В G нет pending';
    } else {
      if(podEligible) {
        const missing=records.filter(r=>!norm(r.city)).map(r=>r.sourceRow);
        if(missing.length) item.why='Нет города Drop Off в строке Брокера: '+missing.join(', ');
        else {
          item.city=records.map(r=>String(r.city).trim()).join(' / ');
          if(/^[=+@-]/.test(item.city)) item.why='Проверьте название города';
          else item.podReady=true;
        }
      } else if(!item.podFilled) item.why='В G нет pending';
      if(voyageEligible){
        const code=groupVoyage(records);
        if(code.code){item.voyageReady=true;item.voyage=code.code;}
        else item.why=[item.why,code.why].filter(Boolean).join(' · ');
      }
      if(item.podReady || item.voyageReady) item.status='READY';
      if(exactRows.length>1) {
        const id=JSON.stringify(['dst',full(v),exactRows.map(n=>{
          const t=values[n-first];
          return [n,t[0],t[1],t[5],t[6],t[7],t[11],t[12]];
        })]);
        if(chosen.get(id)!==item.row || !item.podReady){
          if(!offered.has(id) && item.podReady && !chosen.has(id)) {
            offered.add(id);
            const options=[], info=[];
            for(const n of exactRows) {
              const t=values[n-first];
              const label='Excel '+n+' · G '+(t[6]||'—')+' · H '+(t[7]||'—')+' · POD '+(t[11]||'—');
              if(norm(t[6])==='PENDING' && blank(n-first,11)) options.push({row:n,label});
              else info.push(label);
            }
            reviews.push({status:'choice',id,booking,type,row:0,
              why:'Excel · '+booking+' · '+item.pol+' · '+type+' × '+item.qty+' · '+item.city+
                  (info.length?'\nТолько для просмотра: '+info.join(' / '):''),options});
          }
          item.status='SKIP';item.podReady=false;item.voyageReady=false;
          item.why='Несколько одинаковых строк в Excel (букинг, POL, тип, кол-во): '+exactRows.join(', ')+(item.why?' · '+item.why:'');
        }
      }
      if(item.status==='READY') {
        item.signature=JSON.stringify(v.slice(0,13));
        item.source=records.map(r=>r.sourceRow);
      }
    }
    result.push(item);
  }
  if(data.schema===2) {
    for(const [k,rs] of groups) if(!seen.has(k)&&!blocked.has(k)){
      result.push({booking:rs[0].booking,type:rs[0].type,row:0,status:'SKIP',why:'Нет совпадения по букингу, POL и типу в последних 500 строках'});
    }
    result.push(...reviews);
  }
  return result;
}
// Re-check the row just before the write; H and L are independent targets.
async function writeOne(ctx, ws, item, data) {
  const rg=ws.getRange('A'+item.row+':M'+item.row);
  rg.load('values,formulas');await ctx.sync();
  const v=rg.values[0], f=rg.formulas[0];
  if(JSON.stringify(v)!==item.signature || port(v[10])!==item.pol || Number(v[3])!==item.qty) return {pod:false,voyage:false};
  const pod=item.podReady && norm(v[6])==='PENDING' && !norm(v[11]) && !norm(f[11]);
  const voyage=item.voyageReady && !norm(v[7]) && !norm(f[7]);
  if (!pod && !voyage) return {pod:false,voyage:false};
  if (pod) ws.getRange('L'+item.row).values=[[item.city]];
  if (voyage) {
    const h=ws.getRange('H'+item.row);
    h.values=[[item.voyage]];
    h.format.font.bold=false;
  }
  await ctx.sync();
  const checks=[];
  if (pod) {const r=ws.getRange('L'+item.row);r.load('values');checks.push(['L',r,item.city]);}
  if (voyage) {const r=ws.getRange('H'+item.row);r.load('values');checks.push(['H',r,item.voyage]);}
  await ctx.sync();
  for (const [col,r,wanted] of checks) if (String(r.values[0][0])!==wanted) throw Error('Не подтверждена запись '+col+item.row);
  return {pod,voyage};
}
function validateBook(data) {
  if (!data || !['main','test'].includes(data.workbookMode)) {
    throw Error('Broker POD: режим книги не указан. Запись запрещена.');
  }
  const url = String(Office.context.document.url || '').trim();
  if (!url) throw Error('Broker POD: Excel не сообщил адрес книги. Запись запрещена.');
  const canonical = raw => {
    const u = new URL(raw);
    return u.origin.toLowerCase() + decodeURIComponent(u.pathname)
      .normalize('NFC').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ')
      .replace(/\/$/, '').toUpperCase();
  };
  if (data.workbookMode === 'main') {
    const expected = String(data.expectedWorkbookUrl || '').trim();
    if (!expected.startsWith('https://') || !url.startsWith('https://'))
      throw Error('Broker POD: отсутствует защищённая привязка основной книги.');
    const docId = raw => {
      const u=new URL(raw);
      for(const [k,v] of u.searchParams) if(k.toLowerCase()==='sourcedoc') return v.toUpperCase();
      return '';
    };
    if (canonical(url) !== canonical(expected) || docId(url)!==docId(expected))
      throw Error('Broker POD: открыта другая книга. Ожидалась: ' + expected + '; открыта: ' + url);
    if (/ПРОБА/i.test(decodeURIComponent(new URL(url).pathname)))
      throw Error('Broker POD: тестовая книга не разрешена в основном режиме.');
  } else {
    const filename = decodeURIComponent(new URL(url).pathname).split('/').filter(Boolean).pop() || '';
    if (!/ПРОБА/i.test(filename) || !/\.xlsx?$/i.test(filename))
      throw Error('Broker POD: тестовая запись разрешена только в ПРОБА.xlsx. Открыто: ' + url);
  }
}

async function snapshot(data) {
  validateBook(data);
  return Excel.run(async ctx=>{
    const ws=ctx.workbook.worksheets.getItemOrNullObject(data.sheet);
    ws.load('isNullObject'); await ctx.sync();
    if(ws.isNullObject) throw Error('Не найден лист '+data.sheet);
    const header=ws.getRange('A1:M1'); header.load('values');
    const used=ws.getUsedRange(true);used.load('rowIndex,rowCount');
    await ctx.sync();
    const h=header.values[0].map(norm);
    if (!h[2].includes('БУКИНГ') || !h[3].includes('КОЛИЧЕСТВО') || !h[4].includes('ТИП') || !h[6].includes('РЕЛИЗ') || !h[7].includes('РЕЙС') || h[10]!=='POL' || h[11]!=='POD') throw Error('Заголовки Excel A:M не соответствуют схеме.');
    const last=used.rowIndex+used.rowCount, first=Math.max(2,last-499);
    if(last<first) return {first,values:[],formulas:[]};
    const range=ws.getRange('A'+first+':M'+last);range.load('values,formulas');await ctx.sync();
    return {first,values:range.values,formulas:range.formulas};
  });
}
function resultText(rows) {
  return rows.map(x=>x.booking+' / '+x.type+' / '+x.row+': '
    +(x.podReady ? 'POD='+x.city+' ' : '')+(x.voyageReady ? 'H='+x.voyage : '')
    +((!x.podReady&&!x.voyageReady) ? x.why : '')).join('\n');
}
async function check() {
  if(running) return;
  running=true; $('broker-write').disabled=true;
  try {
    current=parse(); const snap=await snapshot(current);
    preview=calc(current,snap.values,snap.first,snap.formulas);
    const ready=preview.filter(x=>x.status==='READY');
    const podCount=ready.filter(x=>x.podReady).length, voyageCount=ready.filter(x=>x.voyageReady).length;
    display('Готово к записи POD (L): '+podCount+'; рейсов (H): '+voyageCount+'; пропущено: '+(preview.length-ready.length)+'\n'+resultText(preview));
    $('broker-write').disabled=!ready.length;
  } catch(e) {preview=null;display(e.message,true);} finally {running=false;}
}
async function write() {
  if(running || !preview || !current) return;
  running=true;$('broker-write').disabled=true;
  try {
    const snap=await snapshot(current);
    const latest=calc(current,snap.values,snap.first,snap.formulas);
    if(JSON.stringify(latest)!==JSON.stringify(preview)) throw Error('Таблица изменилась. Выполните проверку повторно.');
    const approved=latest.filter(x=>x.status==='READY');
    const output=await Excel.run(async ctx=>{
      validateBook(current);
      const ws=ctx.workbook.worksheets.getItem(current.sheet);
      ws.protection.load('protected,isPasswordProtected,isPaused');await ctx.sync();
      let paused=false, err=null, pods=0, voyages=0;
      try {
        if(ws.protection.protected&&!ws.protection.isPaused) {
          if(ws.protection.isPasswordProtected) throw Error('Лист защищён паролем. Запись запрещена.');
          if(typeof ws.protection.pauseProtection !== 'function') throw Error('Excel не поддерживает приостановку защиты.');
          ws.protection.pauseProtection(); await ctx.sync(); paused=true;
        }
        for(const item of approved) {
          const wrote=await writeOne(ctx,ws,item,current);
          if(wrote.pod) pods++;
          if(wrote.voyage) voyages++;
        }
      } catch(e) {err=e;} finally {
        if(paused) try {ws.protection.resumeProtection();await ctx.sync();} catch(e){err=Error('Не удалось восстановить защиту листа. Проверьте Excel: '+e.message);}
      }
      if(err) throw err;
      return {pods,voyages};
    });
    display('Записано и проверено: POD (L) '+output.pods+'; рейсов (H) '+output.voyages+'. Остальные ячейки не изменены.');preview=null;
  } catch(e) {display('Ошибка: '+e.message+'; проверьте уже записанные ячейки.',true);} finally {running=false;}
}
async function automatic(data) {
  if (running) throw Error('Broker POD занят');
  running = true;
  try {
    if (data.app !== 'NECO_BROKER_POD' || ![1,2].includes(data.schema) || !Array.isArray(data.rows) || !data.rows.length || data.rows.length>20000) throw Error('Неверный Broker payload');
    if(data.rows.some(r=>!norm(r.booking)||!port(r.pol)||!containerType(r.type)||!Number.isSafeInteger(+r.qty)||+r.qty<1||!['COC','SOC'].includes(norm(r.soc)))) throw Error('Некорректная запись Брокера');
    if(data.schema===2 && (data.rows.some(r=>!Number.isSafeInteger(r.sourceRow)||r.sourceRow<1)||new Set(data.rows.map(r=>r.sourceRow)).size!==data.rows.length)) throw Error('Проверьте номера строк Брокера');
    const snap=await snapshot(data);
    const rows=calc(data,snap.values,snap.first,snap.formulas);
    const approved=rows.filter(x=>x.status==='READY');
    const written=[];let podCount=0, voyageCount=0;
    if(approved.length) await Excel.run(async ctx=>{
      validateBook(data);
      const ws=ctx.workbook.worksheets.getItem(data.sheet);
      ws.protection.load('protected,isPasswordProtected,isPaused'); await ctx.sync();
      let pausedHere=false,opErr=null;
      try {
        if(ws.protection.protected && !ws.protection.isPaused) {
          if(ws.protection.isPasswordProtected) throw Error('Лист защищён паролем. Запись запрещена.');
          if(typeof ws.protection.pauseProtection !== 'function') throw Error('Excel не поддерживает приостановку защиты.');
          ws.protection.pauseProtection(); await ctx.sync(); pausedHere=true;
        }
        for(const item of approved) {
          const done=await writeOne(ctx,ws,item,data);
          if(done.pod || done.voyage) written.push({...item,podWritten:done.pod,voyageWritten:done.voyage});
          if(done.pod) podCount++;
          if(done.voyage) voyageCount++;
        }
      } catch(e) {opErr=e;} finally {
        if(pausedHere) {
          try {ws.protection.resumeProtection(); await ctx.sync();}
          catch(e) {opErr=Error((opErr ? opErr.message+'; ' : '')+'Не удалось восстановить защиту: '+e.message);}
        }
      }
      if(opErr) throw opErr;
    });
    if(data.schema===2) {
      const confirmed=new Map(written.map(x=>[x.row,x]));
      const report=rows.map(r=>{
        if(r.status==='choice') return r;
        const w=confirmed.get(r.row);
        return {booking:r.booking,type:r.type,row:r.row,status:w?'written':r.status==='READY'?'changed':r.status.toLowerCase(),
          podWritten:!!w?.podWritten,voyageWritten:!!w?.voyageWritten,podFilled:!!r.podFilled,
          why:!w && r.status==='READY'?'Строка изменилась. Перепроверьте её.':r.why||''};
      });
      const limit=210000;
      let total=0;
      const compact=[];
      for(const row of report.sort((a,b)=>Number(['choice','conflict'].includes(b.status))-Number(['choice','conflict'].includes(a.status)))){
        const bytes=new TextEncoder().encode(JSON.stringify(row)).length+1;
        if(total+bytes>limit) continue;
        total+=bytes;compact.push(row);
      }
      compact.unshift({status:'summary',pods:podCount,voyages:voyageCount,
        filled:report.filter(x=>x.podFilled).length,skips:report.filter(x=>['skip','changed','soc','review'].includes(x.status)).length,
        missing:report.filter(x=>x.why.includes('Нет города Drop Off')).length,
        conflicts:report.filter(x=>x.status==='conflict').length,choices:report.filter(x=>x.status==='choice').length,omitted:report.length-compact.length});
      return {written:written.length,rows:compact};
    }
    if (!written.length) {
      const reasons=rows.length ? rows.slice(0,20).map(r=>r.booking+' '+r.status+' '+(r.why||'')).join('; ') : 'Совпадений по booking + POL + type среди последних 500 строк не найдено';
      throw Error('Broker POD/Voyage: записано 0. Кандидатов: '+rows.length+', готовых: '+approved.length+'. '+reasons+'; Excel: '+data.sheet+'. Проверьте POL, тип, количество, H и L.');
    }
    return {written:written.length,podWritten:podCount,voyageWritten:voyageCount,
      rows:rows.map(r=>({booking:r.booking,type:r.type,row:r.row,status:written.some(w=>w.row===r.row)?'written':r.status.toLowerCase(),why:r.why||''})),
      diagnostic:'POD (L): '+podCount+'; рейсов (H): '+voyageCount+'; кандидатов: '+rows.length+'; готовых: '+approved.length};
  } finally {running=false;}
}
window.NECO_BROKER_AUTO = automatic;
Office.onReady(info=>{
  if(info.host!==Office.HostType.Excel) return;
  $('broker-check').onclick=check;
  $('broker-write').onclick=write;
  $('broker-paste').addEventListener('input',()=>{$('broker-write').disabled=true;preview=null;});
});
})();
