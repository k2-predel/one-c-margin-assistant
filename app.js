'use strict';
(() => {
  const $ = id=>document.getElementById(id);
  const set = (id,text)=>{$(id).textContent=text;};
  const rub = n=>(n/100).toLocaleString('ru-RU',{maximumFractionDigits:2})+' ₽';
  const num = n=>n.toLocaleString('ru-RU',{maximumFractionDigits:2});
  const pct = n=>n===null?'—':num(n)+'%';
  const signed = n=>(n>0?'+':'')+num(n);
  const pretty = iso=>iso.split('-').reverse().join('.');
  function message(id,text=''){set(id,text);$(id).hidden=!text;}
  let rows=[], question={intent:'effect'}, page=0, docPage=0, data, docs=[], ticket=0;
  let groupLabel='', blocked=false, selectedPair='2,0';
  const labels={effect:'Влияние возвратов',summary:'Итоги продаж',audit:'Проверка расчёта',best:'Лидер выборки',loss:'Проверка на убытки',returns:'Возвраты клиентов'};
  function explain(d){
    const {now:a,before:b,list,returns,reverse}=d;
    const diff=a.profit-b.profit;
    const facts = 'Выручка без НДС за вычетом себестоимости даёт '+rub(a.profit)+' валовой прибыли.';
    const overview = question.metric==='rate' ? (a.rate===null?'Маржа не определена':'Валовая маржа · '+pct(a.rate)) :
      question.metric==='net'?'Выручка · '+rub(a.net):question.metric==='cost'?'Себестоимость · '+rub(a.cost):'Валовая прибыль · '+rub(a.profit);
    const shift = (diff===0?'Валовая прибыль не изменилась':('Валовая прибыль '+(diff>0?'выросла':'снизилась')+' на '+rub(Math.abs(diff))))+'.';
    switch(question.intent){
      case 'effect':
        if(!returns.length) return ['Возвратов нет',facts];
        if(question.without) return ['Без возвратов · '+pct(b.rate),'По строкам продаж валовая прибыль составила '+rub(b.profit)+' при выручке '+rub(b.net)+'. После возвратов она составила '+rub(a.profit)+'. Сводка ниже учитывает возвраты.'];
        if(a.rate===null || b.rate===null) return ['Сравнить проценты нельзя',shift+' При неположительной выручке долю прибыли не рассчитываем.'];
        return [pct(a.rate)===pct(b.rate)?'Маржа осталась на уровне '+pct(a.rate):'Маржа '+(a.rate>b.rate?'выросла':'снизилась')+' с '+pct(b.rate)+' до '+pct(a.rate),
          'Покупателям вернули '+rub(-reverse.net)+'. Себестоимость продаж уменьшилась на '+rub(-reverse.cost)+'. '+shift+
          (diff<0&&a.rate>b.rate?' Вернули менее маржинальный товар. Доля прибыли в оставшейся выручке стала выше.':'')];
      case 'best': {
        const metric=question.metric;
        const by=[...list].filter(x=>x[metric]!==null).sort((a,b)=>b[metric]-a[metric]);
        if(!by.length) return ['Лидера определить нельзя','У всех позиций выручка неположительная.'];
        const top=by[0], tied=by.filter(s=>s[metric]===top[metric]).length;
        return [top.key+' · '+(metric==='rate'?pct(top.rate):rub(top[metric])),
          (tied>1?'Одинаковый результат у '+tied+' позиций. Показана первая. ':'')+
          (by.length===1?'В выборке одна позиция с доступным показателем. ':'')+
          'Сравниваем '+({profit:'валовую прибыль в рублях',rate:'маржу в процентах',net:'выручку без НДС'})[metric]+'. У лидера выручка '+rub(top.net)+', себестоимость '+rub(top.cost)+'. '+(top.profit<0?'У этой позиции убыток.':'')];
      }
      case 'loss': {
        const loss=list.filter(r=>r.profit<0);
        if (!loss.length) return ['Убыточных позиций нет','В каждой строке сводки валовая прибыль не ниже нуля. По отдельным документам возможны возвраты.'];
        return ['В минусе '+loss.length+' из '+list.length,'Суммарный убыток этих позиций — '+rub(-loss.reduce((s,r)=>s+r.profit,0))+'. Наибольший убыток у позиции «'+loss.at(-1).key+'». Проверьте даты исходных продаж.'];
      }
      case 'returns': {
        if(!returns.length) return ['Возвратов нет','В выбранных строках только продажи.'];
        return ['Вернули на '+rub(-reverse.net),'Строк возврата — '+returns.length+'. '+shift+' Ниже показаны документы возврата.'];
      }
      case 'audit':
        return ['От документа до маржи',facts+' Внизу раскрыты строки файла. Продажи прибавляем, возвраты вычитаем.'];
      default:
        return [overview,'Из выручки '+rub(a.net)+' вычитаем себестоимость '+rub(a.cost)+'.'+(a.rate===null?'':' На каждые 100 ₽ выручки приходится '+rub(Math.round(a.rate*100))+' валовой прибыли.')];
    }
  }
  function ring(id,rate){
    const value=Math.max(0,Math.min(100,rate??0));
    $(id).setAttribute('stroke-dasharray',value+' '+(100-value));
    $(id).setAttribute('opacity',value?'1':'0');
  }
  function addRow(parent,values){
    const tr=document.createElement('tr');
    values.forEach(v=>{
      const td=document.createElement('td');
      if(v instanceof Node) td.append(v); else td.textContent=v;
      tr.append(td);
    });
    $(parent).append(tr);
  }
  const cells=a=>[rub(a.net),rub(a.cost),rub(a.profit),pct(a.rate)];
  function paged(id,arr,index,fn,size=12) {
    $(id).replaceChildren();
    if(printing) return arr;
    if(arr.length>size) {
      const first=document.createElement('button'),next=document.createElement('button');
      first.textContent='Назад';next.textContent='Дальше';
      first.disabled=index===0;next.disabled=(index+1)*size>=arr.length;
      first.onclick=()=>fn(index-1);next.onclick=()=>fn(index+1);
      $(id).append(first,(index+1)+' / '+Math.ceil(arr.length/size),next);
    }
    return arr.slice(index*size,(index+1)*size);
  }
  function proof(ops,label,open=false) {
    docs=ops;docPage=0;
    set('docLabel',label+' · '+docs.length);
    $('proof').open=open;
    showDocs();
  }
  function showDocs() {
    $('documents').replaceChildren();
    const arr=paged('docPages',docs,docPage,n=>{docPage=n;showDocs();},20);
    for(const r of arr) addRow('documents',[r.line,pretty(r.day),r.document,r.ref||'—',r.sign<0?'Возврат':'Продажа',r.item,rub(r.net),rub(r.cost),rub(r.net-r.cost)]);
  }
  function listRows() {
    $('lines').replaceChildren();$('total').replaceChildren();
    const arr=paged('pages',data.list,page,n=>{page=n;listRows();});
    for(const g of arr){
      const btn=document.createElement('button');
      btn.textContent=g.key;
      btn.title='Раскрыть строки выгрузки';
      btn.onclick=()=>{proof(g.ops,g.key,true);$('proof').scrollIntoView({block:'nearest'});};
      addRow('lines',[btn,...cells(g)]);
    }
    const all=document.createElement('button');all.textContent='Все строки';
    all.onclick=()=>proof(data.rows,groupLabel,true);
    addRow('total',[all,...cells(data.now)]);
  }
  function show(){
    if(blocked) return;
    page=0;
    const field=$('group').value;
    const [item,ref,from,to]=['item','ref','from','to'].map(id=>$(id).value);
    const chosen=rows.filter(r=>(!item||item===r.item)&&(!ref||ref===r.ref)&&(!from||r.day>=from)&&(!to||r.day<=to));
    const filters=[item,ref,from&&'с '+pretty(from),to&&'по '+pretty(to)].filter(Boolean);
    groupLabel=field==='ref'?'По заказам':'По товарам';
    set('active',[groupLabel,...filters].join(' · '));
    $('results').hidden=!chosen.length;
    $('comparison').hidden=$('demo').hidden || chosen.length!==rows.length || !['0,0','0,2'].includes(selectedPair);
    message('warn',chosen.length?'':'В выбранном диапазоне нет строк. Сбросьте фильтры или измените даты.');
    if(!chosen.length) return;
    data=Ledger.report(chosen,field);
    const {now:a,before:b,returns}=data;
    const [title,detail]=explain(data);
    set('topic',labels[question.intent]+'　/　'+(filters.length?filters.join(' · '):groupLabel));
    set('headline',title);set('detail',detail);
    set('calc',a.rate===null?'Маржа не определена при выручке не выше нуля.':rub(a.profit)+' ÷ '+rub(a.net)+' × 100 = '+pct(a.rate));
    set('rate',pct(a.rate));$('rate').classList.toggle('long',pct(a.rate).length>6);
    set('base','Без возвратов · '+pct(b.rate));
    set('delta',a.rate===null||b.rate===null?'нет сравнения':signed(a.rate-b.rate)+' п. п.');
    ring('outer',a.rate);ring('inner',b.rate);
    set('revenue',rub(a.net));set('cost',rub(a.cost));set('profit',rub(a.profit));
    set('breakTitle',groupLabel);set('groupHead',field==='ref'?'Заказ':'Товар');
    set('scope','Строк в расчёте — '+chosen.length+' из '+rows.length+'. Нажмите на '+(field==='ref'?'заказ':'товар')+', чтобы увидеть исходные документы.');
    const flags=[];
    if(data.list.some(r=>r.net<0||r.cost<0))flags.push('Возвраты превышают продажи по сумме или себестоимости. Проверьте границы периода.');
    if(chosen.some(r=>r.cost===0))flags.push('Есть нулевая себестоимость. Проверьте, завершён ли расчёт себестоимости в 1С.');
    if(field==='ref'&&chosen.some(r=>!r.ref))flags.push('Строки без номера заказа собраны в отдельную группу.');
    message('notice',flags.join(' '));
    listRows();
    if(question.intent==='returns'&&returns.length)proof(returns,'Возвраты',true);
    else proof(chosen,'Вся выборка',question.intent==='audit');
  }
  function chooseItem(text) {
    const words=Ledger.clean(text).split(/[^a-zа-я0-9]+/);
    const opts=[...$('item').options].filter(o=>o.value);
    const found=opts.filter(o=>{
      const name=Ledger.clean(o.value);
      if(name.length<4||name.includes(' ')) return false;
      const stem=name.replace(/(ка|ки|ы|а|и|я)$/,'');
      return words.some(w=>w.startsWith(stem)&&/^(а|у|ом|ами|ы|и|ам|ов|ах|е|ка|ку|ки|ок|кам|ками|ках)?$/.test(w.slice(stem.length)));
    });
    if(found.length===1){
      $('item').value=found[0].value;
      const prefix=Ledger.clean(found[0].value).replace(/(ка|ки|ы|а|и|я)$/,'');
      return words.filter(w=>!w.startsWith(prefix)).join(' ').trim().replace(/ (по|у|на|для)$/,'');
    }
    if(found.length>1) return '';
    return text;
  }
  function ask(text) {
    const query=chooseItem(text);
    const result=Analyst.classify(query);
    const error=result.error || (result.field==='ref'&&$('ref').disabled?'В выгрузке нет номеров заказов. Для группировки добавьте столбец «Заказ».':'');
    blocked=!!error;
    if(error){$('results').hidden=true;message('warn',error);return;}
    question=result;
    if(result.field) $('group').value=result.field;
    show();
  }
  function fill(id,title){
    const values=[...new Set(rows.map(r=>r[id]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'ru'));
    const frag=document.createDocumentFragment();
    frag.append(new Option(title,''));
    for(const val of values)frag.append(new Option(val,val));
    $(id).replaceChildren(frag);
    $(id).disabled=!values.length;
  }
  function clear(){
    for(const id of ['from','to','item','ref'])$(id).value='';
    $('group').value='item';
    $('q').value='Как возврат изменил маржу?';
    ask($('q').value);
  }
  function load(next,fileName=''){
    rows=next;
    message('alert');message('warn');
    set('fileName',fileName||'Учебные данные');
    const days=rows.map(r=>r.day).sort();
    set('range',pretty(days[0])+' — '+pretty(days.at(-1)));
    $('demo').hidden=!!fileName;$('reset').hidden=!fileName;
    fill('item','Все товары');fill('ref','Все заказы');
    $('group').options[1].disabled=$('ref').disabled;
    $('settings').open=!!fileName;
    clear();
  }
  function demo(pair){
    ticket++;
    selectedPair=pair;
    for(const b of $('options').children)b.setAttribute('aria-pressed',String(b.dataset.pair===pair));
    load(Ledger.parse(Ledger.example(...pair.split(',').map(Number))));
  }
  async function importFile(file) {
    if(!file)return;
    const key=++ticket;
    try{
      if(!/\.(csv|tsv|txt)$/i.test(file.name))throw Error('Сохраните выгрузку как CSV или TSV.');
      if(file.size>Ledger.maxBytes)throw Error('Лимит файла — 5 МБ.');
      const buffer=await file.arrayBuffer();
      if(key!==ticket)return;
      const data=Ledger.parse(Ledger.decode(buffer));
      load(data,file.name);
    }catch(error){
      if(key!==ticket)return;
      message('alert','Файл не загружен. '+error.message+' Ниже остаются прежние данные.');
      $('help').open=true;
    }
  }
  $('open').onclick=()=>$('file').click();
  $('file').onchange=()=>{importFile($('file').files[0]);$('file').value='';};
  document.addEventListener('dragover',e=>{e.preventDefault();document.body.classList.add('drag');});
  document.addEventListener('dragleave',()=>document.body.classList.remove('drag'));
  document.addEventListener('drop',e=>{
    e.preventDefault();document.body.classList.remove('drag');
    if(e.dataTransfer.files.length!==1){message('alert','Перенесите один CSV за раз. Ниже прежние данные.');return;}
    importFile(e.dataTransfer.files[0]);
  });
  $('ask').onsubmit=e=>{e.preventDefault();ask($('q').value);};
  for(const button of $('chips').children)button.onclick=()=>{ $('q').value=button.textContent;ask($('q').value); };
  for(const button of $('options').children)button.onclick=()=>demo(button.dataset.pair);
  for(const id of ['item','ref','from','to','group'])$(id).onchange=()=>{if(blocked)ask($('q').value);else show();};
  $('clear').onclick=clear;
  $('reset').onclick=()=>demo(selectedPair);
  function download(file,name){
    const a=document.createElement('a');
    a.href=URL.createObjectURL(file);
    a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5000);
  }
  $('template').onclick=()=>download(Ledger.exampleFile(),'sample.csv');
  $('downloadExample').onclick=()=>{
    if($('demo').hidden)return;
    const [pumps,gears]=selectedPair.split(',').map(Number);
    download(Ledger.exampleFile(pumps,gears),'margin-'+rows[0].day.slice(0,7)+'-pumps-'+pumps+'-reducers-'+gears+'.csv');
  };
  let printing=false;
  window.addEventListener('beforeprint',()=>{if(data){printing=true;listRows();showDocs();}});
  window.addEventListener('afterprint',()=>{if(data){printing=false;listRows();showDocs();}});
  $('print').onclick=()=>window.print();
  demo(new URLSearchParams(location.search).get('return')==='reducers'?'0,2':'2,0');
})();
