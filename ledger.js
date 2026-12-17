/* Money is integer kopecks, quantities are optional. No text from the file is evaluated. */
'use strict';
const Ledger = (() => {
  const maxBytes = 5 * 1024 * 1024;
  const maxRows = 25000;
  const header = 'Дата;Документ;Заказ;Операция;Номенклатура;Количество;Выручка без НДС;Себестоимость';
  // The three reference scenarios match skills/one-c-financial-analyst/sample.csv.
  const sales = {
    october: [
      '03.10.2026;РТ-091;З-301;Продажа;Насос;4;40000;24000',
      '04.10.2026;РТ-092;З-302;Продажа;Редуктор;6;60000;48000'
    ],
    november: [
      '03.11.2026;РТ-101;З-401;Продажа;Насос;4;40000;24000',
      '04.11.2026;РТ-102;З-402;Продажа;Редуктор;6;60000;48000'
    ],
    december: [
      '03.12.2026;РТ-111;З-501;Продажа;Насос;4;40000;24000',
      '04.12.2026;РТ-112;З-502;Продажа;Редуктор;6;60000;48000'
    ]
  };
  function example(pumps = 2, gears = 0) {
    const december=pumps===0 && gears===2;
    const base=december?sales.december:(!pumps && !gears?sales.october:sales.november);
    const rows = [header, ...base];
    if (pumps) rows.push(['12.11.2026','ВЗ-017','З-401','Возврат','Насос',pumps,10000*pumps,6000*pumps].join(';'));
    if (gears) rows.push([december?'12.12.2026':'12.11.2026','ВЗ-018',december?'З-502':'З-402','Возврат','Редуктор',gears,10000*gears,8000*gears].join(';'));
    return rows.join('\r\n') + '\r\n';
  }
  function exampleFile(pumps,gears) {
    return new Blob(['\uFEFF',example(pumps,gears)],{type:'text/csv;charset=utf-8'});
  }
  function decode(buffer) {
    if (buffer.byteLength > maxBytes) throw Error('Размер файла превышает 5 МБ.');
    try { return new TextDecoder('utf-8', {fatal:true}).decode(buffer); }
    catch { return new TextDecoder('windows-1251').decode(buffer); }
  }
  function fail(line, message) { throw Error('Строка ' + line + '. ' + message); }
  function splitRow(s, sep, line) {
    const fields = [];
    let field = '', quote = false, ended = false;
    for (let i=0; i<s.length; i++) {
      const c=s[i];
      if (quote) {
        if (c!=='"') field+=c;
        else if (s[i+1]==='"') { field+='"'; i++; }
        else { quote=false; ended=true; }
      } else if (c===sep) {
        fields.push(field.trim()); field=''; ended=false;
      } else if (c==='"' && !ended && field.trim()==='') {
        field=''; quote=true;
      } else if (c==='"' || (ended && c.trim())) fail(line,'Проверьте кавычки в CSV.');
      else field+=c;
    }
    if (quote) fail(line,'Незакрытые кавычки или перенос строки внутри поля.');
    fields.push(field.trim());
    return fields;
  }
  function dateKey(s,line) {
    const a=/^(\d\d?)\.(\d\d?)\.(\d{4})$/.exec(s);
    const b=/^(\d{4})-(\d\d)-(\d\d)$/.exec(s);
    if (!a&&!b) fail(line,'Нужна дата ДД.ММ.ГГГГ или ГГГГ-ММ-ДД.');
    const [y,m,d]=(a?[a[3],a[2],a[1]]:b.slice(1)).map(Number);
    const dt=new Date(Date.UTC(y,m-1,d));
    if (y<1900||dt.getUTCFullYear()!==y||dt.getUTCMonth()!==m-1||dt.getUTCDate()!==d) fail(line,'Проверьте дату.');
    return dt.toISOString().slice(0,10);
  }
  function money(s,line,title) {
    s=s.replace(/[\u00A0\u202F]/g,' ');
    if (!/^(?:\d+|\d{1,3}(?: \d{3})+)(?:[.,]\d{1,2})?$/.test(s)) {
      fail(line,'«'+title+'» — нужна сумма от нуля, до двух знаков после запятой. Для возврата укажите сумму без минуса.');
    }
    const [r,k='']=s.replace(/ /g,'').split(/[.,]/);
    const n=Number(r)*100+Number(k.padEnd(2,'0'));
    if (!Number.isSafeInteger(n)) fail(line,'Слишком большая сумма.');
    return n;
  }
  const clean = s=>s.toLowerCase().replace(/ё/g,'е').replace(/\s+/g,' ').trim();
  const rubles=new Set(['rub','руб.','руб','₽','рубль','рубля','рублей','российский рубль','643']);
  function parse(text) {
    if (text.length>maxBytes || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(text)) throw Error('Ожидается текстовый CSV или TSV до 5 МБ.');
    const lines=text.replace(/^\uFEFF/,'').split(/\r\n?|\n/);
    const first=lines.findIndex(s=>s.trim());
    if(first<0) throw Error('Файл пуст.');
    const sep=lines[first].includes('\t')?'\t':lines[first].includes(';')?';':',';
    const names=splitRow(lines[first],sep,first+1).map(clean);
    const find=(options,optional=false)=>{
      const ids=names.flatMap((n,i)=>options.includes(n)?[i]:[]);
      if (ids.length>1) fail(first+1,'Неоднозначный столбец «'+options[0]+'».');
      if (!optional&&!ids.length) fail(first+1,'Добавьте столбец «'+options[0]+'».');
      return ids[0]??-1;
    };
    const date=find(['дата','период']), doc=find(['документ','регистратор']), type=find(['операция','вид операции']);
    const product=find(['номенклатура','товар']), order=find(['заказ','заказ клиента'],true);
    const revenue=find(['выручка без ндс','сумма без ндс','выручка (без ндс)']);
    const cost=find(['себестоимость','себестоимость продаж','себестоимость без ндс']);
    const qty=find(['количество','кол-во'],true);
    const currency=find(['валюта','валюта документа','валюта операции','код валюты','currency','currency code'],true);
    const rows=[], seen=new Map(), invalidCurrencies=[];
    let limit=0;
    for(let i=first+1; i<lines.length; i++) {
      if(!lines[i].trim()) continue;
      const line=i+1, f=splitRow(lines[i],sep,line);
      if(f.length!==names.length) fail(line,'Число ячеек отличается от заголовка.');
      if(rows.length>=maxRows) fail(line,'В файле больше 25 000 операций.');
      if(currency!==-1 && !rubles.has(clean(f[currency]))) {
        const value=f[currency];
        invalidCurrencies.push('Строка '+line+'. '+(value?'Не удалось подтвердить рубли по значению «'+value.slice(0,30)+'».':'Валюта не указана.'));
      }
      const item=f[product], document=f[doc], ref=f[order]||'', op=clean(f[type]);
      if(!document || !item || [document,item,ref].some(s=>s.length>200 || /^итого|^всего$/i.test(s))) {
        fail(line,'Проверьте документ, заказ и товар. Уберите строки итогов.');
      }
      const sign=['продажа','реализация','реализация товаров и услуг'].includes(op)?1:
        ['возврат','возврат от покупателя','возврат товаров от клиента','возврат от клиента'].includes(op)?-1:0;
      if(!sign) fail(line,'Укажите «Продажа» или «Возврат». Уберите итоги и прочие операции.');
      const net=money(f[revenue],line,'Выручка без НДС'), c=money(f[cost],line,'Себестоимость');
      limit+=net+c;
      if(!Number.isSafeInteger(limit)||limit>2**52) fail(line,'Суммы выходят за пределы точного расчёта.');
      const day=dateKey(f[date],line);
      const quantity=(f[qty]||'').replace(/[\u00a0\u202f]/g,' ');
      if(quantity&&!/^(?:\d+|\d{1,3}(?: \d{3})+)(?:[.,]\d{1,6})?$/.test(quantity)) fail(line,'Проверьте количество. Используйте положительное число без единиц измерения.');
      const q=quantity?Number(quantity.replace(/ /g,'').replace(',','.')):null;
      if(q!==null&&(!(q>0)||!Number.isFinite(q))) fail(line,'Количество должно быть больше нуля.');
      const key=JSON.stringify([day,document,ref,item,sign,net,c,q]);
      if(seen.has(key)) fail(line,'Возможный повтор строки '+seen.get(key)+'. Проверьте выгрузку и объедините одинаковые строки одного документа.');
      seen.set(key,line);
      rows.push({line,day,document,ref,item,sign,q,net:net*sign,cost:c*sign});
    }
    if (invalidCurrencies.length) {
      const more=invalidCurrencies.length>5?' Ещё строк с ошибками — '+(invalidCurrencies.length-5)+'.':'';
      throw Error(invalidCurrencies.slice(0,5).join(' ')+more+' В столбце «Валюта» допустимы только российские рубли (RUB, руб. или ₽). Смешивать валюты нельзя.');
    }
    if (!rows.length) throw Error('В файле нет операций под заголовком.');
    return rows;
  }
  function totals(rows) {
    let net=0,cost=0;
    for(const r of rows) {net+=r.net;cost+=r.cost;}
    const profit=net-cost;
    return {net,cost,profit,rate:net>0?100*profit/net:null};
  }
  function report(rows,field='item') {
    const groups=new Map();
    rows.forEach(r=>{
      const key=r[field]||'Без заказа';
      if(!groups.has(key)) groups.set(key,[]);
      groups.get(key).push(r);
    });
    const sales=rows.filter(r=>r.sign===1),returns=rows.filter(r=>r.sign===-1);
    const before=totals(sales), now=totals(rows);
    const list=Array.from(groups,([key,ops])=>({key,ops,...totals(ops)}));
    list.sort((a,b)=>b.profit-a.profit||a.key.localeCompare(b.key,'ru'));
    return {list,now,before,returns,reverse:totals(returns),sales,rows};
  }
  return {example,exampleFile,decode,parse,totals,report,maxBytes,clean};
})();
if (typeof module!=='undefined') module.exports=Ledger;
