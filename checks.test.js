'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const {parse,report,example,exampleFile,decode}=require('./ledger.js');
const {classify}=require('./assistant.js');
const build=require('./bundle.js');
const fixture=example();
const read=file=>fs.readFileSync(path.join(__dirname,file));
const data=(p,r)=>report(parse(example(p,r)));
for(const [p,r,net,cost,profit,rate] of [
  [0,0,100000,72000,28000,28],
  [2,0,80000,60000,20000,25],
  [0,2,80000,56000,24000,30],
  [1,1,80000,58000,22000,27.5],
  [4,6,0,0,0,null]
]) test('Return '+p+' pumps and '+r+' reducers, then export and recalculate',async()=>{
  const d=data(p,r);
  assert.deepEqual(d.now,{net:net*100,cost:cost*100,profit:profit*100,rate});
  assert.equal(d.before.rate,28);
  assert.equal(d.list.reduce((s,x)=>s+x.profit,0),d.now.profit);
  const file=exampleFile(p,r);
  assert.equal(file.type,'text/csv;charset=utf-8');
  const bytes=Buffer.from(await file.arrayBuffer());
  assert.equal(bytes.toString(),'\uFEFF'+example(p,r));
  assert.deepEqual(report(parse(decode(bytes))),d);
});
test('October, November and December match the source skill CSV line for line',()=>{
  const [header,...records]=decode(read('skills/one-c-financial-analyst/sample.csv')).trim().split(/\r?\n/);
  for(const [month,p,r] of [['10',0,0],['11',2,0],['12',0,2]]) {
    const lines=records.filter(row=>row.slice(3,5)===month);
    assert.deepEqual(example(p,r).trim().split('\r\n'),[header,...lines]);
  }
});
test('December order, October baseline and effect of ВЗ-018 reconcile',()=>{
  const d=data(0,2), october=data(0,0);
  assert.deepEqual(d.before,october.now);
  assert.deepEqual(d.rows.map(r=>[r.document,r.ref,r.day,r.q]),[
    ['РТ-111','З-501','2026-12-03',4],
    ['РТ-112','З-502','2026-12-04',6],
    ['ВЗ-018','З-502','2026-12-12',2]
  ]);
  assert.deepEqual(d.reverse,{net:-2000000,cost:-1600000,profit:-400000,rate:null});
  assert.equal(d.now.profit-october.now.profit,-400000);
  assert.equal(d.now.rate-october.now.rate,2);
  const order=report(d.rows,'ref').list.find(x=>x.key==='З-502');
  assert.deepEqual(order.ops.map(r=>r.line),[3,4]);
  assert.equal(order.profit,800000);
});
test('The fixed template, sample file, calculation and document trail agree',async()=>{
  const csv=decode(read('sample.csv'));
  assert.deepEqual(parse(decode(await exampleFile().arrayBuffer())),parse(csv));
  assert.deepEqual(parse(csv),parse(fixture));
  const d=report(parse(csv),'ref');
  assert.equal(d.list.length,2);
  const x=d.list.find(r=>r.key==='З-401');
  assert.equal(x.rate,40);
  assert.deepEqual(x.ops.map(o=>o.line),[2,4]);
  assert.equal(x.ops[1].document,'ВЗ-017');
  assert.equal(x.ops[1].cost,-1200000);
  assert.equal(d.returns.length,1);
});
test('Return in another period has no standalone percentage',()=>{
  const r=report(parse(fixture).filter(x=>x.day==='2026-11-12'));
  assert.equal(r.now.rate,null);assert.equal(r.now.profit,-800000);
});
test('Negative profit with positive net revenue',()=>{
  assert.equal(report(parse(fixture.replace('48000','78000'))).now.rate,-12.5);
});
test('Localized money, escaped quotations, BOM, semicolons and kopecks',()=>{
  const t=fixture.replace('Насос','"Насос; ""М"""').replace('40000','40\u202f000,01');
  const r=parse('\uFEFF'+t);
  assert.equal(r[0].item,'Насос; "М"');
  assert.equal(report(r).now.net,8000001);
});
test('TSV, CSV with commas, alternative headers and ISO dates',()=>{
  for(const sep of ['\t',',']) {
    const t=fixture.replace('03.11.2026','2026-11-03').replace('Номенклатура','Товар').replaceAll(';',sep);
    assert.deepEqual(parse(t),parse(fixture));
  }
});
test('Legacy Windows-1251',()=>assert.equal(decode(Uint8Array.from([0xcd,0xe0,0xf1,0xee,0xf1])),'Насос'));
test('Minimal CSV without order and quantity',()=>{
  const t='Дата;Регистратор;Вид операции;Товар;Сумма без НДС;Себестоимость продаж\n1.1.2025;А;Реализация;B;11,20;10,10';
  assert.equal(report(parse(t)).now.profit,110);
});
function withCurrency(values,name='Валюта') {
  const currencies=[name,...values];
  return fixture.trim().split('\r\n').map((row,i)=>row+';'+currencies[i]).join('\r\n');
}
test('Optional currency column accepts equivalent RUB labels and codes',()=>{
  for (const values of [['rub',' РУБ. ','₽'],['руб','рубль','рублей'],['Российский рубль','рубля','643']]) {
    assert.deepEqual(parse(withCurrency(values)),parse(fixture));
  }
});
test('Currency errors identify mixed, unsupported, blank or unclear rows',()=>{
  assert.throws(()=>parse(withCurrency(['RUB','USD','руб.'])),/Строка 3.*USD.*рубли.*Смешивать валюты нельзя/);
  assert.throws(()=>parse(withCurrency(['EUR','EUR','EUR'])),/Строка 2.*EUR.*Строка 3.*Строка 4/);
  assert.throws(()=>parse(withCurrency(['₽',' ','?'])),/Строка 3.*не указана.*Строка 4.*«\?»/);
  assert.throws(()=>parse(withCurrency(['RUB','RUB','RUB\/USD'])),/Строка 4.*RUB\/USD/);
  assert.throws(()=>parse(withCurrency(['руб.','RUB','₽']).replace('Количество','Валюта')),/Строка 1.*Неоднозначный/);
  for (const name of ['Валюта документа','Валюта операции','Код валюты','Currency','Currency code']) {
    assert.throws(()=>parse(withCurrency(['RUB','CNY','RUB'],name)),/Строка 3.*CNY/);
  }
});
for (const [label,csv,re] of [
  ['duplicate',fixture+fixture.split('\r\n')[1],/повтор строки 2/],
  ['missing cost',fixture.replace('12000',''),/Строка 4.*Себестоимость/],
  ['unknown header',fixture.replace('Выручка без НДС','Выручка'),/столбец/],
  ['ambiguous header',fixture.replace('Количество','Товар'),/Неоднозначный/],
  ['inconsistent sign',fixture.replace('12000','-12000'),/без минуса/],
  ['unknown operation',fixture.replace('Возврат','Возврат поставщику'),/Строка 4/],
  ['bad date',fixture.replace('12.11','31.11'),/дату/],
  ['summary row',fixture.replace('Насос','Итого'),/итогов/],
  ['more than two decimals',fixture.replace('24000','24000,666'),/знаков/],
  ['empty file','',/пуст/],
  ['unsafe integer',fixture.replace('12000','100000000000000'),/сумм/],
  ['unterminated quotes',fixture.replace('Насос','"Насос'),/кавычки/]
]) test('Reject '+label,()=>assert.throws(()=>parse(csv),re));
test('25,000 operations and overflow handling',()=>{
  const [header,row]=fixture.split('\r\n');
  const file=header+'\n'+Array.from({length:25000},(_,i)=>row.replace('РТ-101','A'+i)).join('\n');
  assert.equal(report(parse(file)).now.net,25000*4000000);
  assert.throws(()=>parse(file+'\n'+row),/25 000/);
});
for(const [q,expected] of [
  ['Как возврат изменил маржу?','effect'],['Сколько заработали?','summary'],['Самый прибыльный товар','best'],
  ['Есть ли убыток?','loss'],['Откуда цифры?','audit'],['Что вернули покупатели?','returns'],
  ['Какой товар принес наибольшую прибыль?','best'],['Какие документы подтверждают сумму?','audit'],
  ['Маржа','summary'],['Маржа по заказам','summary'],['Какая маржа без возвратов?','effect']
]) test('Classify '+q,()=>assert.equal(classify(q).intent,expected));
test('Reject unsupported scope',()=>{
  for(const q of ['Погода в Перми','Выручка за май 2020','Какова чистая прибыль?','Наценка','Прогноз выручки','Какая маржа у виджетов?'])assert.ok(classify(q).error,q);
});
test('Portable page is reproducible and has no script dependencies',()=>{
  const page=read('demo.html').toString().replace(/\r\n/g,'\n');
  assert.ok(page===build());
  assert.doesNotMatch(page,/<script[^>]+src=|<link /);
  assert.match(page,/connect-src 'none'/);
  assert.equal(page.match(/sha256-/g).length,4);
});
