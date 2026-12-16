'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const {parse,report,example,decode}=require('./ledger.js');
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
]) test('Return '+p+' pumps and '+r+' reducers',()=>{
  const d=data(p,r);
  assert.deepEqual(d.now,{net:net*100,cost:cost*100,profit:profit*100,rate});
  assert.equal(d.before.rate,28);
  assert.equal(d.list.reduce((s,x)=>s+x.profit,0),d.now.profit);
});
test('Sample file, calculation and document trail agree',()=>{
  const csv=decode(read('sample.csv'));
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
