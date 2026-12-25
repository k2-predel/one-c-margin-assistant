'use strict';
// Each result contains four KPIs followed by the two quantities in the comparison chart.
// All currency amounts in the input are RUB. Monetary fields allow two decimal places.
const model = {
 margin:   [[0], [], (a,b,c,d)=> c>a || d>b ? 'Возврат превышает продажи или их себестоимость. Сверьте период.' : false,
  (a,b,c,d)=>[a-c-b+d,100*(a-b)/a,a>c?100*(a-c-b+d)/(a-c):null,d-c,a-b,a-c-b+d]],
 discount: [[0,4], [3],(a,b)=>b>a?'Цена выше прайса. Сверьте цену и скидку.':false,
  (a,b,c,d,e)=>{const limit=Math.round((a*(100-d))+1e-8)/100;return [Math.max(0,limit-b)*e,(1-b/a)*100,limit,(b-c)*e,(b-c)*e,(Math.max(limit,b)-c)*e]}],
 client: [[0],[3],null,(a,b,c,d)=>[a-b-c,a-b,100*(a-b-c)/a,Math.max(0,a*d/100-a+b+c),a-b,c]],
 decline:[[0],[],(a,b,c,d)=> c>a||d>b?'Покупки одного клиента не могут превышать общую выручку периода.':false,
  (a,b,c,d)=>[b-a,100*(b-a)/a,d-c,b-a-d+c,a,b]],
 churn:[[1,3],[],null,(a,b,c,d)=>[a*d/b,Math.max(0,c-b),c/b,a/b,b,c]],
 basket:[[0,1,2],[],(a,b,c,d)=>b>a||c>a||d>Math.min(b,c)||b+c-d>a?'Проверьте пересечение. Чеков с парой не может быть больше, чем с каждым товаром, а общее число должно покрывать оба набора.':false,
  (a,b,c,d)=>[a*d/b/c,100*d/b,100*c/a,100*d/a,100*c/a,100*d/b]],
 plan:[[0],[1],null,(a,b,c,d)=>[c-d-a*b/100,(c-a)*b/100,c-d-c*b/100,c?100*(c-d)/c:null,a*b/100,c-d]],
 debt:[[0],[],(a,b,c,d,e)=> c>b||Math.round((b+d+e)*100)>Math.round(a*100)?'Спорные суммы входят в просрочку. Просрочка, платежи на сегодня и долг без даты вместе не могут превышать весь долг.':false,
  (a,b,c,d,e)=>[b-c,100*b/a,b,a-b-d-e,b,b-c]],
 cash:[[],[],null,(a,b,c,d)=>[Math.max(0,c-a-b),a+b-c,Math.max(0,c+d-a-b),a+b,a+b,c]],
 stock:[[4],[],(a,b)=>b>a?'Резерв превышает остаток. Проверьте количество.':false,
  (a,b,c,d,e)=>[d>=e?(a-b)*c:0,a-b,b*c,Math.max(0,e-d),a*c,d>=e?(a-b)*c:0]],
 purchase:[[0],[],null,(a,b,c,d)=>[Math.max(0,c-b)*a,c-b,c*a+d,Math.max(0,b-c)*a,a*b,a*c]],
 order:[[4],[],null,(a,b,c,d,e,f)=>{const need=a+b, gap=Math.max(0,need-c-d),packs=gap?Math.ceil(Math.max(gap,f)/e):0;return[packs*e,gap,packs,Math.max(0,c+d+packs*e-need),need,c+d+packs*e]}],
 otif:[[0],[],(a,b,c)=>c>b||b>a?'Полных поставок не может быть больше своевременных первых партий. Проверьте общее число заказов.':false,
  (a,b,c)=>[100*c/a,100*b/a,a-c,100*(b-c)/a,100*b/a,100*c/a]],
 mix:[[],[],null,(a,b,c,d)=>[c-d-a+b,a?100*(a-b)/a:null,c?100*(c-d)/c:null,a+c-b-d,a-b,c-d]],
 labor:[[],[],null,(a,b,c,d)=>[a*(b-c)*d/60,a*b/60,a*c/60,a*(b-c)/60,a*b*d/60,a*c*d/60]],
 roi:[[0,3],[],null,(a,b,c,d)=>{const gain=Math.round((b-c)*100)/100;return [gain>0?a/gain:null,gain,gain*d-a,100*(gain*d-a)/a,a,gain*d]}]
};
function calculate(id, fields, raw){
 const [positive,percent,check,run]=model[id],v=[];
 for(let i=0;i<fields.length;i++){
  const part=String(raw[i]??'').trim().replace(/[\s\u00a0\u202f]/g,'').replace(',','.');
  const decimals=['₽','%','мин.'].includes(fields[i][2]);
  const lo=positive.includes(i)?(decimals?0.01:1):0,hi=percent.includes(i)?100:(fields[i][2]==='₽'?1e10:1e6);
  if(!(decimals?/^\d+(?:\.\d{0,2})?$/:/^\d+$/).test(part)|| Number(part)<lo|| Number(part)>hi)
   return {field:i,error:fields[i][0]+' — '+(decimals?'число':'целое число')+' от '+lo.toLocaleString('ru-RU')+' до '+hi.toLocaleString('ru-RU')+'.'};
  v.push(Number(part));
 }
 const error=check&&check(...v);if(error)return {error};
 const values=run(...v);
 if(values.some(val=>val!==null&&(!Number.isFinite(val)||Math.abs(val)>9e12)))return {error:'Слишком большая сумма. Попробуйте меньший период или партию.'};
 return {values:values.map(val=>val===null?null:Math.round((val+Math.sign(val)*1e-10)*1e8)/1e8)};
}
if(typeof module!=='undefined'&&module.exports)module.exports={calculate};
