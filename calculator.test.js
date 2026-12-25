'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs');
const {calculate}=require('./calculator-engine.js');
const specs = Object.fromEntries([...fs.readFileSync(__dirname+'/calculators.html','utf8').matchAll(/class="pane" id="([a-z]+)" data-spec='([^']+)'/g)].map(m=>[m[1],JSON.parse(m[2])]));
const expected={
 margin:[24000,28,30,-4000,28000,24000],discount:[10000,20,9000,5000,5000,15000],
 client:[-25000,200000,-2.5,125000,200000,225000],decline:[-250000,-25,-200000,-50000,1000000,750000],
 churn:[180000,24,2.2,6000,20,44],basket:[53/14,50,700/53,500/53,700/53,50],
 plan:[-60000,30000,-90000,240/11,300000,240000],debt:[480000,600/11,600000,355000,600000,480000],
 cash:[80000,-80000,180000,950000,950000,1030000],stock:[250000,20,50000,0,300000,250000],
 purchase:[18000,180,262000,0,240000,258000],order:[108,105,9,3,155,158],
 otif:[75,100,3,25,100,75],mix:[354000,2/9,30,366000,6000,360000],
 labor:[108000,160,40,120,144000,36000],roi:[9,60000,180000,100/3,540000,720000]
};
const run=(k,...nums)=>calculate(k,specs[k].fields,nums);
test('all calculators have regression examples',()=>assert.deepEqual(Object.keys(specs).sort(),Object.keys(expected).sort()));
for(const [k,out] of Object.entries(expected)){
 test(k+' • input, result, comparison and validation',()=>{
  const fields=specs[k].fields,ex=fields.map(f=>f[1]);
  const result=run(k,...ex);assert.ok(!result.error,result.error);assert.equal(result.values.length,6);
  out.forEach((n,i)=>assert.ok(Math.abs(n-result.values[i])<0.00001,k+' metric '+i+' '+result.values[i]));
  for(const invalid of ['','NaN','1e9','-3','0.001','<img>','999999999999']){
   fields.forEach((f,i)=>{const bad=ex.slice();bad[i]=invalid;assert.ok(run(k,...bad).error,k+' '+i)});
  }
 });
}
test('comparison requires compatible inputs',()=>{
 for(const input of [['margin',100,70,101,30],['margin',90,30,0,40],['discount',10,11,5,10,2],['stock',5,6,3,12,10],['basket',10,7,8,4],['basket',22,4,3,5],['otif',7,4,5],['debt',100,75,20,30,0],['debt',100,75,80,0,0],['plan',200,112,50,10],['decline',100,50,65,51],['order',10,0,0,0,0,12],['roi',0,1,1,12]])assert.ok(run(...input).error,input[0]);
});
test('boundaries and localized currency',()=>{
 assert.equal(run('order',140,15,30,0,12,24).values[0],132);
 assert.equal(run('order',20,0,20,12,12,24).values[0],0);
 assert.equal(run('order',12,0,0,0,12,25).values[0],36);
 assert.equal(run('margin',100,80,100,80).values[2],null);
 assert.equal(run('stock',10,0,25,89,90).values[0],0);
 assert.equal(run('purchase',1,'2 400,10','2 580,11',0).values[0],180.01);
 assert.equal(run('roi',30000,150,150,10).values[0],null);
 assert.equal(run('cash',300,400,700,10).values[2],10);
 assert.equal(run('basket',53,10,5,0).values[0],0);
 assert.equal(run('labor',1,10,15,60).values[0],-5);
 assert.equal(run('plan',400,20,0,0).values[3],null);
});
