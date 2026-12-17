/* node bundle.js — rebuild the portable page with local script and style hashes. */
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const crypto=require('node:crypto');
const read=name=>fs.readFileSync(path.join(__dirname,name),'utf8').replace(/\r\n/g,'\n');
const digest=text=>"'sha256-"+crypto.createHash('sha256').update(text).digest('base64')+"'";
function build(){
  const css=read('style.css');
  let html=read('index.html').replace(/<link rel="canonical" href="[^"]+">\n/,'')
    .replace('<link rel="stylesheet" href="style.css">',()=>'<style>'+css+'</style>').replace("style-src 'self'","style-src "+digest(css));
  const sources=['ledger.js','assistant.js','app.js'];
  const hashes=[];
  let scripts='';
  for(const name of sources) {
    const code=read(name);
    hashes.push(digest(code));
    html=html.replace('<script defer src="'+name+'"></script>','');
    scripts+='<script>'+code+'</script>';
  }
  return html.replace("script-src 'self'","script-src "+hashes.join(' ')).replace('</body>',()=>scripts+'</body>');
}
if(require.main===module) fs.writeFileSync(path.join(__dirname,'demo.html'),build());
module.exports=build;
