import fs from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';
const root = new URL('../', import.meta.url);
const read = p => fs.readFileSync(new URL(p, root), 'utf8');
const manifest = JSON.parse(read('RPC-MANIFEST.json'));
const gas = read('apps-script/Code.gs'), html = read('public/index.html');
const adapter = read('public/posmify-rpc.js');
new vm.Script(gas,{filename:'Code.gs'});
new vm.Script(adapter,{filename:'posmify-rpc.js'});
const scripts=[...html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)]
 .filter(x=>!(/\bsrc\s*=/.test(x[1]))&&!(/type\s*=\s*["'](?:application\/json|text\/template)/i.test(x[1])))
 .map(x=>x[2]);
scripts.forEach((s,i)=>new vm.Script(s,{filename:'Index-inline-'+i+'.js'}));
assert.equal((gas.match(/^function doPost\(/gm)||[]).length,1);
assert.ok(!html.includes('google.script.run'));
assert.ok(html.includes('<script src="/posmify-rpc.js"></script>'));
assert.equal(Object.keys(manifest).length,57);
for(const key of Object.keys(manifest)) if(key!=='vercelHealth') assert.ok(gas.includes('function '+key+'('),key);
assert.ok(!fs.existsSync(new URL('public/Code.gs',root)));
await import('../api/rpc.js');
console.log('Build OK: 57 RPC, '+scripts.length+' inline scripts, Apps Script syntax, API module, public-only output.');
