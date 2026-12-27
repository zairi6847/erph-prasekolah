// Bina salinan untuk Cloudflare dan GitHub Pages. Fail sumber tidak diubah.
'use strict';
const fs = require('node:fs');
const crypto = require('node:crypto');
const vm = require('node:vm');
process.chdir(__dirname);
const read = f => fs.readFileSync(f, 'utf8').replace(/\r\n?/g,'\n').trim();
const {version,date,changelog} = JSON.parse(read('version.json'));
if (typeof version !== 'string' || !/^\d+\.\d+\.\d+$/.test(version) ||
    typeof changelog !== 'string' || !changelog.trim() || typeof date !== 'string')
  throw Error('Semak version, date dan changelog.');
const [,d,m,y] = date.trim().match(/^(\d{1,2})\s+(\S+)\s+(\d{4})$/) || [];
const month = 'Jan Feb Mac Apr Mei Jun Jul Ogo Sep Okt Nov Dis'.split(' ').indexOf(m)+1;
const iso = [y,String(month).padStart(2,'0'),String(d).padStart(2,'0')].join('-');
if (!month || !Number.isFinite(Date.parse(iso)) || new Date(iso).toISOString().slice(0,10)!==iso)
  throw Error('Contoh tarikh yang sah ialah 27 Dis 2026.');
const files = {
  'core_gs.js': read('core_gs.js')
    .replace(/(const\s+VERSI_PRA\s*=\s*['"])\d+\.\d+\.\d+/g,(_,a)=>a+version)
    .replace(/(e-RPH PRA v|appsscript\.json v)\d+\.\d+\.\d+/g,(_,a)=>a+version),
  'ui_sidebar.html': read('ui_sidebar.html')
    .replace(/(id=["']headerVerBadge["'][^>]*>\s*v|localVersion:\s*['"]|v\.localVersion\s*\|\|\s*['"])\d+\.\d+\.\d+/g,(_,a)=>a+version)
};
if (!files['core_gs.js'].includes('function panggilPRA(') || !files['ui_sidebar.html'].includes('runner.execCore('))
  throw Error('Sambungan pemuat PRA tidak lengkap.');
new vm.Script(files['core_gs.js'],{filename:'core_gs.js'});
const sha256 = {};
for (const [name,text] of Object.entries(files))
  sha256[name] = crypto.createHash('sha256').update(text,'utf8').digest('hex');
const meta = {version,date,changelog,product:'eRPH_PRA',updated_at:iso,notes:changelog,
  portal_url:'https://bit.ly/siteerphkpm',video1_url:'https://youtu.be/DeYjEHWWnAg',
  video2_url:'https://youtu.be/u51ixWLp6Qg',sha256};
files['version.json'] = JSON.stringify(meta,null,2);
fs.mkdirSync('dist-pra',{recursive:true});
for(const entry of fs.readdirSync('dist-pra',{withFileTypes:true}))
  if(!entry.isFile() || !Object.hasOwn(files,entry.name)) throw Error('Fail luar dalam dist-pra. Semak '+entry.name);
for(const [name,text] of Object.entries(files)) fs.writeFileSync('dist-pra/'+name,text+'\n');
console.log('e-RPH PRA v'+version+' siap.');
