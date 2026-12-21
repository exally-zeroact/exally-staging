// 使い方: node mk-t1.cjs <ROOT> <OUT>  → t1-sheet-mei.xlsx（アプリの 書き手 lib/xlsx-edit.js で 板を 足す）
const fs=require('fs'),path=require('path');const ROOT=process.argv[2],OUT=process.argv[3];
const XE=require(path.join(ROOT,'lib/xlsx-edit.js')),M=require(path.join(ROOT,'lib/sheet-mei.js')),元=require('./t1-names.cjs');
(async()=>{const b=await XE.open(new Uint8Array(fs.readFileSync(path.join(ROOT,'tests/fixtures/sheetname/t1.xlsx'))));
 const 在る=require(path.join(ROOT,'lib/xlsx.full.min.js')).read(fs.readFileSync(path.join(ROOT,'tests/fixtures/sheetname/t1.xlsx')),{bookSheets:true}).SheetNames.slice(),出=M.名たちを決める(元,在る);
 出.forEach((x,i)=>XE.板を足す(b,x,{A1:{v:i,t:'n'}}));
 const o=await XE.save(b);fs.writeFileSync(path.join(OUT,'t1-sheet-mei.xlsx'),o.bytes||o);
 fs.writeFileSync(path.join(OUT,'t1-app.json'),JSON.stringify({在る,出}));console.log('在る',在る.length,'足した',出.length);
})().catch(e=>{console.log('threw',e.message);process.exit(1);});
