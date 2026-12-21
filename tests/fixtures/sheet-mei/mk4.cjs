const fs=require('fs'),path=require('path');const ROOT=process.argv[2],OUT=process.argv[3];
const XE=require(path.join(ROOT,'lib/xlsx-edit.js'));
const P={kanaNFD:['ガ','カ\u3099'],dataNFD:['データ','テ\u3099ータ'],eAcute:['\u00e9','e\u0301'],AE:['Æ','AE'],zwsp:['a','a\u200b'],shy:['ab','a\u00adb'],fi:['ﬁ','fi'],kelvin:['\u212a','k'],dotlessI:['ı','I'],capSS:['ẞ','ß'],dz:['ǅ','ǆ'],circ1:['①','1'],hwKana:['ｶﾞ','ガ'],zwj:['a','a\u200d'],nbsp:['a b','a\u00a0b'],fwSp:['a b','a\u3000b'],ctl:['ab','ab']};
(async()=>{const res={};for(const [k,[x,y]] of Object.entries(P)){
 const b=await XE.open(new Uint8Array(fs.readFileSync(path.join(ROOT,'tests/fixtures/sheetname/t1.xlsx'))));
 try{XE.板を足す(b,x,{A1:{v:1,t:'n'}});XE.板を足す(b,y,{A1:{v:2,t:'n'}});const o=await XE.save(b);fs.writeFileSync(path.join(OUT,k+'.xlsx'),o.bytes||o);res[k]='written';}catch(e){res[k]='xe threw: '+e.message;}
}console.log(JSON.stringify(res));})();
