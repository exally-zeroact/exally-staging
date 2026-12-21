// ★全角の 禁じ字を 1字ずつ★（nl7 の fwBrk は ［］ を まとめて 測っただけ）＋ 比べ用の 開ける 名 ok
const fs=require('fs'),path=require('path');const ROOT=process.argv[2],OUT=process.argv[3];
const XLSX=require(path.join(ROOT,'lib/xlsx.full.min.js'));
const S1={fwColon1:'a\uff1ab',fwBack1:'a\uff3cb',fwSlash1:'a\uff0fb',fwQ1:'a\uff1fb',fwStar1:'a\uff0ab',fwBrkL:'a\uff3bb',fwBrkR:'a\uff3db',ok:'ab',fwBang:'a\uff01b',fwHash:'a\uff03b'};
for(const [k,x] of Object.entries(S1)){const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[0]]),'S1');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[1]]),x);fs.writeFileSync(path.join(OUT,'s_'+k+'.xlsx'),XLSX.write(wb,{type:'buffer',bookType:'xlsx'}));}
module.exports={S1};console.log('ok');
