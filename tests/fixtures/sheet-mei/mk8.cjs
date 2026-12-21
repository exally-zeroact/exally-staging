const fs=require('fs'),path=require('path');const ROOT=process.argv[2],OUT=process.argv[3];
const XLSX=require(path.join(ROOT,'lib/xlsx.full.min.js'));
const S1={fwBack:'a＼b',div:'a\u2215b',fsl:'a\u2044b',smCol:'a\ufe55b',smQ:'a\ufe56b',smStar:'a\ufe61b',smBrk:'a\ufe5db',fwApHead:'＇ab',fwApTail:'ab＇',rsqHead:'\u2019ab',naka:'a・b',kikko:'〔a〕',kagi:'｢a｣',fwHist:'Ｈｉｓｔｏｒｙ',hwNaka:'a･b',yen:'a¥b',fwBar:'a｜b',lt:'a<b>&"c',c1:'a\u0085b',ls:'a\u2028b',del:'a\u007fb'};
for(const [k,x] of Object.entries(S1)){try{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[0]]),'S1');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[1]]),x);fs.writeFileSync(path.join(OUT,'s_'+k+'.xlsx'),XLSX.write(wb,{type:'buffer',bookType:'xlsx'}));}catch(e){console.log(k,'sheetjs threw',e.message.slice(0,60))}}
module.exports={S1};console.log('ok');
