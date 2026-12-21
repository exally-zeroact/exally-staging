const fs=require('fs'),path=require('path');const ROOT=process.argv[2],OUT=process.argv[3];
const XLSX=require(path.join(ROOT,'lib/xlsx.full.min.js'));
const P={eA:["é","e"],oU:["ö","o"],uE:["ü","ue"],aA:["å","aa"],lS:["ł","l"],dS:["đ","d"],st:["ﬆ","st"],vu:["ゔ","ヴ"],ke:["ヶ","ケ"],kiro:["㌔","キロ"],odori:["々","〃"],ng:["ŋ","n"],hyph:["a-b","ab"],apos2:["ab","a’b"],sp:["ab","a b"],hw:["ﾃﾞｰﾀ","データ"],kanji:["髙","高"],cj:["⼀","一"],ctlA:["Sheet1","Sheet1 "],ctlB:["x","y"]};
for(const [k,[x,y]] of Object.entries(P)){try{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[0]]),'S1');
 XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[1]]),x);XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[2]]),y);
 fs.writeFileSync(path.join(OUT,k+'.xlsx'),XLSX.write(wb,{type:'buffer',bookType:'xlsx'}));}catch(e){console.log(k,"threw",String(e.message).slice(0,80))}}
console.log('ok',Object.keys(P).length);
