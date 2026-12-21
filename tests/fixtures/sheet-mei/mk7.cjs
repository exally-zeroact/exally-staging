// pairs (2 added sheets; Excel cannot open = same name) + singles (1 added sheet; Excel opens & shown name kept)
const fs=require('fs'),path=require('path');const ROOT=process.argv[2],OUT=process.argv[3];
const XLSX=require(path.join(ROOT,'lib/xlsx.full.min.js'));
const P={AE2:['Æ','æ'],cyr:['Ж','ж'],sigma:['ς','σ'],ssvsS:['ß','SS'],ssvsss:['ß','ss'],aA:['a','A'],AvsFwA:['A','Ａ'],hwkana:['ｱ','ア'],hira:['あ','ア'],Idot:['İ','i']};
const S1={fwSlash:'4／1〜4／15分',fwColon:'売上：前期',fwBrk:'［重要］',fwQ:'何？',fwStar:'＊注',circ:'①売上',kabu:'㈱山田 1月分（11日から）',hwGas:'ｶﾞｽ代'};
for(const [k,[x,y]] of Object.entries(P)){const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[0]]),'S1');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[1]]),x);XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[2]]),y);fs.writeFileSync(path.join(OUT,'p_'+k+'.xlsx'),XLSX.write(wb,{type:'buffer',bookType:'xlsx'}));}
for(const [k,x] of Object.entries(S1)){const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[0]]),'S1');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[1]]),x);fs.writeFileSync(path.join(OUT,'s_'+k+'.xlsx'),XLSX.write(wb,{type:'buffer',bookType:'xlsx'}));}
module.exports={P,S1};console.log('ok');
