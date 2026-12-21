const fs=require('fs'),path=require('path');const ROOT=process.argv[2],OUT=process.argv[3];
const XLSX=require(path.join(ROOT,'lib/xlsx.full.min.js'));
const P={capSS:['ẞ','ß'],capSS2:['ẞ','ss'],kelvin:['\u212a','k'],ohm:['\u2126','ω'],angst:['\u212b','å'],dzT:['ǅ','ǆ'],dzL:['ǳ','dz'],dzC:['ǆ','dž'],ff:['ﬀ','ff'],lj:['ǈ','lj'],ij:['ĳ','ij'],oe:['œ','oe'],thorn:['þ','th'],eth:['ð','d'],ostroke:['ø','o'],dotI:['İ','i\u0307'],fsigma:['ς','Σ'],iota:['ͅ','ι'],longS:['ſ','s'],micro:['µ','μ'],sup2:['²','2'],tm:['™','TM'],hira_kata:['が','ガ'],hwdaku:['ｶﾞ','カ\u3099'],choon:['ー','-'],kome:['※','*x']};
for(const [k,[x,y]] of Object.entries(P)){try{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[0]]),'S1');
 XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[1]]),x);XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([[2]]),y);
 fs.writeFileSync(path.join(OUT,k+'.xlsx'),XLSX.write(wb,{type:'buffer',bookType:'xlsx'}));}catch(e){console.log(k,"threw",String(e.message).slice(0,80))}}
console.log('ok',Object.keys(P).length);
