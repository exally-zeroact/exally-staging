const DROP=/[\p{Cf}\p{Cn}\p{Co}\p{Cs}\p{Default_Ignorable_Code_Point}\p{Emoji_Modifier}\u0640]/gu;
const clean=s=>String(s).normalize("NFKC").replace(DROP,"");
const key=s=>clean(s).normalize("NFD").replace(/(?![\u3099\u309A])[\p{Mn}\p{Me}]/gu,"").toLowerCase().toUpperCase().toLowerCase().replace(/æ/g,"ae").replace(/œ/g,"oe").replace(/þ/g,"th").normalize("NFKC");
module.exports={clean,key};
if(require.main===module){
// SAME/DIFF straight from COM records + mk files
const fs=require("fs");const pairs={};
for(const f of ["mk4.cjs","mk5.cjs","mk6.cjs"]){const t=fs.readFileSync(f,"utf8");const m=t.match(/const P=(\{.*?\});/s);Object.assign(pairs,eval("("+m[1]+")"));}
let same=0,sameOk=0,diff=0,diffMerged=0,bad=[];
for(const f of ["com-nl4.txt","com-nl5.txt","com-nl6.txt"]){for(const l of fs.readFileSync(f,"utf8").split(/\r?\n/)){if(!l.trim())continue;const o=JSON.parse(l);const p=pairs[o.id];if(!p)continue;
 if(!o.opened){same++;if(key(p[0])===key(p[1]))sameOk++;else bad.push(o.id)}else{diff++;if(key(p[0])===key(p[1]))diffMerged++}}}
// nl3 rows (no mk file kept): from paper
const nl3S=[["Æ","æ"],["Ж","ж"],["ς","σ"],["ß","SS"],["ß","ss"],["a","A"]];nl3S.forEach(([x,y])=>{same++;if(key(x)===key(y))sameOk++;else bad.push(x+y)});
console.log("SAME",sameOk,"/",same,"bad",bad.join(","),"| DIFF merged",diffMerged,"/",diff);
console.log("S-B:",JSON.stringify(["\u00ad","\u200d","\ufe0f","\u200b"].map(clean)));
console.log("S-C:",key("👍")===key("👍🏻"),key("a")===key("a\u0640"),key("a")===key("a\ue000"),key("a")===key("a\u0378"));
console.log("JP:",key("ガード")===key("カード"),key("データ")===key("テ\u3099ータ"),clean("営業_2024"));
}
