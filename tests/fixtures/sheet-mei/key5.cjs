const k=s=>s.normalize("NFKC").replace(/\p{Default_Ignorable_Code_Point}/gu,"").toLowerCase().toUpperCase().toLowerCase().replace(/æ/g,"ae").replace(/œ/g,"oe").replace(/þ/g,"th").normalize("NFKC");
const S=[["Æ","æ"],["Ж","ж"],["ς","σ"],["ß","SS"],["ß","ss"],["a","A"],["Æ","AE"],["ガ","カ\u3099"],["データ","テ\u3099ータ"],["\u00e9","e\u0301"],["ﬁ","fi"],["ab","a\u00adb"],["a","a\u200d"],
["ẞ","ß"],["ẞ","ss"],["\u212a","k"],["\u2126","ω"],["\u212b","å"],["ǅ","ǆ"],["ǳ","dz"],["ǆ","dž"],["ﬀ","ff"],["ǈ","lj"],["ĳ","ij"],["œ","oe"],["þ","th"],["İ","i\u0307"],["ς","Σ"]];
const D=[["A","Ａ"],["ｱ","ア"],["あ","ア"],["İ","i"],["①","1"],["ı","I"],["ｶﾞ","ガ"],["a","a\u200b"],["a b","a\u00a0b"],["a b","a\u3000b"],["ー","-"],["ð","d"],["が","ガ"],["ｶﾞ","カ\u3099"],["ͅ","ι"],["ſ","s"],["µ","μ"],["ø","o"],["²","2"],["™","TM"]];
const bad=S.filter(([x,y])=>k(x)!==k(y));console.log("SAME",S.length-bad.length,"/",S.length,bad.map(p=>p.join("/")).join(" "));
console.log("DIFF merged",D.filter(([x,y])=>k(x)===k(y)).length,"/",D.length,"apart:",D.filter(([x,y])=>k(x)!==k(y)).map(p=>p.join("/")).join(" "));
module.exports=k;
