import{mkdirSync as M,readdirSync as R,readFileSync as F,writeFileSync as W}from'node:fs';
let I=process.env.MAKEFUN_INPUT_DIR||'/input',O=process.env.MAKEFUN_OUTPUT_DIR||'/output',T=Math.trunc,
K=(c,r)=>r*32+c,C=s=>[s.charCodeAt(0)-64,+s.slice(1)],
E='#DIV/0! #VALUE! #REF! #NAME? #N/A #NUM! #CIRC!'.split(' '),
X=i=>{throw{e:E[i]}},
N=v=>{if(typeof v=='number')return v;if(v==null)return 0;if(typeof v=='boolean')return+v;let m=/^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/.exec(v);return m?m[2]?m[1]/100:+m[1]:X(1)},
S=v=>v==null?'':typeof v=='string'?v:typeof v=='boolean'?v?'TRUE':'FALSE':v?''+Number(v.toPrecision(15)):'0',
B=v=>typeof v=='boolean'?v:v==null?!1:typeof v=='number'?!!v:/^true$/i.test(v)?!0:/^false$/i.test(v)?!1:X(1),
RK=v=>typeof v=='number'?0:typeof v=='string'?1:2,
ORD=(a,b)=>{if(a==null&&b==null)return 0;a??=[0,'',!1][RK(b)];b??=[0,'',!1][RK(a)];let d=RK(a)-RK(b);if(d)return d;if(RK(a)==1)a=a.toLowerCase(),b=b.toLowerCase();return a<b?-1:a>b?1:0},
OPS=[['^'],['*','/'],['+','-'],['&'],['=','<>','<','>','<=','>=']];
for(let id of R(I).sort()){
let A=new Map(),fs=[],D=new Map();
for(let l of F(`${I}/${id}/workbook.txt`,'utf8').split('\n')){
if(!l)continue;
let[ref,raw]=l.split('\t'),[c,r]=C(ref),k=K(c,r),f=raw[0]=='=';
let o={ref,c,r,k,f,raw,v:f?undefined:raw[0]=="'"?raw.slice(1):raw=='TRUE'?!0:raw=='FALSE'?!1:/^-?\d+(\.\d+)?$/.test(raw)?+raw:raw};
A.set(k,o);if(f)fs.push(o)
}
let CV=(c,r)=>{let x=A.get(K(c,r));if(!x)return null;if(!x.f)return x.v;if(circ.has(x.k))return{e:E[6]};if(x.v===undefined)try{let v=x.fn();x.v=v==null?0:v}catch(e){x.v=e}return x.v},
VAL=(c,r)=>{let v=CV(c,r);return v?.e?X(E.indexOf(v.e)):v},
CELLS=(q,raw)=>{let o=[];for(let r=q[1];r<=q[3];r++)for(let c=q[0];c<=q[2];c++)o.push(raw?CV(c,r):VAL(c,r));return o},
NUMS=g=>{let o=[];for(let a of g)if(a.q){for(let v of CELLS(a.q))if(typeof v=='number')o.push(v)}else o.push(N(a()));return o},
LKP=(v,xs,t)=>{let f=-1,rv=RK(v);for(let i=0;i<xs.length;i++){let x=xs[i];if(x==null||x?.e||RK(x)!=rv)continue;let o=ORD(x,v);if(!t){if(!o)return i}else if(t>0?o<=0:o>=0)f=i;else break}return f},
SIDE=(g,L)=>{if(!g.length||g.length>2)X(1);let t=S(g[0]()),n=g[1]?T(N(g[1]())):1;return n<0?X(1):L?t.slice(0,n):n?t.slice(-n):''},
DT=(g,k)=>{if(g.length!=1)X(1);let d=Math.floor(N(g[0]()));if(d<61||d>2958465)X(5);let t=new Date((d-25569)*864e5);return k?k==1?t.getUTCMonth()+1:t.getUTCDate():t.getUTCFullYear()},
FN={
SUM:g=>{let s=NUMS(g).reduce((a,b)=>a+b,0);return isFinite(s)?s:X(5)},
AVERAGE:g=>{let xs=NUMS(g);if(!xs.length)X(0);let s=xs.reduce((a,b)=>a+b,0)/xs.length;return isFinite(s)?s:X(5)},
MIN:g=>{let xs=NUMS(g);return xs.reduce((a,b)=>b<a?b:a,xs[0]||0)},
MAX:g=>{let xs=NUMS(g);return xs.reduce((a,b)=>b>a?b:a,xs[0]||0)},
COUNT:g=>{let n=0;for(let a of g)if(a.q){for(let v of CELLS(a.q,1))if(typeof v=='number')n++}else try{let v=a();if(typeof v=='number'||typeof v=='boolean'||(typeof v=='string'&&(N(v),1)))n++}catch{}return n},
IF:g=>g.length<2||g.length>3?X(1):B(g[0]())?g[1]():g[2]?g[2]():!1,
VLOOKUP:g=>{if(g.length<3||g.length>4)X(1);let v=g[0]();if(v==null)X(4);let q=g[1].q;if(!q)X(1);let col=T(N(g[2]())),ap=g[3]?B(g[3]()):!0;if(col<1)X(1);if(col>q[2]-q[0]+1)X(2);let k=LKP(v,CELLS([q[0],q[1],q[0],q[3]],1),ap?1:0);return k<0?X(4):VAL(q[0]+col-1,q[1]+k)},
INDEX:g=>{if(g.length<2||g.length>3)X(1);let q=g[0].q;if(!q)X(1);let r=T(N(g[1]())),c=g[2]?T(N(g[2]())):1;if(g.length==2&&q[1]==q[3]&&q[2]>q[0])[c,r]=[r,1];if(r<1||c<1)X(1);if(r>q[3]-q[1]+1||c>q[2]-q[0]+1)X(2);return VAL(q[0]+c-1,q[1]+r-1)},
MATCH:g=>{if(g.length<2||g.length>3)X(1);let v=g[0]();if(v==null)X(4);let q=g[1].q;if(!q)X(1);let t=g[2]?Math.sign(T(N(g[2]()))):1;if(q[1]!=q[3]&&q[0]!=q[2])X(4);let k=LKP(v,CELLS(q,1),t);return k<0?X(4):k+1},
CONCAT:g=>g.map(a=>(a.q?CELLS(a.q):[a()]).map(S).join('')).join(''),
LEFT:g=>SIDE(g,1),RIGHT:g=>SIDE(g,0),
LEN:g=>g.length==1?S(g[0]()).length:X(1),
DATE:g=>{if(g.length!=3)X(1);let[y,m,d]=g.map(a=>T(N(a())));if(y<1900||y>9999)X(5);let t=new Date(0);t.setUTCFullYear(y,m-1,d);let s=Math.round(t/864e5)+25569;return s<61||s>2958465?X(5):s},
YEAR:g=>DT(g,0),MONTH:g=>DT(g,1),DAY:g=>DT(g,2)
};
for(let f of fs){
let ts=f.raw.slice(1).match(/\d+(?:\.\d+)?|"(?:[^"]|"")*"|\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?(?![\w.(])|[A-Za-z_][\w.]*|<>|<=|>=|\S/g),i=0,ds=new Set();
let P=(l=4)=>{
if(l<0){
let u=()=>{
let t=ts[i++];
if(t=='+')return u();
if(t=='-'){let a=u();return()=>{let x=N(a());return x?-x:0}}
if(t=='('){let a=P();i++;return a}
if(t[0]=='"'){let v=t.slice(1,-1).replaceAll('""','"');return()=>v}
if(t[0]<='9'&&t[0]>='0'){let v=+t;return()=>v}
if(/^\$?[A-Z]\$?[1-9]\d{0,2}(?::|$)/.test(t)){
let[p,q]=t.replaceAll('$','').split(':'),a=C(p);
if(!q){let g=A.get(K(a[0],a[1]));if(g?.f)ds.add(g.k);let fn=()=>VAL(a[0],a[1]);fn.q=[a[0],a[1],a[0],a[1]];return fn}
let b=C(q),c1=Math.min(a[0],b[0]),r1=Math.min(a[1],b[1]),c2=Math.max(a[0],b[0]),r2=Math.max(a[1],b[1]);
for(let g of fs)if(g.c>=c1&&g.c<=c2&&g.r>=r1&&g.r<=r2)ds.add(g.k);
let fn=()=>X(1);fn.q=[c1,r1,c2,r2];return fn
}
let w=t.toUpperCase();
if(ts[i]=='('){
i++;let g=[];if(ts[i]!=')'){g.push(P());while(ts[i]==',')i++,g.push(P())}i++;
return()=>Object.hasOwn(FN,w)?FN[w](g):X(3)
}
return w=='TRUE'?()=>!0:w=='FALSE'?()=>!1:()=>X(3)
};
let a=u();while(ts[i]=='%'){i++;let b=a;a=()=>N(b())/100}return a
}
let a=P(l-1);
while(OPS[l].includes(ts[i])){
let op=ts[i++],x=a,y=P(l-1);
a=()=>op=='&'?S(x())+S(y()):'=<>'.includes(op[0])?op.includes((o=>o<0?'<':o>0?'>':'=')(ORD(x(),y()))):((p,q,r)=>{r=op=='+'?p+q:op=='-'?p-q:op=='*'?p*q:op=='/'?q?p/q:X(0):p||q>0?p**q:X(q?0:5);return isFinite(r)?r:X(5)})(N(x()),N(y()))
}
return a
};
f.fn=P();D.set(f.k,[...ds])
}
let circ=new Set();
for(let f of fs){
let seen=new Set(),q=[...D.get(f.k)];
while(q.length){let x=q.pop();if(x==f.k){circ.add(f.k);break}if(!seen.has(x)){seen.add(x);for(let y of D.get(x))q.push(y)}}
}
M(`${O}/${id}`,{recursive:!0});
W(`${O}/${id}/values.txt`,fs.map(f=>{let v=CV(f.c,f.r);return`${f.ref}\t${v?.e?v.e:typeof v=='boolean'?v?'TRUE':'FALSE':typeof v=='string'?JSON.stringify(v):v?v:0}\n`}).join(''))
}
