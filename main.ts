let f=require('fs'),{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env,
E='#DIV/0! #VALUE! #REF! #NAME? #N/A #NUM! #CIRC!'.split(' '),
X=i=>{throw{e:E[i]}},J=x=>isFinite(x)?x:X(5),D0=n=>n<61||n>2958465?X(5):n,G=(g,a,b=a)=>(g.length<a||g.length>b)&&X(1),
N=v=>v+''===v?(m=/^\s*([+-]?(\d+\.?|\.\d)\d*(e[+-]?\d+)?)\s*(%?)\s*$/i.exec(v))?m[1]/(m[4]?100:1):X(1):+v,
U=a=>Math.trunc(N(a())),
S=v=>v==null?'':v===+v?v?''+ +v.toPrecision(15):'0':v===!!v?(''+v).toUpperCase():v,
B=v=>v+''===v?/^true$/i.test(v)?!0:/^false$/i.test(v)?!1:X(1):!!v,
K=v=>v===+v?0:v+''===v?1:2,
Q=(a,b)=>(a??b)==null?0:(a??=[0,'',!1][K(b)],b??=[0,'',!1][K(a)],K(a)-K(b)||(a+''===a&&(a=a.toLowerCase(),b=b.toLowerCase()),a<b?-1:a>b?1:0)),
OP=(o,x,y)=>o=='&'?S(x())+S(y()):'=<>'.includes(o[0])?o.includes((z=>z<0?'<':z>0?'>':'=')(Q(x(),y()))):((p,q)=>J(o=='+'?p+q:o=='-'?p-q:o=='*'?p*q:o=='/'?q?p/q:X(0):p||q>0?p**q:X(q?0:5)))(N(x()),N(y())),
PS='^ */ +- & =<>'.split(' '),
H=(p,q)=>{let a=p.charCodeAt(),b=+p.slice(1),c=q.charCodeAt(),d=+q.slice(1),o=[],r,x,w;a>c&&([a,c]=[c,a]);b>d&&([b,d]=[d,b]);for(r=b;r<=d;r++){for(w=[],x=a;x<=c;x++)w.push(String.fromCharCode(x)+r);o.push(w)}return o},m;
for(let d of f.readdirSync(I)){
let A={},F={},D={},
V=k=>{if(!(k in A)){if(!(k in F))return null;try{A[k]=F[k]()??0}catch(e){A[k]=e}}return A[k]},
W=k=>{let v=V(k);if(v?.e)throw v;return v},
M=g=>g.flatMap(a=>a.q?a.q.flat().map(W).filter(v=>v===+v):N(a())),
SM=g=>g.reduce((a,b)=>a+b,0),
L=(v,xs,t)=>{let r=-1,i=0,x,o;for(;i<xs.length;i++)if((x=xs[i])!=null&&!x.e&&K(x)==K(v)){o=Q(x,v);if(!t){if(!o)return i}else if(t*o<=0)r=i;else break}return r<0?X(4):r},
SD=(g,u)=>{G(g,1,2);let t=S(g[0]()),n=g[1]?U(g[1]):1;return n<0?X(1):u?t.slice(0,n):n?t.slice(-n):''},
DT=(g,k)=>(G(g,1),+new Date((D0(Math.floor(N(g[0]())))-25569)*864e5).toISOString().split(/\D/)[k]),
FN={__proto__:null,
SUM:g=>J(SM(M(g))),
AVERAGE:g=>(g=M(g)).length?J(SM(g)/g.length):X(0),
MIN:g=>(g=M(g)).length?Math.min(...g):0,
MAX:g=>(g=M(g)).length?Math.max(...g):0,
COUNT:g=>{let n=0,a,v;for(a of g)if(a.q)for(v of a.q.flat())n+=V(v)===+V(v);else try{n+=(v=a())!=null&&(N(v),1)}catch{}return n},
IF:g=>(G(g,2,3),B(g[0]())?g[1]():g[2]?g[2]():!1),
VLOOKUP:g=>{G(g,3,4);let v=g[0](),t=(v==null&&X(4),g[1].q||X(1)),c=U(g[2]),p=g[3]?B(g[3]()):1;return c<1?X(1):c>t[0].length?X(2):W(t[L(v,t.map(r=>V(r[0])),+p)][c-1])},
INDEX:g=>{G(g,2,3);let t=g[0].q||X(1),r=U(g[1]),c=g[2]?U(g[2]):1;!g[2]&&!t[1]&&t[0][1]&&([c,r]=[r,1]);return r<1||c<1?X(1):W(t[r-1]?.[c-1]||X(2))},
MATCH:g=>{G(g,2,3);let v=g[0](),t=(v==null&&X(4),g[1].q||X(1)),m=g[2]?Math.sign(U(g[2])):1;return t[1]&&t[0][1]?X(4):L(v,t.flat().map(V),m)+1},
CONCAT:g=>g.flatMap(a=>a.q?a.q.flat().map(W):a()).map(S).join(''),
LEFT:g=>SD(g,1),RIGHT:g=>SD(g),LEN:g=>(G(g,1),S(g[0]()).length),
DATE:g=>{G(g,3);let[y,m,d]=g.map(U);return y<1900||y>9999?X(5):D0(new Date(0).setUTCFullYear(y,m-1,d)/864e5+25569)},
YEAR:g=>DT(g,0),MONTH:g=>DT(g,1),DAY:g=>DT(g,2)};
for(let l of f.readFileSync(I+'/'+d+'/workbook.txt','utf8').split('\n'))if(l){let[p,w]=l.split('\t');w[0]=='='?F[p]=w.slice(1):A[p]=w[0]=="'"?w.slice(1):w=='TRUE'?!0:w=='FALSE'?!1:/^-?\d+(\.\d+)?$/.test(w)?+w:w}
for(let k in F){
let ts=F[k].match(/\d+(?:\.\d+)?|"(?:[^"]|"")*"|[$\w.]+|<>|<=|>=|\S/g),i=0,ds=[],
P=(l=4)=>{
let a,t,q,g;
if(l<0){
t=ts[i++];
if(t=='+')a=P(-1);
else if(t=='-'){let x=P(-1);a=()=>-N(x())||0}
else if(t=='(')a=P(),i++;
else if(t[0]=='"'){let x=t.slice(1,-1).replace(/""/g,'"');a=()=>x}
else if(t<'A'&&t>'/'){let x=+t;a=()=>x}
else if(ts[i]=='('){t=t.toUpperCase();i++;g=[];if(ts[i]!=')')do g.push(P());while(ts[i]==','&&++i);i++;a=()=>FN[t]?FN[t](g):X(3)}
else if(/^\$?[A-Z]\$?[1-9]\d{0,2}$/.test(t)){
q=ts[i]==':'&&(i++,ts[i++]);let p=t.replace(/\$/g,''),h=H(p,q?q.replace(/\$/g,''):p);
h.flat().map(j=>j in F&&ds.push(j));
a=q?()=>X(1):()=>W(p);a.q=h
}else t=t.toUpperCase(),a=t=='TRUE'?()=>!0:t=='FALSE'?()=>!1:()=>X(3);
while(ts[i]=='%')i++,a=(b=>()=>N(b())/100)(a);
return a
}
for(a=P(l-1);ts[i]&&PS[l].includes(ts[i][0]);){let o=ts[i++],x=a,y=P(l-1);a=()=>OP(o,x,y)}
return a
};
F[k]=P();D[k]=ds
}
for(let k in F){let s={},q=[...D[k]],y;while(y=q.pop())if(y==k){A[k]={e:E[6]};break}else if(!s[y])s[y]=1,q.push(...D[y])}
f.mkdirSync(O+'/'+d,{recursive:!0});
f.writeFileSync(O+'/'+d+'/values.txt',Object.keys(F).map(k=>{let v=V(k);return k+'\t'+(v?.e||(v+''===v?JSON.stringify(v):v===+v?v||0:S(v)))}).join('\n')+'\n')
}
