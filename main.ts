import fs from'fs';
let{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env,TR='TRUE',FA='FALSE',U=Math.trunc,H=e=>{throw e},
K='DIV/0!,VALUE!,REF!,NAME?,N/A,NUM!,CIRC!'.split(',').map(e=>({e:'#'+e})),E=i=>H(K[i]),CMP='= <> < > <= >='.split(' '),
TOK=/\s*(?:(\d+(?:\.\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z]\$?[1-9]\d{0,2})(?![\w.(])|([A-Za-z_][\w.]*)|(<>|<=|>=|\S))/g,
at=s=>(s=s.replaceAll('$',''),[s.charCodeAt()-64,+s.slice(1)]),fin=x=>x-x==0?x:E(5),T=v=>v===null?3:v?.e?4:'nsb'.indexOf((typeof v)[0]),
P=(s,r)=>{
let t=[...s.matchAll(TOK)],i=0,op=v=>t[i]?.[5]==v,b=(n,o)=>()=>{let a=n();for(;t[i]&&o.includes(t[i][5]);)a=[6,t[i++][5],a,n()];return a},
p=(m=t[i++],e,w,a=[])=>{if(m[1])return[0,+m[1]];if(m[2])return[0,m[2].slice(1,-1).replaceAll('""','"')];
if(m[3]){let[x,y]=at(m[3]),z=op(':'),[u,v]=z?(i++,at(t[i++][3])):[x,y];return r.push(e=[x<u?x:u,y<v?y:v,x>u?x:u,y>v?y:v]),[2,e,!z]}
if(m[4]){w=m[4].toUpperCase();if(!op('('))return w==TR||w==FA?[0,w==TR]:[1];for(i++;!op(')');op(',')&&i++)a.push(c());return i++,[5,w,a]}
return e=c(),i++,e},u=()=>op('-')||op('+')?[3,t[i++][5],u()]:p(),q=()=>{let a=u();for(;op('%');i++)a=[4,a];return a},c=['^','*/','+-','&',CMP].reduce(b,q);return c()};
for(let d of fs.readdirSync(I).sort()){
let m=[],M=[],u=x=>{try{return V(x.a)??0}catch(e){return e}},g=(c,r,x=m[r*32+c])=>x?x.v??=u(x):null,w=(c,r,v=g(c,r))=>v?.e?H(v):v;
for(let l of fs.readFileSync(`${I}/${d}/workbook.txt`,'utf8').split('\n'))if(l){let[n,s]=l.split('\t'),[c,r]=at(n),x;m[r*32+c]=s[0]=='='?(M.push(x={n,c,r,q:[]}),x.a=P(s.slice(1),x.q),x):{v:s[0]=="'"?s.slice(1):s==TR?!0:s==FA?!1:/^-?\d+(\.\d+)?$/.test(s)?+s||0:s}}
for(let f of M)f.d=M.filter(g=>f.q.some(([a,b,c,e])=>g.c>=a&&g.c<=c&&g.r>=b&&g.r<=e));
for(let f of M){let s=new Set(f.d);for(let x of s)for(let y of x.d)s.add(y);s.has(f)&&(f.v=K[6])}
let N=v=>!T(v)?v:v===null?0:T(v)==2?+v:(v=/^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/.exec(v))?v[2]?+v[1]/100:+v[1]:E(1),
S=v=>v===null?'':T(v)==1?v:T(v)==2?v?TR:FA:v?+v.toPrecision(15)+'':'0',B=v=>T(v)==2?v:v===null?!1:!T(v)?!!v:(v=v.toUpperCase())==TR?!0:v==FA?!1:E(1),
W=(a,b)=>(a===null&&(a=[0,'',!1,0][T(b)]),b===null&&(b=[0,'',!1][T(a)]),T(a)-T(b)||(T(a)==1?(a=a.toLowerCase())<(b=b.toLowerCase())?-1:+(a>b):a-b)),
R=n=>n[0]==2&&n[1],Z=n=>U(N(V(n))),C=(a,l,h=l)=>(a.length<l||a.length>h)&&E(1),h=a=>[V(a[0])??E(4),R(a[1])||E(1)],
A=([a,b,c,e],fn=w,o=[])=>{for(let r=b;r<=e;r++)for(let k=a;k<=c;k++)o.push(fn(k,r));return o},G=x=>fin(x.reduce((s,y)=>s+y,0)),
L=(a,o=[],q)=>{for(let n of a)if(q=R(n))for(let v of A(q))!T(v)&&o.push(v);else o.push(N(V(n)));return o},
Q=(v,l,t,f=-1)=>{for(let k=0;k<l.length;k++){let x=l[k],o;if(T(x)==T(v)){o=W(x,v);if(!t){if(!o)return k}else if(t*o<=0)f=k;else break}}return f},
X=s=>a=>{let x=L(a),u=x[0]??0;for(let y of x)if(y*s>u*s)u=y;return u},Y=l=>(a,t=(C(a,1,2),S(V(a[0]))),n=a[1]?Z(a[1]):1)=>n<0?E(1):l?t.slice(0,n):n?t.slice(-n):'',
D=k=>(a,n=(C(a,1),U(N(V(a[0])))))=>n<61||n>2958465?E(5):+new Date((n-25569)*864e5).toISOString().split(/\D/)[k],
I_=(q,r,c)=>r<1||c<1?E(1):r>q[3]-q[1]+1||c>q[2]-q[0]+1?E(2):w(q[0]+c-1,q[1]+r-1),
F={SUM:a=>G(L(a)),AVERAGE:(a,x=L(a))=>x.length?fin(G(x)/x.length):E(0),MIN:X(-1),MAX:X(1),
COUNT:(a,n=0,q)=>{for(let x of a)if(q=R(x))for(let v of A(q,g))!T(v)&&n++;else try{let v=V(x);T(v)<3&&(T(v)!=1||(N(v),1))&&n++}catch{}return n},
IF:a=>(C(a,2,3),B(V(a[0]))?V(a[1]):a[2]?V(a[2]):!1),
VLOOKUP:(a,k)=>{C(a,3,4);let[v,q]=h(a),c=Z(a[2]),p=a[3]?B(V(a[3])):!0;return c<1?E(1):c>q[2]-q[0]+1?E(2):(k=Q(v,A([q[0],q[1],q[0],q[3]],g),+p))<0?E(4):w(q[0]+c-1,q[1]+k)},
INDEX:a=>{C(a,2,3);let q=R(a[0])||E(1),r=Z(a[1]);return a[2]?I_(q,r,Z(a[2])):q[1]==q[3]&&q[2]>q[0]?I_(q,1,r):I_(q,r,1)},
MATCH:(a,k)=>{C(a,2,3);let[v,q]=h(a),t=a[2]?Math.sign(Z(a[2])):1;return q[1]!=q[3]&&q[0]!=q[2]||(k=Q(v,A(q,g),t))<0?E(4):k+1},
CONCAT:(a,q)=>a.map(x=>(q=R(x))?A(q).map(S).join(''):S(V(x))).join(''),LEFT:Y(1),RIGHT:Y(0),LEN:a=>(C(a,1),S(V(a[0])).length),
DATE:a=>{C(a,3);let[y,o,e]=a.map(Z),s=new Date(0).setUTCFullYear(y,o-1,e)/864e5+25569;return y<1900||y>9999||!(s>=61&&s<=2958465)?E(5):s},YEAR:D(0),MONTH:D(1),DAY:D(2)},
V=([k,a,b,c],i,o,x)=>!k?a:k==1?E(3):k==2?b?w(a[0],a[1]):E(1):k==3?a=='+'?V(b):-N(V(b))||0:k==4?N(V(a))/100:k==5?F[a]?F[a](b):E(3):a=='&'?S(V(b))+S(V(c)):(i=CMP.indexOf(a))>=0?(o=W(V(b),V(c)),[!o,!!o,o<0,o>0,o<=0,o>=0][i]):(x=N(V(b)),b=N(V(c)),fin(a=='+'?x+b:a=='-'?x-b:a=='*'?x*b:a=='/'?b?x/b:E(0):!x&&b<=0?E(b?0:5):x**b)),
J=v=>v?.e||(T(v)==1?JSON.stringify(v):T(v)==2?v?TR:FA:(v||0)+'');
fs.mkdirSync(`${O}/${d}`,{recursive:!0});fs.writeFileSync(`${O}/${d}/values.txt`,M.map(f=>`${f.n}\t${J(g(f.c,f.r))}\n`).join(''))}
