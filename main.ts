R=require('fs');({MAKEFUN_INPUT_DIR:h='/input',MAKEFUN_OUTPUT_DIR:j='/output'}=process.env)
X=(e=0)=>{throw e}
Y=f=>{try{return f()}catch(e){return[e]}}
N=v=>v-v==0?v:X(1)
n=v=>v?.big?/^\s*[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?\s*%?\s*$/i.test(v)?parseFloat(v)/100**/%/.test(v):X():+v||0
T=v=>v===+v?''+ +v.toPrecision(15):v===!!v?v?'TRUE':'FALSE':v??''
L=v=>v.toLowerCase?.()??v
c=(x,y)=>(x??=y?.constructor()??0,y??=x.constructor(),(a=(typeof y)[1])==(b=(typeof x)[1])&&(a=L(x),b=L(y)),(a>b)-(a<b))
B=v=>v?.big?!c(v,'true')||c(v,'false')&&X():!!v
I=v=>Math.trunc(n(v()))
Q=k=>k in C?C[k]:M[k]&&(C[k]=(J={},H(k,k))?[6]:Y(M[k]))
H=(x,v)=>W[x].some(w=>w==v||M[w]&&!J[w]&&H(w,v,J[w]=1))
g=k=>(k=Q(k))?.map?X(k[0]):k
W='IF INDEX MATCH VLOOKUP DATE LEFT RIGHT LEN YEAR MONTH DAY SUM AVERAGE MIN MAX COUNT CONCAT'.split` `
Z=[...'ABCDEFGHIJKLMNOPQRSTUVWXYZ']
F=[([c,t,e=_=>!1])=>(B(c())?t:e)(),
([x,r,c],o,l=x.r||X())=>(r=I(r),c=c?I(c):!l[1]&&l[0][1]?[r,r=1][0]:1,r<1|c<1?X():g(l[r-1]?.[c-1]??X(4))),
q=([v,x,k,t],o,l,f=-1)=>(v=v()??X(2),l=x.r||X(),k=k?I(k):1,(o>2?(t=!t||B(t()),k<1?X():l[0][k-1]??X(4),l.map(r=>r[0])):(t=k,l[1]&&l[0][1]&&X(2),x.s)).some((x,i)=>typeof(x=Q(x))==typeof v&&(x=c(x,v),x*t>0||(t||!x)&&(f=i,!t))),f<0?X(2):o>2?g(l[f][k-1]):f+1),q,
a=>([y,m,f]=a.map(I),y>1899&y<1e4&(f=Date.UTC(y,m-1,f)/864e5+25569)>60&f<2958466?f:X(1)),
q=([s,k],o)=>o>7?(s=n(s()))<61|s>=2958466?X(1):+new Date(((s|0)-25569)*864e5).toJSON().split(/\D/)[o-8]:(s=T(s()),k=k?I(k):1)<0?X():o>6?s.length:s.slice(...o>5?[-k||9e9]:[0,k]),q,q,q,q,q,
q=(a,o,l=a.flatMap(x=>x.s?x.s.map(g).filter(v=>v===+v):[n(x())]))=>o>12?l+''?Math[o>13?'max':'min'](...l):0:N(l.reduce((x,y)=>x+y,0))/(o<12||l.length||X(3)),q,q,q,
a=>a.flatMap(x=>x.s?x.s.map(Q).filter(v=>v===+v):!Y(_=>n(v=x())).map&v!=null?[1]:[]).length,
a=>a.flatMap(x=>x.s?x.s.map(g):[x()]).map(T).join``]
E=(m,a=U(),o=t[p],q='<>=&  +- */ ^'.indexOf(o?.[0])/3+1|0,b)=>q>m?(p++,b=E(q),E(m,q<2?_=>o.includes('<=>'[c(a(),b())+1]):q<3?_=>T(a())+T(b()):(x=n(a()),y=n(b()))=>N(o<'+'?x*y:o<'-'?x+y:o<'/'?x-y:o<'^'?y?x/y:X(3):x||y>0?x**y:X(y?3:1)))):a
P=a=>t[p]=='%'?P(_=>n(a())/100,p++):a
U=(a,o=t[p])=>o>'*'&o<'.'?(a=U(p++),_=>o<'-'?a():-n(a())):P(V())
O=(a=[])=>t[p++]==')'?a:O(t[p]==')'?a:[...a,E(0)])
z=/^\$?([A-Z])\$?([1-9]\d?\d?)$/
V=(w=t[p++],f,a,m=w.match(z),e,l,u=w.toUpperCase())=>w=='('?[E(0),p++][0]:w<'#'?_=>w.slice(1,-1).replace(/""/g,'"'):t[p]=='('?(f=W.indexOf(u),a=O(),_=>f<0?X(5):!(v=a.length)|v<'22233'[f]|v>'33343221111'[f]?X():F[f](a,f)):m?(e=t[p]==':'?t[++p,p++].match(z):m,l=[...Array(999)].flatMap((_,i)=>(++i-m[2])*(i-e[2])>0?[]:[Z.filter(c=>[m[1],c,e[1]].sort()[1]==c).map(c=>c+i)]),(f=_=>e==m?g(l+''):X()).r=l,D.push(...f.s=l.flat()),f):_=>u=='TRUE'|u=='FALSE'?u>'G':w<':'?+w:X(5)
for(d of R.readdirSync(h)){C={};M={};o=''
for([,k,f,a,s]of(R.readFileSync(h+`/${d}/workbook.txt`)+'').matchAll(/(.+)\t(=?)('?)(.*)/g))f?(t=s.match(/("[^"]*")+|[\w$.]+|[<>]=|<>|\S/g),p=0,W[k]=D=[],M[k]=E(0)):C[k]=a?s:s=='TRUE'||s!='FALSE'&&(/^-?\d+(\.\d+)?$/.test(s)?+s:s)
for(k in M)o+=`${k}\t${(y=Q(k))?.big?JSON.stringify(y):y?.map?'#VALUE! #NUM! #N/A #DIV/0! #REF! #NAME? #CIRC!'.split` `[y[0]]:T(y??0)}
`
R.mkdirSync(d=j+'/'+d,{recursive:!0,mode:493});R.writeFileSync(d+'/values.txt',o,{mode:420})}
