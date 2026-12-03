import{readFileSync as read,writeFileSync as write,mkdirSync as mkdir,readdirSync as list}from'node:fs';
const I=process.env.MAKEFUN_INPUT_DIR||'/input',O=process.env.MAKEFUN_OUTPUT_DIR||'/output';
const E=s=>({e:'#'+s}),bad=x=>x&&typeof x==='object',V=()=>E('VALUE!'),N=()=>E('NUM!');
function num(x){
if(bad(x))return x;if(x===null)return 0;if(typeof x!=='string')return +x;
let m=/^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\s*(%?)\s*$/i.exec(x);return m?+m[1]/(m[2]?100:1):V()
}
function str(x){return bad(x)?x:x===null?'':typeof x==='boolean'?x?'TRUE':'FALSE':typeof x==='number'?String(Number(x.toPrecision(15))):x}
function bool(x){return bad(x)?x:x===null?false:typeof x==='boolean'?x:typeof x==='number'?x!==0:/^true$/i.test(x)?true:/^false$/i.test(x)?false:V()}
const kind=x=>typeof x==='number'?0:typeof x==='string'?1:2;
function cmp(a,b){
if(a===null&&b===null)return 0;if(a===null)a=[0,'',false][kind(b)];
if(b===null)b=[0,'',false][kind(a)];let d=kind(a)-kind(b);if(d)return Math.sign(d);
if(typeof a==='string'){a=a.toLowerCase();b=b.toLowerCase()}return a<b?-1:a>b?1:0
}
function parse(s){
let ts=s.match(/\s*(?:\d+(?:\.\d+)?|"(?:[^"]|"")*"|\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?(?![A-Za-z0-9_.(])|[A-Za-z_][A-Za-z0-9_.]*|<>|<=|>=|[-+*/^&=<>%(),])/g).map(x=>x.trim()),i=0;
function atom(){
let t=ts[i++];if(t==='('){let a=expr(1);i++;return a}if(/^\d/.test(t))return ['v',+t];
if(t[0]==='"')return ['v',t.slice(1,-1).replaceAll('""','"')];
if(/^\$?[A-Z]\$?\d/.test(t)){let [a,b]=t.replaceAll('$','').split(':').map(x=>[x.charCodeAt(0)-64,+x.slice(1)]),r=!!b;b||=a;return ['r',Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[0],b[0]),Math.max(a[1],b[1]),r]}
t=t.toUpperCase();if(ts[i]==='('){i++;let a=[];if(ts[i]!==')')for(;;){a.push(expr(1));if(ts[i]!==',')break;i++}i++;return ['f',t,a]}
return t==='TRUE'||t==='FALSE'?['v',t==='TRUE']:['n']
}
function prefix(){if(ts[i]==='+'||ts[i]==='-'){let op=ts[i++];return ['u',op,prefix()]}return atom()}
function expr(min){let a=prefix();while(ts[i]==='%'){i++;a=['u','%',a]}let p={'=':1,'<>':1,'<':1,'>':1,'<=':1,'>=':1,'&':2,'+':3,'-':3,'*':4,'/':4,'^':5};while(p[ts[i]]>=min&&p[ts[i]]){let op=ts[i++];a=['b',op,a,expr(p[op]+1)]}return a}
return expr(1)
}
for(let id of list(I)){
let cells={},fs=[];for(let line of read(`${I}/${id}/workbook.txt`,'utf8').split('\n')){if(!line)continue;let [r,s]=line.split('\t'),f=s[0]==='=';let x={r,t:f?parse(s.slice(1)):null,v:f?undefined:s[0]==="'"?s.slice(1):s==='TRUE'?true:s==='FALSE'?false:/^-?\d+(\.\d+)?$/.test(s)?+s:s};cells[r]=x;if(f)fs.push(x)}
const key=(c,r)=>String.fromCharCode(c+64)+r,rect=n=>n[0]==='r'?n:null;
function refs(n,out){
if(n[0]==='r'){for(let x of fs){let c=x.r.charCodeAt(0)-64,r=+x.r.slice(1);if(c>=n[1]&&c<=n[3]&&r>=n[2]&&r<=n[4])out.add(x)}}
else if(n[0]==='b'){refs(n[2],out);refs(n[3],out)}else if(n[0]==='u')refs(n[2],out);else if(n[0]==='f')for(let x of n[2])refs(x,out)
}
for(let x of fs){x.deps=new Set;refs(x.t,x.deps)}
for(let k of fs)for(let x of fs)if(x.deps.has(k))for(let y of k.deps)x.deps.add(y);for(let x of fs)if(x.deps.has(x))x.v=E('CIRC!');
function cell(c,r){let x=cells[key(c,r)];if(!x)return null;if(x.v===undefined){let v=ev(x.t);x.v=v===null?0:v}return x.v}
function rg(q){let a=[];for(let r=q[2];r<=q[4];r++)for(let c=q[1];c<=q[3];c++)a.push(cell(c,r));return a}
function find(v,a,t){let k=-1;for(let i=0;i<a.length;i++){let x=a[i];if(x===null||bad(x)||kind(x)!==kind(v))continue;let d=cmp(x,v);if(!t){if(!d)return i}else if(t>0?d<=0:d>=0)k=i;else break}return k}
function ev(n){
let k=n[0];if(k==='v')return n[1];if(k==='n')return E('NAME?');if(k==='r')return n[5]?V():cell(n[1],n[2]);
if(k==='u'){let x=ev(n[2]);if(n[1]==='+')return x;x=num(x);return bad(x)?x:n[1]==='%'?x/100:-x}
if(k==='b'){
let a=ev(n[2]),b=ev(n[3]),op=n[1];if(op==='&'){a=str(a);if(bad(a))return a;b=str(b);return bad(b)?b:a+b}
if('= <> < > <= >='.split(' ').includes(op)){if(bad(a))return a;if(bad(b))return b;let d=cmp(a,b);return [d===0,d!==0,d<0,d>0,d<=0,d>=0]['= <> < > <= >='.split(' ').indexOf(op)]}
a=num(a);if(bad(a))return a;b=num(b);if(bad(b))return b;if(a===0&&op==='^'&&!b)return N();if(!b&&op==='/'||!a&&op==='^'&&b<0)return E('DIV/0!');
let x=op==='+'?a+b:op==='-'?a-b:op==='*'?a*b:op==='/'?a/b:a**b;return isFinite(x)?x:N()
}
let f=n[1],args=n[2],len=args.length,ok=(a,b)=>len>=a&&len<=b,at=i=>ev(args[i]),int=i=>{let x=num(at(i));return bad(x)?x:Math.trunc(x)};
if(f==='IF'){if(!ok(2,3))return V();let x=bool(at(0));return bad(x)?x:x?at(1):len===3?at(2):false}
if('SUM AVERAGE MIN MAX COUNT CONCAT'.split(' ').includes(f)){
let xs=[];for(let a of args){let q=rect(a);for(let x of q?rg(q):[ev(a)]){
if(f==='COUNT'){if(q?kind(x)===0:x!==null&&!bad(num(x)))xs.push(1)}
else if(f==='CONCAT'){x=str(x);if(bad(x))return x;xs.push(x)}else if(q){if(bad(x))return x;if(kind(x)===0)xs.push(x)}else{x=num(x);if(bad(x))return x;xs.push(x)}
}}
if(f==='COUNT')return xs.length;if(f==='CONCAT')return xs.join('');if(f==='AVERAGE'&&!xs.length)return E('DIV/0!');
if(f==='MIN'||f==='MAX')return xs.length?Math[f==='MIN'?'min':'max'](...xs):0;
let s=xs.reduce((a,b)=>a+b,0);if(f==='AVERAGE')s/=xs.length;return isFinite(s)?s:N()
}
if(f==='INDEX'){
if(!ok(2,3))return V();let q=rect(args[0]);if(!q)return V();let r=int(1);if(bad(r))return r;let c=1;
if(len===3){c=int(2);if(bad(c))return c}else if(q[2]===q[4]&&q[3]>q[1]){c=r;r=1}
return r<1||c<1?V():r>q[4]-q[2]+1||c>q[3]-q[1]+1?E('REF!'):cell(q[1]+c-1,q[2]+r-1)
}
let lookup=f==='VLOOKUP';if(f==='MATCH'||lookup){
if(!ok(lookup?3:2,lookup?4:3))return V();let x=at(0);if(bad(x))return x;if(x===null)return E('N/A');let q=rect(args[1]);if(!q)return V();let t=1,c=1;
if(lookup){c=int(2);if(bad(c))return c;if(len===4){t=bool(at(3));if(bad(t))return t;t=+t}if(c<1)return V();if(c>q[3]-q[1]+1)return E('REF!')}
else{if(len===3){t=int(2);if(bad(t))return t;t=Math.sign(t)}if(q[1]!==q[3]&&q[2]!==q[4])return E('N/A')}
let i=find(x,rg(lookup?['r',q[1],q[2],q[1],q[4]]:q),t);return i<0?E('N/A'):lookup?cell(q[1]+c-1,q[2]+i):i+1
}
if(f==='LEFT'||f==='RIGHT'||f==='LEN'){
if(!ok(1,f==='LEN'?1:2))return V();let s=str(at(0));if(bad(s))return s;if(f==='LEN')return s.length;let n=len===2?int(1):1;
if(bad(n))return n;return n<0?V():f==='LEFT'?s.slice(0,n):n?s.slice(-n):''
}
if(f==='DATE'){
if(!ok(3,3))return V();let a=[];for(let i=0;i<3;i++){let x=int(i);if(bad(x))return x;a.push(x)}if(a[0]<1900||a[0]>9999)return N();
let s=Date.UTC(a[0],a[1]-1,a[2])/86400000+25569;return !(s>=61&&s<=2958465)?N():s
}
if('YEAR MONTH DAY'.split(' ').includes(f)){
if(!ok(1,1))return V();let x=num(at(0));if(bad(x))return x;x=Math.floor(x);if(x<61||x>2958465)return N();let d=new Date((x-25569)*86400000);return f==='YEAR'?d.getUTCFullYear():f==='MONTH'?d.getUTCMonth()+1:d.getUTCDate()
}
return E('NAME?')
}
let out=fs.map(x=>{let v=cell(x.r.charCodeAt(0)-64,+x.r.slice(1));return x.r+'\t'+(bad(v)?v.e:typeof v==='string'?JSON.stringify(v):typeof v==='boolean'?v?'TRUE':'FALSE':String(v))+'\n'}).join('');
mkdir(`${O}/${id}`,{recursive:true});write(`${O}/${id}/values.txt`,out)
}
