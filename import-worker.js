importScripts('./xlsx.full.min.js');
const X=XLSX;
const num=(s,c,i)=>{const a=s[c+i];if(!a||a.v===''||a.v==null)return null;return a.t==='n'&&Number.isFinite(a.v)?a.v:null};
const txt=(s,c,i)=>String(s[c+i]?.v??'').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').trim();
const day=v=>new Date((Math.floor(v)-25569)*86400000).toISOString().slice(0,10);
const clock=(s,c,i)=>{let n=num(s,c,i);if(n==null)return txt(s,c,i);let m=Math.round((n%1)*1440)%1440;return String(Math.floor(m/60)).padStart(2,'0')+':'+String(m%60).padStart(2,'0')};
function parse(buf,stat){
 const {Sheets:s}=X.read(buf,{type:'array',sheets:['Data','Wost Week','Nhập','EQM'],cellFormula:false,cellText:false,bookVBA:false});
 const a=s.Data,b=s['Nhập'],c=s.EQM,d=s['Wost Week'];
 if(!a||!b||!c||!d||!/^STT$/i.test(txt(a,'B',4))||!/time\s*loss/i.test(txt(a,'X',4))||!/^date$/i.test(txt(b,'D',4))||!/^CAPA/i.test(txt(c,'C',5)))throw Error('Sai mẫu Loss Time. Kiểm tra tiêu đề và các sheet Data, Nhập, EQM, Wost Week.');
 const year=num(d,'A',2),week=num(c,'G',3),events=[],input=[],remarks={},alerts=[];
 if(!Number.isInteger(year)||year<2020||year>2100||!Number.isInteger(week)||week<1||week>54)throw Error('Kiểm tra năm ở Wost Week!A2 và tuần ở EQM!G3.');
 const end=m=>X.utils.decode_range(m['!ref']).e.r+1;
 const val=(s,col,i)=>{const a=s[col+i];if(a?.t==='e'||(txt(s,col,i)&&num(s,col,i)==null))throw Error('Kiểm tra ô số '+col+i);return num(s,col,i)};
 for(let i=5;i<=end(a);i++){
  if(!txt(a,'I',i)&&!txt(a,'K',i))continue;
  const dt=val(a,'I',i),shift=txt(a,'O',i).toUpperCase(),line=txt(a,'K',i),loss=val(a,'X',i),time=val(a,'W',i);
  if(!dt||!line||!['A','C'].includes(shift)||loss==null||loss<0||time==null||time<0)throw Error('Kiểm tra sự cố trong Data, dòng '+i);
  events.push([txt(a,'B',i),day(dt),txt(a,'J',i),line,txt(a,'L',i),txt(a,'M',i),txt(a,'N',i),shift,txt(a,'Q',i),txt(a,'R',i),txt(a,'S',i),txt(a,'T',i),clock(a,'U',i),clock(a,'V',i),time,loss,...['Z','AA','AB','AC','AD','AE','AF'].map(k=>txt(a,k,i)),i]);
 }
 for(let i=5;i<=end(b);i++){
  const dt=val(b,'D',i);if(!dt)continue;
  const shift=txt(b,'E',i).toUpperCase(),t=val(b,'H',i),ln=val(b,'G',i),q=val(b,'I',i),uph=val(b,'J',i),target=val(b,'L',i);
  if(!shift&&!ln&&!q&&!t&&!target)continue;
  if(!['A','C'].includes(shift))throw Error('Kiểm tra ca trong Nhập, dòng '+i);
  if(t>24||t<0)alerts.push([day(dt),shift,i,t]);
  input.push([day(dt),shift,ln,t,q,uph,target]);
 }
 for(let i=5;i<=40;i++)if(txt(c,'O',i))remarks[i]=txt(c,'O',i);
 const cols=Array.from('FGHIJKLMN',k=>Array.from({length:36},(_,j)=>num(c,k,j+5)));
 const summary=Array.from({length:24},(_,i)=>Array.from('DEFGHIJKLMNOPQR',k=>num(d,k,i+9)));
 const lastEvent=events.map(r=>r[1]).sort().pop(),lastProd=input.filter(r=>r[4]>0||r[2]>0&&r[3]>0).map(r=>r[0]).sort().pop();
 if(!lastEvent||!lastProd||!events.length||!input.length||!lastProd.startsWith(year+'-'))throw Error('Thiếu dữ liệu sự cố hoặc sản lượng trong năm báo cáo.');
 const total=events.reduce((a,r)=>a+r[15],0),totalTime=events.reduce((a,r)=>a+r[14],0);
 const data={year,week,cols,remarks,alerts,lastEvent,lastProd,events,input,sourceWeek:num(d,'B',3),summary,saved:stat.mtime.toISOString()};
return {...data,version:'local'};
}
onmessage=async ({data:file})=>{
 try{postMessage({report:parse(await file.arrayBuffer(),{mtime:new Date(file.lastModified)})})}
 catch(e){postMessage({error:/^(Sai mẫu|Kiểm tra|Thiếu dữ liệu)/.test(e.message)?e.message:'Không đọc được file. Hãy kiểm tra định dạng, mật khẩu và lưu lại bằng Excel.'})}
};