(()=>{
'use strict';
const $=(s,el=document)=>el.querySelector(s),$$=(s,el=document)=>[...el.querySelectorAll(s)],small=matchMedia('(max-width:850px)'),numbering=n=>Math.round(n).toLocaleString('ko-KR');
const icon=n=>n==='refresh'?'↻':'', mark=()=>'<i class="mark"></i>';
let cleanup=null;
// All merchants and performance data here are fictitious.
const merchants=["소담리빙", "모닝룸", "하루상점", "그린테이블"];
const feeds=[{"name": "네이버 GFA", "labels": ["광고 계정", "총 비용", "전환 매출"], "sheets": [{"month": 6, "file": "naver-gfa-06.xlsx", "rows": [["모닝룸", 180000, 540000], ["소담리빙", 320000, 960000], ["그린테이블", 270000, 1270000], ["하루상점", 190000, 573000]]}, {"month": 5, "file": "naver-gfa-05.xlsx", "rows": [["하루상점", 208000, 522000], ["그린테이블", 288000, 1202000], ["소담리빙", 338000, 943000], ["모닝룸", 198000, 506000]]}]}, {"name": "네이버 검색광고", "labels": ["광고주명", "총비용", "구매금액"], "sheets": [{"month": 6, "file": "naver-search-06.xlsx", "rows": [["하루상점", 620000, 2900000], ["그린테이블", 451000, 970000], ["모닝룸", 220000, 910000], ["소담리빙", 540000, 2160000]]}, {"month": 5, "file": "naver-search-05.xlsx", "rows": [["소담리빙", 567000, 2143000], ["모닝룸", 247000, 876000], ["그린테이블", 478000, 902000], ["하루상점", 647000, 2849000]]}]}, {"name": "카카오모먼트", "labels": ["광고계정명", "비용", "구매 전환 가치"], "sheets": [{"month": 6, "file": "kakao-moment-06.xlsx", "rows": [["소담리빙", 280000, 700000], ["하루상점", 138000, 240000], ["모닝룸", 312000, 700000], ["그린테이블", 194000, 530000]]}, {"month": 5, "file": "kakao-moment-05.xlsx", "rows": [["그린테이블", 230000, 462000], ["모닝룸", 348000, 666000], ["하루상점", 174000, 189000], ["소담리빙", 316000, 683000]]}]}, {"name": "카카오 키워드", "labels": ["계정명", "광고비", "전환금액"], "sheets": [{"month": 6, "file": "kakao-keyword-06.xlsx", "rows": [["그린테이블", 305000, 1220000], ["모닝룸", 110000, 285000], ["소담리빙", 160000, 480000], ["하루상점", 215000, 643000]]}, {"month": 5, "file": "kakao-keyword-05.xlsx", "rows": [["하루상점", 260000, 592000], ["소담리빙", 205000, 463000], ["모닝룸", 155000, 251000], ["그린테이블", 350000, 1152000]]}]}];
'use strict';
// Local simulations: changing sections preserves the working sets in this tab.
const htmlText=value=>String(value).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const optionsFor=(list,sel=0)=>list.map((v,i)=>`<option value="${i}" ${i===sel?'selected':''}>${htmlText(v)}</option>`).join('');
const pick=(id,name,list,sel=0)=>`<label class="sl">${name}<select id="${id}" aria-label="${name}">${optionsFor(list,sel)}</select></label>`;
const pair=(n,amount)=>`<div><small>${n}</small><strong>${amount}</strong></div>`;
const money=v=>numbering(v)+'원';
const rate=(cost,sales)=>cost?numbering(100*sales/cost)+'%':'—';
const toDigits=v=>String(v).replace(/[^0-9]/g,'').slice(0,10);
const systemFile=(name,text,type='text/plain;charset=utf-8')=>{
 const a=document.createElement('a'),url=URL.createObjectURL(new Blob(['\ufeff',text],{type}));
 a.href=url;a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);
};
const badgeIcon=i=>`<i class="publisher ${i<2?'nv':'kk'}">${i<2?'N':'K'}</i>`;
// The eight local XLSX fixtures use one worksheet and a shared string table.
// Read just those XML members. For older browsers keep the same generated rows.
const workbooks=new Map();
async function openWorkbook(file,labels){
 if(workbooks.has(file.file))return workbooks.get(file.file);
 const req=await fetch('assets/example/'+file.file);
 if(!req.ok)throw Error('workbook unavailable');
 const data=await req.arrayBuffer(),dv=new DataView(data),decoder=new TextDecoder();
 const read=(p,len)=>decoder.decode(new Uint8Array(data,p,len));
 const xmls={};
 for(let p=0;p+30<data.byteLength&&dv.getUint32(p,true)===0x04034b50;){
  const count=dv.getUint32(p+18,true),size=dv.getUint16(p+26,true),method=dv.getUint16(p+8,true);
  const name=read(p+30,size);
  const offset=p+30+size+dv.getUint16(p+28,true);
  p=offset+count;
  if(!['xl/sharedStrings.xml','xl/worksheets/sheet1.xml'].includes(name))continue;
  let xml;
  if(method===8){
   const stream=new Blob([data.slice(offset,p)]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
   xml=await new Response(stream).text();
  }else if(method===0)xml=read(offset,count);else throw Error('unsupported zip');
  xmls[name]=new DOMParser().parseFromString(xml,'application/xml');
 }
 const strings=Array.from(xmls['xl/sharedStrings.xml'].getElementsByTagName('si'),v=>v.textContent);
 const grid=Array.from(xmls['xl/worksheets/sheet1.xml'].getElementsByTagName('row')).slice(0,5).map(r=>
   Array.from(r.getElementsByTagName('c'),cell=>{
    const val=cell.getElementsByTagName('v')[0].textContent;
    return cell.getAttribute('t')==='s'?strings[Number(val)]:Number(val);
   }));
 if(JSON.stringify(grid)!==JSON.stringify([labels,...file.rows]))throw Error('fixture mismatch');
 workbooks.set(file.file,grid.slice(1));
 return grid.slice(1);
}


const manualStates=new Map();
let targetAccount=0,targetPeriod=0;
function monthlyDesk(root){
 let s,clockId,loadId=0;
 function init(reset=false){
  const key=targetAccount+'-'+targetPeriod;
  if(reset||!manualStates.has(key))manualStates.set(key,{
   view:0,provider:-1,month:targetPeriod,open:null,files:new Set(),clip:null,
   values:feeds.map(()=>['','']),provenance:feeds.map(()=>null),downloads:0,inputs:0,
   times:[0,0],started:null,finished:[false,false],api:false,
  });
  s=manualStates.get(key);
 }
 const month=()=>feeds[0].sheets[targetPeriod].month;
 const client=()=>merchants[targetAccount];
 const actual=(i)=>feeds[i].sheets[targetPeriod].rows.find(x=>x[0]===client()).slice(1);
 const sum=rows=>rows.reduce(([a,b],r)=>[a+Number(r[0]),b+Number(r[1])],[0,0]);
 const displayTime=t=>(t/1000).toFixed(1)+'초';
 const pad=n=>String(n).padStart(2,'0');
 const stamp=t=>pad(Math.floor(t/60000))+':'+pad(Math.floor(t/1000)%60)+'.'+Math.floor(t/100)%10;
 function elapsed(i){return s.times[i]+(s.view===i&&s.started!==null?performance.now()-s.started:0)}
 function pause(){if(s.started!==null){s.times[s.view]=elapsed(s.view);s.started=null}}
 function start(){if(s.started===null&&!s.finished[s.view]&&!document.hidden)s.started=performance.now()}
 function visibility(){if(document.hidden)pause();else start()}
 function clock(){
  for(let i=0;i<2;i++){
   const el=$('[data-clock="'+i+'"]',root);
   if(!el)continue;
   el.textContent=stamp(elapsed(i));
   const status=s.finished[i]?'완료':i===s.view&&s.started!==null?'측정 중':s.times[i]?'일시 정지':'대기';
   const label=el.parentElement.querySelector('em');
   if(label.textContent!==status)label.textContent=status;
  }
 }
 function end(i){pause();s.finished[i]=true}
 function check(i){
  const pair=s.values[i],proof=s.provenance[i];
  if(pair.includes(''))return 'empty';
  if(proof&&(proof.i!==i||proof.m!==targetPeriod||proof.row[0]!==client()))return 'review';
  return pair.every((v,j)=>+v===actual(i)[j])?'ok':'review';
 }
 const count=()=>feeds.filter((c,i)=>check(i)==='ok').length;
 function top(){
  return `<div class="assignment">
   <div class="goal"><span class="tinyRed">이번 업무</span><b>${month()}월 ${client()}의 광고비와 매출을 모아 보세요.</b><small>광고 상품 4개 · 가상 실적 · 단위 원</small></div>
   <div class="scope">${pick('client','상점',merchants,targetAccount)}${pick('period','기간',['6월','5월'],targetPeriod)}
   <button class="restart" data-op="reset" aria-label="이 작업 초기화" title="이 작업 초기화">${icon('refresh',17)}</button></div>
   </div>
   <div class="methodBar">${['매체별 엑셀 취합','이경미 기획 · 자동 조회'].map((t,i)=>`<button data-op="method" data-id="${i}" aria-pressed="${i===s.view}"><span><b>${i?"AFTER":"BEFORE"}</b>${t}</span><span class="ticker"><em></em><time data-clock="${i}">00:00.0</time></span></button>`).join('')}</div>`;
 }
 function portals(){
  return `<div class="mediaTabs" role="group" aria-label="매체 관리자">${feeds.map((f,i)=>`<button data-op="media" data-id="${i}" aria-label="${f.name} 관리자" aria-pressed="${s.provider===i&&!s.open}">${badgeIcon(i)}<span>${['GFA','검색광고','모먼트','키워드'][i]}</span></button>`).join('')}</div>`;
 }
 function folder(){
  return `<div class="folder"><div class="folderTop"><b>받은 엑셀 · ${s.files.size}</b><small>${s.files.size?'파일을 눌러 다시 열기':''}</small></div><div class="fileList">${[...s.files].map(code=>{
   const [i,m]=code.split('-').map(Number),file=feeds[i].sheets[m];
   return `<button data-op="file" data-id="${code}" aria-pressed="${s.open===code}" title="${file.file}"><i>X</i>${['GFA','검색','모먼트','키워드'][i]} ${file.month}월</button>`;
  }).join('')}</div></div>`;
 }
 function manager(){
  if(s.provider<0)return `<div class="welcome"><div class="paperFiles" aria-hidden="true"><span>X</span><span>X</span><span>X</span></div><h3>먼저, 위에서 매체를 골라 보세요.</h3><p>각 관리자에서 엑셀을 받아 <b>${client()}</b> 행을 찾으세요.<br>행을 선택해 붙이거나 취합표로 끌어 놓으세요.</p></div>`;
  const i=s.provider,f=feeds[i],file=f.sheets[s.month];
  return `<div class="portal ${i<2?'naver':'kakao'}"><div class="portalTitle"><b>${badgeIcon(i)} ${f.name}</b><small>광고 관리 · 재구성</small></div>
   <div class="portalContent">
   <div class="srcRange"><strong>계정별 월간 실적</strong>${pick('sourceMonth','조회월',['6월','5월'],s.month)}</div>
   <div class="metrics">${pair('광고 계정',file.rows.length+'곳')}${pair('전체 광고비',money(sum(file.rows.map(row=>row.slice(1)))[0]))}</div>
   <div class="accounts">${file.rows.map(r=>r[0]).join('　·　')}</div>
   <button class="getSheet" data-op="get">${icon('download',17)} ${file.month}월 엑셀 받기</button>
   <a class="disk" href="assets/example/${file.file}" data-op="disk" download>XLSX 기기에 저장</a>
   <small>엑셀 받기를 누르면 이 화면에서 파일이 열립니다.</small>
   </div></div>`;
 }
 function sheet(){
  const [i,m]=s.open.split('-').map(Number),f=feeds[i],file=f.sheets[m];
  const rows=workbooks.get(file.file);
  return `<div class="excel"><div class="fileTop"><span>X　${file.file}</span><a href="assets/example/${file.file}" download>${icon('download',14)} 기기에 저장</a></div>
   <div class="xlRow xlHead"><i></i>${f.labels.map(t=>`<b>${t}</b>`).join('')}</div>
   ${(rows||file.rows).map((r,j)=>`<button type="button" draggable="false" data-row="${j}" data-op="select" class="xlRow" aria-label="${r[0]} 행 선택" aria-pressed="${s.clip?.code===s.open&&s.clip?.j===j}"><i>${j+2}</i><span>${r[0]}</span><span>${numbering(r[1])}</span><span>${numbering(r[2])}</span></button>`).join('')}
   <div class="sheetHelp"><span class="sheetStatus">${rows?'XLSX 원본':'저장된 예시'}</span>${s.clip?`<b>${s.clip.row[0]} 행 복사됨</b> · 보고서의 매체를 골라 붙여넣으세요.`:`<b>${client()}</b> 행을 선택하거나 취합표로 끌어 보세요.`}</div>
   </div>`;
 }
 function manual(){
  return `<div class="splitWork">
   <div class="source"><div class="partTitle"><b>매체 관리자</b><span>원본</span></div>${portals()}${s.open?sheet():manager()}${folder()}</div>
   <div class="target"><div class="partTitle"><b>${client()} · ${month()}월 취합표</b><span id="filled"></span></div>
   <div class="workGrid workHead"><b>매체</b><b>광고비</b><b>매출</b><b>대조</b></div>
   ${feeds.map((f,i)=>`<div class="workGrid inputRow" data-dest="${i}"><span>${['네이버 GFA','네이버 검색','카카오모먼트','카카오 키워드'][i]}</span>${s.values[i].map((v,j)=>`<input type="text" inputmode="numeric" autocomplete="off" data-col="${j}" placeholder="—" aria-label="${f.name} ${j?'매출':'광고비'}" value="${v===''?'':numbering(v)}">`).join('')}<button data-op="paste" data-id="${i}" aria-label="${f.name} 행에 붙여넣기"></button></div>`).join('')}
   <div class="sheetFoot" aria-live="polite"></div><div class="manualStats"></div>
   <div class="smallNote">직접 입력하거나 엑셀에서 광고비와 매출 두 칸을 복사해 붙여넣어도 됩니다.</div></div></div>`;
 }
 function totals(t,partial=false){
  return `<div class="sumBand">${pair(partial?'입력 광고비':'총 광고비',money(t[0]))}${pair(partial?'입력 매출':'총 매출',money(t[1]))}${pair('ROAS',rate(...t))}</div>`;
 }
 function auto(){
  const rows=feeds.map((f,i)=>actual(i));
  return `<div class="integrated">
   <div class="apiTop">${mark('make')}<b>애드디렉터</b><span>광고주별 통합 조회 · 체험용</span></div>
   <div class="apiMain">
    <div class="query"><div><strong>${client()}　·　${month()}월</strong><small>네이버 GFA · 네이버 검색광고 · 카카오모먼트 · 카카오 키워드</small></div><button data-op="fetch">${s.api?'다시 조회':'실적 한 번에 조회'}</button></div>
    ${s.api?`<div class="autoOutput">${totals(sum(rows))}
     <div class="dataRows"><div><span>연동된 광고 상품</span><span>광고비</span><span>매출</span><span>ROAS</span></div>${rows.map(([c,r],i)=>`<div><span>${badgeIcon(i)}${feeds[i].name}</span><b>${numbering(c)}</b><b>${numbering(r)}</b><b>${rate(c,r)}</b></div>`).join('')}</div>
     <div class="apiBottom"><span>엑셀 다운로드 없이 네 상품의 실적을 한 번에 모았습니다.</span><button data-op="save">${icon('download',15)} 통합표 CSV</button></div></div>`:
     `<div class="apiBlank">${icon('chart',38)}<h3>상점과 기간만 정하면 됩니다.</h3><p>각 매체의 API를 연결해 엑셀을 내려받고 상점별로 취합하는 과정을 줄였습니다.</p></div>`}
   </div></div>`;
 }
 function comparison(){
  const ready=s.finished[0]&&s.finished[1];
  return `<div class="compareBox ${ready?'ready':''}"><div>
   <strong>${ready?'두 방식의 합계 일치 · 시간 차이 '+displayTime(Math.abs(s.times[0]-s.times[1])):s.finished[0]?'이제 같은 상점을 애드디렉터에서 조회해 보세요.':s.api?'같은 실적을 직접 모아 차이를 비교해 보세요.':'두 방식은 같은 상점, 같은 달의 자료를 씁니다.'}</strong>
   <span>${ready?`직접 취합　엑셀 ${s.downloads}회 · ${displayTime(s.times[0])}<br>통합 조회　엑셀 0회 · ${displayTime(s.times[1])}`:'방식을 바꿔도 취합표는 남습니다. 각 방식으로 작업한 시간을 따로 잽니다.'}</span>
   <small>표시된 시간은 이 화면에서 직접 체험한 기록입니다.</small>
   </div><button class="outlineBtn" data-op="method" data-id="${1-s.view}">${s.view?'수작업으로 비교':'자동 수집으로 비교'}</button></div>`;
 }
 function update(){
  const n=count();
  if(n===4&&!s.finished[0])end(0);
  if(n!==4&&s.finished[0]){s.finished[0]=false;start()}
  $('#filled',root).textContent=n+' / 4 일치';
  $$('.inputRow',root).forEach((el,i)=>{
   const flag=check(i);el.dataset.flag=flag;
   const b=$('button',el);
   b.disabled=!s.clip;b.textContent=s.clip?'붙이기':flag==='ok'?'✓':flag==='review'?'확인':'·';
  });
  const bad=feeds.findIndex((_,i)=>check(i)==='review'),p=s.provenance[bad];
  $('.sheetFoot',root).textContent=n===4?'네 상품의 실적을 모두 확인했습니다.':bad>=0?feeds[bad].name+' · '+(p?feeds[p.i].sheets[p.m].month+'월 '+feeds[p.i].name+'의 '+p.row[0]+' 행입니다. 다시 대조해 보세요.':'원본의 금액을 다시 확인하세요.'):s.clip?'복사한 행을 넣을 매체의 ‘붙이기’를 누르세요.':'매체별 원본을 보고 광고비와 매출을 채우세요.';
  $('.manualStats',root).innerHTML=totals(sum(s.values),n!==4)+`<div class="fileDetail">엑셀 ${s.downloads}회 수신 · 행 붙여넣기 ${s.inputs}회</div>`;
  $('.compareBox',root).outerHTML=comparison();clock();
 }
 function draw(){
  root.innerHTML=`<section class="reportRoom">${top()}${s.view?auto():manual()}${comparison()}</section>`;
  if(!s.view)update();clock();
 }
 function grab(j){
  if(!s.open)return;
  const [i,m]=s.open.split('-').map(Number);
  s.clip={i,m,row:(workbooks.get(feeds[i].sheets[m].file)||feeds[i].sheets[m].rows)[j],code:s.open,j};
 }
 function paste(i){
  if(!s.clip)return;
  s.values[i]=s.clip.row.slice(1).map(String);
  s.provenance[i]=s.clip;s.clip=null;s.inputs++;draw();
  if(s.finished[0])$('.compareBox',root).scrollIntoView({block:'nearest'});
  else if(small.matches)$('.mediaTabs',root).scrollIntoView({block:'nearest'});
 }
 function switchMode(i){
  if(s.view===i)return;
  pause();s.view=i;
  start();
  draw();$('.methodBar',root).scrollIntoView({block:'nearest'});
 }
 root.onclick=async e=>{
  const el=e.target.closest('[data-op]');if(!el)return;
  const op=el.dataset.op,i=+el.dataset.id;
  const current=++loadId;
  if(op==='method'){switchMode(i);return}
  if(op==='reset'){pause();init(true);start();draw();return}
  if(op==='save'){
   const raw=feeds.map((x,j)=>[x.name,...actual(j)]);
   systemFile('통합실적_'+client()+'_'+month()+'월.csv',[['매체','광고비','매출'],...raw,['합계',...sum(raw.map(r=>r.slice(1)))]].map(a=>a.join(',')).join('\r\n'),'text/csv;charset=utf-8');return;
  }
  start();
  if(op==='media'){s.open=null;s.provider=i;s.clip=null}
  if(op==='file'){s.open=el.dataset.id;s.clip=null}
  if(op==='get'||op==='disk'){
   const f=feeds[s.provider],file=f.sheets[s.month];
   if(op==='get'){el.disabled=true;el.textContent='엑셀 여는 중…'}
   try{await openWorkbook(file,f.labels)}
   catch{ /* The local mirror is also available when offline. */ }
   if(current!==loadId||!root.isConnected)return;
   s.open=s.provider+'-'+s.month;s.files.add(s.open);s.downloads++;s.clip=null;
  }
  if(op==='select'){grab(+el.dataset.row);draw();const target=$('[data-row="'+el.dataset.row+'"]',root);target.focus({preventScroll:true});if(small.matches)$('.inputRow',root).scrollIntoView({block:'center'});return}
  if(op==='paste'){paste(i);return}
  if(op==='fetch'){s.api=true;draw();if(!s.finished[1])end(1);draw();return}
  draw();
 };
 root.onchange=e=>{
  const target=e.target;++loadId;
  if(target.id==='sourceMonth'){start();s.month=+target.value;draw();return}
  if(target.id==='period'||target.id==='client'){
   const mode=s.view;pause();
   if(target.id==='period')targetPeriod=+target.value;else targetAccount=+target.value;
   init();s.view=mode;start();draw();
  }
 };
 root.oninput=e=>{
  const el=e.target;if(!el.hasAttribute('data-col'))return;
  start();const i=+el.closest('[data-dest]').dataset.dest;
  s.values[i][+el.dataset.col]=el.value=toDigits(el.value);s.provenance[i]=null;update();
 };
 root.onfocusin=e=>{if(e.target.hasAttribute('data-col')){start();e.target.select()}};
 root.onfocusout=e=>{const el=e.target;if(el.hasAttribute('data-col')&&el.value)el.value=numbering(+toDigits(el.value))};
 root.oncopy=e=>{if(s.clip&&e.target.closest('[data-row]')){e.clipboardData.setData('text/plain',s.clip.row.slice(1).join('\t'));e.preventDefault()}};
 root.onpaste=e=>{
  const el=e.target;if(!el.hasAttribute('data-col'))return;
  const lines=e.clipboardData.getData('text/plain').trim().split(/\r?\n/);
  const dest=+el.closest('[data-dest]').dataset.dest,offset=+el.dataset.col;
  e.preventDefault();start();
  for(let j=0;j<Math.min(4-dest,lines.length);j++){
   let values=lines[j].split('\t');if(values.length>2)values=values.slice(-2);
   values.slice(0,2-offset).forEach((v,k)=>s.values[dest+j][k+offset]=toDigits(v));s.provenance[dest+j]=null;s.inputs++;
  }
  s.clip=null;draw();
 };
 // Pointer capture keeps the row in hand across inputs and buttons.
 let drag=null;
 function release(){
  if(!drag)return;
  drag.target?.classList.remove('over');drag.ghost?.remove();
  root.classList.remove('dragging');drag=null;
 }
 root.onpointerdown=e=>{
  const row=e.target.closest('[data-row]');
  if(!row||e.button!==0||e.pointerType==='touch'||!e.isPrimary)return;
  drag={p:e.pointerId,x:e.clientX,y:e.clientY,row,j:+row.dataset.row};
  row.setPointerCapture(e.pointerId);
 };
 function destination(e){return document.elementFromPoint(e.clientX,e.clientY)?.closest('.inputRow')}
 root.onpointermove=e=>{
  if(!drag||drag.p!==e.pointerId)return;
  if(!drag.ghost&&Math.hypot(e.clientX-drag.x,e.clientY-drag.y)<5)return;
  if(!drag.ghost){
   drag.ghost=document.createElement('div');drag.ghost.className='dragSheet';
   drag.ghost.textContent=$$('span',drag.row).map(n=>n.textContent).join('　');
   root.append(drag.ghost);root.classList.add('dragging');
  }
  drag.ghost.style.left=Math.max(2,Math.min(e.clientX+10,window.innerWidth-drag.ghost.offsetWidth-6))+'px';
  drag.ghost.style.top=e.clientY+12+'px';
  drag.target?.classList.remove('over');drag.target=destination(e);drag.target?.classList.add('over');
 };
 root.onpointerup=e=>{
  if(!drag||e.pointerId!==drag.p)return;
  const {j,ghost}=drag,target=destination(e);
  release();
  if(ghost&&target){grab(j);paste(+target.dataset.dest)}
 };
 root.onpointercancel=root.onlostpointercapture=release;

 init();start();draw();
 clockId=setInterval(clock,100);document.addEventListener('visibilitychange',visibility);
 cleanup=()=>{pause();clearInterval(clockId);document.removeEventListener('visibilitychange',visibility);++loadId;release();root.onpointerdown=root.onpointerup=root.onpointermove=root.onpointercancel=root.onlostpointercapture=null};
}

const callout=(t)=>`<div class="note">${t}</div>`;
const switchButtons=(items,active,label)=>`<div class="choices" role="group" aria-label="${label}">${items.map((n,i)=>`<button type="button" data-choice="${i}" aria-pressed="${i===active}">${n}</button>`).join('')}</div>`;
function peerReport(root){
 const fields=['광고 효과','매출','방문자','구매자'],units=['%','만 원','명','명'],sectors=['패션 의류','뷰티','식품','리빙'],grades=['VIP','상','중','하'];
 let metric=0,sector=0,tier=2,auto=true;
 const mine=[320,3400,18500,600],checks=new Set();
 const sets=Array.from({length:32},(_,j)=>{const x=j*11%32;return {name:'몰 '+String(j+1).padStart(2,'0'),sector:x%4,tier:Math.floor(x/4)%4,part:Math.floor(x/16)}});
 function series(d){
  const scale=[320,3650,18700,590][metric]*[1,.82,1.17,1.09][d.sector]*(metric?[5,2.4,1,.45]:[1.13,.96,1,.89])[d.tier];
  return Array.from({length:6},(_,j)=>Math.round(scale*(.81+.04*j+.12*Math.sin(2.1*j+(d.sector+1)*3.3+(d.tier+1)*1.65+metric)+(d.part?.064:-.064))));
 }
 function draw(){
  root.innerHTML=`<div class="brief"><b>같은 조건의 쇼핑몰 두 곳을 찾아 평균을 구해 보세요.</b><p>업종과 전월 매출 등급을 정하세요. 원본에서 직접 고를 때와 애드디렉터가 골라 줄 때의 결과를 비교합니다.</p></div>
  <div class="flexTools">${pick('sector','업종',sectors,sector)}${pick('tier','전월 매출 등급',grades,tier)}</div>${group(fields,metric)}
  ${switchButtons(['원본에서 직접 선별','애드디렉터 자동 선별'],+auto,'선별 방식')}
  <div id="pickSummary"></div>
  ${auto?'':`<div class="peerRows">${sets.map((r,j)=>`<label><input type="checkbox" value="${j}" ${checks.has(j)?'checked':''}><span>${r.name}</span><span>${sectors[r.sector]}</span><span>${grades[r.tier]}</span><b>${numbering(series(r)[5])}${units[metric]}</b></label>`).join('')}</div>`}
  <div class="customPeer"><label>내 상점 ${fields[metric]} (${units[metric]})<input id="myMetric" type="text" inputmode="numeric" aria-label="내 상점 6월 실적" value="${mine[metric]}"></label><b id="gap" role="status"></b></div>
  <div class="graph"></div><p class="taskNote">직접 선별은 비교용 예시입니다. 실제 기능은 26개 업종과 매출 4등급을 기준으로 자동 그래프를 제공합니다.</p>`;
  onSelect(m=>{metric=m;draw()},root);recalc();
 }
 function recalc(){
  const match=r=>r.sector===sector&&r.tier===tier;
  const manual=sets.filter((r,j)=>checks.has(j)),active=auto?sets.filter(match):manual;
  const ok=manual.length===2&&manual.every(match);
  const desc=sectors[sector]+' · '+grades[tier]+' 등급';
  $('#pickSummary').textContent=desc+'　/　'+(auto?'자동 선별 '+active.map(x=>x.name).join(' · '):'직접 선택 '+manual.length+'곳')+(ok?'　✓ 두 방식 일치':!auto&&manual.some(x=>!match(x))?'　선택한 업종과 등급을 확인하세요.':'');
  if(!active.length){$('.graph').innerHTML='목록에서 두 곳을 선택하면 6개월 평균 그래프가 그려집니다.';$('#gap').textContent='';return}
  const data=Array.from({length:6},(_,i)=>Math.round(active.reduce((v,r)=>v+series(r)[i],0)/active.length));
  const low=Math.min(...data)*.94,high=Math.max(...data)*1.06;
  const xy=data.map((v,j)=>[28+j*68,130-(v-low)/(high-low)*102]);
  const path='M'+xy.map(([x,y])=>[x,y].join(',')).join(' L');
  const delta=Math.round((data[5]/data[4]-1)*1000)/10;
  $('.graph').innerHTML=`<div class="graphTop"><div><span>6월 평균 ${['ROAS','매출액','방문자 수','구매자 수'][metric]}</span><strong>${numbering(data[5])}${units[metric]}</strong></div><b>전월 대비 ${delta>0?'+':''}${delta}%</b></div>
   <svg viewBox="0 0 396 163" role="img" aria-label="${data.map((v,j)=>(j+1)+'월 '+numbering(v)+units[metric]).join(', ')}"><path d="${path} L368 134 L28 134Z" fill="#def0ff"/><path class="lineGraph" d="${path}" fill="none" stroke="#1762c5" stroke-linejoin="round" stroke-width="3.7" pathLength="1"/>
   ${xy.map(([x,y],j)=>`<circle cx="${x}" cy="${y}" r="5" fill="#fff" stroke="#196ad4" stroke-width="3"/><text x="${x}" y="${y-12}" text-anchor="middle" font-weight="600">${numbering(data[j])}</text><text x="${x}" y="155" text-anchor="middle">${j+1}월</text>`).join('')}</svg>`;
  const diff=Number(mine[metric])-data[5];
  $('#gap').textContent=mine[metric]===''?'비교할 실적을 입력하세요.':!diff?'선택한 평균과 같아요.':'선택한 평균보다 '+numbering(Math.abs(diff))+(metric===0?'%p':units[metric])+(diff>0?' 높아요.':' 낮아요.');
 }
 root.oninput=e=>{if(e.target.id==='myMetric'){mine[metric]=e.target.value=toDigits(e.target.value);recalc()}};
 root.onchange=e=>{
  const t=e.target;
  if(t.type==='checkbox'){if(t.checked)checks.add(+t.value);else checks.delete(+t.value);recalc()}
  if(t.id==='sector'||t.id==='tier'){sector=+$('#sector').value;tier=+$('#tier').value;checks.clear();draw()}
 };
 root.onclick=e=>{const b=e.target.closest('[data-choice]');if(b){auto=b.dataset.choice==='1';draw()}};
 draw();
}

function group(list,sel){return switchButtons(list,sel,'비교 지표').replaceAll('data-choice','data-metric')}
function onSelect(fn,root){$$('[data-metric]',root).forEach(b=>b.onclick=()=>fn(+b.dataset.metric))}
const desk=$('#desk'), host=$('#sim');
function clear(){cleanup?.();cleanup=null;host.replaceChildren()}
function overview(root){
 const short=['네이버 GFA','네이버 검색','카카오모먼트','카카오 키워드']
 const actions=['매체 열기','엑셀 받기','상점 선택','표에 붙이기']
 const data=feeds.map(f=>f.sheets[0].rows.find(r=>r[0]===merchants[0]))
 const total=data.reduce((n,r)=>n+r[2],0)
 root.innerHTML=`<div class="race">
 <div class="raceTop"><b>6월 소담리빙 · 광고 매출 집계</b><button id="restartDemo">다시 재생</button></div>
 <div class="tracks">${['BEFORE','AFTER'].map((name,i)=>`<section class="track"><div class="eyebrow"><span>${name}</span> ${i?'애드디렉터':'엑셀 취합'}</div><div class="big">${i?'1':'16'}<small>번</small></div>
 <p>${i?'네 상품의 실적을 한 번에 조회':'상품별 4단계를 네 번 반복'}</p>
 <div class="blocks">${Array.from({length:i?1:16},()=>'<i></i>').join('')}</div>
 <div class="running"></div>
 <div class="figures">${short.map((n,j)=>`<div><span>${n}</span><b>—</b></div>`).join('')}</div>
 <div class="result"></div></section>`).join('')}</div>
 <div class="raceFoot"><p>체험 예시에서 상점·기간 선택 후 필요한 조작 횟수입니다.<br>재생 속도는 실제 업무 시간과 다릅니다.</p><button class="pill" id="practice">직접 해보기</button></div></div>`
 const tracks=$$('.track',root)
 let timer
 function render(step){
  tracks.forEach((el,i)=>{
   const n=i?(step?4:0):Math.floor(step/4)
   $$('.blocks i',el).forEach((b,j)=>b.classList.toggle('filled',j<step))
   $('.running',el).textContent=n===4?'집계 완료':i?'통합 조회 준비':short[n]+' · '+actions[step%4]
   $$('.figures b',el).forEach((b,j)=>b.textContent=j<n?money(data[j][2]):'—')
   $('.result',el).textContent=n===4?'매출 '+money(total):n+' / 4개 상품'
  })
 }
 function play(){
  clearInterval(timer)
  if(matchMedia('(prefers-reduced-motion: reduce)').matches){render(16);return}
  let step=0;render(step)
  timer=setInterval(()=>{render(++step);if(step===16)clearInterval(timer)},320)
 }
 $('#restartDemo').onclick=play
 $('#practice').onclick=()=>route(true)
 cleanup=()=>clearInterval(timer);play()
}
function route(practice=false){
 const page=location.hash.slice(1)
 clear()
 if(!['report','makeshop'].includes(page)){desk.close();return}
 if(dlg.open)dlg.close()
 if(!desk.open)desk.showModal()
 desk.scrollTop=0
 $$('.sections button').forEach(b=>b.setAttribute('aria-pressed',b.dataset.page===page))
 const monthly=page==='report'
 const live=monthly&&practice===true
 desk.classList.toggle('live',live)
 $('#heading').textContent=monthly?live?'직접 두 방식의 시간을 비교해 보세요.':'엑셀 네 개를 모으던 일을 한 번의 조회로.':'우리 상점은 같은 업종에서 어느 정도일까?'
 const root=document.createElement('div')
 if(live){
  const back=document.createElement('button')
  back.className='backDemo';back.textContent='과정 비교 다시 보기';back.onclick=()=>route();host.append(back)
 }
 host.append(root)
 if(live)monthlyDesk(root);else if(monthly)overview(root);else peerReport(root)
}
function leave(){history.replaceState(null,'',location.pathname+location.search);route()}
desk.addEventListener('click',e=>{
 if(e.target!==desk)return;
 const r=desk.getBoundingClientRect();
 if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)leave()
});
$('#exitDesk').onclick=leave;desk.oncancel=e=>{e.preventDefault();leave()};
$$('.sections button').forEach(b=>b.onclick=()=>{if(location.hash==='#'+b.dataset.page)route();else location.hash=b.dataset.page});
window.addEventListener('hashchange',route);route()
})();
