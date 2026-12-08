/* ============================================================================
   Báo cáo tiến độ sản xuất · THACO · app.js (bản 20261204b)
   Cần nạp trước: supabase-js 2 (CDN trong index.html) và config.js.
   Thư viện Excel (xlsx) và QR (qrcode-generator) tự tải khi cần (xem cuối file).
   Các phần chính (tìm theo tiêu đề “/* ---------- ” hoặc “/* ===== ”):
     Ô chọn có tìm kiếm · Phân trang · Quyền & đăng nhập · Đồng bộ tự động (sync_state)
     Bộ nhớ đệm trên máy (IndexedDB, tải phần thay đổi) · Nhập tiến độ (quét) · Chuyển giao & xác nhận
     Tạo BBGH · Scan kiểm tra · Tổng quan · Báo cáo tiến độ · Báo cáo đồng bộ · Lịch sử
     Lệnh & In QR · Nhân sự · Thiết lập · Mobile (thanh điều hướng dưới) · Thư viện tải khi cần
   Cấu trúc dữ liệu: SG_toan_bo_SQL.sql + supabase_patch_sg_v7.sql
   ============================================================================ */
/* Cấu hình lấy từ config.js (mỗi project Supabase một file config.js, app.js dùng chung) */
const CFG=window.APP_CONFIG||{};
const SUPABASE_URL=CFG.SUPABASE_URL,SUPABASE_KEY=CFG.SUPABASE_KEY;
// Supabase bắt buộc tài khoản có dạng email. Người dùng chỉ gõ mã nhân viên, phần đuôi này được ghép tự động và không hiển thị.
const EMAIL_DOMAIN=CFG.EMAIL_DOMAIN||'@nhanvien.vn';
if(!SUPABASE_URL||!SUPABASE_KEY)alert('Thiếu config.js hoặc config.js chưa có SUPABASE_URL / SUPABASE_KEY');
/* ---------- Trạng thái kết nối: không làm việc offline, báo rõ khi mất mạng ---------- */
const NET={down:false};
const netFetch=(u,o)=>fetch(u,o).then(r=>{if(NET.down)netSet(false);return r},e=>{if(!(e&&e.name==='AbortError'))netSet(true);throw e});
const sb=supabase.createClient(SUPABASE_URL,SUPABASE_KEY,{global:{fetch:netFetch}});
const $=s=>document.querySelector(s),$$=s=>[...document.querySelectorAll(s)];
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const S={me:null,stages:[],items:[],P:{},users:[],cur:null,sel:new Set(),procs:[],sg:{list:[],map:{},sub:[],smap:{},base:{}},sgView:'*',sbView:'*',procOk:true,batch:[],mode:'one'};
const LS={get(k,d){try{const v=localStorage.getItem('tdsx.'+k);return v==null?d:JSON.parse(v)}catch(e){return d}},set(k,v){try{localStorage.setItem('tdsx.'+k,JSON.stringify(v))}catch(e){}}};
const toast=(m,e)=>{const t=$('#toast');t.textContent=m;t.className='on'+(e?' err':'');clearTimeout(t._t);t._t=setTimeout(()=>t.className='',2600)};
const fmt=n=>Number(n).toLocaleString('vi-VN');
const today=()=>new Date().toISOString().slice(0,10);
const dmy=d=>d?d.split('-').reverse().join('/'):'';
async function all(q){let o=[],f=0;for(;;){const{data,error}=await q().range(f,f+999);if(error)throw error;o=o.concat(data);if(data.length<1000)break;f+=1000}return o}

/* ---------- Ô chọn có tìm kiếm (một hoặc nhiều lựa chọn), bọc ngoài thẻ <select> ---------- */
const normTxt=t=>String(t||'').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/đ/gi,'d').toLowerCase();
let ddOpen=null;
const ddClose=()=>{if(ddOpen){ddOpen.w.classList.remove('open');ddOpen.btn.setAttribute('aria-expanded','false');ddOpen=null}};
const ddSee=(ls,c)=>{const a=c.offsetTop,b=a+c.offsetHeight;if(a<ls.scrollTop)ls.scrollTop=a-4;else if(b>ls.scrollTop+ls.clientHeight)ls.scrollTop=b-ls.clientHeight+4};
function enhanceSel(sel){
  if(!sel||sel._dd)return;const multi=sel.multiple,w=document.createElement('div');w.className='dd'+(multi?' multi':'');w.style.minWidth=sel.style.minWidth||'';
  w.innerHTML='<button type="button" class="dd-btn" aria-haspopup="listbox" aria-expanded="false"><span class="dd-lb"></span><i class="dd-car"></i></button><div class="dd-pn" role="listbox"><div class="dd-sr"><input type="text" class="dd-q" placeholder="Tìm kiếm…" autocomplete="off" spellcheck="false"></div><div class="dd-ls"></div><div class="dd-ft"></div></div>';
  sel.style.display='none';sel.insertAdjacentElement('afterend',w);sel._dd=w;
  const btn=w.querySelector('.dd-btn'),lb=w.querySelector('.dd-lb'),pn=w.querySelector('.dd-pn'),q=w.querySelector('.dd-q'),ls=w.querySelector('.dd-ls'),ft=w.querySelector('.dd-ft');
  let items=[],act=0;
  const label=()=>{const o=[...sel.selectedOptions],t=o.map(x=>x.textContent).join(', '),all=[...sel.options].filter(x=>x.value!=='').length;
    let sh=t;if(multi&&o.length){if(all>2&&o.length===all)sh='Tất cả ('+all+')';else if(t.length>26&&o.length>2)sh=o.slice(0,2).map(x=>x.textContent).join(', ')+' +'+(o.length-2)}
    lb.textContent=sh||sel.dataset.ph||'(chưa chọn)';
    lb.classList.toggle('ph',!t||(!multi&&o[0]&&o[0].value===''));btn.title=t;btn.disabled=sel.disabled};
  const d=Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype,'value');
  Object.defineProperty(sel,'value',{get(){return d.get.call(sel)},set(v){d.set.call(sel,v);label()},configurable:true});
  new MutationObserver(label).observe(sel,{childList:true,subtree:true,attributes:true,attributeFilter:['disabled','selected']});
  {const vis=()=>{w.style.display=sel.classList.contains('hide')?'none':''};vis();new MutationObserver(vis).observe(sel,{attributes:true,attributeFilter:['class']})}
  const draw=keep=>{const k=normTxt(q.value);items=[];let html='',grp=null,total=0;const st=ls.scrollTop;
    [...sel.children].forEach(ch=>{(ch.tagName==='OPTGROUP'?[...ch.children].map(o=>[o,ch.label]):[[ch,'']]).forEach(([o,g])=>{
      if(k&&!normTxt(o.textContent).includes(k))return;total++;if(items.length>=200)return;
      if(g!==grp){grp=g;if(g)html+=`<div class="dd-gh">${esc(g)}</div>`}
      items.push(o);html+=`<div class="dd-op${o.selected?' on':''}" data-i="${items.length-1}" role="option" aria-selected="${o.selected}"><span class="dd-ck"></span><span>${esc(o.textContent)}</span></div>`})});
    if(!keep)act=Math.max(0,items.findIndex(o=>o.selected));if(act>=items.length)act=0;
    ls.innerHTML=html||'<div class="dd-em">Không tìm thấy kết quả</div>';
    const cur=ls.querySelector(`[data-i="${act}"]`);if(cur){cur.classList.add('act');if(!keep)ddSee(ls,cur)}if(keep)ls.scrollTop=st;
    const nSel=[...sel.selectedOptions].filter(o=>o.value!=='').length;
    ft.innerHTML=multi?`<button type="button" data-a="all">Chọn tất cả</button><button type="button" data-a="none">Bỏ chọn</button><span class="sp"></span><span>Đã chọn ${nSel}</span>`:`<span>${total>items.length?`Hiển thị ${items.length}/${total}, gõ thêm để lọc`:`${total} kết quả`}</span>`};
  const fire=()=>sel.dispatchEvent(new Event('change',{bubbles:true}));
  const pick=o=>{if(!o)return;if(multi){o.selected=!o.selected;label();fire();draw(true)}else{sel.value=o.value;fire();ddClose();btn.focus()}};
  const place=()=>{const r=btn.getBoundingClientRect(),vv=window.visualViewport,VW=vv?vv.width:innerWidth,VH=vv?vv.height:innerHeight,OX=vv?vv.offsetLeft:0,OY=vv?vv.offsetTop:0,w2=Math.min(Math.max(r.width,280),VW-16);pn.style.width=w2+'px';
    pn.style.left=Math.max(OX+8,Math.min(r.left,OX+VW-w2-8))+'px';
    const room=Math.max(160,VH-(r.bottom-OY)-12),roomUp=Math.max(160,(r.top-OY)-12);pn.style.maxHeight='';const h=pn.offsetHeight,up=room<h&&roomUp>room;
    ls.style.maxHeight=Math.max(110,Math.min(260,(up?roomUp:room)-100))+'px';
    pn.style.top=up?'auto':(r.bottom+4)+'px';pn.style.bottom=up?(innerHeight-r.top+4)+'px':'auto'};
  const open=()=>{ddClose();w.classList.add('open');btn.setAttribute('aria-expanded','true');ddOpen={w,btn,pn,place};q.value='';draw();place();q.focus({preventScroll:true})};
  btn.onclick=e=>{e.preventDefault();w.classList.contains('open')?ddClose():open()};
  q.oninput=()=>{act=0;draw(true);act=0;draw(true)};
  q.onkeydown=e=>{const mv=n=>{act=Math.max(0,Math.min(items.length-1,act+n));ls.querySelectorAll('.act').forEach(x=>x.classList.remove('act'));const c=ls.querySelector(`[data-i="${act}"]`);if(c){c.classList.add('act');ddSee(ls,c)}};
    if(e.key==='ArrowDown'){e.preventDefault();mv(1)}else if(e.key==='ArrowUp'){e.preventDefault();mv(-1)}
    else if(e.key==='Enter'){e.preventDefault();pick(items[act])}else if(e.key==='Escape'){e.preventDefault();e.stopPropagation();ddClose();btn.focus()}else if(e.key==='Tab')ddClose()};
  ls.onclick=e=>{const o=e.target.closest('.dd-op');if(o)pick(items[+o.dataset.i])};
  ls.onmousemove=e=>{const o=e.target.closest('.dd-op');if(o&&+o.dataset.i!==act){ls.querySelectorAll('.act').forEach(x=>x.classList.remove('act'));act=+o.dataset.i;o.classList.add('act')}};
  ft.onclick=e=>{const b=e.target.closest('button[data-a]');if(!b)return;const k=normTxt(q.value);
    [...sel.options].forEach(o=>{if(o.value==='')return;if(k&&!normTxt(o.textContent).includes(k))return;o.selected=b.dataset.a==='all'});label();fire();draw(true)};
  label()}
document.addEventListener('mousedown',e=>{if(ddOpen&&!ddOpen.w.contains(e.target))ddClose()});
const ddTyping=()=>ddOpen&&ddOpen.pn.contains(document.activeElement);
addEventListener('scroll',e=>{if(ddOpen&&!ddOpen.pn.contains(e.target)&&!ddTyping())ddClose()},true);
addEventListener('resize',()=>{if(!ddOpen)return;if(ddTyping()){ddOpen.place&&ddOpen.place();return}ddClose()});
if(window.visualViewport)visualViewport.addEventListener('resize',()=>{if(ddOpen&&ddOpen.place)ddOpen.place()});

/* ---------- Phân trang dùng chung (trong máy khách): thanh dưới bảng, số dòng/trang nhớ theo từng bảng ---------- */
const PG={},PGN=[25,50,100,200];
const pgS=k=>PG[k]||(PG[k]={p:1,n:PGN.includes(+LS.get('pgn.'+k,50))?+LS.get('pgn.'+k,50):50,sig:null});
function pgPage(k,arr,sig){const s=pgS(k);if(sig!==undefined&&s.sig!==sig){s.sig=sig;s.p=1}const pages=Math.max(1,Math.ceil(arr.length/s.n));if(s.p>pages)s.p=pages;return{rows:arr.slice((s.p-1)*s.n,s.p*s.n),off:(s.p-1)*s.n}}
const pgHide=k=>{const h=$('#pg-'+k);if(h)h.classList.add('hide')};
function pgBar(k,tbl,total,redraw){const s=pgS(k),el=typeof tbl==='string'?$(tbl):tbl;if(!el)return;let h=$('#pg-'+k);
  if(!h){h=document.createElement('div');h.id='pg-'+k;h.className='pgb';(el.closest('.tw')||el).insertAdjacentElement('afterend',h)}
  if(total<=PGN[0]){h.classList.add('hide');h.innerHTML='';return}
  const pages=Math.max(1,Math.ceil(total/s.n)),a=(s.p-1)*s.n+1,b=Math.min(total,s.p*s.n);let btn='',prev=0;
  for(let i=1;i<=pages;i++)if(i===1||i===pages||Math.abs(i-s.p)<=2){if(i-prev>1)btn+='<span>…</span>';btn+=`<button data-p="${i}" class="${i===s.p?'on':''}" ${i===s.p?'aria-current="page"':''}>${i}</button>`;prev=i}
  h.classList.remove('hide');
  h.innerHTML=`<span>Hiển thị <b>${fmt(a)}–${fmt(b)}</b> / ${fmt(total)} dòng</span><span class="pgn"><button data-p="1" ${s.p<=1?'disabled':''} title="Trang đầu">«</button><button data-p="${s.p-1}" ${s.p<=1?'disabled':''} title="Trang trước">‹</button>${btn}<button data-p="${s.p+1}" ${s.p>=pages?'disabled':''} title="Trang sau">›</button><button data-p="${pages}" ${s.p>=pages?'disabled':''} title="Trang cuối">»</button></span><label>Dòng/trang<select>${PGN.map(n=>`<option ${n===s.n?'selected':''}>${n}</option>`).join('')}</select></label>`;
  h.onclick=e=>{const x=e.target.closest('button[data-p]');if(!x||x.disabled)return;s.p=+x.dataset.p;const w=el.closest('.tw');if(w)w.scrollTop=0;redraw()};
  h.querySelector('select').onchange=e=>{s.n=+e.target.value;s.p=1;LS.set('pgn.'+k,s.n);redraw()}}

/* ---------- Đăng nhập ---------- */
const DOM=EMAIL_DOMAIN;const uname=v=>{v=v.trim().toLowerCase().replace(/\s+/g,'');return v.includes('@')?v:v+DOM};
const MSG={'Invalid login credentials':'Sai mã nhân viên hoặc mật khẩu','User is banned':'Tài khoản đã bị khóa, vui lòng liên hệ quản trị viên'};
async function doLogin(){const b=$('#btnLogin'),er=$('#lgErr'),id=$('#em').value,pw=$('#pw').value;
  if(!id.trim()||!pw)return;er.classList.add('hide');b.disabled=true;b.textContent='Đang đăng nhập…';
  const{error}=await sb.auth.signInWithPassword({email:uname(id),password:pw});
  b.disabled=false;b.textContent='Đăng nhập';
  if(error){er.textContent=MSG[error.message]||('Lỗi: '+error.message);er.classList.remove('hide');return}
  window._def=(pw===id.trim());boot()}
$('#btnLogin').onclick=doLogin;
$('#pw').onkeydown=e=>{if(e.key==='Enter')doLogin()};
$('#em').onkeydown=e=>{if(e.key==='Enter')$('#pw').focus()};
$('#eye').onclick=()=>{const p=$('#pw'),h=p.type==='password';p.type=h?'text':'password';$('#eye').textContent=h?'Ẩn':'Hiện'};
function openPw(first){const h=$('#pwHint');h.style.color='var(--mute)';h.textContent=first?'Bạn đang dùng mật khẩu mặc định (trùng mã nhân viên). Nên đổi để bảo mật tài khoản.':'Nhập mật khẩu mới cho tài khoản của bạn.';$('#pw1').value=$('#pw2').value='';$('#pwDlg').showModal()}
$('#btnPw').onclick=()=>openPw(false);
$('#pwSkip').onclick=()=>$('#pwDlg').close();
$('#pwOk').onclick=async()=>{const h=$('#pwHint'),a=$('#pw1').value,err=m=>{h.style.color='var(--late)';h.textContent=m};
  if(a.length<6)return err('Mật khẩu tối thiểu 6 ký tự');if(a!==$('#pw2').value)return err('Hai mật khẩu chưa khớp');
  const{error}=await sb.auth.updateUser({password:a});if(error)return err(error.message);$('#pwDlg').close();toast('Đã đổi mật khẩu')};
$('#btnOut').onclick=async()=>{await sb.auth.signOut();location.reload()};

/* ---------- Phân quyền: tab truy cập + thao tác ---------- */
const ALL_TABS=[['scan','Nhập tiến độ'],['chk','Scan kiểm tra'],['rep','Báo cáo tiến độ'],['syn','Báo cáo đồng bộ'],['his','Lịch sử'],['data','Lệnh & In QR'],['usr','Nhân sự'],['set','Thiết lập']];
const ADMIN_ONLY=['usr','set'];
const ACTS={import:'Nhập lệnh sản xuất (Excel)',print:'In nhãn QR',delete:'Xóa lệnh đã chọn',bbgh:'Tạo BBGH'};
const DEF_TABS=['scan','chk','rep','syn','his'],DEF_ACTS={import:false,print:false,delete:false,bbgh:true};
function permsOf(u){const adm=u.role==='admin',p=u.perms&&typeof u.perms==='object'?u.perms:null;
  const tabs=adm?ALL_TABS.map(x=>x[0]):(p&&Array.isArray(p.tabs)?p.tabs:DEF_TABS).filter(t=>!ADMIN_ONLY.includes(t)&&ALL_TABS.some(x=>x[0]===t));
  const acts={...DEF_ACTS,...(p&&p.acts&&typeof p.acts==='object'?p.acts:{})};if(adm)Object.keys(acts).forEach(k=>acts[k]=true);
  // Phân quyền theo nhóm công đoạn: perms.groups = {<id nhóm>:{tabs,acts}}. Chưa gán nhóm nào = quyền theo vai trò như cũ.
  const groups={};if(!adm&&p&&p.groups&&typeof p.groups==='object')Object.entries(p.groups).forEach(([id,v])=>{if(!v||typeof v!=='object')return;
    groups[id]={tabs:(Array.isArray(v.tabs)?v.tabs:[]).filter(t=>!ADMIN_ONLY.includes(t)&&ALL_TABS.some(x=>x[0]===t)),acts:{...Object.fromEntries(Object.keys(ACTS).map(k=>[k,false])),...(v.acts&&typeof v.acts==='object'?v.acts:{})}}});
  const hasG=Object.keys(groups).length>0,explicit=(Array.isArray(u.stages)&&u.stages.length)||!!u.stage,roleOn=adm||!hasG||explicit;
  if(!hasG)return{tabs,acts,groups,racts:acts,rtabs:tabs,roleOn:true};
  const U={tabs:roleOn?tabs.slice():[],acts:roleOn?{...acts}:Object.fromEntries(Object.keys(ACTS).map(k=>[k,false]))};
  Object.values(groups).forEach(g=>{g.tabs.forEach(t=>{if(!U.tabs.includes(t))U.tabs.push(t)});Object.keys(ACTS).forEach(k=>{if(g.acts[k])U.acts[k]=true})});
  return{tabs:U.tabs,acts:U.acts,groups,racts:acts,rtabs:tabs,roleOn}}
const act=k=>!!S.perm&&!!S.perm.acts[k];
// quyền thao tác tại một công đoạn cụ thể: theo nhóm công đoạn của nó nếu nhân viên được gán nhóm đó, ngược lại theo vai trò
const actAt=(k,st)=>{if(S.me&&S.me.role==='admin')return true;if(!S.perm)return false;const id=subOf(st),g=id&&S.perm.groups&&S.perm.groups[id];
  return g?!!g.acts[k]:(S.perm.roleOn&&!!S.perm.racts[k])};
const bbAllowed=()=>!!S.me&&!!S.perm&&(S.me.role==='admin'||(myScope().some(x=>canBbStage(x)&&actAt('bbgh',x))));
const can=t=>t==='ovw'?!!S.me:t==='bb'?bbAllowed():(!!S.perm&&S.perm.tabs.includes(t));
const deny=w=>toast('Bạn chưa được cấp quyền '+w,'e');
// Chỉ công đoạn Kho (Kho THCK…) mới lập được biên bản giao nhận hàng
const stNorm=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/gi,'d').toLowerCase();
const canBbStage=s=>{const n=stNorm(s);return n.includes('giao hang')||/(^|[^a-z])kho([^a-z]|$)/.test(n)};
function syncBbBtn(){const b=$('#bBbgh');if(b)b.classList.toggle('hide',!(canBbStage(curStage())&&actAt('bbgh',curStage())))}
function applyPerms(){
  $$('.adm').forEach(e=>e.classList.toggle('hide',S.me.role!=='admin'));
  $$('nav button[data-t]').forEach(b=>b.classList.toggle('hide',!can(b.dataset.t)));
  $('#impCard').classList.toggle('hide',!act('import'));$('#rcvAssign').classList.toggle('hide',!act('import'));$('#prnOpts').classList.toggle('hide',!act('print'));$('#btnDel').classList.toggle('hide',!act('delete'));
  syncBbBtn()}
function goFirstTab(){const t=S.me?'ovw':(can('scan')?'scan':S.perm.tabs[0]);
  if(t)return switchTab(t);
  $$('main>section').forEach(x=>x.classList.add('hide'));$('#pageT').textContent='Chưa có quyền truy cập';toast('Tài khoản chưa được cấp quyền truy cập tab nào. Liên hệ quản trị viên.','e')}
function drawMe(){const me=S.me,nm=me.full_name||(me.email||'').split('@')[0]||'?';$('#me').innerHTML=`<span class="av">${esc(nm.trim().charAt(0).toUpperCase())}</span><span class="nm"><b>${esc(nm)}</b><small>${me.role==='admin'?'Quản trị viên':'Công đoạn: '+(stagesOf(me).map(esc).join(', ')||'chưa gán')}</small></span>`;$('#meSide').innerHTML=$('#me').innerHTML}
// Đồng bộ quyền/vai trò/công đoạn của chính mình từ máy chủ và áp dụng ngay cho mọi tab, nút bấm, bộ lọc
let permBusy=false;
async function refreshMe(quiet){
  if(permBusy||!S.me)return;permBusy=true;
  try{const{data:me,error}=await sb.from('profiles').select('*').eq('id',S.me.id).single();if(error||!me)return;
    if(me.locked){await sb.auth.signOut();location.reload();return}
    const sig=m=>JSON.stringify([m.role,m.stage,m.stages||null,m.perms||null]),chg=sig(me)!==sig(S.me),scopeChg=me.role!==S.me.role||JSON.stringify([me.stage,me.stages||null])!==JSON.stringify([S.me.stage,S.me.stages||null]);
    if(!chg)return;
    S.me=me;S.perm=permsOf(me);drawMe();applyPerms();
    if(scopeChg){S.batch=[];S.cur=null;S.sel=new Set();await loadAll();drawMe()}
    document.querySelectorAll('dialog[open]').forEach(d=>{if(d.id!=='permDlg'&&d.id!=='pwDlg')d.close()});
    if(!can(S.tab)||scopeChg)goFirstTab();else switchTab(S.tab);
    if(!quiet)toast('Quyền truy cập của bạn vừa được cập nhật','i')
  }catch(e){}finally{permBusy=false}}
/* ---------- Đồng bộ tự động: 30 phút kiểm tra một lần, chỉ tải lại khi máy chủ có thay đổi ----------
   Mỗi lần kiểm tra chỉ gửi vài truy vấn đếm/1 dòng (vài trăm byte) thay vì tải lại toàn bộ dữ liệu.
   Không kiểm tra khi ứng dụng đang ẩn; mở lại sau hơn 30 phút thì kiểm tra ngay. */
const SYNC_MS=Math.max(5,+CFG.SYNC_MINUTES||30)*60*1000;
const SY={t:0,sig:null,busy:false,off:new Set(),wait:null,err:false};
const syMissing=e=>/42703|42P01|42883|PGRST2|does not exist|column|relation|schema cache|function/i.test(String((e&&e.code)||'')+' '+String((e&&e.message)||''));
// SQL v7: một RPC trả phiên bản từng bảng + giờ máy chủ + hồ sơ của mình (vài trăm byte)
async function syState(){if(S.v7===false||!S.me)return null;
  const{data,error}=await sb.rpc('sync_state');
  if(error){if(syMissing(error)){S.v7=false;return null}throw error}
  S.v7=true;S.hoTrig=!!(data&&data.ho_trigger);S.lastSt=data;return data}
async function sySig(){
  {const st=await syState();if(st)return JSON.stringify([st.ver,st.me])}
  const cnt=(t,f)=>async()=>{let q=sb.from(t).select('*',{count:'exact',head:true});if(f)q=f(q);const{count,error}=await q;if(error)throw error;return count};
  const top=(t,c)=>async()=>{const{data,error}=await sb.from(t).select(c).order(c,{ascending:false,nullsFirst:false}).limit(1);if(error)throw error;return data&&data[0]?data[0][c]:''};
  // Khớp cấu trúc SQL hiện tại: items, handover chưa có updated_at; progress/handover dùng khóa chính id (có chỉ mục, rẻ hơn đếm cả bảng)
  const P=[['it',cnt('items')],['it_c',top('items','created_at')],['it_u',top('items','updated_at')],['st',cnt('stages')],['pg',top('progress','id')],
    ['ho',top('handover','id')],['ho_p',cnt('handover',q=>q.gt('pend',0))],['ho_r',cnt('handover',q=>q.gt('rcv_qty',0))],['ho_b',cnt('handover',q=>q.gt('bbable',0))],['ho_l',top('handover','last_at')],
    ['hs',cnt('lsx_history')],['cfg',top('app_settings','updated_at')],
    ['me',async()=>{const{data,error}=await sb.from('profiles').select('role,stage,stages,perms,locked').eq('id',S.me.id).single();if(error)throw error;return JSON.stringify(data)}]];
  const out=await Promise.all(P.filter(([k])=>!SY.off.has(k)).map(async([k,f])=>{try{return k+'='+(await f())}catch(e){if(syMissing(e)){SY.off.add(k);return''}throw e}}));
  return P.map(([k])=>out.find(x=>x.startsWith(k+'='))||'').join(';')}
function syUi(st){const b=$('#btnSync');if(!b)return;b.classList.toggle('busy',st==='busy');b.classList.toggle('new',!!SY.wait);b.classList.toggle('err',SY.err);
  const tm=SY.t?new Date(SY.t).toLocaleTimeString('vi-VN',{hour:'2-digit',minute:'2-digit'}):'';b.querySelector('.lb2').textContent=st==='busy'?'Đang đồng bộ…':SY.wait?'Có dữ liệu mới':tm?'Đồng bộ '+tm:'Đồng bộ';
  b.title=(SY.wait?'Có dữ liệu mới, sẽ cập nhật khi bạn đóng hộp thoại hoặc rời ô đang nhập. ':'')+(SY.err?'Lần kiểm tra trước bị lỗi mạng. ':'')+`Tự động kiểm tra thay đổi mỗi 30 phút${tm?' · lần cuối '+tm:''}. Bấm để đồng bộ ngay.`;b.setAttribute('aria-label',b.title)}
const syBusyUser=()=>{if(document.querySelector('dialog[open]')||ddOpen)return true;const a=document.activeElement;
  return !!(a&&a.matches&&a.matches('main input:not([type=checkbox]):not([type=radio]):not(.scanin),main textarea')&&a.value)};
async function syApply(){SY.wait=null;const y=scrollY;
  await refreshMe(true);await loadAll();try{if(!(S.v7&&S.lastSt&&S.hoVer===S.lastSt.ver.handover))await loadHo()}catch(e){}
  if(S.me&&can(S.tab))switchTab(S.tab);else goFirstTab();scrollTo(0,y);toast('Đã cập nhật dữ liệu mới từ máy chủ')}
async function syncCheck(force){if(SY.busy||!S.me)return;SY.busy=true;syUi('busy');
  try{try{await hoFlush()}catch(e){}
    const sig=await sySig();SY.t=Date.now();SY.err=false;const chg=SY.sig!==null&&sig!==SY.sig;SY.sig=sig;
    if(force||chg){if(!force&&syBusyUser())SY.wait=1;else await syApply()}}
  catch(e){SY.err=true;SY.t=Date.now()}finally{SY.busy=false;syUi()}}
let permTimer=null;
function startPermSync(){if(permTimer)return;SY.t=Date.now();sySig().then(g=>{SY.sig=g;syUi()}).catch(()=>{});
  const due=()=>!document.hidden&&Date.now()-SY.t>=SYNC_MS;
  permTimer=setInterval(()=>{if(SY.wait&&!syBusyUser())syApply().then(()=>syUi());else if(due())syncCheck()},60000);
  document.addEventListener('visibilitychange',()=>{if(due())syncCheck()});
  window.addEventListener('online',()=>{try{hoFlush()}catch(e){}if(due())syncCheck()});
  document.addEventListener('close',()=>{if(SY.wait)setTimeout(()=>{if(SY.wait&&!syBusyUser())syApply().then(()=>syUi())},300)},true);
  syUi()}
async function boot(){
  const{data:{session}}=await sb.auth.getSession();
  if(!session){$('#loginView').classList.remove('hide');$('#appView').classList.add('hide');return}
  $('#loginView').classList.add('hide');$('#appView').classList.remove('hide');
  try{
    const{data:me}=await sb.from('profiles').select('*').eq('id',session.user.id).single();S.me=me;S.stagesCol='stages' in me;if(me.locked){await sb.auth.signOut();location.reload();return}S.perm=permsOf(me);
    drawMe();applyPerms();
    await loadAll();drawMe();applyPerms();goFirstTab();startPermSync();if(window._def){window._def=false;openPw(true)}
  }catch(e){toast('Không tải được dữ liệu: '+e.message,'e')}
}
/* ---------- Bộ nhớ đệm trên máy (IndexedDB): giữ chi tiết + tiến độ, chỉ tải phần thay đổi (cần SQL v7) ----------
   Lần đầu tải đủ; các lần sau chỉ tải dòng có updated_at mới hơn mốc trước (lùi 5 phút cho an toàn) và các dòng đã xóa.
   Công đoạn đổi (thêm/xóa/đổi tên) hoặc bộ đệm quá 30 ngày: tải lại đủ. Chưa chạy SQL v7: tải đủ như cũ. */
const IDB=(()=>{let p=null;
  const open=()=>p=p||new Promise((ok,no)=>{try{const r=indexedDB.open('tdsx',1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)}catch(e){no(e)}});
  const tx=(m,f)=>open().then(db=>new Promise((ok,no)=>{const t=db.transaction('kv',m),q=f(t.objectStore('kv'));t.oncomplete=()=>ok(q&&q.result);t.onerror=t.onabort=()=>no(t.error)}));
  return{get:k=>tx('readonly',x=>x.get(k)).catch(()=>null),set:(k,v)=>tx('readwrite',x=>x.put(v,k)).catch(()=>null),del:k=>tx('readwrite',x=>x.delete(k)).catch(()=>null)}})();
const DC_V=2,ICOL=new Intl.Collator('vi',{numeric:true}),itemOrd=(a,b)=>ICOL.compare(String(a.lsx),String(b.lsx))||ICOL.compare(String(a.item_no),String(b.item_no));
const issAll=q=>all(()=>q(sb.from('item_stage_summary').select('item_id,stage,visit,qty')).order('item_id').order('stage').order('visit'));
async function loadData(st){
  if(!st){
    S.items=await all(()=>sb.from('items').select('*').order('lsx').order('item_no'));
    S.P={};try{const p=await all(()=>sb.from('v_progress_step').select('*'));p.forEach(r=>S.P[r.item_id+'|'+r.stage+'|'+(r.visit||1)]=+r.qty);S.stepOk=true}catch(e){S.stepOk=false;const p=await all(()=>sb.from('v_progress').select('*'));p.forEach(r=>S.P[r.item_id+'|'+r.stage+'|1']=+r.qty)}
    return}
  try{
    const key='dc:'+SUPABASE_URL+':'+S.me.id,sig=S.stages.join('\u0001'),now=st.now,V=st.ver||{};
    let c=await IDB.get(key);
    const ok=c&&c.v===DC_V&&c.sig===sig&&c.at&&c.ver&&Date.parse(now)-Date.parse(c.at)<30*864e5;
    if(ok){const since=new Date(Date.parse(c.at)-5*60e3).toISOString(),sameI=c.ver.items===V.items,sameP=c.ver.progress===V.progress;
      const[it,del,ps]=await Promise.all([
        sameI?[]:all(()=>sb.from('items').select('*').gt('updated_at',since).order('updated_at').order('id')),
        sameI?[]:all(()=>sb.from('sync_deleted').select('id').eq('tbl','items').gt('at',since).order('at')),
        sameP?[]:all(()=>sb.from('item_stage_summary').select('item_id,stage,visit,qty').gt('updated_at',since).order('updated_at').order('item_id').order('stage').order('visit'))]);
      if(it.length||del.length){const M=new Map(c.items.map(i=>[i.id,i]));it.forEach(i=>M.set(i.id,i));const gone=new Set(del.map(d=>String(d.id)));gone.forEach(id=>M.delete(id));
        c.items=[...M.values()].sort(itemOrd);if(gone.size)Object.keys(c.P).forEach(k=>{if(gone.has(k.slice(0,k.indexOf('|'))))delete c.P[k]})}
      ps.forEach(r=>{const k=r.item_id+'|'+r.stage+'|'+(r.visit||1);if(+r.qty>0)c.P[k]=+r.qty;else delete c.P[k]});
      S.dcLast={mode:'delta',items:it.length,del:del.length,prog:ps.length}}
    else{const[items,ps]=await Promise.all([all(()=>sb.from('items').select('*').order('lsx').order('item_no')),issAll(q=>q.gt('qty',0))]);
      c={v:DC_V,items:items.sort(itemOrd),P:{}};ps.forEach(r=>{c.P[r.item_id+'|'+r.stage+'|'+(r.visit||1)]=+r.qty});
      S.dcLast={mode:'full',items:items.length,prog:ps.length}}
    c.at=now;c.ver=V;c.sig=sig;
    S.items=c.items;S.P=Object.assign({},c.P);S.stepOk=true;IDB.set(key,c)}
  catch(e){if(syMissing(e)){S.v7=false;return loadData(null)}throw e}}
/* ---------- Khẩu hiệu (app_settings 'slogan'): soạn ở Thiết lập, chỉ hiện ở tab Nhập tiến độ, trống thì ẩn ---------- */
const SL_MAX=160;
function drawSlogan(){const t=String(S.slogan||'').trim();$('#sloganTx').textContent=t;$('#slogan').classList.toggle('hide',!t)}
async function loadSlogan(){try{const{data,error}=await sb.from('app_settings').select('value').eq('key','slogan').maybeSingle();if(error)throw error;
  S.slogan=data&&data.value&&typeof data.value.text==='string'?data.value.text:''}catch(e){S.slogan=S.slogan||''}
  drawSlogan();if(document.activeElement!==$('#slIn')){$('#slIn').value=S.slogan;slPreview()}}
function slPreview(){const t=$('#slIn').value.trim();$('#slPvTx').textContent=t||'(Trống: khẩu hiệu sẽ không hiển thị)';$('#slPv').classList.toggle('empty',!t);$('#slCnt').textContent=$('#slIn').value.length+'/'+SL_MAX}
async function saveSlogan(t){t=String(t||'').replace(/\s+\n/g,'\n').trim().slice(0,SL_MAX);
  $('#slSave').disabled=$('#slClr').disabled=true;
  const{error}=await sb.from('app_settings').upsert({key:'slogan',value:{text:t},updated_at:new Date().toISOString()});
  $('#slSave').disabled=$('#slClr').disabled=false;
  if(error)return toast('Chưa lưu được khẩu hiệu: '+error.message+(S.me&&S.me.role!=='admin'?' (chỉ quản trị viên được sửa)':''),'e');
  S.slogan=t;$('#slIn').value=t;slPreview();drawSlogan();toast(t?'Đã lưu khẩu hiệu':'Đã xóa khẩu hiệu, tab Nhập tiến độ sẽ không hiển thị')}
$('#slIn').addEventListener('input',slPreview);
$('#slSave').onclick=()=>saveSlogan($('#slIn').value);
$('#slClr').onclick=()=>{if(!S.slogan&&!$('#slIn').value.trim())return;if(confirm('Xóa khẩu hiệu? Tab Nhập tiến độ sẽ không còn hiển thị khẩu hiệu.'))saveSlogan('')};
async function loadAll(){
  loadSlogan();loadReminders();
  S.stages=(await all(()=>sb.from('stages').select('*').order('seq'))).map(s=>s.name);
  {let st=null;try{st=await syState()}catch(e){}await loadData(st)}
  try{S.procs=(await all(()=>sb.from('processes').select('*').order('seq').order('name'))).map(x=>({...x,stages:(Array.isArray(x.stages)?x.stages:[]).filter(s=>S.stages.includes(s))}));S.procOk=true}
  catch(e){S.procs=[];S.procOk=false}
  const opts=S.stages.map(s=>`<option>${esc(s)}</option>`).join('');
  $('#stageSel').innerHTML=myScope().map(x=>`<option>${esc(x)}</option>`).join('');{const keep=[...$('#pst').selectedOptions].map(o=>o.value);$('#pst').innerHTML=myScope().map(x=>`<option>${esc(x)}</option>`).join('');[...$('#pst').options].forEach(o=>{o.selected=keep.includes(o.value)})}
  const SC=myScope(),optsMy=SC.map(x=>`<option>${esc(x)}</option>`).join('');
  {const v=$('#chkStage').value;$('#chkStage').innerHTML=optsMy;$('#chkStage').value=SC.includes(v)?v:SC[0]}
  {const cur=[...$('#rsg').selectedOptions].map(o=>o.value);$('#rsg').innerHTML=optsMy;[...$('#rsg').options].forEach(o=>o.selected=cur.includes(o.value)&&SC.includes(o.value));$('#rsg')._dd&&$('#rsg').dispatchEvent(new Event('rebuild'));$('#rsg').classList.toggle('hide',S.me.role!=='admin'&&SC.length<2)}
  {const want=S.lastSt||LS.get('curSt',''),st=SC.includes(want)?want:(SC[0]||'');S.lastSt=st;$('#stageSel').value=st;
   $('#myStage').innerHTML=SC.length?(S.me.role==='admin'?'':(SC.length>1?'':stChip(SC[0]))):'<span style="color:var(--late)">(chưa được gán)</span>';
   $('#stageSel').classList.toggle('hide',SC.length<2)}
  if(S.me.role!=='admin'){if(![...$('#pst').selectedOptions].length&&SC[0])$('#pst').value=SC[0];$('#pst').disabled=false}else $('#pst').disabled=false;
  await loadUnits();await loadSg();await loadLbl();hoFlush();loadHo();
  if(!S.stepOk&&S.items.some(i=>Array.isArray(i.steps)&&i.steps.length&&hasMulti(i))&&!S.warnStep){S.warnStep=1;toast('Có chi tiết đi qua một công đoạn nhiều lần: cần chạy supabase_patch_steps.sql để ghi nhận từng lần','e')}
}
function switchTab(t){if(!can(t)){t=S.perm.tabs[0];if(!t)return}
  if(t!=='scan'&&typeof camStop==='function')camStop();
  $$('nav button').forEach(b=>b.classList.toggle('on',b.dataset.t===t));
  $$('main>section').forEach(s=>s.classList.toggle('hide',s.id!=='t-'+t));
  S.tab=t;{const nb=$(`nav button[data-t="${t}"]`);if(nb){const tt=(nb.querySelector('.lb')||nb).textContent.trim();$('#pageT').textContent=tt;document.title=tt+' · Tiến độ sản xuất'}}
  ({ovw:renderOvw,his:renderHistory,rep:()=>{const g0=hoSig();renderReport();loadHoLazy().then(()=>{if(!$('#t-rep').classList.contains('hide')&&hoSig()!==g0)renderReport()})},data:()=>{const g0=hoSig();renderData();loadHoLazy().then(()=>{if(S.tab==='data'&&hoSig()!==g0)renderData()})},usr:renderUsers,set:renderSettings,scan:renderScan,chk:renderChk,syn:renderSync,bb:renderBb})[t]();}
const IC={
 truck:'<path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/><path d="M15 18H9"/><path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/><circle cx="17" cy="18" r="2"/><circle cx="7" cy="18" r="2"/>',
 scan:'<path d="M3 7V5a2 2 0 0 1 2-2h2"/><path d="M17 3h2a2 2 0 0 1 2 2v2"/><path d="M21 17v2a2 2 0 0 1-2 2h-2"/><path d="M7 21H5a2 2 0 0 1-2-2v-2"/><path d="M7 12h10"/>',
 check:'<path d="M3 7V5a2 2 0 0 1 2-2h2"/><path d="M17 3h2a2 2 0 0 1 2 2v2"/><path d="M21 17v2a2 2 0 0 1-2 2h-2"/><path d="M7 21H5a2 2 0 0 1-2-2v-2"/><circle cx="12" cy="12" r="3"/><path d="m16 16-1.9-1.9"/>',
 grid:'<rect width="7" height="7" x="3" y="3" rx="1"/><rect width="7" height="7" x="14" y="3" rx="1"/><rect width="7" height="7" x="14" y="14" rx="1"/><rect width="7" height="7" x="3" y="14" rx="1"/>',
 chart:'<path d="M3 3v16a2 2 0 0 0 2 2h16"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/>',
 layers:'<path d="M12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83Z"/><path d="m22 17.65-9.17 4.16a2 2 0 0 1-1.66 0L2 17.65"/><path d="m22 12.65-9.17 4.16a2 2 0 0 1-1.66 0L2 12.65"/>',
 history:'<path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l4 2"/>',
 qr:'<rect width="5" height="5" x="3" y="3" rx="1"/><rect width="5" height="5" x="16" y="3" rx="1"/><rect width="5" height="5" x="3" y="16" rx="1"/><path d="M21 16h-3a2 2 0 0 0-2 2v3"/><path d="M21 21v.01"/><path d="M12 7v3a2 2 0 0 1-2 2H7"/><path d="M3 12h.01"/><path d="M12 3h.01"/><path d="M12 16v.01"/><path d="M16 12h1"/><path d="M21 12v.01"/><path d="M12 21v-1"/>',
 users:'<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
 sliders:'<line x1="21" x2="14" y1="4" y2="4"/><line x1="10" x2="3" y1="4" y2="4"/><line x1="21" x2="12" y1="12" y2="12"/><line x1="8" x2="3" y1="12" y2="12"/><line x1="21" x2="16" y1="20" y2="20"/><line x1="12" x2="3" y1="20" y2="20"/><line x1="14" x2="14" y1="2" y2="6"/><line x1="8" x2="8" y1="10" y2="14"/><line x1="16" x2="16" y1="18" y2="22"/>',
 collapse:'<path d="m11 17-5-5 5-5"/><path d="m18 17-5-5 5-5"/>',
 expand:'<path d="m6 17 5-5-5-5"/><path d="m13 17 5-5-5-5"/>',
 install:'<path d="M12 3v12"/><path d="m7 10 5 5 5-5"/><path d="M5 21h14"/>',
 menu:'<line x1="4" x2="20" y1="12" y2="12"/><line x1="4" x2="20" y1="6" y2="6"/><line x1="4" x2="20" y1="18" y2="18"/>',
 logout:'<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" x2="9" y1="12" y2="12"/>',
 sync:'<path d="M21 12a9 9 0 0 0-9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/><path d="M3 12a9 9 0 0 0 9 9 9.75 9.75 0 0 0 6.74-2.74L21 16"/><path d="M16 16h5v5"/>',
 key:'<circle cx="7.5" cy="15.5" r="4.5"/><path d="m10.7 12.3 9.8-9.8"/><path d="m16 7 3 3"/><path d="m14 9 2 2"/>',
 factory:'<path d="M2 20a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V8l-7 5V8l-7 5V4a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2Z"/><path d="M17 18h1"/><path d="M12 18h1"/><path d="M7 18h1"/>'};
const icon=n=>`<svg class="ic" viewBox="0 0 24 24" aria-hidden="true">${IC[n]||''}</svg>`;
$$('[data-ic]').forEach(b=>b.insertAdjacentHTML('afterbegin',icon(b.dataset.ic)));
function setSideMin(m){const sd=$('#side'),t=$('#sideToggle');sd.classList.toggle('min',m);LS.set('sideMin',m);
  t.setAttribute('aria-expanded',String(!m));t.dataset.tip=m?'Mở rộng menu':'Thu gọn menu';t.setAttribute('aria-label',t.dataset.tip);if(typeof tipOff==='function')tipOff();t.querySelector('svg').innerHTML=IC[m?'expand':'collapse'];t.querySelector('.lb').textContent=m?'Mở rộng':'Thu gọn menu'}
const navTip=document.createElement('div');navTip.id='navTip';document.body.appendChild(navTip);
$$('#nav button,#sideToggle').forEach(b=>{b.dataset.tip=b.title;b.setAttribute('aria-label',b.title);b.removeAttribute('title')});
const tipOff=()=>navTip.classList.remove('on');
function tipOn(b){if(!$('#side').classList.contains('min')||innerWidth<=860)return tipOff();const r=b.getBoundingClientRect();navTip.textContent=b.dataset.tip;navTip.style.left=r.right+10+'px';navTip.style.top=r.top+r.height/2+'px';navTip.classList.add('on')}
$('#side').addEventListener('mouseover',e=>{const b=e.target.closest('button[data-tip]');b?tipOn(b):tipOff()});
$('#side').addEventListener('mouseleave',tipOff);$('#side').addEventListener('focusin',e=>{const b=e.target.closest('button[data-tip]');b?tipOn(b):tipOff()});$('#side').addEventListener('focusout',tipOff);
const sideOpen=o=>{$('#side').classList.toggle('open',o);$('#sideBg').classList.toggle('on',o)};
setSideMin(!!LS.get('sideMin',false));
let deferredInstall=null;
window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();deferredInstall=e});
window.addEventListener('appinstalled',()=>{deferredInstall=null;$('#btnInstall').classList.add('hide');toast('Đã tạo lối tắt ứng dụng')});
if(matchMedia('(display-mode: standalone)').matches||navigator.standalone)$('#btnInstall').classList.add('hide');
$('#btnInstall').onclick=async()=>{if(deferredInstall){deferredInstall.prompt();try{await deferredInstall.userChoice}catch(e){}deferredInstall=null;return}
  alert(/iphone|ipad|ipod/i.test(navigator.userAgent)?'Trên iPhone/iPad (Safari): bấm nút Chia sẻ rồi chọn “Thêm vào MH chính”.':'Trên Chrome: mở menu ⋮ rồi chọn “Cài đặt ứng dụng” hoặc “Thêm vào màn hình chính”. Trên máy tính, dùng biểu tượng cài đặt ở cuối thanh địa chỉ.')};
if('serviceWorker' in navigator&&location.protocol==='https:')navigator.serviceWorker.register('sw.js').catch(()=>{});
$('#sideToggle').onclick=()=>{setSideMin(!$('#side').classList.contains('min'));if(typeof focusScan==='function')focusScan()};
$('#btnSync').onclick=()=>syncCheck(true);
$('#menuBtn').onclick=()=>sideOpen(!$('#side').classList.contains('open'));$('#sideBg').onclick=()=>sideOpen(false);
document.addEventListener('keydown',e=>{if(e.key==='Escape')sideOpen(false)});
$('#nav').onclick=e=>{const b=e.target.closest('button[data-t]');if(b){switchTab(b.dataset.t);sideOpen(false)}};

/* ---------- Trạng thái (mô hình bước: mỗi bước = công đoạn + lần đi qua) ---------- */
const spOf=i=>{const v=+i.qty_per_product;return v>0?v:1};
// màu theo công đoạn (theo thứ tự trong danh mục), tránh xanh lá/đỏ vì đã dành cho trạng thái
const PAL=['#2563eb','#7c3aed','#0891b2','#b45309','#c026d3','#4f46e5','#0f766e','#64748b'];
const mixW=(h,p)=>{const n=parseInt(h.slice(1),16),m=c=>Math.round(c*p+255*(1-p));return`rgb(${m(n>>16)},${m(n>>8&255)},${m(n&255)})`};
const stC=s=>{const k=S.stages.indexOf(s),c=PAL[(k<0?0:k)%PAL.length];return`--sc:${c};--sb:${mixW(c,.12)};--sd:${mixW(c,.28)};--sf:${mixW(c,.045)}`};
const stChip=(s,x='')=>`<span class="sch" style="${stC(s)}">${esc(s)}${x}</span>`;
const thSt=s=>`<th class="sth" style="${stC(s)}">${esc(s)}</th>`;
const procOf=i=>i.process_id?S.procs.find(p=>p.id===i.process_id):null;
const legacyAp=(i,s)=>{const d=i.due_dates;return !d||!Object.keys(d).length||(s in d)};
// Trình tự bước: ưu tiên i.steps (số thứ tự trong file import), sau đó quy trình, sau đó ô Hạn cũ
const stepsOf=i=>{const a=Array.isArray(i.steps)?i.steps.filter(s=>S.stages.includes(s)):[];let r;
  if(a.length)r=a;else{const p=procOf(i);r=p?p.stages.slice():S.stages.filter(s=>legacyAp(i,s))}
  const n={};return r.map((s,k)=>({s,v:n[s]=(n[s]||0)+1,k,n:r.length}))};
const applies=(i,s)=>stepsOf(i).some(x=>x.s===s);
const stepsAt=(i,s)=>stepsOf(i).filter(x=>x.s===s);
const route=i=>stepsOf(i).map(x=>x.s);
const hasMulti=i=>{const r=route(i);return new Set(r).size<r.length};
const kS=(i,s,v)=>i.id+'|'+s+'|'+v;
const cumS=(i,s,v)=>S.P[kS(i,s,v)]||0;
const pickStep=(i,s)=>stepsAt(i,s).find(x=>cumS(i,s,x.v)<i.qty_required)||null;
const nextStep=(i,x)=>stepsOf(i)[x.k+1]||null,prevStep=(i,x)=>x.k>0?stepsOf(i)[x.k-1]:null;
const dueOf=(i,s)=>(i.due_dates&&i.due_dates[s])||i.delivery_date||'';
const dueShow=i=>i.delivery_date||(i.due_dates?Object.values(i.due_dates).filter(Boolean).sort()[0]:'')||'';
function stepSt(i,x){const c=cumS(i,x.s,x.v);if(c>=i.qty_required)return'done';const d=dueOf(i,x.s);if(d&&d<today())return'late';return c>0?'doing':'todo'}
function stOf(i,s){const a=stepsAt(i,s);if(!a.length)return'na';const k=a.map(x=>stepSt(i,x));return k.every(v=>v==='done')?'done':k.includes('late')?'late':k.some(v=>v!=='todo')?'doing':'todo'}
const itemDone=i=>{const r=stepsOf(i);if(!r.length)return false;const L=x=>cumS(i,x.s,x.v)>=i.qty_required;return Array.isArray(i.steps)&&i.steps.length?r.every(L):L(r[r.length-1])};
// Trạng thái chung của LSX (sc = các công đoạn xét; bỏ trống = mọi công đoạn)
function lsxSt(its,sc){const full=!sc||sc.length>=S.stages.length;let xs=[];
  its.forEach(i=>{if(full&&itemDone(i))return;stepsOf(i).forEach(x=>{if(full||sc.includes(x.s))xs.push([i,x])})});
  const has=its.some(i=>stepsOf(i).some(x=>full||sc.includes(x.s)));if(!has)return null;
  if(full){if(its.every(itemDone))return'done'}else{const all=[];its.forEach(i=>stepsOf(i).forEach(x=>{if(sc.includes(x.s))all.push(stepSt(i,x))}));if(all.every(v=>v==='done'))return'done'}
  const k=xs.map(([i,x])=>stepSt(i,x));
  if(k.includes('late'))return'late';
  const prog=its.some(i=>stepsOf(i).some(x=>(full||sc.includes(x.s))&&cumS(i,x.s,x.v)>0));
  return prog?'doing':'todo'}
// Phạm vi nhìn thấy: quản trị thấy mọi công đoạn, nhân viên chỉ thấy công đoạn của mình
// Một nhân viên có thể gắn nhiều công đoạn: profiles.stages (mảng); profiles.stage là công đoạn đầu tiên, giữ để tương thích
const stagesOf=u=>{const a=Array.isArray(u&&u.stages)&&u.stages.length?u.stages:(u&&u.stage?[u.stage]:[]);return a.filter(x=>S.stages.includes(x))};
const scopeOf=u=>{const set=new Set(stagesOf(u));Object.keys(permsOf(u).groups||{}).forEach(id=>subStages(id).forEach(x=>set.add(x)));return S.stages.filter(x=>set.has(x))};
const myScope=()=>S.me.role==='admin'?S.stages:scopeOf(S.me);
const visIt=i=>myScope().some(s=>applies(i,s));
const visItems=()=>S.me.role==='admin'?S.items:S.items.filter(visIt);
const pct=(c,r)=>Math.min(100,Math.round(c/r*100));
const LBL={ship:'Đang giao',cfm:'Hoàn thành, chưa xác nhận',na:'Không qua công đoạn',todo:'Chưa bắt đầu',doing:'Đang thực hiện',late:'Trễ hạn',done:'Hoàn thành'};

/* ---------- TAB 1: Nhập tiến độ (máy quét DataWedge TC15) ---------- */
const curStage=()=>{const v=$('#stageSel').value;return myScope().includes(v)?v:(myScope()[0]||'')};
const scanEl=$('#scan'),chkEl=$('#chkIn');
let AC=null;
function beep(ok){try{AC=AC||new(window.AudioContext||window.webkitAudioContext)();const o=AC.createOscillator(),g=AC.createGain();o.connect(g);g.connect(AC.destination);o.type='square';o.frequency.value=ok?1500:300;g.gain.value=.08;o.start();o.stop(AC.currentTime+(ok?.07:.28))}catch(e){}}
function fb(ok){beep(ok);try{navigator.vibrate&&navigator.vibrate(ok?30:[60,40,60])}catch(e){}
  const c=$(S.tab==='chk'?'#chkCard':'#scanCard');c.classList.remove('ok','bad');void c.offsetWidth;c.classList.add(ok?'ok':'bad');clearTimeout(fb._t);fb._t=setTimeout(()=>c.classList.remove('ok','bad'),500)}
const bad=m=>{toast(m,'e');fb(false)};
const scanOn=()=>(S.tab==='scan'||S.tab==='chk')&&!document.querySelector('dialog[open]');
const inEl=()=>S.tab==='chk'?chkEl:scanEl;
function focusScan(){const el=inEl();if(scanOn()&&document.activeElement!==el)el.focus({preventScroll:true})}
function wireIn(el,dot,st,btn){
  el.addEventListener('focus',()=>{$(dot).classList.add('on');$(st).textContent='Sẵn sàng quét'});
  el.addEventListener('blur',()=>{$(dot).classList.remove('on');$(st).textContent='Chưa sẵn sàng, chạm vào ô quét';
    setTimeout(()=>{const a=document.activeElement;if(scanOn()&&(!a||a===document.body))focusScan()},120)});
  let kb=false;const b=$(btn);b.classList.add('ghost');
  b.onclick=()=>{kb=!kb;el.setAttribute('inputmode',kb?'text':'none');b.classList.toggle('ghost',!kb);el.blur();el.focus()}}
wireIn(scanEl,'#scanDot','#scanSt','#btnKb');wireIn(chkEl,'#chkDot','#chkSt','#chkKb');
document.addEventListener('click',e=>{if(scanOn()&&!e.target.closest('input,select,button,label,a,textarea,table'))focusScan()});

// Máy quét DataWedge gõ mã như bàn phím rất nhanh rồi Enter. Bắt chuỗi này ở mọi ô nhập của tab quét,
// để quét tem tiếp theo vẫn hoạt động ngay cả khi con trỏ đang ở ô số lượng.
let bf='',bLast=0,bStart=0,bEl=null,bVal='';
document.addEventListener('keydown',e=>{
  if(!scanOn()||e.ctrlKey||e.altKey||e.metaKey)return;
  const now=performance.now();
  if(e.key==='Enter'||e.key==='Tab'){
    // Con trỏ đang ở ô quét: lấy NGUYÊN nội dung ô (máy quét có thể khựng ở chữ có dấu, bộ đệm phím chỉ giữ phần cuối)
    const fe=document.activeElement;
    if((fe===scanEl||fe===chkEl)&&fe.value.trim()){e.preventDefault();e.stopPropagation();const v=fe.value;fe.value='';bf='';handleScan(v);return}
    if(bf.length>=4&&now-bLast<1000&&(bLast-bStart)/(bf.length-1)<60){
      e.preventDefault();e.stopPropagation();const code=bf;bf='';
      if(bEl&&bEl.tagName==='INPUT'&&bEl.type!=='checkbox')bEl.value=bVal;
      handleScan(code)}
    else bf='';
    return}
  if(e.key.length===1){
    // Bắt đầu lần quét mới khi: chưa có gì, nghỉ > 1 giây, hoặc mới vài phím mà gõ chậm (người gõ tay).
    // Đã vào nhịp máy quét (≥ 4 phím nhanh) thì chịu được các khoảng khựng ở chữ có dấu.
    const gap=now-bLast;
    if(!bf||gap>1000||(gap>80&&bf.length<4)){bf='';bStart=now;bEl=document.activeElement;bVal=bEl&&'value' in bEl?bEl.value:''}
    bf+=e.key;bLast=now}
},true);
// Nhập tay ở ô quét (bàn phím ảo) hoặc DataWedge chậm
[scanEl,chkEl].forEach(el=>el.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key==='Tab'){const v=el.value;if(v.trim()){e.preventDefault();el.value='';handleScan(v)}}}));

function resolveCode(raw){
  const k=raw.replace(/[\u0000-\u001f]/g,'').replace(/[\uff5c\u2502\u00a6\u01c0]/g,'|').trim().toLowerCase();if(!k)return{err:''};
  if(k.includes('|')){   // tem mới: LSX | Mục | Mã CT [| Tên | SL/ĐH]
    const pp=k.split('|').map(x=>x.trim()),nk=v=>qf(v).toLowerCase();
    // Mã CT có thể trống (hàng tiêu chuẩn như bu lông): khi đó nhận theo LSX + Mục, rồi Tên chi tiết + SL/ĐH để phân biệt
    if(pp.length>=3&&pp[0]&&(pp[2]||pp[1])){
      let c=S.items.filter(x=>nk(x.lsx)===pp[0]&&nk(x.item_no)===pp[1]&&nk(x.part_code)===pp[2]);
      if(c.length>1&&pp[3])c=(t=>{const m=c.filter(x=>normTxt(qf(x.part_name))===normTxt(t));return m.length?m:c})(pp[3]);
      if(c.length>1&&pp[4])c=(t=>{const m=c.filter(x=>String(+x.qty_required)===t);return m.length?m:c})(pp[4]);
      if(c.length===1)return{item:c[0]};
      const lb=`${pp[0].toUpperCase()} | Mục ${pp[1]||'(trống)'} | ${pp[2]?pp[2].toUpperCase():'không có Mã CT'}${pp[3]&&!pp[2]?' | '+pp[3].toUpperCase():''}`;
      if(c.length>1)return{err:`Tem ${lb} trùng ${c.length} chi tiết, hãy kiểm tra dữ liệu`};
      return{err:`Tem không khớp chi tiết nào (${lb}). Có thể đã xóa hoặc đổi mã, hãy in lại tem`}}
    return{err:`Tem đọc thiếu hoặc sai định dạng (cần LSX | Mục | Mã CT | Tên chi tiết | SL/ĐH). Đã đọc: “${raw.trim().slice(0,60)}”. Quét lại; nếu vẫn lỗi hãy in lại tem`}}
  const a=S.items.find(x=>x.id.toLowerCase()===k);if(a)return{item:a};   // tem cũ (ID) vẫn quét được
  const f=S.items.filter(x=>x.part_code.toLowerCase()===k);if(f.length===1)return{item:f[0]};
  if(f.length>1)return{err:`Mã ${raw} trùng ${f.length} chi tiết, hãy quét tem QR`};
  const g=S.items.filter(x=>x.lsx.toLowerCase()===k);if(g.length===1)return{item:g[0]};
  if(g.length>1)return{err:`LSX ${raw} có ${g.length} chi tiết, hãy quét tem QR`};
  if(/^[0-9a-f]{12}$/.test(k)){const h=S.items.filter(x=>String(x.id).replace(/-/g,'').toLowerCase().startsWith(k));if(h.length===1)return{item:h[0]};if(h.length>1)return{err:`Mã barcode ${raw} trùng ${h.length} chi tiết, hãy quét tem QR`}}
  return{err:'Mã không thuộc hệ thống: '+raw.slice(0,40)}}
let lastScan={c:'',t:0};
function handleScan(raw){
  const code=String(raw).trim();if(!code)return;
  const now=Date.now();if(code===lastScan.c&&now-lastScan.t<400)return;lastScan={c:code,t:now};
  if(S.tab==='chk')return checkScan(code);
  if(!myScope().length)return bad('Tài khoản chưa được gán công đoạn');
  const s=curStage();if(!s)return bad('Chưa chọn công đoạn');
  const r=resolveCode(code);if(!r.item)return bad(r.err||'Mã trống');
  const i=r.item,nm=i.part_code||i.part_name||('Mục '+i.item_no);if(!applies(i,s))return bad(`Chi tiết ${nm} không đi qua công đoạn ${s}`);
  if(!pickStep(i,s))return bad(`${nm} đã đủ số lượng ở công đoạn ${s}`);
  if(!S.stepOk&&stepsAt(i,s).length>1)return bad('Chi tiết đi qua công đoạn này nhiều lần: cần chạy supabase_patch_steps.sql');
  batchAdd(i,s)}


/* --- Quét bằng camera (QR + Code 128): toàn màn hình, nhận diện liên tục khi di chuyển, khoanh vùng mã --- */
const cam={on:false,stream:null,det:null,rd:null,raf:0,busy:false,last:{c:'',t:0},dev:[],di:-1,torch:false,canT:false,boxes:[],lastRun:0,vw:0,vh:0};
document.body.appendChild($('#camBox'));
const camSt=m=>{$('#camSt').textContent=m||''};
const camFmts=['qr_code','code_128'];
async function camDet(){
  if(cam.det||cam.rd)return true;
  if('BarcodeDetector' in window){try{const sup=await BarcodeDetector.getSupportedFormats();const f=camFmts.filter(x=>sup.includes(x));if(f.length===camFmts.length){cam.det=new BarcodeDetector({formats:f});return true}}catch(e){}}
  if(!window.ZXing){camSt('Đang tải bộ đọc mã…');try{await new Promise((ok,no)=>{const sc=document.createElement('script');sc.src='https://cdn.jsdelivr.net/npm/@zxing/library@0.21.3/umd/index.min.js';sc.onload=ok;sc.onerror=no;document.head.appendChild(sc)})}catch(e){return false}}
  try{const Z=window.ZXing,h=new Map();h.set(Z.DecodeHintType.POSSIBLE_FORMATS,[Z.BarcodeFormat.QR_CODE,Z.BarcodeFormat.CODE_128]);h.set(Z.DecodeHintType.TRY_HARDER,true);const r=new Z.MultiFormatReader();r.setHints(h);cam.rd=r;cam.cv=document.createElement('canvas');return true}catch(e){return false}}
// Trả về [{c:mã, p:[[x,y]×4 theo pixel video]}]
function camRead(v){
  if(cam.det)return cam.det.detect(v).then(a=>(a||[]).filter(x=>x.rawValue).map(x=>({c:x.rawValue,p:(x.cornerPoints||[]).map(q=>[q.x,q.y])})));
  const w=Math.min(960,v.videoWidth),h=Math.round(v.videoHeight*w/v.videoWidth),k=v.videoWidth/w,c=cam.cv;c.width=w;c.height=h;const x=c.getContext('2d',{willReadFrequently:true});x.drawImage(v,0,0,w,h);
  const d=x.getImageData(0,0,w,h).data,l=new Uint8ClampedArray(w*h);for(let i=0,j=0;i<l.length;i++,j+=4)l[i]=(d[j]*306+d[j+1]*601+d[j+2]*117)>>10;
  const Z=window.ZXing;try{const r=cam.rd.decode(new Z.BinaryBitmap(new Z.HybridBinarizer(new Z.RGBLuminanceSource(l,w,h))));
    const pts=(r.getResultPoints()||[]).map(q=>[q.getX()*k,q.getY()*k]);let p=[];
    if(pts.length){const xs=pts.map(q=>q[0]),ys=pts.map(q=>q[1]),m=Math.max(...xs)-Math.min(...xs),n=Math.max(...ys)-Math.min(...ys),pad=Math.max(m,n)*.12+8,x0=Math.min(...xs)-pad,x1=Math.max(...xs)+pad,y0=Math.min(...ys)-pad,y1=Math.max(...ys)+pad;p=[[x0,y0],[x1,y0],[x1,y1],[x0,y1]]}
    return Promise.resolve([{c:r.getText(),p}])}catch(e){return Promise.resolve([])}}
// Vẽ khung khoanh vùng mã trên canvas (video dùng object-fit: cover nên phải quy đổi toạ độ)
function camMap(){const v=$('#camVid'),W=v.clientWidth,H=v.clientHeight,vw=v.videoWidth||1,vh=v.videoHeight||1,sc=Math.max(W/vw,H/vh);return{sc,ox:(W-vw*sc)/2,oy:(H-vh*sc)/2,W,H}}
function camDraw(){
  const cv=$('#camCv'),dpr=window.devicePixelRatio||1,m=camMap();
  if(cv.width!==Math.round(m.W*dpr)||cv.height!==Math.round(m.H*dpr)){cv.width=Math.round(m.W*dpr);cv.height=Math.round(m.H*dpr)}
  const g=cv.getContext('2d');g.setTransform(dpr,0,0,dpr,0,0);g.clearRect(0,0,m.W,m.H);const now=performance.now();
  cam.boxes=cam.boxes.filter(b=>now-b.t<450);
  cam.boxes.forEach(b=>{
    // làm mượt: khung hiển thị bám dần về vị trí mới nhất
    b.cur=b.cur?b.cur.map((q,i)=>[q[0]+(b.p[i][0]-q[0])*.55,q[1]+(b.p[i][1]-q[1])*.55]):b.p.map(q=>q.slice());
    const a=Math.max(0,1-(now-b.t)/450),P=b.cur.map(q=>[q[0]*m.sc+m.ox,q[1]*m.sc+m.oy]),col=b.st==='ok'?'46,230,128':b.st==='bad'?'255,90,90':b.main?'255,255,255':'255,200,60';
    g.globalAlpha=a;g.lineJoin='round';g.lineCap='round';
    g.beginPath();P.forEach((q,i)=>i?g.lineTo(q[0],q[1]):g.moveTo(q[0],q[1]));g.closePath();g.fillStyle=`rgba(${col},.16)`;g.fill();
    g.lineWidth=2;g.strokeStyle=`rgba(${col},.95)`;g.stroke();
    // 4 góc đậm
    g.lineWidth=5;for(let i=0;i<4;i++){const q=P[i],n=P[(i+1)%4],r=P[(i+3)%4],f=(u,t)=>[q[0]+(u[0]-q[0])*.28,q[1]+(u[1]-q[1])*.28];const A=f(n),B=f(r);g.beginPath();g.moveTo(A[0],A[1]);g.lineTo(q[0],q[1]);g.lineTo(B[0],B[1]);g.stroke()}
    g.globalAlpha=1});
  $('#camFr').classList.toggle('hit',cam.boxes.length>0)}
function camHandle(res){
  const now=performance.now(),m=[cam.vw/2,cam.vh/2];
  const mp=camMap(),vis=r=>{const p=r.p.length===4?r.p:[[m[0],m[1]]];const cx=p.reduce((a,q)=>a+q[0],0)/p.length*mp.sc+mp.ox,cy=p.reduce((a,q)=>a+q[1],0)/p.length*mp.sc+mp.oy;return cx>=0&&cx<=mp.W&&cy>=0&&cy<=mp.H};
  res=res.filter(vis);if(!res.length)return;
  const items=res.map(r=>{const p=r.p.length===4?r.p:[[m[0]-60,m[1]-60],[m[0]+60,m[1]-60],[m[0]+60,m[1]+60],[m[0]-60,m[1]+60]];const cx=p.reduce((a,q)=>a+q[0],0)/4,cy=p.reduce((a,q)=>a+q[1],0)/4;return{c:String(r.c).trim(),p,d:Math.hypot(cx-m[0],cy-m[1])}});
  items.sort((a,b)=>a.d-b.d);
  items.forEach((it,i)=>{
    let b=cam.boxes.find(x=>x.code===it.c);if(!b){b={code:it.c,st:'',cur:null};cam.boxes.push(b)}
    b.p=it.p;b.t=now;b.main=i===0;
    // chỉ xử lý mã gần tâm nhất; mã khác trong khung chỉ được đánh dấu vàng
    if(i===0){
      if(it.c===cam.last.c&&Date.now()-cam.last.t<2500){cam.last.t=Date.now()}
      else{cam.last={c:it.c,t:Date.now()};const before=S.batch.length;handleScan(it.c);const ok=S.batch.length>before;b.st=ok?'ok':'bad';
        const L=$('#camLast');L.className='camlast '+(ok?'ok':'bad');L.textContent=(ok?'✓ Đã thêm ':'✗ Không thêm được ')+(it.c.length>26?it.c.slice(0,24)+'…':it.c);$('#camCnt').textContent='Đã quét '+S.batch.length}
    }})}
function camTick(){
  cam.raf=requestAnimationFrame(camTick);
  if(!cam.on||!cam.stream)return;
  const v=$('#camVid');if(document.hidden){return camStop(true)}
  camDraw();
  if(cam.busy||v.readyState<2||!v.videoWidth)return;
  const gap=cam.rd?90:0,n=performance.now();if(n-cam.lastRun<gap)return;cam.lastRun=n;cam.vw=v.videoWidth;cam.vh=v.videoHeight;
  cam.busy=true;camRead(v).then(r=>{cam.busy=false;if(r.length)camHandle(r)}).catch(()=>{cam.busy=false})}
async function camStart(){
  if(cam.stream)return;
  if(!navigator.mediaDevices||!navigator.mediaDevices.getUserMedia){camOffUI();return toast('Trình duyệt không cho dùng camera. Hãy mở trang bằng HTTPS (địa chỉ bắt đầu bằng https://)','e')}
  camSt('Đang mở camera…');
  if(!await camDet()){camOffUI();return toast('Không tải được bộ đọc mã. Kiểm tra mạng rồi bật lại, hoặc dùng máy quét TC15','e')}
  try{
    const c={video:{width:{ideal:1920},height:{ideal:1080},frameRate:{ideal:30},...(cam.di>=0&&cam.dev[cam.di]?{deviceId:{exact:cam.dev[cam.di].deviceId}}:{facingMode:{ideal:'environment'}})},audio:false};
    cam.stream=await navigator.mediaDevices.getUserMedia(c);
    const tr=cam.stream.getVideoTracks()[0],caps=(tr.getCapabilities&&tr.getCapabilities())||{};
    try{const adv=[];if(caps.focusMode&&caps.focusMode.includes('continuous'))adv.push({focusMode:'continuous'});if(caps.exposureMode&&caps.exposureMode.includes('continuous'))adv.push({exposureMode:'continuous'});if(adv.length)await tr.applyConstraints({advanced:adv})}catch(e){}
    cam.canT=!!caps.torch;cam.torch=false;$('#camTorch').textContent='Đèn pin';$('#camTorch').classList.toggle('hide',!cam.canT);
    try{cam.dev=(await navigator.mediaDevices.enumerateDevices()).filter(d=>d.kind==='videoinput');if(cam.di<0){const id=tr.getSettings&&tr.getSettings().deviceId;cam.di=Math.max(0,cam.dev.findIndex(d=>d.deviceId===id))}}catch(e){}
    $('#camFlip').classList.toggle('hide',cam.dev.length<2);
    const v=$('#camVid');v.srcObject=cam.stream;await v.play().catch(()=>{});
    $('#camStg').textContent=(typeof curStage==='function'&&curStage())?'Công đoạn: '+curStage():'';$('#camCnt').textContent='Đã quét '+S.batch.length;
    const L=$('#camLast');L.className='camlast';L.textContent='Đưa tem QR hoặc Barcode vào màn hình, tự nhận kể cả khi đang di chuyển';
    cam.boxes=[];$('#camBox').classList.remove('hide');document.documentElement.classList.add('camopen');camSt('Camera đang bật');
    cancelAnimationFrame(cam.raf);camTick()
  }catch(e){
    cam.stream=null;camOffUI();
    toast(e&&(e.name==='NotAllowedError'||e.name==='SecurityError')?'Chưa được cấp quyền camera. Vào cài đặt trình duyệt, cho phép camera cho trang này rồi bật lại':e&&e.name==='NotFoundError'?'Thiết bị không có camera':'Không mở được camera: '+(e&&e.message||e),'e')}}
function camOffUI(){cam.on=false;$('#camTg').checked=false;LS.set('cam',0);camStop();camSt('')}
function camStop(soft){
  cancelAnimationFrame(cam.raf);if(cam.stream){try{cam.stream.getTracks().forEach(t=>t.stop())}catch(e){}cam.stream=null}
  const v=$('#camVid');if(v)v.srcObject=null;const b=$('#camBox');if(b)b.classList.add('hide');cam.busy=false;cam.boxes=[];
  document.documentElement.classList.remove('camopen');
  try{if(document.fullscreenElement)document.exitFullscreen()}catch(e){}
  if(soft){camSt(cam.on?'Camera tạm dừng, bật lại công tắc để quét tiếp':'');if(cam.on){cam.on=false;$('#camTg').checked=false}}}
function camSync(){const want=!!LS.get('cam',0);$('#camTg').checked=want;cam.on=want;if(want)camStart();else camStop()}
const camFull=()=>{try{const e=$('#camBox');(e.requestFullscreen||e.webkitRequestFullscreen)&&(e.requestFullscreen||e.webkitRequestFullscreen).call(e)}catch(x){}};
$('#camTg').addEventListener('change',e=>{cam.on=e.target.checked;LS.set('cam',cam.on?1:0);if(cam.on){camFull();camStart()}else{camStop();camSt('')}});
$('#camDone').onclick=()=>{$('#camTg').checked=false;cam.on=false;LS.set('cam',0);camStop();camSt('');try{drawBatch()}catch(e){}};
$('#camFlip').onclick=async()=>{if(cam.dev.length<2)return;cam.di=(cam.di+1)%cam.dev.length;camStop();cam.on=true;await camStart()};
$('#camTorch').onclick=async()=>{const tr=cam.stream&&cam.stream.getVideoTracks()[0];if(!tr)return;try{cam.torch=!cam.torch;await tr.applyConstraints({advanced:[{torch:cam.torch}]});$('#camTorch').textContent=cam.torch?'Tắt đèn':'Đèn pin'}catch(e){cam.torch=false;toast('Thiết bị không bật được đèn pin','e')}};
document.addEventListener('visibilitychange',()=>{if(document.hidden&&cam.stream){camStop();camSt('Camera tạm dừng khi rời trang')}else if(!document.hidden&&cam.on&&!cam.stream&&S.tab==='scan'&&$('#scanView').offsetParent)camStart()});
// Chỉ gọi lưu Lịch sử cho LSX mà mọi chi tiết đã hoàn thành mọi bước
async function archiveDone(items){const seen=new Set(),ls=[];items.forEach(i=>{if(seen.has(i.lsx))return;seen.add(i.lsx);if(S.items.filter(x=>x.lsx===i.lsx).every(itemDone))ls.push(i.lsx)});
  let got=[];for(const l of ls){try{const{data,error}=await sb.rpc('archive_lsx',{p_lsx:l,p_apply:true});if(!error&&data&&data.n>0)got.push(l)}catch(e){}}
  if(got.length){toast(`LSX ${got.join(', ')} đã hoàn thành, lưu vào Lịch sử và xóa khỏi các tag khác`);await reloadAfterArchive()}}
async function reloadAfterArchive(){try{await loadAll();await loadHo();if(S.tab&&can(S.tab))switchTab(S.tab)}catch(e){}}
$('#stageSel').onchange=()=>{if(S.batch.length&&!confirm('Đổi công đoạn sẽ xóa danh sách quét chưa lưu. Tiếp tục?')){$('#stageSel').value=S.lastSt;return}S.lastSt=$('#stageSel').value;LS.set('curSt',S.lastSt);S.batch=[];drawBatch();focusScan()};

/* --- Chế độ hàng loạt --- */
function batchAdd(i,s){
  const x=pickStep(i,s),rem=i.qty_required-cumS(i,s,x.v),r=S.batch.find(y=>y.i.id===i.id);
  if(r){fb(false);toast(`${i.part_code} đã có trong danh sách, sửa số lượng ở dòng đó`,'e');drawBatch();flashRow(i.id);return}
  S.batch.unshift({i,q:rem,sug:true,v:x.v});fb(true);drawBatch();flashRow(i.id)}
function flashRow(id){const el=$(`#bTab input[data-id="${id}"]`);if(el){const tr=el.closest('tr');tr.style.background='var(--sky)';setTimeout(()=>tr.style.background='',900)}}
function drawBatch(){
  syncBbBtn();const s=curStage()||'';$('#bCnt').textContent=S.batch.length;$('#bSum').textContent=fmt(S.batch.reduce((a,r)=>a+(+r.q||0),0));
  $('#bTab').innerHTML=`<thead><tr><th>LSX</th><th>Tên đơn hàng</th><th>Mã CT</th><th>Tên chi tiết</th><th>Vật liệu / KT</th><th>Ghi chú kỹ thuật</th><th>Lũy kế</th><th>Còn lại</th><th>SL lần này (gợi ý = còn lại)</th><th>CĐ kế tiếp</th><th></th></tr></thead><tbody>`+
  (S.batch.map(r=>{const c=cumS(r.i,s,r.v),rem=r.i.qty_required-c,q=+r.q||0,mt=stepsAt(r.i,s).length,xx=stepsAt(r.i,s).find(y=>y.v===r.v),nx=xx&&nextStep(r.i,xx);
    return`<tr class="${r.e||q>rem?'err':''}"><td class="el" title="${esc(r.i.lsx)}"><b>${esc(r.i.lsx)}</b></td><td class="el e3" title="${esc(r.i.order_name)}">${esc(r.i.order_name)||'—'}</td><td class="el" title="${esc(r.i.part_code)}">${esc(r.i.part_code)}</td><td class="el e3" title="${esc(r.i.part_name)}">${esc(r.i.part_name)}</td><td>${specCell(r.i)||'—'}</td><td class="el e3" title="${esc(r.i.tech_note)}">${esc(r.i.tech_note)||'—'}</td><td>${fmt(c)}/${fmt(r.i.qty_required)}${mt>1?`<small style="display:block;color:var(--mute)">lần ${r.v}/${mt}</small>`:''}</td><td>${fmt(rem)}</td><td><input class="bq" type="number" inputmode="numeric" min="1" max="${rem}" data-id="${r.i.id}" value="${r.q}"></td><td>${nx?stChip(nx.s):'<span style="color:var(--ok)">Cuối</span>'}</td><td><button class="x rm" data-id="${r.i.id}" title="Bỏ dòng">✕</button></td></tr>`}).join('')||'<tr><td colspan="9" style="text-align:center;color:var(--mute);padding:20px">Chưa có tem nào. Hãy quét QR.</td></tr>')+'</tbody>'}
$('#bTab').addEventListener('input',e=>{const el=e.target.closest('input.bq');if(!el)return;const r=S.batch.find(x=>x.i.id===el.dataset.id);if(!r)return;r.q=el.value===''?'':+el.value;r.e=false;r.sug=false;
  const rem=r.i.qty_required-cumS(r.i,curStage(),r.v);el.closest('tr').classList.toggle('err',(+r.q||0)>rem);$('#bSum').textContent=fmt(S.batch.reduce((a,x)=>a+(+x.q||0),0))});
$('#bTab').addEventListener('focusin',e=>{if(e.target.classList.contains('bq'))e.target.select()});
$('#bTab').addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.classList.contains('bq')){e.preventDefault();focusScan()}});
$('#bTab').addEventListener('click',e=>{const b=e.target.closest('.rm');if(!b)return;S.batch=S.batch.filter(r=>r.i.id!==b.dataset.id);drawBatch();focusScan()});
$('#bClear').onclick=()=>{if(S.batch.length&&!confirm('Xóa toàn bộ danh sách đã quét (chưa lưu)?'))return;S.batch=[];drawBatch();focusScan()};
$('#bSave').onclick=async()=>{
  if(NET.down||!navigator.onLine)return toast('Mất kết nối mạng, chưa lưu được. Kiểm tra Wi-Fi/4G rồi bấm Lưu tất cả lại','e');
  const s=curStage();if(!s)return bad('Chưa chọn công đoạn');if(!S.batch.length)return toast('Danh sách trống','e');
  let ok=true;S.batch.forEach(r=>{const q=+r.q,rem=r.i.qty_required-cumS(r.i,s,r.v);r.e=!(q>0)||q>rem;if(r.e)ok=false});
  if(!ok){drawBatch();return bad('Có dòng chưa hợp lệ: SL trống hoặc vượt yêu cầu')}
  const rows=S.batch.map(r=>({item_id:r.i.id,stage:s,qty:+r.q,...(S.stepOk?{visit:r.v}:{})}));
  $('#bSave').disabled=true;const{data:ins,error}=await sb.from('progress').insert(rows).select('id,item_id');$('#bSave').disabled=false;
  if(error)return bad(error.message);
  const done=S.batch.slice().reverse();
  done.forEach(r=>{S.P[kS(r.i,s,r.v)]=cumS(r.i,s,r.v)+ +r.q;S.recent=[{t:new Date(),i:r.i,s,q:+r.q,v:r.v,pid:(ins||[]).find(x=>x.item_id===r.i.id)?.id},...(S.recent||[])]});
  S.recent=S.recent.slice(0,10);S.batch=[];drawBatch();renderRecent();archiveDone(done.map(r=>r.i));
  if(S.hoOk!==false){const bid=crypto.randomUUID(),hr=[];done.forEach(r=>{const xx=stepsAt(r.i,s).find(y=>y.v===r.v),nx=xx&&nextStep(r.i,xx);if(nx)hr.push({batch_id:bid,item_id:r.i.id,from_stage:s,from_visit:r.v,to_stage:nx.s,to_visit:nx.v,qty:+r.q,from_pid:(ins||[]).find(x=>x.item_id===r.i.id)?.id||null})});
    const hr2=S.hoTrig?hr.filter(r=>{const it=S.items.find(x=>x.id===r.item_id);return!(it&&Array.isArray(it.steps)&&it.steps.length)}):hr;
    if(hr2.length)hoQueue(hr2);else if(hr.length)setTimeout(loadHo,400)}
  toast(`Đã lưu ${rows.length} dòng · ${fmt(rows.reduce((a,r)=>a+r.qty,0))} sản phẩm`);fb(true);focusScan()};

/* BBGH-DOC-START */
function bbDoc(cfg,d){
  const dmyS=v=>v?String(v).split('-').reverse().join('/'):'';
  const line=(l,v)=>({columns:[{width:66,text:l},{width:'*',text:v||''}],margin:[10,1.5,0,1.5]});
  const two=(a,b,w)=>({columns:[{width:'*',text:a},{width:w||200,text:b}],margin:[10,1.5,0,1.5]});
  const party=(t,p)=>[{text:t+(p.name||''),bold:true,fontSize:11,margin:[0,6,0,2]},line('Địa chỉ:',p.address),two('Đại diện: '+(p.rep||''),'Điện thoại: '+(p.phone||''))];
  const M=d.measure,FS=10,PAD=2.5,LHP=FS*(d.lh||1.386);      // cỡ chữ bảng, đệm trên/dưới ô, chiều cao 1 dòng chữ
  const soft=t=>String(t==null?'':t).replace(/([-\/])(?=[^\s])/g,'$1\u200B');
  const nLines=(t,w,bold,size)=>{t=String(t==null?'':t);if(!M||!t)return 1;size=size||FS;let n=1,cur=0;
    for(const p of (soft(t).match(/[^ \u200B]+[ \u200B]*|[ \u200B]+/g)||[])){const wd=M(p.replace(/\u200B/g,''),size,bold);
      if(wd>w){n+=Math.ceil(wd/w)-1;cur=wd%w;continue}if(cur+wd>w&&cur>0){n++;cur=wd}else cur+=wd}
    return n};
  const mid=(area,lines)=>M?Math.max(0,(area-lines*LHP)/2):0;
  const PADX=3,CW=595.28-60,W=[18,64,54,66,null,24,38,26,60],NAMEW=CW-W.reduce((a,b)=>a+(b||0),0)-9*2*PADX;   // NAMEW: bề rộng chữ thực của cột tên chi tiết
  const colw=i=>(i===4?NAMEW:W[i]);
  const H=(t,ln)=>({text:t,bold:true,alignment:'center',fillColor:'#eceff3',fontSize:9.5,margin:[0,M?mid(2*LHP,ln||1):4,0,M?0:4]});
  const head=()=>[H('TT'),H('LSX-ĐH'),H('SỐ PO'),H('MÃ SP'),H('TÊN CHI TIẾT'),H('ĐVT'),H('SỐ\nLƯỢNG',2),H('MỤC'),H('GHI CHÚ')];
  const rows=d.rows,sum=rows.reduce((a,x)=>a+(+x.qty||0),0);
  const info=rows.map(x=>({rl:Math.max(nLines(x.name,colw(4)),nLines(soft(x.code),colw(3)),nLines(x.unit,colw(5)),nLines(x.item,colw(7)),1)}));
  const groups=[];rows.forEach((x,i)=>{const g=groups[groups.length-1];if(g&&g.lsx===x.lsx&&g.po===x.po)g.idx.push(i);else groups.push({lsx:x.lsx,po:x.po,note:(d.notes&&d.notes[x.lsx+'¦'+x.po])||'',idx:[i]})});
  const gLines=g=>[nLines(g.lsx,colw(1),true),nLines(soft(g.po),colw(2)),nLines(g.note,colw(8))];
  /* --- chia trang thủ công: mỗi trang một bảng riêng, không bao giờ cắt đôi một dòng --- */
  const rh=i=>info[i].rl*LHP+2*PAD+.8;
  const segH=(g,idx)=>Math.max(idx.reduce((a,i)=>a+rh(i),0),Math.max(...gLines(g))*LHP+2*PAD+.8);
  const TOT=26,HDRH=32,USABLE=841.89-22-40;
  const ex=(t,w,size,bold)=>nLines(t,w,bold,size)-1;                       // số dòng chữ thừa do xuống dòng
  const extra=M?(ex('Địa Chỉ: '+(cfg.address||''),383,10.5)+ex(cfg.company||'',383,12,true)+ex('A. BÊN GIAO: '+(d.giver.name||''),535,11,true)+ex(d.giver.address||'',459,10.5)+ex('B. BÊN NHẬN: '+(d.rcv.name||''),535,11,true)+ex(d.rcv.address||'',459,10.5)):0;
  const H1=(d.h1||338)+extra*14.6,cap1=USABLE-H1-HDRH-5,capN=USABLE-HDRH-4;
  const chunks=[[]];
  if(!M)chunks[0]=groups.map(g=>({g,idx:g.idx}));
  else groups.forEach(g=>g.idx.forEach((i,gi)=>{
    const add=c=>{const l=c[c.length-1];return l&&l.g===g?c.slice(0,-1).concat([{g,idx:l.idx.concat([i])}]):c.concat([{g,idx:[i]}])};
    const cur=chunks[chunks.length-1],trial=add(cur),isLast=i===rows.length-1;
    const need=trial.reduce((a,s)=>a+segH(s.g,s.idx),0)+(isLast?TOT:0);
    if(need<=(chunks.length===1?cap1:capN)||!cur.length)chunks[chunks.length-1]=trial;else chunks.push(add([]));
  }));
  const lay={hLineWidth:()=>.8,vLineWidth:()=>.8,hLineColor:()=>'#000',vLineColor:()=>'#000',paddingLeft:()=>PADX,paddingRight:()=>PADX,paddingTop:()=>PAD,paddingBottom:()=>PAD};
  const build=(segs,last)=>{const body=[head()];
    for(const s of segs){const g=s.g,n=s.idx.length,gl=gLines(g),rl=s.idx.map(i=>info[i].rl);
      if(n===1)rl[0]=Math.max(rl[0],...gl);
      const area=rl.reduce((a,l)=>a+l*LHP+2*PAD,0)-2*PAD;
      s.idx.forEach((i,q)=>{const x=rows[i],a=rl[q]*LHP,m1=lines=>({margin:[0,mid(a,lines),0,0]}),rs=n>1?{rowSpan:n}:{};
        body.push([
          {text:String(i+1),alignment:'center',bold:true,...m1(1)},
          q===0?{text:g.lsx,alignment:'center',bold:true,...rs,margin:[0,mid(area,gl[0]),0,0]}:{},
          q===0?{text:soft(g.po),alignment:'center',...rs,margin:[0,mid(area,gl[1]),0,0]}:{},
          {text:soft(x.code),alignment:'center',...m1(nLines(soft(x.code),colw(3)))},
          {text:x.name,...m1(nLines(x.name,colw(4)))},
          {text:x.unit,alignment:'center',...m1(1)},
          {text:fmt(x.qty),alignment:'center',bold:true,...m1(1)},
          {text:x.item,alignment:'center',...m1(nLines(x.item,colw(7)))},
          q===0?{text:g.note,italics:true,...rs,margin:[0,mid(area,gl[2]),0,0]}:{}]);});}
    if(last)body.push([{text:'Tổng cộng',colSpan:6,alignment:'center',bold:true,margin:[0,1,0,1]},{},{},{},{},{},{text:fmt(sum),alignment:'center',bold:true,margin:[0,1,0,1]},{text:'',colSpan:2},{}]);
    return body};
  const tables=chunks.map((segs,ci)=>{const t={style:'tb',table:{headerRows:1,keepWithHeaderRows:1,widths:[18,64,54,66,'*',24,38,26,60],body:build(segs,ci===chunks.length-1)},layout:lay};if(ci>0)t.pageBreak='before';return t});
  const logo=cfg.logo?{image:cfg.logo,fit:[120,50],alignment:'center'}:{text:'THACO\nINDUSTRIES',bold:true,color:'#0b63c5',fontSize:17,alignment:'center',lineHeight:.95};
  const signs=(cfg.signs&&cfg.signs.length?cfg.signs:['Người lập']).map(r=>({width:'*',stack:[{text:String(r).toUpperCase(),bold:true,fontSize:9,alignment:'center'},{text:'(Ký, họ tên)',italics:true,fontSize:8.5,alignment:'center',color:'#333'}]}));
  return{
    pageSize:'A4',pageMargins:[30,22,30,40],defaultStyle:{font:d.font||'Roboto',fontSize:10.5,lineHeight:1.2},styles:{tb:{fontSize:10}},
    info:{title:d.no,author:d.author||'',subject:'Biên bản giao nhận hàng'},
    footer:(cur,total)=>({text:d.no+'  ·  Trang '+cur+'/'+total,alignment:'center',fontSize:8.5,color:'#6b7787',margin:[0,14,0,0]}),
    content:[
      {text:cfg.formCode||'',alignment:'right',fontSize:9.5,margin:[0,0,0,4]},
      {table:{widths:[140,'*'],body:[[{stack:[logo],margin:[2,6,2,6]},{stack:[{text:cfg.company||'',bold:true,fontSize:12},{text:'Địa Chỉ: '+(cfg.address||''),fontSize:10.5},{text:'Điện Thoại: '+(cfg.phone||'')+(cfg.tax?'   MST: '+cfg.tax:''),fontSize:10.5}],margin:[6,5,6,5]}]]},layout:{hLineWidth:()=>1.2,vLineWidth:()=>1.2,hLineColor:()=>'#000',vLineColor:()=>'#000'}},
      {text:'BIÊN BẢN GIAO NHẬN HÀNG',alignment:'center',bold:true,fontSize:18,margin:[0,9,0,3]},
      {text:(cfg.place||'')+', ngày '+dmyS(d.date),alignment:'right',italics:true,fontSize:10.5},
      {text:'SỐ: '+d.no,alignment:'right',bold:true,fontSize:11.5,margin:[0,1,0,1]},
      ...party('A. BÊN GIAO: ',d.giver),
      ...party('B. BÊN NHẬN: ',d.rcv),
      {text:'C. BÊN VẬN CHUYỂN:',bold:true,fontSize:11,margin:[0,6,0,2]},
      two('Tên tài xế: '+(d.drv.name||''),'Điện thoại: '+(d.drv.phone||'')),
      {columns:[{width:'*',text:'BSX: '+(d.drv.plate||'')},{width:200,text:[{text:'Số chuyến: '},{text:String(d.drv.trip||''),bold:true},{text:'     Số kệ: '+(d.drv.rack||'')}]}],margin:[10,1.5,0,1.5]},
      {text:'Các bên tiến hành giao nhận hàng hóa với nội dung sau:',margin:[0,7,0,3]},
      ...tables,
      {unbreakable:true,stack:[
        {text:cfg.goods||'',italics:true,margin:[0,6,0,2]},
        {text:[{text:'Ghi chú: ',bold:true},{text:'- '+(cfg.note||''),italics:true}],margin:[0,0,0,6]},
        {columns:signs},{text:' ',fontSize:1,margin:[0,0,0,34]}]}
    ]};
}
/* BBGH-DOC-END */


/* ===== Biên bản giao nhận hàng (BBGH) ===== */
const BB_DEF={formCode:'QT.TOMC.TKVT/06-BM01',company:'CÔNG TY TNHH TỔ HỢP CƠ KHÍ THACO',address:'KCN Cơ khí Ô tô Chu Lai Trường Hải - Xã Núi Thành - TP. Đà Nẵng',phone:'02353.565.327',tax:'4001264725',logo:'',place:'Chu Lai',prefix:'BBGH',
  giver:{name:'CÔNG TY TNHH TỔ HỢP CƠ KHÍ THACO',address:'KCN Cơ khí Ô tô Chu Lai Trường Hải - Xã Núi Thành - TP. Đà Nẵng',rep:'',phone:''},
  receivers:[{code:'',name:'CÔNG TY TNHH SẢN XUẤT LINH KIỆN KHUNG THÂN VỎ Ô TÔ THACO',address:'KCN Cơ khí Ô tô Chu Lai Trường Hải - Xã Núi Thành - TP. Đà Nẵng',rep:'',phone:''}],
  unit:'CT',goods:'Hàng khô ráo, đúng quy cách',note:'Biên bản này được lập 03 bản, có giá trị pháp lý như nhau, mỗi bên giữ 01 bản',
  signs:['Duyệt','P. Chất lượng','Bên giao','Bảo vệ','Bên vận chuyển','Bên nhận','Người lập']};
const bbMerge=v=>{const d=JSON.parse(JSON.stringify(BB_DEF));if(v&&typeof v==='object')Object.keys(v).forEach(k=>{if(v[k]==null)return;d[k]=(k==='giver'&&typeof v[k]==='object')?{...d.giver,...v[k]}:v[k]});if(!Array.isArray(d.receivers)||!d.receivers.length)d.receivers=JSON.parse(JSON.stringify(BB_DEF.receivers));return d};
async function bbLoad(force){if(S.bb&&!force)return S.bb;let v=null;
  try{const{data,error}=await sb.from('app_settings').select('value').eq('key','bbgh').maybeSingle();if(error)throw error;v=data&&data.value;S.bbOk=true}catch(e){S.bbOk=false}
  S.bb=bbMerge(v);return S.bb}
const loadScript=u=>new Promise((res,rej)=>{const e=document.createElement('script');e.src=u;e.onload=res;e.onerror=()=>rej(new Error('Không tải được thư viện PDF, kiểm tra kết nối mạng'));document.head.appendChild(e)});
let pdfP=null,vfsP=null;function pdfLib(){if(window.pdfMake)return Promise.resolve();
  return pdfP=pdfP||loadScript('https://cdn.jsdelivr.net/npm/pdfmake@0.2.23/build/pdfmake.min.js').catch(e=>{pdfP=null;throw e})}
const robotoLib=()=>vfsP=vfsP||loadScript('https://cdn.jsdelivr.net/npm/pdfmake@0.2.23/build/vfs_fonts.js').catch(e=>{vfsP=null;throw e});
/* Font Tinos (tương thích số đo với Times New Roman, giấy phép mở) nhúng vào PDF; đo chữ bằng canvas để canh giữa và chia trang */
const TINOS='https://cdn.jsdelivr.net/npm/@expo-google-fonts/tinos@0.4.2',TFILES={normal:'400Regular/Tinos_400Regular.ttf',bold:'700Bold/Tinos_700Bold.ttf',italics:'400Regular_Italic/Tinos_400Regular_Italic.ttf',bolditalics:'700Bold_Italic/Tinos_700Bold_Italic.ttf'};
let tinosP=null;
const b64=buf=>{const u=new Uint8Array(buf);let t='';for(let i=0;i<u.length;i+=0x8000)t+=String.fromCharCode.apply(null,u.subarray(i,i+0x8000));return btoa(t)};
function loadTinos(){return tinosP=tinosP||(async()=>{
  const bufs={};await Promise.all(Object.entries(TFILES).map(async([k,f])=>{const r=await fetch(TINOS+'/'+f);if(!r.ok)throw new Error('Không tải được font');bufs[k]=await r.arrayBuffer()}));
  const vfs={},fonts={Tinos:{}};Object.keys(bufs).forEach(k=>{vfs['Tinos-'+k+'.ttf']=b64(bufs[k]);fonts.Tinos[k]='Tinos-'+k+'.ttf'});
  for(const[fam,buf]of[['R',bufs.normal],['B',bufs.bold]]){const ff=new FontFace('TinosPDF'+fam,buf);await ff.load();document.fonts.add(ff)}
  const cx=document.createElement('canvas').getContext('2d');
  return{vfs,fonts,measure:(t,fs,bold)=>{cx.font=fs+'px TinosPDF'+(bold?'B':'R');return cx.measureText(t).width}}})().catch(e=>{tinosP=null;throw e})}
const bbUser=()=>((S.me&&S.me.email)||'').split('@')[0]||'user';
const bbNo=(cfg,iso)=>{const p=(iso||today()).split('-');return`${cfg.prefix||'BBGH'}${p[2]}${p[1]}${p[0]}-${bbUser()}-${Math.random().toString(16).slice(2,6)}`};
const bbKey=x=>x.lsx+'¦'+x.po;
const numItem=v=>{const n=parseFloat(String(v).replace(/[^\d.]/g,''));return isNaN(n)?1e9:n};

/* --- Cấu hình trong Thiết lập --- */
function rcvHtml(r,n){return`<div class="rcvc" data-n="${n}"><div class="bbg"><label>Mã đơn vị nhận<input class="rc_code" value="${esc(r.code)}"></label><label class="w2">Tên bên nhận<input class="rc_name" value="${esc(r.name)}"></label><label class="w2">Địa chỉ<input class="rc_addr" value="${esc(r.address)}"></label><label>Đại diện<input class="rc_rep" value="${esc(r.rep)}"></label><label>Điện thoại<input class="rc_phone" value="${esc(r.phone)}"></label></div><div style="margin-top:8px"><button class="btn red rc_del" style="padding:4px 10px">Xóa bên nhận này</button></div></div>`}
async function bbDraw(){
  const c=await bbLoad();S.bbLogo=c.logo||'';
  $('#bbHint').innerHTML=S.bbOk?'':'<div class="warn e">Chưa có bảng cấu hình trong cơ sở dữ liệu. Chạy file <b>supabase_patch_bbgh.sql</b> trong Supabase › SQL Editor rồi tải lại trang để lưu được cấu hình (vẫn tạo được biên bản với giá trị mặc định).</div>';
  const set=(id,v)=>{$('#'+id).value=v==null?'':v};
  set('cf_formCode',c.formCode);set('cf_place',c.place);set('cf_prefix',c.prefix);set('cf_unit',c.unit);set('cf_company',c.company);set('cf_address',c.address);set('cf_phone',c.phone);set('cf_tax',c.tax);
  set('cf_gName',c.giver.name);set('cf_gAddr',c.giver.address);set('cf_gRep',c.giver.rep);set('cf_gPhone',c.giver.phone);set('cf_goods',c.goods);set('cf_note',c.note);set('cf_signs',(c.signs||[]).join('\n'));
  $('#rcvList').innerHTML=c.receivers.map(rcvHtml).join('');
  $('#cf_logoPv').src=S.bbLogo||'';$('#cf_logoPv').style.visibility=S.bbLogo?'visible':'hidden'}
function bbRead(){
  const v=id=>$('#'+id).value.trim();
  return{formCode:v('cf_formCode'),place:v('cf_place'),prefix:v('cf_prefix')||'BBGH',unit:v('cf_unit')||'CT',company:v('cf_company'),address:v('cf_address'),phone:v('cf_phone'),tax:v('cf_tax'),logo:S.bbLogo||'',
    giver:{name:v('cf_gName'),address:v('cf_gAddr'),rep:v('cf_gRep'),phone:v('cf_gPhone')},
    receivers:$$('#rcvList .rcvc').map(d=>({code:d.querySelector('.rc_code').value.trim(),name:d.querySelector('.rc_name').value.trim(),address:d.querySelector('.rc_addr').value.trim(),rep:d.querySelector('.rc_rep').value.trim(),phone:d.querySelector('.rc_phone').value.trim()})),
    goods:v('cf_goods'),note:v('cf_note'),signs:$('#cf_signs').value.split('\n').map(x=>x.trim()).filter(Boolean)}}
$('#rcvAdd').onclick=()=>{$('#rcvList').insertAdjacentHTML('beforeend',rcvHtml({code:'',name:'',address:'',rep:'',phone:''},0))};
$('#rcvList').addEventListener('click',e=>{const b=e.target.closest('.rc_del');if(!b)return;if($$('#rcvList .rcvc').length<2)return toast('Cần giữ lại ít nhất một bên nhận','e');b.closest('.rcvc').remove()});
$('#cf_logoF').onchange=e=>{const f=e.target.files[0];if(!f)return;const im=new Image();
  im.onload=()=>{const k=Math.min(1,480/im.width,160/im.height),c=document.createElement('canvas');c.width=Math.round(im.width*k);c.height=Math.round(im.height*k);c.getContext('2d').drawImage(im,0,0,c.width,c.height);
    S.bbLogo=c.toDataURL('image/png');$('#cf_logoPv').src=S.bbLogo;$('#cf_logoPv').style.visibility='visible'};
  im.onerror=()=>toast('Không đọc được file ảnh','e');im.src=URL.createObjectURL(f);e.target.value=''};
$('#cf_logoX').onclick=()=>{S.bbLogo='';$('#cf_logoPv').style.visibility='hidden'};
$('#bbSaveCfg').onclick=async()=>{const cfg=bbRead();
  if(!cfg.receivers.some(r=>r.name))return toast('Nhập tên cho ít nhất một bên nhận','e');
  $('#bbSaveCfg').disabled=true;const{error}=await sb.from('app_settings').upsert({key:'bbgh',value:cfg,updated_at:new Date().toISOString()});$('#bbSaveCfg').disabled=false;
  if(error)return toast('Không lưu được: '+error.message+' (chạy supabase_patch_bbgh.sql)','e');S.bb=bbMerge(cfg);S.bbOk=true;toast('Đã lưu cấu hình BBGH')};
$('#bbReset').onclick=()=>{if(!confirm('Khôi phục toàn bộ cấu hình BBGH về mặc định (chưa lưu cho đến khi bạn bấm Lưu)?'))return;S.bb=bbMerge(null);bbDraw()};
async function bbMakePdf(cfg,d,mode){
  await pdfLib();let fonts=null,vfs=null;
  try{const t=await loadTinos();d.font='Tinos';d.measure=t.measure;fonts=t.fonts;vfs=t.vfs}
  catch(e){d.font='Roboto';d.measure=null;await robotoLib();toast('Không tải được font Times, đang dùng font dự phòng','e')}
  const pdf=fonts?pdfMake.createPdf(bbDoc(cfg,d),null,fonts,vfs):pdfMake.createPdf(bbDoc(cfg,d));
  if(mode==='open')pdf.open();else pdf.download(d.no+'.pdf')}
$('#bbTest').onclick=async()=>{const cfg=bbRead(),R=(l,po,c,n,q,m)=>({lsx:l,po,code:c,name:n,unit:cfg.unit,qty:q,item:m});
  const r0=cfg.receivers[0]||{};
  const d={no:bbNo(cfg),date:today(),author:bbUser(),giver:cfg.giver,rcv:r0,drv:{name:'',phone:'',plate:'',trip:1,rack:''},
    rows:[R('CHAS.718/10','VTCHAS06-1026TACB-TOMC','P-10054VU0','PHÔI ĐÀ NGANG HỘP SỐ 01',30,'21'),R('CHAS.720/10','VTCHAS09-1026TACB-TOMC','62512-4E600','CROSS MBR-NO.1 REINFTấm gia cố đà ngang số 1',120,'78'),R('CHAS.720/10','VTCHAS09-1026TACB-TOMC','62521-4E601-1','CROSS MBR-NO.2Chi tiết đà ngang số 2-1',120,'81')],
    notes:{'CHAS.718/10¦VTCHAS06-1026TACB-TOMC':'đơn hàng mẫu 1','CHAS.720/10¦VTCHAS09-1026TACB-TOMC':'đơn hàng mẫu 2'}};
  try{toast('Đang tạo PDF mẫu…');await bbMakePdf(cfg,d,'open')}catch(e){toast(e.message,'e')}};

/* --- Tạo BBGH từ danh sách quét hàng loạt --- */
function bbSumTxt(){const q=S.bbd.rows.reduce((a,r)=>a+(+r.b.q||0),0);$('#bbSum').textContent=`${S.bbd.rows.length} dòng · tổng ${fmt(q)} sản phẩm`}
function bcFill(){const c=S.bbCo[+$('#bcSel').value]||S.bbCo[0],set=(id,v)=>$('#'+id).value=v||'';set('bcAddr',c.address);set('bcPhone',c.phone);set('bcTax',c.tax)}
function bbFill(r){const set=(id,v)=>{$('#'+id).value=v==null?'':v};set('brName',r.name);set('brAddr',r.address);set('brRep',r.rep);set('brPhone',r.phone)}
async function bbOpen(src){const fromHo=Array.isArray(src);
  if(!act('bbgh')&&S.me.role!=='admin')return deny('tạo biên bản giao nhận hàng');
  if(!fromHo&&!canBbStage(curStage()))return toast('Chỉ lập biên bản giao nhận hàng ở công đoạn Kho (ví dụ Kho THCK)','e');
  if(!fromHo&&!S.batch.length)return toast('Danh sách trống, hãy quét tem trước','e');
  const cfg=await bbLoad();pdfLib().catch(()=>{});loadTinos().catch(()=>{});
  const rows=(fromHo?src:S.batch).map(b=>({b,unit:cfg.unit||'CT'})).sort((x,y)=>x.b.i.lsx.localeCompare(y.b.i.lsx,'vi',{numeric:true})||String(x.b.i.po).localeCompare(String(y.b.i.po),'vi',{numeric:true})||numItem(x.b.i.item_no)-numItem(y.b.i.item_no));
  S.bbd={rows,cfg,notes:{},src:fromHo?'ho':'batch'};
  $('#bbWarn').innerHTML=S.bbOk?'':'<div class="warn e">Chưa lưu được cấu hình BBGH trong hệ thống nên đang dùng giá trị mặc định. Quản trị viên chạy <b>supabase_patch_bbgh.sql</b> và cấu hình trong tab Thiết lập.</div>';
  const date=today();$('#bbDate').value=date;$('#bbNo').value=bbNo(cfg,date);
  const g=cfg.giver;[['bgName',g.name],['bgAddr',g.address],['bgRep',g.rep],['bgPhone',g.phone]].forEach(([id,v])=>$('#'+id).value=v||'');
  ['bdName','bdPhone','bdPlate','bdTrip','bdRack'].forEach(id=>$('#'+id).value='');
  const uo=S.units.map((u,n)=>`<option value="u:${n}">${esc(unLabelBB(u))}</option>`).join('');
  $('#bgSel').innerHTML=`<option value="c:g">${esc(cfg.giver.name||'(mặc định trong Thiết lập)')} — mặc định</option>`+(uo?`<optgroup label="Danh sách đơn vị giao nhận">${uo}</optgroup>`:'');
  $('#bbRcv').innerHTML=(cfg.receivers.some(r=>r.name)?`<optgroup label="Cấu hình BBGH">${cfg.receivers.map((r,n)=>`<option value="c:${n}">${esc(r.name||'(chưa đặt tên)')}${r.code?' · '+esc(r.code):''}</option>`).join('')}</optgroup>`:'')+(uo?`<optgroup label="Danh sách đơn vị giao nhận">${uo}</optgroup>`:'');
  const recv=[...new Set(rows.map(r=>String(r.b.i.receiver||'').trim().toLowerCase()))];
  let pick=$('#bbRcv').options.length?$('#bbRcv').options[0].value:'c:0';
  if(recv.length===1&&recv[0]){const ku=S.units.findIndex(u=>[u.tax,u.short,u.name].some(x=>x&&x.toLowerCase()===recv[0])),kc=cfg.receivers.findIndex(r=>r.code&&r.code.toLowerCase()===recv[0]);
    if(kc>=0)pick='c:'+kc;else if(ku>=0)pick='u:'+ku}
  $('#bbRcv').value=pick;bbFill(bbParty(pick));
  S.bbCo=[{name:cfg.company||'',address:cfg.address||'',phone:cfg.phone||'',tax:cfg.tax||''},...S.units.map(u=>({name:u.name,address:u.address,phone:cfg.phone||'',tax:u.tax||''}))];
  $('#bcSel').innerHTML=S.bbCo.map((c,n)=>`<option value="${n}">${esc(c.name||'(chưa đặt tên)')}${n===0?' — mặc định':(S.units[n-1].tax?' · '+esc(S.units[n-1].tax):'')}</option>`).join('');$('#bcSel').value='0';$('#bcSel').onchange=()=>bcFill();bcFill();enhanceSel($('#bcSel'));
  if(recv.length>1)$('#bbWarn').innerHTML+='<div class="warn e">Danh sách có nhiều đơn vị nhận khác nhau. Nên lập biên bản riêng cho từng đơn vị nhận.</div>';
  $('#bbTab').innerHTML='<thead><tr><th>TT</th><th>LSX-ĐH</th><th>Số PO</th><th>Mã SP</th><th>Tên chi tiết</th><th>ĐVT</th><th>Số lượng</th><th>Mục</th></tr></thead><tbody>'+
    rows.map((r,n)=>`<tr><td>${n+1}</td><td><b>${esc(r.b.i.lsx)}</b></td><td>${esc(r.b.i.po)}</td><td>${esc(r.b.i.part_code)}</td><td>${esc(r.b.i.part_name)}</td><td><input class="bbu" data-n="${n}" value="${esc(r.unit)}" style="width:64px"></td><td><input class="bbq" data-n="${n}" type="number" min="1" ${r.b.cap?`max="${r.b.cap}" title="Tối đa ${r.b.cap} (số đã xác nhận còn lại)"`:''} value="${r.b.q}" style="width:90px"></td><td>${esc(r.b.i.item_no)}</td></tr>`).join('')+'</tbody>';
  const keys=[...new Map(rows.map(r=>[bbKey(r.b.i),r.b.i])).values()];
  $('#bbNotes').innerHTML=keys.map(i=>`<label class="w2">${esc(i.lsx)}${i.po?' · '+esc(i.po):''}<input class="bbn" data-k="${esc(bbKey(i))}" placeholder="Ví dụ: đơn hàng, dự án, mã xe…"></label>`).join('');
  $('#bbSaveProg').checked=false;$('#bbSaveProg').closest('p').classList.toggle('hide',fromHo);
  if(fromHo)$('#bbWarn').innerHTML+='<div class="warn">Số lượng chỉ được ghi nhận vào BBGH (để không lập trùng) khi bạn bấm <b>Tải PDF</b>; <b>Tải Excel</b> chỉ để xem. Số lượng mỗi dòng không vượt số đã xác nhận còn lại.</div>';
  bbSumTxt();$('#bbDlg').showModal()}
$('#bBbgh').onclick=()=>bbOpen();
const bbParty=v=>{const[t,n]=String(v).split(':');if(t==='u'){const u=S.units[+n];return u?{name:u.name,address:u.address,rep:'',phone:''}:{}}
  if(t==='c'&&n==='g')return S.bbd.cfg.giver;return S.bbd.cfg.receivers[+n]||{}};
$('#bbRcv').onchange=()=>bbFill(bbParty($('#bbRcv').value));
$('#bgSel').onchange=()=>{const p=bbParty($('#bgSel').value);[['bgName',p.name],['bgAddr',p.address],['bgRep',p.rep],['bgPhone',p.phone]].forEach(([id,v])=>$('#'+id).value=v||'')};
$('#bbTab').addEventListener('input',e=>{const n=e.target.dataset.n;if(n==null)return;const r=S.bbd.rows[+n];
  if(e.target.classList.contains('bbq')){r.b.q=e.target.value===''?'':+e.target.value;r.b.sug=false;bbSumTxt()}else if(e.target.classList.contains('bbu'))r.unit=e.target.value});
function bbCollect(){
  const v=id=>$('#'+id).value.trim();
  for(const r of S.bbd.rows){if(!(+r.b.q>0))return{err:`Số lượng của ${r.b.i.part_code} phải lớn hơn 0`};if(r.b.cap&&+r.b.q>r.b.cap)return{err:`Số lượng của ${r.b.i.part_code} không được vượt ${r.b.cap} (số đã xác nhận còn lại)`}}
  if(!v('bbNo'))return{err:'Nhập số biên bản'};
  const notes={};$$('#bbNotes .bbn').forEach(e=>notes[e.dataset.k]=e.value.trim());
  const co=S.bbCo[+$('#bcSel').value]||S.bbCo[0],hdr={company:co.name,address:v('bcAddr'),phone:v('bcPhone'),tax:v('bcTax')};
  return{hdr,d:{no:v('bbNo'),date:$('#bbDate').value||today(),author:bbUser(),giver:{name:v('bgName'),address:v('bgAddr'),rep:v('bgRep'),phone:v('bgPhone')},rcv:{name:v('brName'),address:v('brAddr'),rep:v('brRep'),phone:v('brPhone')},
    drv:{name:v('bdName'),phone:v('bdPhone'),plate:v('bdPlate'),trip:v('bdTrip'),rack:v('bdRack')},notes,
    rows:S.bbd.rows.map(r=>({lsx:r.b.i.lsx,po:r.b.i.po,code:r.b.i.part_code,name:r.b.i.part_name||'',unit:r.unit||'CT',qty:+r.b.q,item:String(r.b.i.item_no||'')}))}}}
async function bbGo(mode){
  const c=bbCollect();if(c.err)return toast(c.err,'e');
  const bt=mode==='open'?$('#bbView'):$('#bbDl');bt.disabled=true;
  try{await bbMakePdf({...S.bbd.cfg,...c.hdr},c.d,mode);
    if(mode==='dl'){toast('Đã tạo '+c.d.no+'.pdf');
      if(S.bbd.src==='ho'){const pay=S.bbd.rows.map(r=>({id:r.b.ho,qty:+r.b.q,lsx:r.b.i.lsx,code:r.b.i.part_code})),{error}=await sb.rpc('make_bbgh',{p:pay,hdr:{no:c.d.no,date:c.d.date,rcv:c.d.rcv.name}});
        if(error)return bad('PDF đã tải nhưng CHƯA ghi nhận số lượng vào BBGH: '+error.message+(/function|schema cache|column/i.test(error.message)?' (chạy supabase_patch_handover2.sql)':''));
        $('#bbDlg').close();S.bbSel=new Set();S.bbQty={};await loadHo();drawBb();toast('Đã lập '+c.d.no+' và ghi nhận số lượng')}
      else if($('#bbSaveProg').checked){$('#bbDlg').close();drawBatch();$('#bSave').click()}}}
  catch(e){toast('Lỗi tạo PDF: '+e.message,'e')}finally{bt.disabled=false}}
function bbXlsx(){const c=bbCollect();if(c.err)return toast(c.err,'e');const d=c.d;
  const A=[[c.hdr.company],['Địa chỉ',c.hdr.address],['Điện thoại',c.hdr.phone,'','MST',c.hdr.tax],[],['BIÊN BẢN GIAO NHẬN HÀNG'],['Số biên bản',d.no,'','Ngày',d.date],[],['BÊN GIAO'],['Đơn vị',d.giver.name],['Địa chỉ',d.giver.address],['Người đại diện',d.giver.rep,'','Điện thoại',d.giver.phone],[],['BÊN NHẬN'],['Đơn vị',d.rcv.name],['Địa chỉ',d.rcv.address],['Người đại diện',d.rcv.rep,'','Điện thoại',d.rcv.phone],[],['VẬN CHUYỂN'],['Lái xe',d.drv.name,'','Điện thoại',d.drv.phone],['Biển số',d.drv.plate,'','Chuyến',d.drv.trip],['Giá/Kệ',d.drv.rack],[],
   ['STT','LSX','PO','Mục','Mã chi tiết','Tên chi tiết','ĐVT','Số lượng']];
  d.rows.forEach((r,n)=>A.push([n+1,r.lsx,r.po,r.item,r.code,r.name,r.unit,r.qty]));
  A.push(['','','','','','','Tổng',d.rows.reduce((a,r)=>a+r.qty,0)]);
  const ns=Object.entries(d.notes||{}).filter(([,v])=>v);if(ns.length){A.push([]);ns.forEach(([k,v])=>A.push([k,v]))}
  const ws=XLSX.utils.aoa_to_sheet(A);ws['!cols']=[{wch:16},{wch:18},{wch:12},{wch:8},{wch:18},{wch:30},{wch:8},{wch:12}];
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'BBGH');XLSX.writeFile(wb,d.no.replace(/[\\\/:*?"<>|]/g,'-')+'.xlsx');
  toast('Đã xuất Excel '+d.no+' (chưa ghi nhận số lượng vào BBGH, hãy Tải PDF để ghi nhận)')}
$('#bbXl').onclick=bbXlsx;
$('#bbDl').onclick=()=>bbGo('dl');$('#bbView').onclick=()=>bbGo('open');
$('#bbClose').onclick=$('#bbCancel').onclick=()=>$('#bbDlg').close();
$('#bbDlg').addEventListener('close',()=>drawBatch());

let scanInit=false;
function renderScan(){
  if(!scanInit){scanInit=true;S.mode='batch'}
  drawBatch();renderRecent();if(S.hoV==='scan')focusScan();else loadHoLazy().then(drawHo);hoBadge();camSync()}
function renderRecent(){$('#recent').innerHTML=(S.recent||[]).map((r,n)=>`<div class="row" style="padding:5px 0;border-bottom:1px solid var(--line);color:var(--ink);justify-content:space-between;flex-wrap:nowrap"><span>${r.t.toLocaleTimeString('vi-VN')} · <b>${esc(r.i.part_code)}</b> · ${esc(r.s)} · +${fmt(r.q)}</span>${r.pid&&Date.now()-r.t<600000?`<button class="btn ghost undo" data-n="${n}" style="padding:3px 10px">Hoàn tác</button>`:''}</div>`).join('')||'Chưa có.'}
$('#recent').addEventListener('click',async e=>{const b=e.target.closest('.undo');if(!b)return;const r=S.recent[+b.dataset.n];if(!r||!r.pid)return;
  if(!confirm(`Hoàn tác báo cáo +${fmt(r.q)} cho ${r.i.part_code} (${r.s})?`))return;b.disabled=true;
  if(S.hoOk!==false){const{data:hh}=await sb.from('handover').select('*').eq('from_pid',r.pid);
    if(hh&&hh.some(x=>+x.conf_qty>0||+x.ret_qty>0||+x.rcv_qty>0||+x.bb_qty>0)){b.disabled=false;return bad('Dòng này đã được công đoạn kế tiếp xử lý, không hoàn tác được')}
    if(hh&&hh.length)await sb.from('handover').delete().eq('from_pid',r.pid)}
  const{data,error}=await sb.from('progress').delete().eq('id',r.pid).select('id');
  if(error||!data?.length){b.disabled=false;return bad(error?error.message:'Không hoàn tác được (quá 10 phút hoặc chưa chạy supabase_patch_scan.sql)')}
  S.P[kS(r.i,r.s,r.v||1)]=Math.max(0,cumS(r.i,r.s,r.v||1)-r.q);S.recent.splice(+b.dataset.n,1);renderRecent();toast('Đã hoàn tác');fb(true)});

/* ---------- Chuyển giao & xác nhận giữa các công đoạn ---------- */
S.ho=[];S.hoV='scan';S.hoSel=new Set();S.hoQ={};S.pn={};
const hoScope=st=>S.me.role==='admin'||myScope().includes(st);
const hoItem=id=>S.items.find(x=>x.id===id);
const SPEC=[['material','Vật liệu'],['dim_l','Dài'],['dim_w','Rộng'],['dim_t','Dày'],['shape','Hình/Hộp'],['dn','Dn'],['dt','DT']];
const sp1=v=>v==null?'':String(v).trim();
const hasSpec=i=>SPEC.some(([k])=>sp1(i[k]));
const dimTxt=i=>[i.dim_l,i.dim_w,i.dim_t].map(sp1).filter(Boolean).join('×');
const specTxt=i=>[sp1(i.material),dimTxt(i),sp1(i.shape),sp1(i.dn)&&'Dn '+sp1(i.dn),sp1(i.dt)&&'DT '+sp1(i.dt)].filter(Boolean).join(' · ');
const specCell=i=>hasSpec(i)?`<small style="display:block;color:var(--mute);white-space:normal;line-height:1.35">${SPEC.filter(([k])=>sp1(i[k])).map(([k,l])=>`${l}: <b style="color:var(--ink)">${esc(sp1(i[k]))}</b>`).join(' · ')}</small>`:'';
const hoName=id=>S.pn[id]||'—';
const hoWhen=t=>t?new Date(t).toLocaleString('vi-VN',{hour:'2-digit',minute:'2-digit',day:'2-digit',month:'2-digit'}):'';
const hoCap=h=>{const i=hoItem(h.item_id);if(!i)return 0;return Math.max(0,Math.min(+h.pend,i.qty_required-cumS(i,h.to_stage,h.to_visit)))};
const hoMine=()=>S.ho.filter(h=>+h.pend>0&&hoScope(h.to_stage)&&hoItem(h.item_id)&&hoCap(h)>0);
const hoRets=()=>S.ho.filter(h=>h.ret_seen===false&&hoScope(h.from_stage)&&hoItem(h.item_id));
const hoRcvCap=h=>{const i=hoItem(h.item_id);return i?Math.max(0,Math.min(+h.rcv_qty,i.qty_required-cumS(i,h.to_stage,h.to_visit))):0};
const hoRcv=()=>S.ho.filter(h=>+h.rcv_qty>0&&hoScope(h.to_stage)&&hoItem(h.item_id)&&hoRcvCap(h)>0);

/* ---------- Gửi lô chờ xác nhận: tự thử lại, lưu hàng đợi cục bộ nếu mạng lỗi (không để mất lô) ---------- */
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
async function hoSend(hr){
  for(let k=0;k<4;k++){
    let todo=hr;
    if(k>0){await sleep(700*k);   // sau lỗi: kiểm tra dòng nào của lô đã vào server để không tạo trùng
      try{const{data,error}=await sb.from('handover').select('item_id,from_visit').eq('batch_id',hr[0].batch_id);if(error)throw error;
        const have=new Set((data||[]).map(x=>x.item_id+'|'+x.from_visit));todo=hr.filter(r=>!have.has(r.item_id+'|'+r.from_visit))}catch(e){if(hoMissing(e))return'missing';continue}}
    if(!todo.length)return'ok';
    // Nếu đã chạy supabase_patch_handover_trigger.sql: server có thể đã tạo lô này rồi -> bỏ qua dòng trùng (from_pid duy nhất)
    let{error}=S.hoUq===false?await sb.from('handover').insert(todo):await sb.from('handover').upsert(todo,{onConflict:'from_pid',ignoreDuplicates:true});
    if(error&&/42P10|no unique or exclusion constraint/i.test(String(error.code+' '+error.message))){S.hoUq=false;({error}=await sb.from('handover').insert(todo))}
    if(error&&String(error.code)==='23505')return'ok';
    if(!error)return'ok';
    if(hoMissing(error))return'missing'}
  return'fail'}
const hoOutGet=()=>LS.get('ho_out',[]),hoOutSet=a=>LS.set('ho_out',a);
async function hoQueue(hr){
  hoOutSet([...hoOutGet().filter(b=>b[0].batch_id!==hr[0].batch_id),hr]);
  const r=await hoSend(hr);
  if(r==='ok'){hoOutSet(hoOutGet().filter(b=>b[0].batch_id!==hr[0].batch_id));loadHo()}
  else if(r==='missing'){hoOutSet(hoOutGet().filter(b=>b[0].batch_id!==hr[0].batch_id));S.hoOk=false;hoBadge();toast('Đã lưu tiến độ nhưng chưa tạo được lô chờ xác nhận cho công đoạn kế tiếp (chạy supabase_patch_handover.sql)','e')}
  else toast('Mạng chập chờn: đã lưu tiến độ, lô chờ xác nhận sẽ tự gửi lại khi có mạng','e')}
let hoFlushing=false;
async function hoFlush(){if(hoFlushing||S.hoOk===false||!S.me)return;const q=hoOutGet();if(!q.length)return;hoFlushing=true;
  try{for(const b of q){const r=await hoSend(b);if(r==='ok'||r==='missing')hoOutSet(hoOutGet().filter(x=>x[0].batch_id!==b[0].batch_id));if(r==='fail')break}}finally{hoFlushing=false}
  if(!hoOutGet().length)loadHo()}
// Lỗi “thiếu bảng/cột” (chưa chạy SQL) khác với lỗi mạng tạm thời: chỉ lỗi thiếu mới tắt tính năng chuyển giao
const hoMissing=e=>/42P01|42703|PGRST20[45]|does not exist|schema cache|Could not find/i.test(String((e&&(e.code+' '+e.message))||e||''));
let hoFly=null,hoNext=null;
// Một lượt tải tại một thời điểm; yêu cầu đến khi đang tải sẽ được chạy lại sau đó để không nhận dữ liệu cũ
// Khi chuyển tab: bỏ qua nếu vừa tải dưới 60 giây; có SQL v7 thì hỏi 1 truy vấn nhỏ xem bảng chuyển giao có đổi không
async function loadHoLazy(){if(S.hoOk===false||!S.me)return;if(S.hoAt&&Date.now()-S.hoAt<60000)return;
  if(S.v7&&S.hoVer!=null){try{const st=await syState();if(st&&st.ver.handover===S.hoVer){S.hoAt=Date.now();return}}catch(e){}}
  return loadHo()}
function loadHo(){if(S.hoOk===false||!S.me)return Promise.resolve();
  const run=()=>{const p=loadHoRun().finally(()=>{if(hoFly===p)hoFly=null});hoFly=p;return p};
  if(!hoFly)return run();
  if(!hoNext)hoNext=hoFly.catch(()=>{}).then(()=>{hoNext=null;return run()});
  return hoNext}
const hoSig=()=>(S.hoOk?S.ho:[]).map(h=>h.id+':'+h.pend+':'+(h.rcv_qty||0)+':'+(h.conf_qty||0)+':'+(h.ret_qty||0)).join('|');
// Cột handover cần dùng (bỏ cột log: lịch sử thao tác dạng jsonb, lớn dần, app không đọc)
const HO_COLS='id,batch_id,item_id,from_stage,from_visit,to_stage,to_visit,qty,conf_qty,ret_qty,rcv_qty,bb_qty,pend,bbable,from_pid,created_by,created_at,last_by,last_at,last_note,ret_seen';
let hoCols=HO_COLS;
async function loadHoRun(){const hv=S.lastSt&&S.lastSt.ver?S.lastSt.ver.handover:null;
  const ord=q=>q.order('created_at',{ascending:false}).order('id',{ascending:true});   // khóa phụ id: phân trang ổn định, không sót/trùng dòng
  try{
    let ho;try{ho=await all(()=>ord(sb.from('handover').select(hoCols).or('pend.gt.0,ret_seen.eq.false')))}catch(e){if(hoCols!=='*'&&/42703|column/i.test(String(e.code+' '+e.message))){hoCols='*';ho=await all(()=>ord(sb.from('handover').select('*').or('pend.gt.0,ret_seen.eq.false')))}else throw e}
    let ho2=S.ho2,down=S.hoDown||[];
    try{const m=new Map(ho.map(h=>[h.id,h])),ex=await all(()=>ord(sb.from('handover').select(hoCols).gt('rcv_qty',0)));ex.forEach(h=>m.set(h.id,h));
      if(bbAllowed()){const ds=S.stages.filter(canBbStage);if(ds.length){const bb=await all(()=>ord(sb.from('handover').select(hoCols).gt('bbable',0).in('to_stage',ds)));bb.forEach(h=>m.set(h.id,h));down=await all(()=>sb.from('handover').select('id,item_id,from_stage,from_visit,conf_qty,rcv_qty').in('from_stage',ds).or('conf_qty.gt.0,rcv_qty.gt.0').order('id',{ascending:true}))}else down=[]}else down=[];
      ho=[...m.values()].sort((x,y)=>String(y.created_at).localeCompare(String(x.created_at))||String(x.id).localeCompare(String(y.id)));ho2=true}
    catch(e){if(hoMissing(e)){ho2=false;down=[]}else throw e}
    S.ho=ho;S.hoDown=down;S.ho2=ho2;S.hoOk=true;S.hoErr=0;S.hoAt=Date.now();S.hoVer=hv;
    const need=[...new Set(S.ho.flatMap(h=>[h.created_by,h.last_by]).filter(x=>x&&!S.pn[x]))];
    if(need.length){try{const{data}=await sb.from('profiles').select('id,full_name,email').in('id',need);(data||[]).forEach(p=>S.pn[p.id]=p.full_name||(p.email||'').replace(DOM,''))}catch(e){}}}
  catch(e){if(hoMissing(e)){S.hoOk=false;S.ho=[]}else S.hoErr=(S.hoErr||0)+1}   // lỗi mạng tạm thời: giữ nguyên dữ liệu cũ, lần sau tải lại
  hoBadge()}
function hoBadge(){const on=S.hoOk===true,n=on?hoMine().length:0,r=on?hoRets().length:0;
  $('#hoSeg').classList.toggle('hide',!on);$('#hoN').textContent=n;$('#hoN').classList.toggle('z',!n);const rv=on&&S.ho2?hoRcv().length:0;$('#hoV').textContent=rv;$('#hoV').classList.toggle('z',!rv);$('#hoSegRcv').classList.toggle('hide',!S.ho2);$('#hoR').textContent=r;$('#hoR').classList.toggle('z',!r);
  let nb=$('#navN');const btn=$('.side nav button[data-t="scan"]');if(btn&&!nb){nb=document.createElement('span');nb.id='navN';nb.className='nb';btn.appendChild(nb)}
  if(nb){nb.textContent=n+r;nb.classList.toggle('hide',!(n+r))}
  const ban=$('#hoBan');ban.classList.toggle('hide',!(n+r)||S.hoV!=='scan');
  ban.innerHTML=(n?`<button type="button" data-v="in">📥 ${n} dòng chờ bạn xác nhận · Xem</button>`:'')+(r?`<button type="button" class="r" data-v="ret">↩ ${r} dòng bị trả lại · Xem</button>`:'')}
function setHoV(v){S.hoV=v;$$('#hoSeg button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
  $('#scanView').classList.toggle('hide',v!=='scan');$('#hoView').classList.toggle('hide',v==='scan');hoBadge();
  if(v==='scan'){focusScan();return}
  $('#hoAct').classList.toggle('hide',v!=='in');$('#hoAct2').classList.toggle('hide',v!=='ret');$('#hoAct3').classList.toggle('hide',v!=='rcv');$('#hoDel').classList.toggle('hide',!(S.me&&S.me.role==='admin'));$('#hoPurge').classList.toggle('hide',!(S.me&&S.me.role==='admin'));$('#hoRc').classList.toggle('hide',!S.ho2);$('#hoBb').classList.toggle('hide',!(S.ho2&&bbAllowed()));
  loadHo().then(drawHo)}
$('#hoSeg').onclick=e=>{const b=e.target.closest('button[data-v]');if(b)setHoV(b.dataset.v)};
$('#hoBan').onclick=e=>{const b=e.target.closest('button[data-v]');if(b)setHoV(b.dataset.v)};
$('#hoRef').onclick=()=>loadHo().then(drawHo);
$('#hoQ').oninput=()=>drawHo();$('#hoSt').onchange=()=>drawHo();
function hoSums(){const rows=hoMine().filter(h=>S.hoSel.has(h.id));const rcvV=S.hoV==='rcv',rows2=rcvV?hoRcv().filter(h=>S.hoSel.has(h.id)):rows;if(rcvV){$('#hoSum3').textContent=rows2.length?`Đã chọn ${rows2.length} dòng · ${fmt(rows2.reduce((a,h)=>a+(+(S.hoQ[h.id]??hoRcvCap(h))||0),0))} sản phẩm`:'Chọn các dòng cần báo tiến độ';$('#hoRp').disabled=$('#hoDel').disabled=!rows2.length;return}
  $('#hoSum').textContent=rows.length?`Đã chọn ${rows.length} dòng · ${fmt(rows.reduce((a,h)=>a+(+(S.hoQ[h.id]??hoCap(h))||0),0))} sản phẩm`:'Chọn các dòng cần xác nhận hoặc trả lại';
  $('#hoRt').disabled=$('#hoRc').disabled=!rows.length}
function drawHo(){
  if(S.hoV==='scan')return;const inV=S.hoV==='in',adm=S.me.role==='admin';
  $('#hoT').textContent=inV?'Lô chờ xác nhận':S.hoV==='rcv'?'Đã nhận, chưa báo tiến độ':'Đã xử lý';
  const rcvV=S.hoV==='rcv',sts=[...new Set((inV?hoMine():rcvV?hoRcv():hoRets()).map(h=>inV||rcvV?h.to_stage:h.from_stage))],cur=$('#hoSt').value;
  $('#hoSt').innerHTML='<option value="">'+(inV?'Mọi công đoạn nhận':'Mọi công đoạn')+'</option>'+sts.map(x=>`<option ${x===cur?'selected':''}>${esc(x)}</option>`).join('');$('#hoSt').classList.toggle('hide',sts.length<2);
  const k=normTxt($('#hoQ').value),stf=$('#hoSt').value,match=h=>{const i=hoItem(h.item_id);return(!stf||(inV||rcvV?h.to_stage:h.from_stage)===stf)&&(!k||normTxt(i.lsx+' '+i.part_code+' '+(i.part_name||'')+' '+i.po).includes(k))};
  if(rcvV){const rows=hoRcv().filter(match);S.hoSel=new Set([...S.hoSel].filter(id=>rows.some(h=>h.id===id)));const pp=pgPage('hor',rows,k+'|'+stf);
    $('#hoList').innerHTML=rows.length?`<div class="tw"><table class="bt"><thead><tr><th></th><th>Nhận lúc</th><th>Từ → Đến</th><th>LSX</th><th>Mã CT</th><th>Tên chi tiết</th><th>Đã nhận</th><th>Đã lập BBGH</th><th>Báo tối đa</th><th>SL báo tiến độ</th></tr></thead><tbody>`+pp.rows.map(h=>{const i=hoItem(h.item_id),cap=hoRcvCap(h),q=Math.min(S.hoQ[h.id]??cap,cap);return`<tr class="${S.hoSel.has(h.id)?'sel':''}" data-id="${h.id}"><td><input type="checkbox" class="hck" data-id="${h.id}" ${S.hoSel.has(h.id)?'checked':''} ${cap<=0?'disabled':''}></td><td>${hoWhen(h.last_at)}</td><td>${esc(h.from_stage)} → ${esc(h.to_stage)}</td><td>${esc(i.lsx)}</td><td><b>${esc(i.part_code)}</b></td><td>${esc(i.part_name)}</td><td><b>${fmt(h.rcv_qty)}</b></td><td>${fmt(h.bb_qty||0)}</td><td>${fmt(cap)}${cap<+h.rcv_qty?'<small style="color:var(--late)">đủ SL/ĐH</small>':''}</td><td><input class="hq" type="number" min="1" max="${cap}" step="1" data-id="${h.id}" value="${cap>0?q:''}" ${cap<=0?'disabled':''}></td></tr>`}).join('')+'</tbody></table></div>':'<p style="color:var(--mute);padding:14px 4px">Không có dòng nào đã nhận mà chưa báo tiến độ.</p>';
    pgBar('hor','#hoList',rows.length,drawHo);hoSums();$('#hoAllR').checked=rows.length>0&&rows.filter(h=>hoRcvCap(h)>0).every(h=>S.hoSel.has(h.id));return}
  if(!inV){const rows=hoRets().filter(match);hoSums2(rows);
    $('#hoList').innerHTML=rows.length?`<div class="tw"><table class="bt"><thead><tr><th>Thời gian</th><th>Chuyển</th><th>LSX</th><th>Mã CT</th><th>Tên chi tiết</th><th>SL trả</th><th>Lý do</th><th>Người trả</th><th></th></tr></thead><tbody>`+rows.map(h=>{const i=hoItem(h.item_id);return`<tr><td>${hoWhen(h.last_at)}</td><td>${esc(h.from_stage)} → ${esc(h.to_stage)}</td><td>${esc(i.lsx)}</td><td><b>${esc(i.part_code)}</b></td><td>${esc(i.part_name)}</td><td><b>${fmt(h.ret_qty)}</b></td><td style="white-space:normal;min-width:180px">${esc(h.last_note||'')}</td><td>${esc(hoName(h.last_by))}</td><td><button class="btn ghost hak" data-id="${h.id}" style="padding:4px 10px">Đã xem</button></td></tr>`}).join('')+'</tbody></table></div>':'<p style="color:var(--mute);padding:14px 4px">Không có mục nào bị trả lại.</p>';
    $('#pg-ho')&&$('#pg-ho').classList.add('hide');return}
  const rows=hoMine().filter(match),G=new Map();rows.forEach(h=>{const g=G.get(h.batch_id)||{b:h.batch_id,rows:[],t:h.created_at,by:h.created_by,f:h.from_stage,to:h.to_stage};g.rows.push(h);G.set(h.batch_id,g)});
  const gs=[...G.values()];const pp=pgPage('ho',gs,k+'|'+stf);
  S.hoSel=new Set([...S.hoSel].filter(id=>rows.some(h=>h.id===id)));
  $('#hoList').innerHTML=pp.rows.map(g=>`<div class="hob" data-b="${g.b}"><div class="hobh"><input type="checkbox" class="hbk" data-b="${g.b}" title="Chọn cả lô"><span><b>${esc(g.f)}</b> → <b>${esc(g.to)}</b></span><span class="mu">${esc(hoName(g.by))} · ${hoWhen(g.t)}</span><span class="c s-doing">${g.rows.length} dòng · ${fmt(g.rows.reduce((a,h)=>a+(+h.pend),0))} SP</span><span class="sp"></span><button type="button" class="btn hbq" data-b="${g.b}" style="padding:6px 12px">Xác nhận cả lô</button></div>
   <div class="tw" style="border:0;border-radius:0;max-height:none"><table class="bt"><thead><tr><th></th><th>LSX</th><th>Mục</th><th>Tên chi tiết</th><th>SL chuyển</th><th>Đang chờ</th><th>Nhận tối đa</th><th>SL xác nhận</th><th>CĐ kế tiếp</th></tr></thead><tbody>`+
   g.rows.map(h=>{const i=hoItem(h.item_id),cap=hoCap(h),q=Math.min(S.hoQ[h.id]??cap,cap);return`<tr class="${S.hoSel.has(h.id)?'sel':''}" data-id="${h.id}"><td><input type="checkbox" class="hck" data-id="${h.id}" ${S.hoSel.has(h.id)?'checked':''} ${cap<=0?'disabled':''}></td><td>${esc(i.lsx)}</td><td><b>${esc(i.item_no)||'—'}</b></td><td>${esc(i.part_name)}</td><td>${fmt(h.qty)}</td><td>${fmt(h.pend)}${+h.pend<+h.qty?`<small>đã xử lý ${fmt(+h.qty-+h.pend)}</small>`:''}</td><td>${fmt(cap)}${cap<+h.pend?`<small style="color:var(--late)">đủ SL/ĐH</small>`:''}</td><td><input class="hq" type="number" min="1" max="${cap}" step="1" data-id="${h.id}" value="${cap>0?q:''}" ${cap<=0?'disabled':''}></td><td>${(()=>{const x=stepsAt(i,h.to_stage).find(y=>y.v===h.to_visit),nx=x&&nextStep(i,x);return nx?stChip(nx.s):'<span style="color:var(--ok)">Cuối</span>'})()}</td></tr>`}).join('')+'</tbody></table></div></div>').join('')||'<p style="color:var(--mute);padding:14px 4px">Không có lô nào chờ xác nhận.</p>';
  pgBar('ho','#hoList',gs.length,drawHo);hoSums();$('#hoAll').checked=rows.length>0&&rows.every(h=>S.hoSel.has(h.id)||hoCap(h)<=0)&&rows.some(h=>hoCap(h)>0)}
function hoSums2(rows){$('#hoSum2').textContent=rows.length?`${rows.length} dòng bị trả lại chưa xem`:''}
$('#hoList').addEventListener('change',e=>{const t=e.target;
  if(t.classList.contains('hck')){t.checked?S.hoSel.add(+t.dataset.id):S.hoSel.delete(+t.dataset.id);t.closest('tr').classList.toggle('sel',t.checked);hoSums()}
  else if(t.classList.contains('hbk')){const b=t.dataset.b;hoMine().filter(h=>h.batch_id===b&&hoCap(h)>0).forEach(h=>t.checked?S.hoSel.add(h.id):S.hoSel.delete(h.id));drawHo()}
  else if(t.classList.contains('hq')){const id=+t.dataset.id,h=S.ho.find(x=>x.id===id),cap=S.hoV==='rcv'?hoRcvCap(h):hoCap(h),v=Math.floor(+t.value);S.hoQ[id]=v>0?Math.min(v,cap):cap;t.value=S.hoQ[id];hoSums()}});
$('#hoList').addEventListener('click',e=>{const q=e.target.closest('.hbq'),a=e.target.closest('.hak');
  if(q)hoConfirm(hoMine().filter(h=>h.batch_id===q.dataset.b&&hoCap(h)>0).map(h=>h.id));
  if(a)hoAck([+a.dataset.id])});
$('#hoAll').onchange=e=>{const on=e.target.checked,k=normTxt($('#hoQ').value),stf=$('#hoSt').value;
  hoMine().filter(h=>{const i=hoItem(h.item_id);return(!stf||h.to_stage===stf)&&(!k||normTxt(i.lsx+' '+i.part_code+' '+(i.part_name||'')+' '+i.po).includes(k))&&hoCap(h)>0}).forEach(h=>on?S.hoSel.add(h.id):S.hoSel.delete(h.id));drawHo()};
$('#hoRt').onclick=()=>hoReturn([...S.hoSel]);
async function hoConfirm(ids){
  const rows=ids.map(id=>S.ho.find(h=>h.id===id)).filter(Boolean);if(!rows.length)return toast('Chưa chọn dòng nào','e');
  const pay=rows.map(h=>({id:h.id,qty:Math.min(S.hoQ[h.id]??hoCap(h),hoCap(h))}));if(pay.some(p=>!(p.qty>0)))return bad('Có dòng chưa có số lượng hợp lệ');
  const tot=pay.reduce((a,p)=>a+p.qty,0);if(!confirm(`Xác nhận đã nhận ${rows.length} dòng · ${fmt(tot)} sản phẩm?\nTiến độ công đoạn của bạn báo bằng cách quét như bình thường.`))return;
  $('#hoRc').disabled=true;const ok=await hoRpc('receive_handovers',pay);$('#hoRc').disabled=false;if(!ok)return;
  rows.forEach(h=>{S.hoSel.delete(h.id);delete S.hoQ[h.id]});await loadHo();drawHo();toast(`Đã xác nhận nhận ${rows.length} dòng · ${fmt(tot)} sản phẩm`);fb(true)}
let hrIds=[];
function hoReturn(ids){const rows=ids.map(id=>S.ho.find(h=>h.id===id)).filter(Boolean);if(!rows.length)return toast('Chưa chọn dòng nào','e');hrIds=rows.map(h=>h.id);
  $('#hrTab').innerHTML='<thead><tr><th>LSX</th><th>Mã CT</th><th>Từ</th><th>Đang chờ</th><th>SL trả lại</th></tr></thead><tbody>'+rows.map(h=>{const i=hoItem(h.item_id);return`<tr data-id="${h.id}"><td>${esc(i.lsx)}</td><td><b>${esc(i.part_code)}</b></td><td>${esc(h.from_stage)}</td><td>${fmt(h.pend)}</td><td><input type="number" min="1" max="${h.pend}" step="1" value="${h.pend}" style="width:84px;padding:5px 6px;border:1px solid var(--line);border-radius:6px;font:inherit;font-size:13px"></td></tr>`}).join('')+'</tbody>';
  $('#hrWhy').selectedIndex=0;$('#hrNote').value='';$('#hoRetDlg').showModal();setTimeout(()=>$('#hrNote').focus(),30)}
$('#hrCancel').onclick=()=>$('#hoRetDlg').close();
$('#hrOk').onclick=async()=>{
  const why=$('#hrWhy').value,note=$('#hrNote').value.trim();if(/^Khác/.test(why)&&!note)return toast('Chọn “Khác” thì cần ghi rõ lý do','e');
  const pay=[];for(const tr of $$('#hrTab tbody tr')){const id=+tr.dataset.id,h=S.ho.find(x=>x.id===id),q=Math.floor(+tr.querySelector('input').value);if(!(q>0&&q<=+h.pend))return toast('Số lượng trả lại không hợp lệ','e');pay.push({id,qty:q,note:(/^Khác/.test(why)?'':why+(note?' – ':''))+note})}
  $('#hrOk').disabled=true;const{error}=await sb.rpc('return_handovers',{p:pay});$('#hrOk').disabled=false;
  if(error)return bad(error.message+(/function|schema cache/i.test(error.message)?' (chạy supabase_patch_handover.sql)':''));
  pay.forEach(p=>{const h=S.ho.find(x=>x.id===p.id),i=hoItem(h.item_id),k=kS(i,h.from_stage,h.from_visit);S.P[k]=Math.max(0,(S.P[k]||0)-p.qty);S.hoSel.delete(p.id)});
  $('#hoRetDlg').close();await loadHo();drawHo();toast(`Đã trả lại ${pay.length} dòng`);fb(true)};
async function hoAck(ids){if(!ids.length)return;const{error}=await sb.rpc('ack_handovers',{p_ids:ids});if(error)return bad(error.message);await loadHo();drawHo()}
$('#hoAck').onclick=()=>hoAck(hoRets().filter(h=>{const k=normTxt($('#hoQ').value),i=hoItem(h.item_id),stf=$('#hoSt').value;return(!stf||h.from_stage===stf)&&(!k||normTxt(i.lsx+' '+i.part_code+' '+(i.part_name||'')+' '+i.po).includes(k))}).map(h=>h.id));
$('#hoAllR').onchange=e=>{const on=e.target.checked,k=normTxt($('#hoQ').value),stf=$('#hoSt').value;
  hoRcv().filter(h=>{const i=hoItem(h.item_id);return(!stf||h.to_stage===stf)&&(!k||normTxt(i.lsx+' '+i.part_code+' '+(i.part_name||'')+' '+i.po).includes(k))&&hoRcvCap(h)>0}).forEach(h=>on?S.hoSel.add(h.id):S.hoSel.delete(h.id));drawHo()};
$('#hoBb').onclick=()=>switchTab('bb');
async function hoRpc(fn,pay,okMsg){const{error}=await sb.rpc(fn,{p:pay});if(error)return bad(error.message+(/function|schema cache|column/i.test(error.message)?(fn==='delete_received'?' (chạy supabase_patch_handover3.sql)':' (chạy supabase_patch_handover2.sql)'):''));return true}
$('#hoRc').onclick=()=>hoConfirm([...S.hoSel]);
$('#hoPurge').onclick=async()=>{if(!S.me||S.me.role!=='admin')return deny('dọn dòng chuyển giao');
  const b=$('#hoPurge');b.disabled=true;let r=await sb.rpc('purge_hidden_handover',{p_apply:false});
  if(r.error){b.disabled=false;return bad(r.error.message+(/function|schema cache/i.test(r.error.message)?' (chạy supabase_patch_sg_v4.sql)':''))}
  const d=r.data||{};if(!(d.pend_rows||d.rcv_rows)){b.disabled=false;return toast('Không có dòng nào cần dọn')}
  if(!confirm(`Dọn các dòng chuyển giao đã bị ẩn vì chi tiết đã đủ SL/ĐH?\n· Chờ xác nhận: ${d.pend_rows} dòng · ${fmt(d.pend_qty)} sản phẩm\n· Đã nhận chưa báo: ${d.rcv_rows} dòng · ${fmt(d.rcv_qty)} sản phẩm\nKhông đụng tới phần đã xác nhận, đã trả lại hoặc đã lập BBGH. Không hoàn tác được.`)){b.disabled=false;return}
  r=await sb.rpc('purge_hidden_handover',{p_apply:true});b.disabled=false;if(r.error)return bad(r.error.message);
  await loadHo();drawHo();toast(`Đã dọn ${(r.data.pend_rows||0)+(r.data.rcv_rows||0)} dòng`)};
$('#hoDel').onclick=async()=>{if(!S.me||S.me.role!=='admin')return deny('xóa dòng đã nhận');
  const rows=[...S.hoSel].map(id=>S.ho.find(h=>h.id===id)).filter(Boolean);if(!rows.length)return toast('Chưa chọn dòng nào','e');
  const blocked=rows.filter(h=>+h.bb_qty>0);if(blocked.length)return bad(`${blocked.length} dòng đã lập BBGH nên không xóa được. Bỏ chọn các dòng đó rồi thử lại.`);
  const tot=rows.reduce((a,h)=>a+(+h.rcv_qty),0);if(!confirm(`Xóa ${rows.length} dòng “đã nhận, chưa báo” · ${fmt(tot)} sản phẩm?\nTiến độ đã báo ở công đoạn gửi được giữ nguyên. Không hoàn tác được.`))return;
  $('#hoDel').disabled=true;const ok=await hoRpc('delete_received',rows.map(h=>({id:h.id})));$('#hoDel').disabled=false;if(!ok)return;
  rows.forEach(h=>{S.hoSel.delete(h.id);delete S.hoQ[h.id]});await loadHo();drawHo();toast(`Đã xóa ${rows.length} dòng đã nhận chưa báo`)};
$('#hoRp').onclick=async()=>{const rows=[...S.hoSel].map(id=>S.ho.find(h=>h.id===id)).filter(Boolean);if(!rows.length)return toast('Chưa chọn dòng nào','e');
  const pay=[];for(const h of rows){const i=hoItem(h.item_id),cap=hoRcvCap(h),q=Math.min(S.hoQ[h.id]??cap,cap);if(!(q>0))return bad(`Dòng ${i.part_code} chưa có số lượng hợp lệ`);
    const x=stepsAt(i,h.to_stage).find(y=>y.v===h.to_visit),nx=x&&nextStep(i,x);pay.push({id:h.id,qty:q,ns:nx?nx.s:'',nv:nx?nx.v:1})}
  const tot=pay.reduce((a,p)=>a+p.qty,0);if(!confirm(`Báo tiến độ ${rows.length} dòng · ${fmt(tot)} sản phẩm?`))return;
  $('#hoRp').disabled=true;const ok=await hoRpc('report_received',pay);$('#hoRp').disabled=false;if(!ok)return;
  const its=[];rows.forEach((h,n)=>{const i=hoItem(h.item_id);S.P[kS(i,h.to_stage,h.to_visit)]=cumS(i,h.to_stage,h.to_visit)+pay[n].qty;its.push(i);S.hoSel.delete(h.id);delete S.hoQ[h.id]});
  await loadHo();drawHo();archiveDone(its);toast(`Đã báo tiến độ ${rows.length} dòng · ${fmt(tot)} sản phẩm`);fb(true)};
/* ---------- TAB: Tạo BBGH từ các lô đã xác nhận ---------- */
S.bbSel=new Set();S.bbQty={};
/* Số còn lập được BBGH = đã xác nhận − đã lập BBGH − phần công đoạn liền sau đã nhận/xác nhận (trừ dần từ lô cũ nhất) */
function bbCalc(){const G=new Map(),Dn=new Map();(S.hoDown||[]).forEach(d=>{const k=d.item_id+'|'+d.from_stage+'|'+d.from_visit;Dn.set(k,(Dn.get(k)||0)+(+d.conf_qty||0)+(+d.rcv_qty||0))});
  S.ho.filter(h=>+h.bbable>0&&canBbStage(h.to_stage)).forEach(h=>{const k=h.item_id+'|'+h.to_stage+'|'+h.to_visit;(G.get(k)||G.set(k,[]).get(k)).push(h)});
  const E=new Map();G.forEach((rs,k)=>{let rem=Dn.get(k)||0;rs.sort((a,b)=>String(a.created_at).localeCompare(String(b.created_at))).forEach(h=>{const b=+h.bbable,t=Math.min(rem,b);rem-=t;E.set(h.id,{av:b-t,dn:t})})});S.bbEff=E}
const bbAv=h=>(S.bbEff&&S.bbEff.get(h.id)?S.bbEff.get(h.id).av:+h.bbable);
const bbRows=()=>{bbCalc();return S.ho.filter(h=>+h.bbable>0&&canBbStage(h.to_stage)&&hoScope(h.to_stage)&&hoItem(h.item_id)&&bbAv(h)>0)};
const bbMatch=h=>{const k=normTxt($('#bbQ').value),i=hoItem(h.item_id);return!k||normTxt(i.lsx+' '+i.po+' '+i.part_code+' '+(i.part_name||'')+' '+(i.receiver||'')).includes(k)};
const bbQ=h=>Math.max(1,Math.min(bbAv(h),Math.floor(+S.bbQty[h.id])>0?Math.floor(+S.bbQty[h.id]):bbAv(h)));
async function renderBb(){$('#bbMiss').classList.toggle('hide',S.ho2!==false);await loadHo();$('#bbMiss').classList.toggle('hide',S.hoOk!==false?S.ho2!==false:false);if(S.hoOk===false)$('#bbMiss').classList.remove('hide');drawBb()}
function bbSums(){const rows=bbRows().filter(h=>S.bbSel.has(h.id));$('#bbSelSum').textContent=rows.length?`Đã chọn ${rows.length} dòng · ${fmt(rows.reduce((a,h)=>a+bbQ(h),0))} sản phẩm`:'Chọn các dòng cần lập BBGH';$('#bbMk').disabled=!rows.length;$('#bbMk').textContent=rows.length?`Tạo BBGH (${rows.length} dòng)`:'Tạo BBGH'}
function drawBb(){const rows=bbRows().filter(bbMatch),G=new Map();rows.forEach(h=>{const g=G.get(h.batch_id)||{b:h.batch_id,rows:[],t:h.created_at,by:h.created_by,f:h.from_stage};g.rows.push(h);G.set(h.batch_id,g)});
  const gs=[...G.values()],pp=pgPage('bb',gs,$('#bbQ').value);S.bbSel=new Set([...S.bbSel].filter(id=>bbRows().some(h=>h.id===id)));
  $('#bbList').innerHTML=pp.rows.map(g=>`<div class="hob" data-b="${g.b}"><div class="hobh"><input type="checkbox" class="bbk" data-b="${g.b}" title="Chọn cả lô"><span>Lô từ <b>${esc(g.f)}</b></span><span class="mu">${esc(hoName(g.by))} · ${hoWhen(g.t)}</span><span class="c s-doing">${g.rows.length} dòng · ${fmt(g.rows.reduce((a,h)=>a+bbAv(h),0))} SP chưa lập BBGH</span></div>
   <div class="tw" style="border:0;border-radius:0;max-height:none"><table class="bt"><thead><tr><th></th><th>LSX</th><th>PO</th><th>Mã CT</th><th>Tên chi tiết</th><th>Đơn vị nhận</th><th>Đã xác nhận</th><th>Đã lập BBGH</th><th>CĐ kế đã nhận</th><th>Còn lại</th><th>SL BBGH</th></tr></thead><tbody>`+
   g.rows.map(h=>{const i=hoItem(h.item_id);return`<tr class="${S.bbSel.has(h.id)?'sel':''}" data-id="${h.id}"><td><input type="checkbox" class="bck" data-id="${h.id}" ${S.bbSel.has(h.id)?'checked':''}></td><td>${esc(i.lsx)}</td><td>${esc(i.po)}</td><td><b>${esc(i.part_code)}</b></td><td>${esc(i.part_name)}</td><td>${esc(i.receiver)}</td><td>${fmt(+h.conf_qty+ +h.rcv_qty)}</td><td>${fmt(h.bb_qty||0)}</td><td>${fmt((S.bbEff.get(h.id)||{}).dn||0)}</td><td><b>${fmt(bbAv(h))}</b></td><td><input class="bcq" type="number" min="1" max="${bbAv(h)}" step="1" data-id="${h.id}" value="${bbQ(h)}" style="width:84px;padding:5px 6px;border:1px solid var(--line);border-radius:6px;font:inherit;font-size:13px"></td></tr>`}).join('')+'</tbody></table></div></div>').join('')||'<p style="color:var(--mute);padding:14px 4px">Chưa có dòng nào đã xác nhận để lập BBGH. Dòng xuất hiện ở đây sau khi công đoạn Giao hàng xác nhận lô nhận từ công đoạn trước.</p>';
  pgBar('bb','#bbList',gs.length,drawBb);bbSums();$('#bbAll').checked=rows.length>0&&rows.every(h=>S.bbSel.has(h.id))}
$('#bbList').addEventListener('change',e=>{const t=e.target;
  if(t.classList.contains('bck')){t.checked?S.bbSel.add(+t.dataset.id):S.bbSel.delete(+t.dataset.id);t.closest('tr').classList.toggle('sel',t.checked);bbSums()}
  else if(t.classList.contains('bbk')){bbRows().filter(h=>h.batch_id===t.dataset.b).forEach(h=>t.checked?S.bbSel.add(h.id):S.bbSel.delete(h.id));drawBb()}
  else if(t.classList.contains('bcq')){const id=+t.dataset.id,h=S.ho.find(x=>x.id===id),v=Math.floor(+t.value);S.bbQty[id]=v>0?Math.min(v,bbAv(h)):bbAv(h);t.value=S.bbQty[id];bbSums()}});
$('#bbAll').onchange=e=>{bbRows().filter(bbMatch).forEach(h=>e.target.checked?S.bbSel.add(h.id):S.bbSel.delete(h.id));drawBb()};
$('#bbQ').oninput=()=>drawBb();$('#bbRef').onclick=()=>renderBb();
$('#bbMk').onclick=()=>{const rows=bbRows().filter(h=>S.bbSel.has(h.id));if(!rows.length)return toast('Chưa chọn dòng nào','e');
  bbOpen(rows.map(h=>({i:hoItem(h.item_id),q:bbQ(h),cap:bbAv(h),ho:h.id})))};
async function hoPoll(){if(S.hoOk===false||!S.me||!S.items)return;await hoFlush();const g0=hoSig();await loadHo();if(hoSig()!==g0){if(S.tab==='rep')renderReport();else if(S.tab==='ovw')drawOvw()}const a=document.activeElement;if(S.hoV!=='scan'&&!(a&&$('#hoView').contains(a)&&a.tagName==='INPUT')&&!$('#hoRetDlg').open)drawHo()}

/* ---------- TAB: Scan kiểm tra công đoạn liền trước / liền sau ---------- */
S.chk=[];S.chkLast=null;
async function checkScan(code){
  S.chkRaw=String(code||'');const r=resolveCode(code);if(!r.item)return bad(r.err||'Mã trống');const i=r.item;
  try{const{data}=await sb.from(S.stepOk?'v_progress_step':'v_progress').select('*').eq('item_id',i.id);
    if(data){Object.keys(S.P).forEach(k=>{if(k.startsWith(i.id+'|'))delete S.P[k]});data.forEach(x=>S.P[x.item_id+'|'+x.stage+'|'+(x.visit||1)]=+x.qty)}}catch(e){}
  S.chk=[{t:new Date(),i},...S.chk.filter(x=>x.i.id!==i.id)].slice(0,8);
  const ok=showCheck(i);fb(ok);renderChkRecent()}
function showCheck(i){
  const s=$('#chkStage').value,rt=stepsOf(i),R=i.qty_required,at=stepsAt(i,s),cur=at.find(x=>cumS(i,s,x.v)<R)||at[at.length-1]||null;S.chkLast=i;
  const pv=cur&&prevStep(i,cur),nx=cur&&nextStep(i,cur),c=cur?cumS(i,cur.s,cur.v):0,bn=y=>`${stChip(y.s)} (bước ${y.k+1})`;
  const v=[];let ok=true;
  if(!cur){ok=false;v.push(['er',`Chi tiết này <b>không đi qua</b> công đoạn ${stChip(s)}. Trình tự của chi tiết: ${rt.map(x=>bn(x)).join(' → ')||'—'}`])}
  else{
    if(at.length>1)v.push(['in',`${stChip(s)} được đi qua <b>${at.length} lần</b> (bước ${at.map(x=>x.k+1).join(', ')}); đang xem lần ${cur.v}, bước ${cur.k+1}.`]);
    if(pv){const cp=cumS(i,pv.s,pv.v),av=cp-c;
      if(c>cp){ok=false;v.push(['er',`<b>Lệch số liệu:</b> lũy kế ${bn(cur)} (${fmt(c)}) lớn hơn công đoạn liền trước ${bn(pv)} (${fmt(cp)}). Hãy kiểm tra lại báo cáo.`])}
      else if(av>0)v.push(['ok',`Công đoạn liền trước ${bn(pv)} đã làm <b>${fmt(cp)}</b>/${fmt(R)}. ${stChip(s)} có thể nhận làm thêm tối đa <b>${fmt(Math.min(av,R-c))}</b>.`]);
      else v.push(['wr',`Công đoạn liền trước ${bn(pv)} đã làm <b>${fmt(cp)}</b>/${fmt(R)}, ${c>=R?'công đoạn này đã đủ số lượng.':'<b>chưa có hàng mới</b> chuyển sang cho '+esc(s)+'.'}`])}
    else v.push(['in',`${stChip(s)} là <b>công đoạn đầu tiên</b> của chi tiết, không có công đoạn liền trước.`]);
    if(nx){const cn=cumS(i,nx.s,nx.v),wt=c-cn;
      v.push([wt>0?'wr':'in',`Công đoạn liền sau ${bn(nx)} đã nhận <b>${fmt(cn)}</b>/${fmt(R)}. ${wt>0?`Còn <b>${fmt(wt)}</b> đã làm xong ở ${esc(s)} nhưng chưa chuyển sang.`:'Chưa có hàng chờ chuyển sang.'}`])}
    else v.push(['in',`${stChip(s)} là <b>công đoạn cuối</b>: đủ số lượng thì chi tiết hoàn thành.`])}
  const step=rt.map(x=>{const cx=cumS(i,x.s,x.v),isC=cur&&x.k===cur.k,tg=isC?'Hiện tại':cur&&x.k===cur.k-1?'Liền trước':cur&&x.k===cur.k+1?'Liền sau':'',d=dueOf(i,x.s);
    return`<div class="stb ${isC?'cur':tg?'':'dim'}" style="${stC(x.s)}">${tg?`<span class="tg">${tg}</span>`:''}${stChip(x.s)}<b>${fmt(cx)}<small> / ${fmt(R)}</small></b><div class="bar"><i style="width:${pct(cx,R)}%"></i></div><small>Bước ${x.k+1} · ${LBL[stepSt(i,x)]}${d?' · hạn '+dmy(d):''}</small></div>`}).join('');
  $('#chkRes').innerHTML=`<div class="card" style="border-top:4px solid ${ok?'var(--ok)':'var(--late)'}">
    <div class="info"><span>LSX</span><b>${esc(i.lsx)}</b><span>PO</span><b>${esc(i.po)}</b><span>Mục / Mã CT</span><b>${esc(i.item_no)} / ${esc(i.part_code)}</b><span>Tên chi tiết</span><b>${esc(i.part_name)||'—'}</b><span>SL/SP · SL/ĐH</span><b>${fmt(spOf(i))} · ${fmt(R)}</b><span>Tên đơn hàng</span><b>${esc(i.order_name)||'—'}</b><span>Ghi chú kỹ thuật</span><b>${esc(i.tech_note)||'—'}</b>${SPEC.map(([k,l])=>`<span>${l}</span><b>${esc(sp1(i[k]))||'—'}</b>`).join('')}<span>Hạn giao hàng</span><b>${dmy(dueShow(i))||'—'}</b></div>${qrStaleHtml(i,S.chkRaw)}
    <div class="stp">${step}</div>${v.map(x=>`<div class="vd ${x[0]}">${x[1]}</div>`).join('')}</div>`;
  return ok}
function renderChkRecent(){$('#chkRecent').innerHTML=S.chk.map((x,n)=>`<div class="row" style="padding:5px 0;border-bottom:1px solid var(--line);color:var(--ink);justify-content:space-between;flex-wrap:nowrap"><span>${x.t.toLocaleTimeString('vi-VN')} · <b>${esc(x.i.part_code)}</b> · ${esc(x.i.lsx)}</span><button class="btn ghost rck" data-n="${n}" style="padding:3px 10px">Xem lại</button></div>`).join('')||'Chưa có.'}
$('#chkRecent').addEventListener('click',e=>{const b=e.target.closest('.rck');if(b){checkScan(S.chk[+b.dataset.n].i.id)}});
$('#chkStage').onchange=()=>{if(S.chkLast)showCheck(S.chkLast);focusScan()};
function renderChk(){renderChkRecent();if(S.chkLast)showCheck(S.chkLast);focusScan()}


/* ---------- Phễu lọc theo cột công đoạn (dùng chung cho Tổng quan, Báo cáo tiến độ, Báo cáo đồng bộ) ---------- */
const CF_ST=[['todo','Chưa bắt đầu'],['doing','Đang thực hiện'],['late','Trễ hạn'],['done','Hoàn thành'],['na','Không đi qua']];
S.cf={rep:{},ovw:{},syn:{}};S.allCols=false;
const FUN='<svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M22 3H2l8 9.46V19l4 2v-8.54z"/></svg>';
const cfOn=f=>!!f&&((Array.isArray(f.st)&&f.st.length<CF_ST.length)||!!f.q);
const cfAny=t=>Object.values(S.cf[t]).some(cfOn);
const cfSig=t=>JSON.stringify(Object.entries(S.cf[t]).filter(([,f])=>cfOn(f)));
const cfOk=(t,k,st,txt)=>{const f=S.cf[t][k];if(!cfOn(f))return true;if(Array.isArray(f.st)&&f.st.length<CF_ST.length&&!f.st.includes(st))return false;return !f.q||normTxt(txt).includes(normTxt(f.q))};
const thF=(t,k,lb,s)=>{const on=cfOn(S.cf[t][k]);return`<th class="sth" style="${stC(s)}"><div class="thc"><span class="el e1" title="${esc(lb)}">${esc(lb)}</span><button type="button" class="fnl${on?' on':''}" data-t="${t}" data-k="${esc(k)}" aria-label="Lọc cột ${esc(lb)}" title="Lọc cột ${esc(lb)}${on?' (đang lọc)':''}">${FUN}</button></div></th>`};
const CF_RE={rep:()=>renderReport(),ovw:()=>renderOvw(),syn:()=>drawSync()};
let cfCur=null;
function cfPlace(btn){const pop=$('#cfPop');if(innerWidth<=560)return;const r=btn.getBoundingClientRect(),w=250;pop.style.left=Math.max(8,Math.min(r.left+r.width/2-w/2,innerWidth-w-8))+'px';pop.style.top=Math.min(r.bottom+6,innerHeight-Math.min(pop.offsetHeight,innerHeight-16)-8)+'px'}
function cfDraw(){const{t,k}=cfCur,f=S.cf[t][k],pop=$('#cfPop');
  pop.innerHTML=`<div class="cfh"><b class="el e3" title="${esc(k)}">Lọc cột: ${esc(k)}</b><button type="button" class="cfx" aria-label="Đóng">×</button></div><input id="cfQ" type="search" placeholder="Tìm trong cột (vd 8/12, 100%)…" value="${esc(f.q)}" autocomplete="off">`+
   CF_ST.map(([v,l])=>`<label class="cfc"><input type="checkbox" value="${v}" ${f.st.includes(v)?'checked':''}><span class="c s-${v}" style="display:inline-block;min-width:0;padding:1px 9px">${l}</span></label>`).join('')+
   `<div class="cfa"><button type="button" class="btn ghost" id="cfClr">Xóa lọc cột</button><button type="button" class="btn" id="cfOk">Xong</button></div>`}
function cfOpen(btn){const t=btn.dataset.t,k=btn.dataset.k;if(!S.cf[t][k])S.cf[t][k]={st:CF_ST.map(x=>x[0]),q:''};cfCur={t,k,btn};
  const pop=$('#cfPop');cfDraw();pop.classList.remove('hide');cfPlace(btn);setTimeout(()=>{const q=$('#cfQ');if(q&&innerWidth>560)q.focus()},30)}
function cfClose(){const pop=$('#cfPop');if(pop)pop.classList.add('hide');cfCur=null}
function cfApply(){if(cfCur)CF_RE[cfCur.t]()}
document.addEventListener('click',e=>{const b=e.target.closest('.fnl');
  if(b){e.preventDefault();e.stopPropagation();if(cfCur&&cfCur.t===b.dataset.t&&cfCur.k===b.dataset.k)return cfClose();return cfOpen(b)}
  const pop=$('#cfPop');if(!pop||pop.classList.contains('hide'))return;
  if(e.target.closest('#cfPop')){if(e.target.closest('.cfx')||e.target.closest('#cfOk'))cfClose();
    else if(e.target.closest('#cfClr')){const f=S.cf[cfCur.t][cfCur.k];f.st=CF_ST.map(x=>x[0]);f.q='';cfDraw();cfApply()}return}
  cfClose()},true);
document.addEventListener('change',e=>{if(!cfCur||!e.target.closest('#cfPop')||e.target.type!=='checkbox')return;const f=S.cf[cfCur.t][cfCur.k];f.st=$$('#cfPop input[type=checkbox]').filter(x=>x.checked).map(x=>x.value);cfApply()});
document.addEventListener('input',e=>{if(e.target.id!=='cfQ'||!cfCur)return;S.cf[cfCur.t][cfCur.k].q=e.target.value.trim();cfApply()});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&cfCur)cfClose()});
addEventListener('resize',()=>{if(cfCur&&cfCur.btn&&document.body.contains(cfCur.btn))cfPlace(cfCur.btn)});
const cfClear=t=>{S.cf[t]={};cfClose();CF_RE[t]()};

/* ---------- Trạng thái giao hàng của LSX: Đã giao / Đang thực hiện / Chưa thực hiện ---------- */
const lastFull=i=>{const xs=stepsOf(i);if(!xs.length)return false;const x=xs[xs.length-1];return cumS(i,x.s,x.v)>=i.qty_required};
const pendSet=()=>{const P=new Set();(S.hoOk?S.ho:[]).forEach(h=>{if(+h.pend>0)P.add(h.item_id)});return P};
// Đã giao: mọi chi tiết đủ SL/ĐH ở bước cuối (Kho) và Kho đã xác nhận hết (không còn dòng chờ). Chưa thực hiện: chưa có tiến độ nào.
const dlOf=(g,P)=>{if(!g||!g.length)return'nw';if(g.every(i=>lastFull(i)&&!P.has(i.id)))return'dl';return g.some(i=>stepsOf(i).some(x=>cumS(i,x.s,x.v)>0))?'wip':'nw'};
const DL={dl:'Đã giao',wip:'Đang thực hiện',nw:'Chưa thực hiện'},DLC={dl:'done',wip:'doing',nw:'todo'};
const dlB=k=>`<span class="c s-${DLC[k]}" style="display:inline-block;min-width:0;font-weight:600">${DL[k]}</span>`;
const dayDiff=d=>Math.round((new Date(d+'T00:00:00')-new Date(today()+'T00:00:00'))/864e5);

/* ---------- Dữ liệu chuyển giao sang công đoạn kế tiếp (chỉ xem, cho nhân viên) ---------- */
async function loadNx(force){if(!S.me||S.me.role==='admin'||S.hoOk===false)return false;if(!force&&S.nxT&&Date.now()-S.nxT<20000)return false;S.nxT=Date.now();
  try{const sc=myScope();S.hoNx=sc.length?await all(()=>sb.from('handover').select(hoCols).in('from_stage',sc).order('id',{ascending:true})):[]}catch(e){S.hoNx=[]}return true}
const nxCell=(i,s,x,nx)=>{if(!nx)return`<div class="c nx" title="Công đoạn cuối của chi tiết">Công đoạn cuối</div>`;
  const hs=(S.hoNx||[]).filter(h=>h.item_id===i.id&&h.from_stage===s&&h.from_visit===x.v&&h.to_stage===nx.s&&h.to_visit===nx.v),
    g=hs.reduce((a,h)=>a+(+h.qty||0),0),r=hs.reduce((a,h)=>a+(+h.conf_qty||0)+(+h.rcv_qty||0),0),w=hs.reduce((a,h)=>a+(+h.pend||0),0),t=hs.reduce((a,h)=>a+(+h.ret_qty||0),0),
    cl=w>0?' cho':(g>0&&r>=g?' xong':''),tx=g?`Giao ${fmt(g)} · Nhận ${fmt(r)}${w?` · Chờ ${fmt(w)}`:''}${t?` · Trả ${fmt(t)}`:''}`:'Chưa giao';
  return`<div class="c nx${cl}" title="${esc(nx.s)}: ${esc(tx)} · đã báo tiến độ ${fmt(cumS(i,nx.s,nx.v))}/${fmt(i.qty_required)}"><b class="el e1" style="display:block">→ ${esc(nx.s)}</b><small>${esc(tx)}</small></div>`};

/* ---------- TAB: Tổng quan (mỗi LSX một dòng) ---------- */
S.ovF='';
function ovAgg(l,its,stg,P){
  const xs=[];its.forEach(i=>stepsOf(i).forEach(x=>{if(stg.includes(x.s))xs.push([i,x])}));
  let qc=0,qr=0;xs.forEach(([i,x])=>{qc+=Math.min(cumS(i,x.s,x.v),i.qty_required);qr+=i.qty_required});
  const per={};stg.forEach(s=>{const ap=its.filter(i=>applies(i,s));if(!ap.length){per[s]=null;return}
    let d=0,c=0,r=0;const ks=[];ap.forEach(i=>{const a=stepsAt(i,s);if(a.every(x=>cumS(i,s,x.v)>=i.qty_required))d++;a.forEach(x=>{c+=Math.min(cumS(i,s,x.v),i.qty_required);r+=i.qty_required;ks.push(stepSt(i,x))})});
    per[s]={d,n:ap.length,c,r,st:ks.every(k=>k==='done')?'done':ks.includes('late')?'late':ks.some(k=>k!=='todo')?'doing':'todo'}});
  const dues=its.map(dueShow).filter(Boolean).sort(),due=dues[0]||'',dl=dlOf(its,P),
    po=[...new Set(its.map(i=>String(i.po||'').trim()).filter(Boolean))].join(', '),on=[...new Set(its.map(i=>String(i.order_name||'').trim()).filter(Boolean))].join(', '),
    nd=its.filter(i=>{const a=stepsOf(i).filter(x=>stg.includes(x.s));return a.length&&a.every(x=>cumS(i,x.s,x.v)>=i.qty_required)}).length;
  return{l,its,per,dl,po,on,due,qc,qr,pc:qr?Math.round(qc/qr*100):0,sp:its.reduce((a,i)=>a+spOf(i),0),tg:syTarget(its),nct:its.length,nd,sl:its.reduce((a,i)=>a+(+i.qty_required||0),0),
    late:!!due&&due<today()&&dl!=='dl',dd:due?dayDiff(due):null}}
function ovData(){
  const stg=myScope(),P=pendSet(),grp=new Map();visItems().forEach(i=>{if(!grp.has(i.lsx))grp.set(i.lsx,[]);grp.get(i.lsx).push(i)});
  const all=[...grp.keys()].map(l=>ovAgg(l,grp.get(l),stg,P));
  all.sort((a,b)=>(a.dl==='dl')-(b.dl==='dl')||(a.due||'9999').localeCompare(b.due||'9999')||a.l.localeCompare(b.l,'vi',{numeric:true}));
  return{stg,all}}
const ovDue=a=>a.due?`${dmy(a.due)}${a.dl==='dl'?'':`<span class="dday${a.late?' late':''}">${a.dd<0?'Trễ '+(-a.dd)+' ngày':a.dd===0?'Hạn hôm nay':'Còn '+a.dd+' ngày'}</span>`}`:'—';
function renderOvw(){
  const SC=myScope();pgHide('ovw');
  if(!SC.length){$('#ovKpi').innerHTML=$('#ovTags').innerHTML='';$('#ovTab').innerHTML='<tbody><tr><td style="padding:24px;color:var(--late)">Tài khoản chưa được gán công đoạn nên chưa có số liệu để hiển thị.</td></tr></tbody>';return}
  const g0=hoSig();loadHoLazy().then(()=>{if(S.tab==='ovw'&&hoSig()!==g0)drawOvw()});drawOvw()}
function drawOvw(){
  const{stg,all}=ovData(),q=normTxt($('#ovQ').value),F=S.ovF,
    base=all.filter(a=>!q||normTxt(a.l+' '+a.po+' '+a.on).includes(q)),
    cnt={all:base.length,dl:0,wip:0,nw:0,late:0};base.forEach(a=>{cnt[a.dl]++;if(a.late)cnt.late++});
  const rows0=base.filter(a=>!F||(F==='late'?a.late:a.dl===F)),
    rows=rows0.filter(a=>stg.every(s=>{const f=S.cf.ovw[s];if(!cfOn(f))return true;const c=a.per[s];return cfOk('ovw',s,c?c.st:'na',c?`${c.d}/${c.n} ${c.r?Math.round(c.c/c.r*100):0}%`:'—')}));
  const anyF=!!(q||F||cfAny('ovw')),pass=new Set();rows0.forEach(a=>stg.forEach(s=>{if(a.per[s])pass.add(s)}));
  const hide=anyF&&!S.allCols&&rows0.length>0,CL=hide?stg.filter(s=>pass.has(s)||cfOn(S.cf.ovw[s])):stg,nHid=stg.length-CL.length;
  const tq=rows.reduce((o,a)=>({c:o.c+a.qc,r:o.r+a.qr,ct:o.ct+a.nct,sl:o.sl+a.sl}),{c:0,r:0,ct:0,sl:0}),pc=tq.r?Math.round(tq.c/tq.r*100):0;
  $('#ovKpi').innerHTML=`<div class="kpi"><span>Số LSX${anyF?' (theo bộ lọc)':''}</span><b>${fmt(rows.length)}${anyF?`<small style="font-size:13px;color:var(--mute);font-weight:500"> / ${fmt(all.length)}</small>`:''}</b></div>
   <div class="kpi"><span>Tổng chi tiết · Tổng SL/ĐH</span><b>${fmt(tq.ct)}<small style="font-size:13px;color:var(--mute);font-weight:500"> · ${fmt(tq.sl)}</small></b></div>
   <div class="kpi g"><span>Tiến độ tổng theo số lượng</span><b>${pc}%</b><div class="bar"><i style="width:${pc}%"></i></div></div>`;
  const TG=[['','Tất cả LSX','all'],['dl','Đã giao','done'],['wip','Đang thực hiện','doing'],['nw','Chưa thực hiện','todo'],['late','Trễ hạn','late']];
  $('#ovTags').innerHTML=TG.map(([k,l,c])=>`<button class="${c}${F===k?' on':''}" data-k="${k}" aria-pressed="${F===k}"><b>${fmt(k===''?cnt.all:cnt[k])}</b><span>${l}</span></button>`).join('');
  $('#ovAll').classList.toggle('hide',!(anyF&&(nHid>0||S.allCols)));$('#ovAll').textContent=S.allCols?'Chỉ hiện công đoạn có bước đi qua':`Hiện đủ công đoạn (+${nHid})`;
  $('#ovClr').classList.toggle('hide',!cfAny('ovw'));
  $('#ovTab').innerHTML=`<thead><tr><th>LSX</th><th>Trạng thái</th><th>PO</th><th>Tên đơn hàng</th><th class="n" title="Tổng SL/SP của các chi tiết">SL/SP</th><th class="n" title="Số bộ đặt hàng">SL/ĐH</th><th class="n" title="Số dòng chi tiết">Tổng CT</th><th class="n" title="Tổng số lượng chi tiết (SL/ĐH của mọi chi tiết)">Tổng SL</th><th>Tiến độ</th><th>Hạn giao</th>${CL.map(s=>thF('ovw',s,s,s)).join('')}</tr></thead><tbody>`+
  (rows.length?pgPage('ovw',rows,[q,F,cfSig('ovw')].join('|')).rows.map(a=>`<tr><td class="el" title="${esc(a.l)}"><button type="button" class="eyeb" data-l="${esc(a.l)}" title="Xem các chi tiết chưa hoàn thành của LSX này ở Báo cáo tiến độ" aria-label="Xem chi tiết chưa hoàn thành của LSX ${esc(a.l)}"><svg viewBox="0 0 24 24"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg></button><b>${esc(a.l)}</b></td><td>${dlB(a.dl)}</td><td class="el e1" title="${esc(a.po)}">${esc(a.po)||'—'}</td><td class="el e3" title="${esc(a.on)}">${esc(a.on)||'—'}</td><td class="n">${fmt(a.sp)}</td><td class="n" title="Số bộ đặt hàng">${fmt(a.tg)}</td><td class="n" title="${fmt(a.nd)} chi tiết đã hoàn thành trong phạm vi xem">${fmt(a.nct)}<small style="display:block;color:var(--mute)">${fmt(a.nd)} xong</small></td><td class="n">${fmt(a.sl)}</td>
    <td><div class="ovp" title="${fmt(a.qc)}/${fmt(a.qr)} theo số lượng"><div class="bar"><i style="width:${a.pc}%"></i></div><b>${a.pc}%</b></div></td><td>${ovDue(a)}</td>`+
    CL.map(s=>{const c=a.per[s];if(!c)return`<td class="stc" style="${stC(s)}"><div class="c s-na" title="Không qua công đoạn này">—</div></td>`;const p=c.r?Math.round(c.c/c.r*100):0;
      return`<td class="stc" style="${stC(s)}"><div class="c s-${c.st}" title="${esc(s)}: ${fmt(c.d)}/${fmt(c.n)} chi tiết đủ SL/ĐH · ${fmt(c.c)}/${fmt(c.r)} theo số lượng (${p}%) · ${LBL[c.st]}"><b>${fmt(c.d)}/${fmt(c.n)}</b><small>${p}%</small></div></td>`}).join('')+'</tr>').join('')
   :`<tr><td colspan="${10+CL.length}" style="text-align:center;color:var(--mute);padding:24px">Không có LSX nào khớp bộ lọc.</td></tr>`)+'</tbody>';
  pgBar('ovw','#ovTab',rows.length,drawOvw)}
$('#ovTab').addEventListener('click',e=>{const b=e.target.closest('.eyeb');if(!b)return;
  // mở Báo cáo tiến độ, chỉ LSX này và chỉ chi tiết chưa hoàn thành; xóa các bộ lọc khác để không bị ẩn kết quả
  S.rLsx=b.dataset.l;S.rUn=true;rls='';$('#rq').value='';$('#rst').value='';$('#rdl').value='';S.cf.rep={};cfClose();switchTab('rep')});
$('#ovTags').onclick=e=>{const b=e.target.closest('button');if(!b)return;S.ovF=S.ovF===b.dataset.k?'':b.dataset.k;drawOvw()};
$('#ovQ').oninput=drawOvw;$('#ovAll').onclick=()=>{S.allCols=!S.allCols;drawOvw()};$('#ovClr').onclick=()=>cfClear('ovw');
$('#ovRef').onclick=async()=>{await loadAll();await loadHo();renderOvw();toast('Đã làm mới')};
$('#ovExp').onclick=()=>{const{stg,all}=ovData();const h=['LSX','Trạng thái','PO','Tên đơn hàng','SL/SP','SL/ĐH (bộ)','Tổng chi tiết','Chi tiết xong','Tổng SL','Tiến độ %','Hạn giao','Số ngày còn lại (âm = trễ)',...stg.map(s=>s+' (CT xong/tổng CT)')];
  const d=all.map(a=>[a.l,DL[a.dl],a.po,a.on,a.sp,a.tg,a.nct,a.nd,a.sl,a.pc,dmy(a.due),a.dd==null?'':a.dd,...stg.map(s=>a.per[s]?a.per[s].d+'/'+a.per[s].n:'—')]);
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([h,...d]),'Tổng quan');XLSX.writeFile(wb,'tong-quan-lsx.xlsx')};

/* ---------- TAB 2: Báo cáo ma trận ---------- */
let rls='';
async function sweepDone(){if(S.swept||S.me.role!=='admin')return;S.swept=1;
  try{const{data,error}=await sb.rpc('auto_archive_done',{p_days:1});
    if(!error){if(data&&Array.isArray(data.archived)&&data.archived.length)reloadAfterArchive();return}
    if(!syMissing(error))return}catch(e){return}
  const ls=[...new Set(S.items.map(i=>i.lsx))].filter(l=>S.items.filter(i=>i.lsx===l).every(itemDone)).slice(0,40);
  let any=false;for(const l of ls){try{const{data,error}=await sb.rpc('archive_lsx',{p_lsx:l,p_apply:true});if(!error&&data&&data.n>0)any=true}catch(e){}}
  if(any)reloadAfterArchive()}
function renderReport(){
  sweepDone();pgHide('rep');
  const SC=myScope(),adm=S.me.role==='admin';
  const q=$('#rq').value.toLowerCase(),st=$('#rst').value;
  const sgs=[...$('#rsg').selectedOptions].map(o=>o.value).filter(v=>SC.includes(v)),sg=sgs.join(', '),stg=sgs.length?sgs:SC,CL0=stg,vis=visItems();
  if(!SC.length){$('#lsxTags').innerHTML='';$('#kpis').innerHTML='';$('#matrix').innerHTML='<tbody><tr><td style="padding:24px;color:var(--late)">Tài khoản chưa được gán công đoạn nên chưa có số liệu để hiển thị.</td></tr></tbody>';return}
  const base=vis.filter(i=>(i.lsx+i.po+i.part_code+(i.part_name||'')+i.item_no).toLowerCase().includes(q)&&(!sgs.length||sgs.some(x=>applies(i,x)))&&(!st||stg.some(s=>stOf(i,s)===st))&&(!S.rLsx||i.lsx===S.rLsx));
  const grp=new Map();vis.forEach(i=>{if(!grp.has(i.lsx))grp.set(i.lsx,[]);grp.get(i.lsx).push(i)});
  const LS_=new Map();[...new Set(base.map(i=>i.lsx))].forEach(l=>LS_.set(l,lsxSt(grp.get(l),stg)));
  const cnt={done:0,doing:0,late:0,todo:0};LS_.forEach(v=>{if(v)cnt[v]++});
  const HP=new Map();(S.hoOk?S.ho:[]).forEach(h=>{if(!(+h.pend>0))return;const it=hoItem(h.item_id);if(!it||hoCap(h)<=0)return;const m=HP.get(it.id)||[];m.push(h);HP.set(it.id,m)});
  const shipL=new Set();base.forEach(i=>{if(HP.has(i.id))shipL.add(i.lsx)});cnt.ship=shipL.size;
  const PEND=pendSet(),dl=$('#rdl').value,adm0=adm;
  const cfmL=new Set();[...new Set(base.map(i=>i.lsx))].forEach(l=>{const g=grp.get(l)||[];if(g.length&&g.every(lastFull)&&g.some(i=>PEND.has(i.id)))cfmL.add(l)});cnt.cfm=cfmL.size;
  const DLM=new Map();[...new Set(base.map(i=>i.lsx))].forEach(l=>DLM.set(l,dlOf(grp.get(l),PEND)));const dlc={dl:0,wip:0,nw:0};DLM.forEach(v=>dlc[v]++);
  {const o=$('#rdl'),want=o.value,tx={dl:'Đã giao',wip:'Đang thực hiện',nw:'Chưa thực hiện'};[...o.options].forEach(op=>{if(op.value)op.textContent=`${tx[op.value]} (${dlc[op.value]} LSX)`;else op.textContent='Mọi trạng thái giao hàng'});o.value=want}
  const undone=i=>{if(!S.rLsx)return true;if(!sgs.length&&stg.length>=S.stages.length)return !itemDone(i);const xs=stepsOf(i).filter(x=>stg.includes(x.s));return !!xs.length&&!xs.every(x=>cumS(i,x.s,x.v)>=i.qty_required)};
  const rows0=base.filter(i=>(!rls||(rls==='ship'?shipL.has(i.lsx):rls==='cfm'?cfmL.has(i.lsx):LS_.get(i.lsx)===rls))&&(!dl||DLM.get(i.lsx)===dl)&&(!S.rUn||undone(i)));
  const cfRow=i=>CL0.every(s=>{const f=S.cf.rep[s];if(!cfOn(f))return true;const a=stepsAt(i,s);if(!a.length)return cfOk('rep',s,'na','—');return a.some(x=>{const c=cumS(i,s,x.v);return cfOk('rep',s,stepSt(i,x),`${c}/${i.qty_required} ${pct(c,i.qty_required)}% B${x.k+1}`)})});
  const rows=rows0.filter(cfRow);
  const anyF=!!(q||st||sg||rls||dl||S.rLsx||cfAny('rep')),pass=new Set();rows0.forEach(i=>stepsOf(i).forEach(x=>pass.add(x.s)));
  const hideC=anyF&&!S.allCols&&rows0.length>0,CL=hideC?CL0.filter(s=>pass.has(s)||cfOn(S.cf.rep[s])):CL0,nHid=CL0.length-CL.length;
  {const c=$('#rChip');c.classList.toggle('hide',!S.rLsx);if(S.rLsx)c.innerHTML=`<span>Đang xem LSX <b>${esc(S.rLsx)}</b>${S.rUn?' · chỉ chi tiết <b>chưa hoàn thành</b>':''} · ${fmt(rows.length)} chi tiết</span><label style="display:inline-flex;gap:4px;align-items:center"><input type="checkbox" id="rUn"${S.rUn?' checked':''}> Chỉ chưa hoàn thành</label><button class="btn ghost" id="rChipX" type="button" style="padding:3px 10px">Bỏ lọc LSX</button>`}
  $('#rAll').classList.toggle('hide',!(anyF&&(nHid>0||S.allCols)));$('#rAll').textContent=S.allCols?'Chỉ hiện công đoạn có bước đi qua':`Hiện đủ công đoạn (+${nHid})`;$('#rClr').classList.toggle('hide',!cfAny('rep'));
  const NX=!adm&&S.hoOk!==false;if(NX)loadNx().then(f=>{if(f&&S.tab==='rep')renderReport()});
  $('#lsxTags').innerHTML=['done','doing','late','todo','ship','cfm'].map(k=>`<button class="${k}${rls===k?' on':''}" data-k="${k}" aria-pressed="${rls===k}" ${k==='ship'?'title="LSX có chi tiết đã quét tiến độ nhưng công đoạn kế tiếp chưa xác nhận"':k==='cfm'?'title="Mọi chi tiết đã đủ SL/ĐH ở công đoạn cuối nhưng còn dòng chuyển giao chờ xác nhận"':''}><b>${fmt(cnt[k])}</b><span>LSX ${LBL[k].toLowerCase()}</span></button>`).join('');
  let done=0,late=0,doing=0,sumC=0,sumR=0;const full=!sgs.length&&stg.length>=S.stages.length;
  rows.forEach(i=>{const xs=stepsOf(i).filter(x=>stg.includes(x.s));xs.forEach(x=>{sumC+=Math.min(cumS(i,x.s,x.v),i.qty_required);sumR+=i.qty_required;if(stepSt(i,x)==='late')late++});
    if(full?itemDone(i):(xs.length&&xs.every(x=>cumS(i,x.s,x.v)>=i.qty_required)))done++;else if(xs.some(x=>cumS(i,x.s,x.v)>0))doing++});
  const tot=rows.length,ov=sumR?Math.round(sumC/sumR*100):0,flt=!!(q||st||sg||rls||dl||S.rLsx||cfAny('rep'));
  const ctx=[S.rLsx&&`LSX ${esc(S.rLsx)}${S.rUn?' · chưa hoàn thành':''}`,q&&`“${esc($('#rq').value.trim())}”`,rls&&'LSX '+LBL[rls].toLowerCase(),dl&&DL[dl],cfAny('rep')&&'lọc theo cột',st&&LBL[st],sg&&`CĐ ${esc(sg)}`,].filter(Boolean);
  const one=sgs.length===1?sgs[0]:sgs.length?sgs.join(' + '):(!adm&&SC.length===1?SC[0]:'');
  $('#kpis').innerHTML=`<div class="kpi"><span>Tiến độ ${one?'công đoạn '+esc(one):'tổng thể'}${flt?' (theo bộ lọc)':''}</span><b>${ov}%</b><div class="bar"><i style="width:${ov}%"></i></div></div>
   <div class="kpi"><span>${flt?'Chi tiết khớp bộ lọc':'Tổng chi tiết'}</span><b>${fmt(tot)}${flt?`<small style="font-size:13px;color:var(--mute);font-weight:500"> / ${fmt(vis.length)}</small>`:''}</b>${ctx.length?`<span>${ctx.join(' · ')}</span>`:''}</div>
   <div class="kpi o"><span>Đang sản xuất</span><b>${fmt(doing)}</b></div>
   <div class="kpi g"><span>${one?'Hoàn thành tại '+esc(one):'Đã hoàn thành mọi công đoạn'}</span><b>${fmt(done)}</b></div>
   <div class="kpi r"><span>Bước trễ hạn</span><b>${fmt(late)}</b></div>`;
  const td=i=>{const d=dueShow(i);return d?`<span style="${d<today()&&!itemDone(i)?'color:var(--late);font-weight:600':''}">${dmy(d)}</span>`:'—'};
  $('#matrix').innerHTML=`<thead><tr><th>LSX</th><th>PO</th><th>Mục</th><th>Mã CT</th><th>Tên chi tiết</th><th>Vật liệu / KT</th><th>SL/SP</th><th>SL/ĐH</th><th>Hạn giao</th>${CL.map(s=>thF('rep',s,s,s)+(NX&&SC.includes(s)?`<th class="nxh" title="Chỉ xem: công đoạn kế tiếp của ${esc(s)} và tình trạng giao nhận"><div class="thc"><span class="el e1">Kế tiếp · ${esc(s)}</span></div></th>`:'')).join('')}<th>Tổng</th></tr></thead><tbody>`+
  pgPage('rep',rows,[q,st,sg,rls,dl,S.rLsx,S.rUn,cfSig('rep')].join('|')).rows.map(i=>{let sc=0,nst=0;
    const nxTd=(s,a)=>NX&&SC.includes(s)?`<td class="nxc">`+(a.length?a.map(x=>nxCell(i,s,x,nextStep(i,x))).join(''):'<div class="c s-na">—</div>')+'</td>':'';
    const cells=CL.map(s=>{const a=stepsAt(i,s);if(!a.length)return`<td class="stc" style="${stC(s)}"><div class="c s-na" title="Không qua công đoạn này">—</div></td>`+nxTd(s,a);
      return`<td class="stc" style="${stC(s)}">`+a.map(x=>{const c=cumS(i,s,x.v),k=stepSt(i,x),d=dueOf(i,s);sc+=Math.min(c,i.qty_required);nst++;
        const dim=(st&&k!==st)?' dim':'';const hh=(HP.get(i.id)||[]).filter(h=>h.from_stage===s&&h.from_visit===x.v),hq=hh.reduce((t,h)=>t+Math.min(+h.pend,hoCap(h)),0);
        return`<div class="c s-${k}${dim}${hq?' hl-ho':''}" title="${LBL[k]} · bước ${x.k+1}${a.length>1?' (lần '+x.v+')':''}${d?' · hạn '+dmy(d):''}${hq?' · '+hh.map(h=>fmt(Math.min(+h.pend,hoCap(h)))+' chờ '+h.to_stage+' xác nhận').join('; '):''}">${fmt(c)}/${fmt(i.qty_required)}<small>${pct(c,i.qty_required)}% · B${x.k+1}</small>${hq?`<span class="hob2">⏳ ${fmt(hq)} chờ xác nhận</span>`:''}</div>`}).join('')+'</td>'+nxTd(s,a)}).join('');
    const hp=HP.get(i.id)||[],hq=hp.reduce((t,h)=>t+Math.min(+h.pend,hoCap(h)),0),hs='';
    return`<tr><td class="el" title="${esc(i.lsx)}"><b>${esc(i.lsx)}</b>${hs}</td><td class="el e1" title="${esc(i.po)}">${esc(i.po)}</td><td class="el e1" title="${esc(i.item_no)}">${esc(i.item_no)}</td><td class="el" title="${esc(i.part_code)}">${esc(i.part_code)}</td><td class="el e3" title="${esc(i.part_name)}">${esc(i.part_name)}</td><td class="el e3" title="${esc((specCell(i)||'').replace(/<[^>]+>/g,''))}">${specCell(i)||'—'}</td><td>${fmt(spOf(i))}</td><td>${fmt(i.qty_required)}</td><td>${td(i)}</td>${cells}<td><b>${nst?Math.round(sc/(i.qty_required*nst)*100):0}%</b></td></tr>`}).join('')+'</tbody>';
  pgBar('rep','#matrix',rows.length,renderReport);
}
$('#lsxTags').onclick=e=>{const b=e.target.closest('button');if(!b)return;rls=rls===b.dataset.k?'':b.dataset.k;renderReport()};
['rq','rst','rsg','rdl'].forEach(id=>$('#'+id).oninput=renderReport);$('#rdl').onchange=renderReport;$('#rAll').onclick=()=>{S.allCols=!S.allCols;renderReport()};$('#rClr').onclick=()=>cfClear('rep');$('#rChip').onclick=e=>{if(e.target.closest('#rChipX')){S.rLsx='';S.rUn=false;renderReport()}else if(e.target.id==='rUn'){S.rUn=e.target.checked;renderReport()}};$('#rsg').onchange=renderReport;
$('#btnRef').onclick=async()=>{await loadAll();await loadHo();await loadNx(true);renderReport();toast('Đã làm mới')};
$('#btnExp').onclick=()=>{const SC0=myScope(),SC=(sx=>sx.length?SC0.filter(x=>sx.includes(x)):SC0)([...$('#rsg').selectedOptions].map(o=>o.value)),h=['LSX','PO','Mục','Mã CT','Tên chi tiết','SL/SP','SL/ĐH','Hạn giao',...SC];
  const grp=new Map();visItems().forEach(i=>{if(!grp.has(i.lsx))grp.set(i.lsx,[]);grp.get(i.lsx).push(i)});
  const d=visItems().map(i=>[i.lsx,i.po,i.item_no,i.part_code,i.part_name||'',spOf(i),i.qty_required,dmy(dueShow(i)),...SC.map(s=>{const a=stepsAt(i,s);return a.length?a.map(x=>cumS(i,s,x.v)+'/'+i.qty_required).join(' | '):'—'})]);
  d.forEach((r,n)=>{});const stt=visItems().map(i=>LBL[lsxSt(grp.get(i.lsx),SC)||'todo']);
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['Trạng thái LSX',...h],...d.map((r,n)=>[stt[n],...r])]),'Tiến độ');XLSX.writeFile(wb,'bao-cao-tien-do.xlsx')};

/* ---------- Báo cáo đồng bộ theo LSX (mỗi cột = một công đoạn, nhiều lần thì tách "lần 1, lần 2…") ---------- */
function syCols(its,sc){const cols=[];sc.forEach(s=>{const mv=Math.max(0,...its.map(i=>stepsAt(i,s).length));for(let v=1;v<=mv;v++)cols.push({s,v,mv,key:s+'|'+v,lb:mv>1?`${s} · lần ${v}`:s})});return cols}
const hasStep=(i,c)=>stepsAt(i,c.s).some(x=>x.v===c.v);
const chipCol=c=>stChip(c.s,c.mv>1?` · lần ${c.v}`:'');
function syncCalc(lsx,sc){
  const all=visItems().filter(i=>i.lsx===lsx),its=all.filter(i=>sc.some(s=>applies(i,s))),cols=syCols(its,sc),per={};
  cols.forEach(c=>{const ap=its.filter(i=>hasStep(i,c));if(!ap.length){per[c.key]=null;return}
    const v=ap.map(i=>({i,n:Math.floor(cumS(i,c.s,c.v)/spOf(i))})),m=Math.min(...v.map(x=>x.n));
    per[c.key]={n:m,min:v.filter(x=>x.n===m).map(x=>x.i),spread:v.some(x=>x.n>m)}});
  return{all,its,cols,per}}
const syTarget=its=>its.length?Math.min(...its.map(i=>Math.floor(i.qty_required/spOf(i)))):0;
function fillSyncLsx(){
  const q=$('#syQ').value.trim().toLowerCase(),cnt=new Map();visItems().forEach(i=>cnt.set(i.lsx,(cnt.get(i.lsx)||0)+1));
  const cur=$('#syL').value,ls=[...cnt.keys()].sort((a,b)=>a.localeCompare(b,'vi',{numeric:true})).filter(l=>!q||l.toLowerCase().includes(q));
  $('#syL').innerHTML=ls.map(l=>`<option value="${esc(l)}">${esc(l)} (${cnt.get(l)} CT)</option>`).join('')||'<option value="">(không có LSX)</option>';
  if(ls.includes(cur))$('#syL').value=cur}
function syScope(){
  const sc=myScope(),v=$('#syS').value;return v&&sc.includes(v)?[v]:sc}
function fillSyncStages(){const v=$('#syS').value;$('#syS').innerHTML='<option value="">Mọi công đoạn</option>'+myScope().map(s=>`<option>${esc(s)}</option>`).join('');$('#syS').value=myScope().includes(v)?v:''}
function renderSync(){fillSyncStages();fillSyncLsx();drawSync()}
// Top 10 chi tiết cần ưu tiên: đang có ít bộ đồng bộ nhất trong phạm vi xem, trễ hạn lên trước
function syTop(its,cols,target){
  const rows=[];
  its.forEach(i=>{let b=null;cols.forEach(c=>{if(!hasStep(i,c))return;const n=Math.floor(cumS(i,c.s,c.v)/spOf(i));if(!b||n<b.n)b={c,n}});
    if(!b||b.n>=target)return;const sp=spOf(i),cu=cumS(i,b.c.s,b.c.v),d=dueOf(i,b.c.s);if(cu>=i.qty_required)return;
    rows.push({i,col:b.c,n:b.n,c:cu,sp,d,late:!!d&&d<today(),need:Math.min((b.n+1)*sp,i.qty_required)-cu})});
  return rows.sort((a,b)=>a.n-b.n||b.late-a.late||(a.d||'9999').localeCompare(b.d||'9999')||a.i.part_code.localeCompare(b.i.part_code,'vi',{numeric:true})).slice(0,10)}
function drawSync(){
  pgHide('syn');const lsx=$('#syL').value,sc=syScope(),user=S.me.role!=='admin';
  $('#syS').closest('label').classList.toggle('hide',user&&myScope().length<2);
  if(!lsx){$('#syKpi').innerHTML=$('#syStg').innerHTML=$('#syTab').innerHTML=$('#syTop').innerHTML='';return}
  if(!sc.length){$('#syKpi').innerHTML=$('#syStg').innerHTML=$('#syTab').innerHTML=$('#syTop').innerHTML='';$('#syStg').innerHTML='<div class="warn e" style="grid-column:1/-1">Tài khoản chưa được gán công đoạn nên chưa có số liệu đồng bộ để hiển thị.</div>';return}
  const{all,its,cols,per}=syncCalc(lsx,sc),flt=sc.length<S.stages.length,target=syTarget(its),
    stg=cols.filter(c=>per[c.key]),last=stg[stg.length-1],fin=last?per[last.key]:null,P=n=>target?Math.min(100,Math.round(n/target*100)):0;
  const top=syTop(its,cols,target);
  $('#syKpi').innerHTML=`<div class="kpi"><span>${flt?'Chi tiết qua '+(sc.length===1?'công đoạn '+esc(sc[0]):'các công đoạn đã chọn'):'Số chi tiết của LSX'}</span><b>${fmt(its.length)}${its.length!==all.length?`<small style="font-size:13px;color:var(--mute);font-weight:500"> / ${fmt(all.length)}</small>`:''}</b></div>
   <div class="kpi"><span>Số bộ theo kế hoạch (min SL/ĐH ÷ SL/SP)${flt?' · theo bộ lọc':''}</span><b>${fmt(target)}</b></div>
   <div class="kpi g"><span>Đồng bộ hoàn thành${last?' · '+esc(last.lb):''}</span><b>${fin?fmt(fin.n):0} / ${fmt(target)}</b><div class="bar"><i style="width:${fin?P(fin.n):0}%"></i></div></div>
   <button class="kpi o kbtn" id="syTopBtn" aria-expanded="${!!S.syTopOpen}"><span>Top 10 sản phẩm cần ưu tiên</span><b>${top.length}</b><span>${S.syTopOpen?'Bấm để ẩn danh sách':'Bấm để xem danh sách'}</span></button>`;
  $('#syTopBtn').onclick=()=>{S.syTopOpen=!S.syTopOpen;drawSync()};
  $('#syTop').innerHTML=S.syTopOpen?`<div class="card"><h2>Top 10 sản phẩm cần ưu tiên${sc.length===1?' · '+esc(sc[0]):''}</h2>
    <p style="color:var(--mute);margin:0 0 10px;font-size:12px">Xếp theo số bộ đồng bộ ít nhất, rồi đến chi tiết đã trễ hạn, rồi hạn sớm nhất. “Cần làm thêm” là số chi tiết phải làm để tăng thêm 1 bộ đồng bộ.</p>
    <div class="tw" style="max-height:none"><table><thead><tr><th>#</th><th>Mã CT</th><th>Tên chi tiết</th>${cols.length>1?'<th>Công đoạn</th>':''}<th>Đã làm / SL/ĐH</th><th>Số bộ đồng bộ</th><th>Cần làm thêm</th><th>Hạn giao</th></tr></thead><tbody>`+
    (top.map((r,n)=>`<tr><td><b>${n+1}</b></td><td><b>${esc(r.i.part_code)}</b></td><td>${esc(r.i.part_name)}</td>${cols.length>1?`<td>${chipCol(r.col)}</td>`:''}<td>${fmt(r.c)} / ${fmt(r.i.qty_required)}</td><td>${fmt(r.n)} / ${fmt(target)}</td><td><b>${fmt(r.need)}</b></td><td>${r.d?`<span class="c ${r.late?'s-late':'s-todo'}" style="display:inline-block;min-width:0">${r.late?'Trễ · ':''}${dmy(r.d)}</span>`:'—'}</td></tr>`).join('')||`<tr><td colspan="8" style="text-align:center;color:var(--mute);padding:20px">Không có chi tiết nào cần ưu tiên.</td></tr>`)+'</tbody></table></div></div>':'';
  $('#syStg').innerHTML=stg.map(c=>{const d=per[c.key];return`<div class="sgc" style="${stC(c.s)}">${chipCol(c)}<div style="margin-top:8px"><b>${fmt(d.n)}</b> / ${fmt(target)} bộ</div><div class="bar"><i style="width:${P(d.n)}%"></i></div></div>`}).join('');
  const itsF=its.filter(i=>cols.every(c=>{const f=S.cf.syn[c.key];if(!cfOn(f))return true;if(!per[c.key]||!hasStep(i,c))return cfOk('syn',c.key,'na','—');
    const x=stepsAt(i,c.s).find(y=>y.v===c.v),cc=cumS(i,c.s,c.v);return cfOk('syn',c.key,stepSt(i,x),`${cc} ${Math.floor(cc/spOf(i))} bộ`)}));
  $('#syClr').classList.toggle('hide',!cfAny('syn'));
  $('#syTab').innerHTML=`<thead><tr><th>Mã CT</th><th>Tên chi tiết</th><th>SL/SP</th><th>SL/ĐH</th><th>Bộ kế hoạch</th>${cols.map(c=>thF('syn',c.key,c.lb,c.s)).join('')}</tr></thead><tbody>
   <tr class="sumrow"><td colspan="6" style="text-align:right">ĐỒNG BỘ (min của các chi tiết)</td>${cols.map(c=>`<td class="stc" style="${stC(c.s)}">${per[c.key]?`<b>${fmt(per[c.key].n)}</b> / ${fmt(target)} bộ`:'—'}</td>`).join('')}</tr>`+
   (itsF.length?pgPage('syn',itsF,lsx+'|'+$('#syS').value+'|'+cfSig('syn')).rows:[]).map(i=>{const sp=spOf(i);return`<tr><td class="el" title="${esc(i.part_code)}"><b>${esc(i.part_code)}</b></td><td class="el e3" title="${esc(i.part_name)}">${esc(i.part_name)}</td><td>${fmt(sp)}</td><td>${fmt(i.qty_required)}</td><td>${fmt(Math.floor(i.qty_required/sp))}</td>`+
     cols.map(c=>{const st=`class="stc" style="${stC(c.s)}"`;if(!per[c.key]||!hasStep(i,c))return`<td ${st}><div class="c s-na">—</div></td>`;
       const x=stepsAt(i,c.s).find(y=>y.v===c.v),cc=cumS(i,c.s,c.v),n=Math.floor(cc/sp),m=per[c.key].n;
       return`<td ${st}><div class="c s-${stepSt(i,x)}">${fmt(cc)}<small>= ${fmt(n)} bộ${n>m?` · dư ${fmt(cc-m*sp)}`:''}</small></div></td>`}).join('')+'</tr>'}).join('')+'</tbody>';pgBar('syn','#syTab',itsF.length,drawSync)}
$('#syClr').onclick=()=>cfClear('syn');$('#syL').onchange=drawSync;$('#syQ').oninput=renderSync;$('#syS').onchange=drawSync;
$('#syRef').onclick=async()=>{await loadAll();renderSync();toast('Đã làm mới')};
$('#syExp').onclick=()=>{const lsx=$('#syL').value,sc=syScope();if(!lsx)return toast('Chưa chọn LSX','e');if(!sc.length)return toast('Chưa có công đoạn để xuất','e');const{its,cols,per}=syncCalc(lsx,sc),target=syTarget(its);
  const h=['Mã CT','Tên chi tiết','SL/SP','SL/ĐH','Bộ kế hoạch'];cols.forEach(c=>h.push(c.lb+' (CT)',c.lb+' (bộ)'));
  const rows=its.map(i=>{const sp=spOf(i),r=[i.part_code,i.part_name||'',sp,i.qty_required,Math.floor(i.qty_required/sp)];
    cols.forEach(c=>{if(!hasStep(i,c)){r.push('—','—')}else{const cc=cumS(i,c.s,c.v);r.push(cc,Math.floor(cc/sp))}});return r});
  const tot=['ĐỒNG BỘ','','','','',target];cols.forEach(c=>tot.push('',per[c.key]?per[c.key].n:'—'));
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([h,tot,...rows]),'Đồng bộ');XLSX.writeFile(wb,'dong-bo-'+lsx.replace(/[^\w\-]+/g,'_')+'.xlsx')};

/* ---------- Lịch sử LSX hoàn thành ---------- */
let H=[];const dt=v=>v?new Date(v).toLocaleDateString('vi-VN'):'—';
// Chi tiết trong payload lịch sử có đi qua công đoạn s không (nhân viên: chỉ tính chi tiết có bước ở công đoạn mình)
const payAp=(it,s,strict)=>{if(Array.isArray(it.steps)&&it.steps.length)return it.steps.includes(s);
  const d=it.due_dates;if(d&&Object.keys(d).length)return s in d;return strict?(+(it.cum&&it.cum[s])||0)>0:true};
const hisCols=()=>S.me.role==='admin'?S.stages:myScope();
const hisItems=(p,strict)=>strict?p.filter(it=>hisCols().some(s=>payAp(it,s,true))):p;
async function renderHistory(){
  const adm=S.me.role==='admin';
  ['hBk','hUpB','hSweep'].forEach(k=>$('#'+k).classList.toggle('hide',!adm));
  if(S.hArch){H=S.hArch.rows.map((x,n)=>({...x,id:'a'+n,p:x.payload||[]}));$('#hArch').classList.remove('hide');
    $('#hArch').innerHTML=`Đang xem file sao lưu “${esc(S.hArch.name)}” · ${fmt(H.length)} LSX (chỉ xem tạm, không ghi vào hệ thống). <button class="btn ghost" id="hArchX" style="padding:4px 10px;margin-left:8px">Quay lại dữ liệu hệ thống</button>`;
    $('#hArchX').onclick=()=>{S.hArch=null;renderHistory()};drawHistory();return}
  $('#hArch').classList.add('hide');
  try{H=await all(()=>!adm&&S.v7?sb.rpc('history_mine'):sb.from('lsx_history').select('id,lsx,total_items,total_qty,started_at,completed_at'+(adm?'':',payload')).order('completed_at',{ascending:false}))}
  catch(e){toast('Không tải được lịch sử: '+e.message+' (chạy supabase_patch_history.sql)','e');return}
  if(!adm){const sc=hisCols();H=H.map(x=>{const it=hisItems(x.payload||[],true);return{...x,p:x.payload||[],total_items:it.length,total_qty:it.reduce((a,t)=>a+sc.reduce((b,s)=>b+(payAp(t,s,true)?(+(t.cum&&t.cum[s])||0):0),0),0)}}).filter(x=>x.total_items>0)}
  drawHistory()}
function drawHistory(){pgHide('his');const q=$('#hq').value.toLowerCase(),r=H.filter(x=>x.lsx.toLowerCase().includes(q));
  {const flt=!!q;$('#hKpi').innerHTML=`<div class="kpi g"><span>LSX đã hoàn thành${flt?' (theo bộ lọc)':''}</span><b>${fmt(r.length)}${flt?`<small style="font-size:13px;color:var(--mute);font-weight:500"> / ${fmt(H.length)}</small>`:''}</b></div><div class="kpi"><span>Tổng số chi tiết${flt?' (theo bộ lọc)':''}</span><b>${fmt(r.reduce((a,x)=>a+x.total_items,0))}</b></div>`}
  $('#htab').innerHTML=`<thead><tr><th>LSX</th><th>Số chi tiết</th><th>${S.me.role==='admin'?'Tổng SL':'Tổng SL tại '+esc(myScope().join(', '))}</th><th>Bắt đầu</th><th>Hoàn thành</th><th>Thao tác</th></tr></thead><tbody>`+
   (pgPage('his',r,q).rows.map(x=>`<tr data-id="${x.id}"><td><b>${esc(x.lsx)}</b></td><td>${fmt(x.total_items)}</td><td>${fmt(x.total_qty)}</td><td>${dt(x.started_at)}</td><td>${dt(x.completed_at)}</td>
   <td><div class="row" style="gap:6px;flex-wrap:nowrap"><button class="btn ghost hv" style="padding:5px 10px">Xem chi tiết</button><button class="btn red hd adm ${S.me.role==='admin'&&!S.hArch?'':'hide'}" style="padding:5px 10px">Xóa</button></div></td></tr>`).join('')||'<tr><td colspan="6" style="text-align:center;color:var(--mute);padding:24px">Chưa có LSX nào hoàn thành.</td></tr>')+'</tbody>';pgBar('his','#htab',r.length,drawHistory)}
// Công đoạn có ít nhất một chi tiết đi qua (theo trình tự bước; bản lưu cũ không có bước thì theo số lượng đã làm)
const hisUsed=(items,cols)=>cols.filter(s=>items.some(it=>payAp(it,s,true)||(+(it.cum&&it.cum[s])||0)>0));
function drawHisDet(){const{x,pay}=S.hCur,adm=S.me.role==='admin',all=hisCols(),items=adm?pay:hisItems(pay,true);
  const used=hisUsed(items,all),cols=S.hAllCols?all:used,nHid=all.length-used.length;
  $('#hT').textContent=`LSX ${x.lsx} · hoàn thành ${dt(x.completed_at)}`;
  $('#hSub').textContent=`${fmt(items.length)} chi tiết · ${S.hAllCols?`đang hiện đủ ${all.length} công đoạn`:`${used.length} công đoạn có chi tiết đi qua`}`;
  $('#hAll').classList.toggle('hide',!nHid);$('#hAll').textContent=S.hAllCols?'Chỉ hiện công đoạn có chi tiết đi qua':`Hiện đủ công đoạn (+${nHid})`;
  $('#hDet').innerHTML=`<thead><tr><th>LSX</th><th>PO</th><th>Mục</th><th>Mã CT</th><th>Tên chi tiết</th><th>SL/ĐH</th>${cols.map(thSt).join('')}</tr></thead><tbody>`+
    items.map(it=>`<tr><td>${esc(x.lsx)}</td><td>${esc(it.po)}</td><td>${esc(it.item_no)}</td><td>${esc(it.part_code)}</td><td>${esc(it.part_name)}</td><td>${fmt(it.qty)}</td>`+
    cols.map(s=>payAp(it,s,true)?`<td><div class="c ${(it.cum?.[s]||0)>=it.qty?'s-done':'s-doing'}">${fmt(it.cum?.[s]||0)}/${fmt(it.qty)}</div></td>`:'<td><div class="c s-na">—</div></td>').join('')+'</tr>').join('')+'</tbody>'}
$('#hAll').onclick=()=>{S.hAllCols=!S.hAllCols;drawHisDet()};
$('#hq').oninput=drawHistory;$('#hClose').onclick=()=>$('#hDlg').close();$('#hRef').onclick=renderHistory;
$('#htab').onclick=async e=>{const b=e.target.closest('button');if(!b)return;const id=b.closest('tr').dataset.id,x=H.find(h=>h.id===id),adm=S.me.role==='admin';
  if(b.classList.contains('hv')){let pay=x.p;if(!pay){const{data,error}=await sb.from('lsx_history').select('payload').eq('id',id).single();if(error)return toast(error.message,'e');pay=data.payload}
    S.hCur={x,pay};S.hAllCols=false;drawHisDet();
    $('#hDlg').showModal()}
  else if(b.classList.contains('hd')&&!S.hArch){if(!confirm(`Xóa LSX ${x.lsx} khỏi lịch sử?\nNếu lệnh này vẫn còn trong hệ thống và đã hoàn thành, nó sẽ được lưu lại ở lần cập nhật sau.`))return;
    const{error}=await sb.from('lsx_history').delete().eq('id',id);error?toast(error.message,'e'):(toast('Đã xóa khỏi lịch sử'),renderHistory())}};
$('#hExp').onclick=async()=>{const r=H.filter(x=>x.lsx.toLowerCase().includes($('#hq').value.toLowerCase()));if(!r.length)return toast('Không có dữ liệu để xuất','e');
  const adm=S.me.role==='admin',acc=[];
  const push=(h,lsx,pay)=>(adm?pay:hisItems(pay,true)).forEach(it=>acc.push([h,lsx,it]));
  if(adm&&!S.hArch){for(let k=0;k<r.length;k+=20){const{data,error}=await sb.from('lsx_history').select('lsx,completed_at,payload').in('id',r.slice(k,k+20).map(x=>x.id));if(error)return toast(error.message,'e');data.forEach(h=>push(h,h.lsx,h.payload))}}
  else r.forEach(h=>push(h,h.lsx,h.p));
  const cols=hisUsed(acc.map(a=>a[2]),hisCols()),rows=[['LSX','Hoàn thành','PO','Mục','Mã CT','Tên chi tiết','SL/ĐH',...cols]];
  acc.forEach(([h,lsx,it])=>rows.push([lsx,dt(h.completed_at),it.po,it.item_no,it.part_code,it.part_name||'',it.qty,...cols.map(s=>payAp(it,s,true)?(it.cum?.[s]||0):'—')]));
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),'Lịch sử');XLSX.writeFile(wb,'lich-su-lsx.xlsx')};

/* ---- Sao lưu / mở file sao lưu / dọn LSX hoàn thành (admin) ---- */
function bkRange(){const t=$('#bkT').value;let a=null,b=null,lab='tat-ca';
  if(t==='m'){const v=$('#bkM').value;if(!v)return null;const[y,m]=v.split('-').map(Number);a=new Date(y,m-1,1);b=new Date(y,m,1);lab=v}
  else if(t==='q'){const y=+$('#bkY').value,q=+$('#bkQ').value;if(!y)return null;a=new Date(y,(q-1)*3,1);b=new Date(y,q*3,1);lab=`${y}-Q${q}`}
  else if(t==='y'){const y=+$('#bkY').value;if(!y)return null;a=new Date(y,0,1);b=new Date(y+1,0,1);lab=String(y)}
  return{t,a,b,lab}}
function bkSync(){const t=$('#bkT').value;$('#bkMW').classList.toggle('hide',t!=='m');$('#bkQW').classList.toggle('hide',t!=='q');$('#bkYW').classList.toggle('hide',!(t==='q'||t==='y'))}
$('#bkT').onchange=bkSync;
$('#hBk').onclick=()=>{const n=new Date();$('#bkM').value=n.getFullYear()+'-'+String(n.getMonth()+1).padStart(2,'0');$('#bkY').value=n.getFullYear();$('#bkQ').value=Math.floor(n.getMonth()/3)+1;$('#bkDel').checked=false;bkSync();$('#hBkDlg').showModal()};
$('#hBkX').onclick=$('#hBkC').onclick=()=>$('#hBkDlg').close();
$('#hBkGo').onclick=async()=>{if(S.me.role!=='admin')return;const R=bkRange();if(!R)return toast('Hãy chọn kỳ sao lưu','e');
  const btn=$('#hBkGo');btn.disabled=true;
  try{const mk=()=>{let q=sb.from('lsx_history').select('id,lsx,total_items,total_qty,started_at,completed_at,payload').order('completed_at',{ascending:true});
    if(R.a)q=q.gte('completed_at',R.a.toISOString()).lt('completed_at',R.b.toISOString());return q};
    const rows=await all(mk);if(!rows.length){toast('Không có LSX nào trong kỳ này','e');return}
    const doc={app:'production-progress',type:'lsx_history_backup',version:1,period:R.lab,from:R.a?R.a.toISOString():null,to:R.b?R.b.toISOString():null,exported_at:new Date().toISOString(),count:rows.length,
      rows:rows.map(({id,...x})=>x)};
    const blob=new Blob([JSON.stringify(doc)],{type:'application/json'}),a=document.createElement('a');
    a.href=URL.createObjectURL(blob);a.download=`sao-luu-lich-su-${R.lab}.json`;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),4000);
    let msg=`Đã tải file sao lưu ${rows.length} LSX`;
    if($('#bkDel').checked){if(confirm(`Xóa ${rows.length} LSX vừa sao lưu khỏi Lịch sử trên hệ thống?\nHãy chắc chắn file .json đã được tải về và lưu cẩn thận.`)){
      for(let k=0;k<rows.length;k+=50){const{error}=await sb.from('lsx_history').delete().in('id',rows.slice(k,k+50).map(x=>x.id));if(error)throw error}
      msg+=' và đã xóa khỏi hệ thống'}}
    toast(msg);$('#hBkDlg').close();if(!S.hArch)renderHistory()}
  catch(e){toast('Sao lưu lỗi: '+(e.message||e),'e')}finally{btn.disabled=false}};
$('#hUpB').onclick=()=>{$('#hUp').value='';$('#hUp').click()};
$('#hUp').onchange=async e=>{const f=e.target.files[0];if(!f)return;
  try{const d=JSON.parse(await f.text());if(!d||d.type!=='lsx_history_backup'||!Array.isArray(d.rows))throw new Error('Không phải file sao lưu Lịch sử hợp lệ');
    S.hArch={name:f.name,rows:d.rows.filter(x=>x&&x.lsx)};toast(`Đã mở ${S.hArch.rows.length} LSX từ file sao lưu`);renderHistory()}
  catch(er){toast(er.message||'File không hợp lệ','e')}};
$('#hSweep').onclick=async()=>{if(S.me.role!=='admin')return;const b=$('#hSweep');b.disabled=true;
  const list=(a,n=15)=>a.slice(0,n).join(', ')+(a.length>n?` … (+${a.length-n})`:'');
  try{const{data:pv,error}=await sb.rpc('archive_lsx',{p_lsx:null,p_apply:false});if(error)throw error;
    const bl=(pv&&pv.blocked)||[];
    if(!pv||(!pv.n&&!bl.length))return toast('Không có LSX hoàn thành nào cần dọn');
    let done=0,skipped=0;
    if(pv.n){if(!confirm(`Có ${pv.n} LSX đã hoàn thành (${pv.items} chi tiết):\n${list(pv.lsx||[])}\n\nLưu vào Lịch sử và XÓA khỏi các tag khác? Không thể hoàn tác (chỉ xem lại được trong Lịch sử).`))return;
      const{data,error:e2}=await sb.rpc('archive_lsx',{p_lsx:null,p_apply:true});if(e2)throw e2;done+=data.n;skipped+=data.skipped||0}
    if(bl.length&&confirm(`Còn ${bl.length} LSX đã đủ SL/ĐH ở mọi công đoạn nhưng BBGH chưa lập hết:\n${list(bl)}\n\nXem như đã giao hàng không cần lập BBGH, lưu vào Lịch sử và XÓA khỏi các tag khác (kể cả phần BBGH còn lại)? Không thể hoàn tác.`)){
      const{data,error:e3}=await sb.rpc('archive_lsx',{p_lsx:null,p_apply:true,p_force:true});if(e3)throw e3;done+=data.n;skipped+=data.skipped||0}
    if(!done)return toast('Chưa dọn LSX nào'+(bl.length?` (còn ${bl.length} LSX chờ lập BBGH)`:''));
    toast(`Đã lưu ${done} LSX vào Lịch sử và xóa khỏi các tag khác`+(skipped?` (bỏ qua ${skipped} LSX đã có trong Lịch sử)`:''));
    await reloadAfterArchive();renderHistory()}
  catch(e){toast('Lỗi: '+(e.message||e),'e')}finally{b.disabled=false}};

/* ---------- Lệnh: import, chọn, in QR ---------- */
const FIXH=['LSX','PO','Tên đơn hàng','Đơn vị nhận','Mục','Mã chi tiết','Tên chi tiết','Vật liệu','Dài','Rộng','Dày','Hình/Hộp','Dn','DT','SL/SP','SL/ĐH','Kế hoạch giao hàng'];
const TNH='Ghi chú kỹ thuật';
const HEAD=()=>[...FIXH,...S.stages,TNH];
$('#btnTpl').onclick=()=>{if(!act('import'))return deny('nhập lệnh sản xuất');
  const ex=['LSX A','A1','Đơn hàng mẫu','',1,'A1A','Thanh vè','Thép SPHC','100','50','2','Hộp','10','5',1,10,'16/11/2026','',...S.stages.map((_,k)=>k===0?'1,3':k===1?'2':''),'Laser theo bản vẽ'];
  const guide=[['HƯỚNG DẪN'],['Điền dữ liệu ở sheet “LSX”, giữ nguyên dòng tiêu đề; mỗi dòng là một chi tiết.'],['Bắt buộc: LSX, Mục (để không trùng khóa), SL/ĐH (số lượng đơn hàng, lớn hơn 0) và số thứ tự ở ít nhất một công đoạn. Mã chi tiết, Vật liệu, Dài, Rộng, Dày, Hình/Hộp, Dn, DT không bắt buộc (cột Mã chi tiết, Tên chi tiết đứng ngay sau Mục). SL/SP để trống = 1. PO, Mục, Tên chi tiết, Tên đơn hàng, Đơn vị nhận có thể để trống. Tên đơn hàng (không bắt buộc) hiện ở tag Tổng quan; các dòng cùng LSX nên ghi giống nhau.'],['Đơn vị nhận: chọn đúng tên đơn vị đã nhập ở Thiết lập › Quản lý đơn vị giao nhận.'],['Dòng trùng LSX + PO + Mục + Mã chi tiết với dữ liệu đã có sẽ được hỏi: cập nhật hoặc bỏ qua.'],['Kế hoạch giao hàng: ngày dd/mm/yyyy của chi tiết.'],['Mỗi cột công đoạn ghi số thứ tự bước 1, 2, 3… (số nhỏ làm trước, số lớn làm sau). Số 2 là công đoạn liền sau của 1 và liền trước của 3.'],['Một ô có thể ghi nhiều số cách nhau bằng dấu phẩy, ví dụ 1,3: chi tiết đi qua công đoạn đó nhiều lần.'],['Ví dụ dòng mẫu: '+(S.stages[0]||'CĐ 1')+' = 1,3 và '+(S.stages[1]||'CĐ 2')+' = 2 nghĩa là '+(S.stages[0]||'CĐ 1')+' → '+(S.stages[1]||'CĐ 2')+' → '+(S.stages[0]||'CĐ 1')+'.'],['Ô trống = chi tiết không đi qua công đoạn đó. Mỗi dòng phải có số thứ tự ở ít nhất một công đoạn; dòng không ghi số nào ở công đoạn nào sẽ bị cảnh báo và không được nhập vào app.']];
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([HEAD(),ex]),'LSX');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(guide),'Hướng dẫn');XLSX.writeFile(wb,'mau-import-lsx.xlsx')};
function toISO(v){if(v===''||v==null)return null;
  if(typeof v==='number'){const d=new Date(Math.round((v-25569)*864e5));return d.toISOString().slice(0,10)}
  const m=String(v).trim().match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);return m?`${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`:null}
const looksDate=v=>(typeof v==='number'&&v>=30000)||/^\s*\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{4}\s*$/.test(String(v))||/^\d{4}-\d{2}-\d{2}/.test(String(v).trim());
// Ô số thứ tự: "1", "1,3", "1; 3", "1 3" -> [1,3]
const parseSeq=v=>typeof v==='number'?(Number.isInteger(v)&&v>0?[v]:[]):String(v).split(/[^0-9]+/).filter(Boolean).map(Number).filter(n=>n>0);
const keyOf=o=>[o.lsx,o.po,o.item_no,o.part_code].join('¦');
$('#file').onchange=async e=>{const f=e.target.files[0];if(!f)return;if(!act('import')){e.target.value='';return deny('nhập lệnh sản xuất')}
  try{const wb=XLSX.read(await f.arrayBuffer());const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''});await importRows(rows,{})}
  catch(x){toast('Lỗi import: '+x.message,'e')}e.target.value=''};
async function importRows(rows,cx){
  try{
    const out=[],err=[],badSeq=[],badDate=[],badNone=[];
    const keys0=rows.length?Object.keys(rows[0]):[];
    const colOf=s=>[s,'Thứ tự - '+s].find(h=>(h in (rows[0]||{}))&&(h!==s||!FIXH.includes(s)));   // cột số thứ tự của công đoạn s
    {const known=new Set([...FIXH,TNH,...S.stages,'SL yêu cầu','Ngày giao hàng','Hạn giao hàng','__row']),
        bad=keys0.filter(k=>!known.has(k)&&!/^(Thứ tự|Hạn) - /.test(k)&&rows.some(r=>String(r[k]??'').trim()!==''));
      if(bad.length)cx.note=(cx.note||'')+`<p style="color:#9a6700;font-size:13px">Cột <b>không khớp công đoạn nào của app</b> nên bị bỏ qua: ${bad.slice(0,12).map(esc).join(', ')}${bad.length>12?'…':''}. Tên cột công đoạn phải trùng tên công đoạn ở tab Thiết lập (ví dụ “Kho THCK”).</p>`}
    const hasNum=S.stages.some(s=>colOf(s)),delCol=['Kế hoạch giao hàng','Ngày giao hàng','Hạn giao hàng'].find(h=>keys0.includes(h));
    rows.forEach((r,n)=>{const lsx=String(r['LSX']??'').trim(),pc=String(r['Mã chi tiết']??'').trim(),q=+(('SL/ĐH' in r)?r['SL/ĐH']:r['SL yêu cầu']),hasSp='SL/SP' in r,sp=hasSp&&String(r['SL/SP']).trim()!==''?+r['SL/SP']:1;
      if(!lsx||!String(r['Mục']??'').trim()||!(q>0)||!Number.isFinite(q)||!(sp>0)||!Number.isFinite(sp)||Math.round(sp)<1){err.push((r.__row||n+2));return}
      let dl=null;if(delCol){const raw=r[delCol];if(String(raw).trim()!==''){dl=toISO(raw);if(!dl){badDate.push((r.__row||n+2));return}}}
      const due={};
      // số thứ tự bước ở từng công đoạn; ô là ngày dd/mm/yyyy (file cũ) vẫn được hiểu là hạn của công đoạn
      const pairs=[];let legacy=false,seqBad=false;
      S.stages.forEach(st=>{const h=colOf(st);if(h){const v=r[h];if(String(v).trim()!==''){
          if(looksDate(v)){legacy=true;due[st]=toISO(v)||''}else{const a=parseSeq(v);if(!a.length)seqBad=true;[...new Set(a)].forEach(k=>pairs.push([k,st]))}}}
        else if(('Hạn - '+st) in r){legacy=true;const v=r['Hạn - '+st];if(String(v).trim()!=='')due[st]=toISO(v)||''}});
      const ns=pairs.map(p=>p[0]);if(seqBad||new Set(ns).size!==ns.length){badSeq.push((r.__row||n+2));return}
      if(!pairs.length){badNone.push((r.__row||n+2));return}
      pairs.sort((a,b)=>a[0]-b[0]);const steps=pairs.map(p=>p[1]);
      let dd={};if(steps){dd={}}else{S.stages.forEach(st=>{if(st in due)dd[st]=due[st]})}
      const o={lsx,po:String(r['PO']??'').trim(),receiver:rcvFull(String(r['Đơn vị nhận']??'').trim()),item_no:String(r['Mục']??'').trim(),part_code:pc,qty_required:q,due_dates:dd};
      o.steps=steps;
      if(delCol)o.delivery_date=dl;
      if(hasSp)o.qty_per_product=Math.round(sp);
      if('Tên chi tiết' in r)o.part_name=String(r['Tên chi tiết']).trim();{const on=String(r['Tên đơn hàng']??'').trim();if(on)o.order_name=on}{const tn=String(r[TNH]??'').trim();if(tn)o.tech_note=tn}SPEC.forEach(([k,l])=>{if(l in r)o[k]=String(r[l]).trim()||null});out.push(o)});
    if(out.some(o=>'steps' in o)){out.forEach(o=>{if(!('steps' in o))o.steps=null})}
    const seen=new Map(),dupFile=[];out.forEach(o=>{const k=keyOf(o);if(seen.has(k))dupFile.push(o);seen.set(k,o)});
    const U=[...seen.values()];
    const{data:cur,error:e0}=await sb.from('items').select('lsx,po,item_no,part_code').limit(100000);if(e0)throw e0;
    const have=new Set(cur.map(keyOf)),dupDb=U.filter(o=>have.has(keyOf(o)));
    const fm=o=>`${esc(o.lsx)} · Mục ${esc(o.item_no)} · ${esc(o.part_code)}`;
    let mode='update';
    if(err.length||dupFile.length||dupDb.length||badSeq.length||badDate.length||badNone.length||cx.note){
      mode=await askDup('Kiểm tra dữ liệu trước khi nhập',
        `<p>${cx.src||'File'} có <b>${rows.length}</b> dòng, trong đó <b>${U.length-dupDb.length}</b> dòng mới.</p>`+(cx.note||'')+
        (dupDb.length?`<p><b>${dupDb.length}</b> dòng đã có trong hệ thống (trùng LSX, PO, Mục, Mã chi tiết):<br>${lst(dupDb,fm)}</p>`:'')+
        (dupFile.length?`<p><b>${dupFile.length}</b> dòng bị lặp ngay trong file, chỉ giữ dòng cuối:<br>${lst(dupFile,fm)}</p>`:'')+
        (badSeq.length?`<p style="color:var(--late)"><b>${badSeq.length}</b> dòng có số thứ tự công đoạn không hợp lệ (hai công đoạn trùng một số, hoặc không phải số nguyên dương) nên bị bỏ qua (dòng ${badSeq.slice(0,10).join(', ')}).</p>`:'')+
        (badNone.length?`<p style="color:var(--late)"><b>${badNone.length}</b> dòng <b>không ghi số thứ tự ở công đoạn nào</b> nên bị loại, không nhập vào app (dòng ${badNone.slice(0,10).join(', ')}${badNone.length>10?'…':''}).</p>`:'')+
        (badDate.length?`<p style="color:var(--late)"><b>${badDate.length}</b> dòng có Kế hoạch giao hàng không đúng dạng dd/mm/yyyy nên bị bỏ qua (dòng ${badDate.slice(0,10).join(', ')}).</p>`:'')+
        (err.length?`<p style="color:var(--late)"><b>${err.length}</b> dòng thiếu LSX, Mục, SL/ĐH hoặc có SL/SP không hợp lệ nên bị bỏ qua (dòng ${err.slice(0,10).join(', ')}).</p>`:''),
        dupDb.length>0,'Cập nhật cả dòng trùng');
      if(mode==='cancel'){toast('Đã hủy import');return}}
    const send=mode==='skip'?U.filter(o=>!have.has(keyOf(o))):U;
    if(!send.length){if(badNone.length)toast(`Không nhập dòng nào: ${badNone.length} dòng không ghi số thứ tự công đoạn (dòng ${badNone.slice(0,10).join(', ')})`,'e');else toast('Không có dòng mới để nhập');return}
    const gr=new Map();send.forEach(o=>{const g=Object.keys(o).sort().join();if(!gr.has(g))gr.set(g,[]);gr.get(g).push(o)});   // ô trống (không có khóa) giữ nguyên dữ liệu cũ
    for(const arr of gr.values())for(let k=0;k<arr.length;k+=500){const{error}=await sb.from('items').upsert(arr.slice(k,k+500),{onConflict:'lsx,po,item_no,part_code',ignoreDuplicates:mode==='skip'});if(error)throw error}
    $('#impMsg').textContent=`Đã nhập ${send.length} dòng`+(mode==='skip'&&dupDb.length?`, bỏ qua ${dupDb.length} dòng trùng`:'')+(err.length?`. Dòng lỗi: ${err.slice(0,10).join(', ')}`:'')+(badSeq.length?`. Sai số thứ tự: dòng ${badSeq.slice(0,10).join(', ')}`:'')+(badNone.length?`. Thiếu số công đoạn (bị loại): dòng ${badNone.slice(0,10).join(', ')}`:'')+(badDate.length?`. Sai ngày giao: dòng ${badDate.slice(0,10).join(', ')}`:'');
    await loadAll();renderData()}catch(x){toast('Lỗi import: '+x.message+(/permission denied/i.test(x.message)?' — phiên đăng nhập có thể đã hết hạn: hãy đăng xuất, đăng nhập lại rồi thử lại; nếu vẫn lỗi, chạy supabase_patch_sg_grants.sql':'')+(/items_qty_per_product_pos/i.test(x.message)?' — có dòng SL/SP bằng 0 hoặc nhỏ hơn 1; kiểm tra cột SL/SP trong file (để trống = 1)':/qty_per_product|schema cache|steps|delivery_date/i.test(x.message)?' (chạy supabase_patch_steps.sql / supabase_patch_sync.sql trước)':'')+(/material|dim_|shape|\bdn\b|\bdt\b/i.test(x.message)?' (chạy supabase_patch_specs.sql)':''),'e')}}

/* ---------- Import theo BOM (sheet “04.BM04 ĐMVT Tạm”: tiêu đề dòng 7, dữ liệu từ dòng 9) ---------- */
const BOM={first:9,hdr:7,
  v2:{cols:{item_no:'A',part_code:'AB',part_name:'AC',material:'AE',material2:'AF',dim_l:'AM',dim_w:'AN',dim_t:'AO',shape:'AP',dn:'AQ',dt:'AR',sp:'AT',qty:'AU'},st0:'AY',st1:'FL'},   // mẫu BOM mới (nhóm “Quy cách trả về” AM→AR): SL/SP = AT, SL/ĐH = AU
  v1:{cols:{item_no:'A',part_code:'AB',part_name:'AC',material:'AE',material2:'AF',dim_l:'AL',dim_w:'AM',dim_t:'AN',shape:'AO',dn:'AP',dt:'AQ',sp:'AS',qty:'AT'},st0:'AX',st1:'FK'}};   // mẫu cũ
const bomLay=h=>{const t=c=>bomTxt(h[XLSX.utils.decode_col(c)]),q=/sl\s*\/?\s*(đh|dh)/i,p=/sl\s*\/?\s*b/i;
  return p.test(t(BOM.v2.cols.sp))&&q.test(t(BOM.v2.cols.qty))?BOM.v2:p.test(t(BOM.v1.cols.sp))&&q.test(t(BOM.v1.cols.qty))?BOM.v1:null};
const bomTxt=v=>String(v==null?'':v).replace(/\s+/g,' ').trim();
function bomSheets(wb){return bomFind(wb,true)}
function bomFind(wb,all){const hid=n=>{const m=(wb.Workbook&&wb.Workbook.Sheets||[]).find(x=>x.name===n);return m&&m.Hidden};
  const ok=n=>{const ws=wb.Sheets[n];if(!ws||!ws['!ref'])return null;const g=XLSX.utils.decode_range(ws['!ref']);g.s.r=0;g.s.c=0;ws['!ref']=XLSX.utils.encode_range(g);
    const a=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',blankrows:true,raw:true});const h=a[BOM.hdr-1]||[];
    const L=bomLay(h);return L?{a,ws}:null};
  const names=[...wb.SheetNames.filter(n=>!hid(n)),...wb.SheetNames.filter(n=>hid(n))];
  if(all){const o=[];for(const n of names){const r=ok(n);if(r)o.push({name:n,a:r.a,ws:r.ws,hid:!!hid(n)})}return o}
  for(const n of names){const r=ok(n);if(r)return{name:n,a:r.a,ws:r.ws}}return null}
// Đọc tiêu đề theo ô gộp: dòng 4 = nhà máy, dòng 5 = nhóm công đoạn, dòng 7 = công đoạn (vùng AY:FL)
function bomGrid(ws){const M=new Map();(ws['!merges']||[]).forEach(m=>{const cell=ws[XLSX.utils.encode_cell({r:m.s.r,c:m.s.c})];const v=cell?cell.v:'';
    for(let r=m.s.r;r<=m.e.r;r++)for(let c=m.s.c;c<=m.e.c;c++)M.set(r*100000+c,v)});
  return(r,c)=>{const k=(r-1)*100000+c;if(M.has(k))return bomTxt(M.get(k));const cell=ws[XLSX.utils.encode_cell({r:r-1,c})];return cell?bomTxt(cell.v):''}}
function bomRows(a,lsx,po,rcv,ws,on){
  const LY=bomLay(a[BOM.hdr-1]||[]);if(!LY)return{rows:[],marks:0,matched:0,cols:[],use:new Map(),LY:null};
  const col=k=>XLSX.utils.decode_col(LY.cols[k]),c0=XLSX.utils.decode_col(LY.st0),c1=XLSX.utils.decode_col(LY.st1);
  const byBase=new Map();S.stages.forEach(x=>{const b=bomTxt(stBase(x)).toLowerCase();if(!byBase.has(b))byBase.set(b,[]);byBase.get(b).push(x)});
  const pickSt=(st,f,g)=>{const c=byBase.get(st.toLowerCase());if(!c)return null;if(c.length===1)return c[0];
    let best=null,bs=0;c.forEach(x=>{const sf=sgOf(x),sg=subName(subOf(x)),sc=(f&&sf&&stNorm(f)===stNorm(sf)?2:0)+(g&&sg&&stNorm(g)===stNorm(sg)?1:0);if(sc>bs){bs=sc;best=x}});
    return bs>=2||(bs===1&&!f)?best:null};
  const G=ws?bomGrid(ws):((r,c)=>bomTxt((a[r-1]||[])[c]));
  // Ghi chú kỹ thuật: tìm cột có tiêu đề “Ghi chú kỹ thuật” ở dòng 4–7 (mặc định cột GC)
  let tnC=XLSX.utils.decode_col('GC');{const w=Math.max(...a.slice(3,7).map(x=>(x||[]).length),0);
    outer:for(let r=4;r<=7;r++)for(let c=0;c<w;c++){if(/ghi\s*chú\s*kỹ\s*thuật/i.test(G(r,c)||'')){tnC=c;break outer}}}
  const cols=[];let pf='';
  for(let c=c0;c<=c1;c++){const f0=G(4,c),g=G(5,c),st=G(7,c)||G(6,c),fb=!G(7,c)&&!!G(6,c);if(f0)pf=f0;
    cols.push({c,L:XLSX.utils.encode_col(c),st,f:f0||pf,g,noF:!f0,noG:!g,fb,hit:st?pickSt(st,f0||pf,g):null})}
  const cmap=cols.filter(x=>x.hit).map(x=>[x.c,x.hit]);
  const rows=[];let marks=0;const use=new Map();
  for(let r=BOM.first;r<=a.length;r++){const x=a[r-1]||[];const no=x[col('item_no')];
    if(!(typeof no==='number'||/^\d+$/.test(bomTxt(no))))continue;
    const o={'LSX':lsx,'PO':po,'Đơn vị nhận':rcv,'Mục':bomTxt(no),'__row':r,'Mã chi tiết':bomTxt(x[col('part_code')]),'Tên chi tiết':bomTxt(x[col('part_name')]),
      'Vật liệu':bomTxt(x[col('material')])||bomTxt(x[col('material2')]),'Dài':bomTxt(x[col('dim_l')]),'Rộng':bomTxt(x[col('dim_w')]),'Dày':bomTxt(x[col('dim_t')]),'Hình/Hộp':bomTxt(x[col('shape')]),'Dn':bomTxt(x[col('dn')]),'DT':bomTxt(x[col('dt')]),
      'SL/SP':x[col('sp')]==='' ?'':x[col('sp')],'SL/ĐH':x[col('qty')],'Kế hoạch giao hàng':'','Tên đơn hàng':on||'',[TNH]:bomTxt(x[tnC])};
    const per={};cmap.forEach(([c,st])=>{const v=x[c];if(v===''||v==null)return;const t=bomTxt(v);if(!/\d/.test(t)){marks++;return}use.set(c,(use.get(c)||0)+1);(per[st]=per[st]||[]).push(t)});
    cols.forEach(k=>{if(k.hit)return;const v=x[k.c];if(v!==''&&v!=null&&/\d/.test(bomTxt(v)))use.set(k.c,(use.get(k.c)||0)+1)});
    S.stages.forEach(st=>{o[st]=per[st]?per[st].join(','):''});
    rows.push(o)}
  return{rows,marks,matched:cmap.length,cols,use,LY,c1}}
// Kiểm tra cấu trúc + đối chiếu công đoạn với Thiết lập
function bomCheck(R,ws,a){
  const E=[],W=[],I=[],miss=new Map(),cap=(x,n=10)=>x.slice(0,n).join(', ')+(x.length>n?` … (+${x.length-n})`:''),cl=x=>x.map(k=>k.L);
  const used=k=>R.use.get(k.c)||0;
  if(!R.cols.some(k=>k.st))E.push({t:'Sai cấu trúc',m:`Không đọc được tên công đoạn nào ở dòng 7 trong vùng ${R.LY.st0}:${R.LY.st1}.`});
  const noName=R.cols.filter(k=>!k.st);const noNameData=noName.filter(k=>used(k)>0);
  if(noNameData.length)E.push({t:'Cột có số liệu nhưng không có tên công đoạn (dòng 7)',m:cap(noNameData.map(k=>`${k.L} (${used(k)} dòng)`))});
  const noNameEmpty=noName.filter(k=>!used(k));
  if(noNameEmpty.length)W.push({t:'Cột trống tiêu đề công đoạn (dòng 7), không có số liệu',m:cap(cl(noNameEmpty))});
  const fb=R.cols.filter(k=>k.fb);if(fb.length)W.push({t:'Tên công đoạn lấy từ dòng 6 vì dòng 7 trống',m:cap(fb.map(k=>`${k.L} “${k.st}”`))});
  // thiếu công đoạn tại Thiết lập
  R.cols.filter(k=>k.st&&!k.hit).forEach(k=>{const key=k.st.toLowerCase()+'|'+stNorm(k.f)+'|'+stNorm(k.g);const m=miss.get(key)||{st:k.st,f:k.f,g:k.g,cols:[],n:0};m.cols.push(k.L);m.n+=used(k);miss.set(key,m)});
  const missUse=[...miss.values()].filter(m=>m.n>0),missNone=[...miss.values()].filter(m=>!m.n);
  if(missUse.length)E.push({t:`Thiếu công đoạn tại Thiết lập (${missUse.length}) — BOM có số liệu`,m:cap(missUse.map(m=>`${m.st} [${m.cols.join('/')}] ${m.n} dòng`),12)});
  if(missNone.length)I.push({t:`Công đoạn trong BOM chưa có tại Thiết lập nhưng không có số liệu (${missNone.length}), không ảnh hưởng`,m:cap(missNone.map(m=>m.st),12)});
  // trùng tên công đoạn ở nhiều cột
  const by=new Map();R.cols.filter(k=>k.hit).forEach(k=>{const a2=by.get(k.hit)||[];a2.push(k);by.set(k.hit,a2)});
  const dups=[...by.entries()].filter(([,v])=>v.length>1&&v.some(k=>used(k)>0));
  if(dups.length)W.push({t:'Công đoạn xuất hiện ở nhiều cột — số thứ tự được gộp thành một công đoạn',m:cap(dups.map(([st,v])=>`${st} [${v.map(k=>k.L+(k.g?'·'+k.g:'')).join(' / ')}]`),8)});
  // nhà máy / nhóm
  const nf=R.cols.filter(k=>k.st&&k.noF),ng=R.cols.filter(k=>k.st&&k.noG);
  if(nf.length)W.push({t:'Ô nhà máy (dòng 4) trống, lấy theo cột bên trái',m:cap(cl(nf))});
  if(ng.length)W.push({t:'Ô nhóm công đoạn (dòng 5) trống',m:cap(cl(ng))});
  const mm=[],un=[];const seen=new Set();
  R.cols.filter(k=>k.hit&&used(k)>0).forEach(k=>{if(seen.has(k.hit))return;seen.add(k.hit);const sf=sgOf(k.hit),sg=subName(subOf(k.hit));
    if(!sf&&!sg){un.push(k.hit);return}
    const dif=(k.f&&sf&&stNorm(k.f)!==stNorm(sf))||(k.g&&sg&&stNorm(k.g)!==stNorm(sg));if(dif)mm.push(`${k.hit}: BOM “${k.f||'—'} / ${k.g||'—'}”, Thiết lập “${sf||'—'} / ${sg||'—'}”`)});
  if(mm.length)W.push({t:'Nhà máy/nhóm trong BOM khác Thiết lập (giữ theo Thiết lập)',m:cap(mm,6)});
  if(un.length)I.push({t:`Công đoạn chưa gán nhà máy/nhóm tại Thiết lập (${un.length})`,m:cap(un,10)});
  // thừa: có trong Thiết lập nhưng BOM không có cột
  const inB=new Set(R.cols.filter(k=>k.hit).map(k=>k.hit)),extra=S.stages.filter(x=>!inB.has(x));
  if(extra.length)I.push({t:`Công đoạn có trong Thiết lập nhưng BOM không có cột (${extra.length})`,m:cap(extra,12)});
  // cột công đoạn nằm ngoài vùng
  if(ws&&ws['!ref']){const g=bomGrid(ws),rg=XLSX.utils.decode_range(ws['!ref']),out=[];
    for(let c=R.c1+1;c<=rg.e.c;c++){const h=g(7,c);if(!h||!S.stages.some(x=>stBase(x).toLowerCase()===h.toLowerCase()))continue;let n=0;for(let r=BOM.first;r<=Math.min(a.length,BOM.first+400)&&n<1;r++){const v=(a[r-1]||[])[c];if(v!==''&&v!=null&&/\d/.test(bomTxt(v)))n++}if(n)out.push(`${XLSX.utils.encode_col(c)} “${h}”`)}
    if(out.length)W.push({t:`Cột trùng tên công đoạn nhưng nằm ngoài vùng ${R.LY.st0}:${R.LY.st1} — có thể BOM bị lệch cột (không được nhập)`,m:cap(out,8)})}
  return{E,W,I,missUse}}
const bomSec=(arr,c,ic)=>arr.map(x=>`<div style="margin:6px 0;padding:8px 10px;border-left:4px solid ${c};background:${c}14;border-radius:4px"><b>${ic} ${esc(x.t)}</b><div style="font-size:12px;color:var(--ink);margin-top:2px;word-break:break-word">${esc(x.m)}</div></div>`).join('');
function bomAsk(chk,info){return new Promise(res=>{const d=$('#bomChkDlg'),adm=S.me.role==='admin',can=adm&&chk.missUse.length>0;
  $('#bcInfo').textContent=info;
  $('#bcBody').innerHTML=(chk.E.length?bomSec(chk.E,'#d33a3a','⛔'):'')+(chk.W.length?bomSec(chk.W,'#c98a00','⚠'):'')+(chk.I.length?bomSec(chk.I,'#5d7390','ℹ'):'');
  $('#bcHint').textContent=can?'“Thêm công đoạn thiếu” sẽ tạo công đoạn (kèm nhà máy/nhóm theo BOM) ở Thiết lập, rồi tiếp tục import.':chk.missUse.length?'Chỉ quản trị viên mới thêm được công đoạn ở Thiết lập; hãy nhờ quản trị viên hoặc chọn bỏ qua.':'';
  $('#bcAdd').classList.toggle('hide',!can);$('#bcSkip').textContent=chk.E.length?'Bỏ qua cột lỗi/thiếu và tiếp tục':'Tiếp tục import';
  let done=false;const fin=v=>{if(done)return;done=true;d.close();res(v)};
  $('#bcAdd').onclick=()=>fin('add');$('#bcSkip').onclick=()=>fin('skip');$('#bcCancel').onclick=$('#bcX').onclick=()=>fin('cancel');d.oncancel=e=>{e.preventDefault();fin('cancel')};
  d.showModal()})}
let bomWb=null,bomList=[];
$('#bomF').onchange=async()=>{const f=$('#bomF').files[0],msg=$('#bomMsg');bomWb=null;$('#bomSW').classList.add('hide');if(!f)return;msg.textContent='';
  try{bomWb=XLSX.read(await f.arrayBuffer());bomList=bomSheets(bomWb);
    if(!bomList.length){msg.textContent='Không tìm thấy sheet BOM hợp lệ (tiêu đề dòng 7 phải có SL/bộ ở AT và SL/ĐH ở AU).';return}
    $('#bomS').innerHTML=bomList.map((x,n)=>`<option value="${n}">${esc(x.name)}${x.hid?' (ẩn)':''}</option>`).join('');
    $('#bomSW').classList.toggle('hide',bomList.length<2);bomSuggest();
    if(bomList.length>1)msg.textContent=`File có ${bomList.length} sheet BOM hợp lệ, hãy chọn đúng sheet cần nhập.`}
  catch(x){msg.textContent='Không đọc được file: '+x.message}};
function bomOpen(){if(!act('import'))return deny('nhập lệnh sản xuất');$('#bomL').value='';$('#bomP').value='';$('#bomN').value='';delete $('#bomN').dataset.u;$('#bomF').value='';$('#bomSW').classList.add('hide');bomWb=null;$('#bomMsg').textContent='';rcvFill($('#bomR'),'');$('#bomDlg').showModal()}
function bomSuggest(){const el=$('#bomN');if(el.dataset.u)return;const sh=bomList[+$('#bomS').value||0],t=bomTxt(((sh&&sh.a&&sh.a[0])||[])[0]),m=t.match(/đơn\s*hàng\s*:?\s*(.+)$/i);if(m)el.value=m[1].trim()}
$('#bomN').oninput=e=>{e.target.dataset.u=e.target.value?'1':''};$('#bomS').addEventListener('change',bomSuggest);
$('#btnBom').onclick=bomOpen;$('#bomC').onclick=$('#bomX').onclick=()=>$('#bomDlg').close();
$('#bomGo').onclick=async()=>{const lsx=$('#bomL').value.trim(),f=$('#bomF').files[0],msg=$('#bomMsg');
  if(!lsx)return msg.textContent='Hãy nhập LSX.';if(!f)return msg.textContent='Hãy chọn file BOM (.xlsx).';
  const btn=$('#bomGo');btn.disabled=true;msg.textContent='Đang đọc BOM…';
  try{if(!bomWb){bomWb=XLSX.read(await f.arrayBuffer());bomList=bomSheets(bomWb)}const sh=bomList[+$('#bomS').value||0];
    if(!sh){msg.textContent='Không tìm thấy sheet BOM hợp lệ (tiêu đề dòng 7 phải có SL/bộ ở AT và SL/ĐH ở AU).';return}
    const mkR=()=>bomRows(sh.a,lsx,$('#bomP').value.trim(),$('#bomR').value,sh.ws,$('#bomN').value.trim());let R=mkR();
    if(!R.rows.length){msg.textContent=`Sheet “${sh.name}” không có dòng dữ liệu nào (cột A là số thứ tự, từ dòng ${BOM.first}).`;return}
    let chk=bomCheck(R,sh.ws,sh.a);
    const info=`Sheet “${sh.name}” · ${R.rows.length} chi tiết · vùng công đoạn ${R.LY.st0}:${R.LY.st1} · khớp ${R.matched}/${R.cols.filter(k=>k.st).length} cột có tên`;
    $('#bomDlg').close();
    if(chk.E.length||chk.W.length||chk.I.length){const ans=await bomAsk(chk,info);
      if(ans==='cancel'){toast('Đã hủy import BOM');return}
      if(ans==='add'){const rows=chk.missUse.map(m=>({'Nhà máy':m.f,'Nhóm công đoạn':m.g,'Công đoạn':m.st}));
        if(!await stImport(rows,{quiet:true,ctx:true}))return toast('Chưa thêm được công đoạn nên dừng import BOM','e');
        R=mkR();chk=bomCheck(R,sh.ws,sh.a)}}
    if(!R.matched)return toast('Không có công đoạn nào trong BOM khớp với Thiết lập','e');
    const note=`<p style="color:var(--mute);font-size:13px">${esc(info)}.</p>`+
      (chk.E.length?`<p style="color:#9a6700;font-size:13px">Còn <b>${chk.E.length}</b> lỗi cấu trúc/thiếu công đoạn đã được bỏ qua: ${esc(chk.E.map(x=>x.t.replace(/ — .*/,'')).join('; '))}.</p>`:'')+
      (R.marks?`<p style="color:#9a6700;font-size:13px"><b>${R.marks}</b> ô công đoạn chỉ có dấu (ví dụ “x”) không có số thứ tự nên bị bỏ qua.</p>`:'');
    await importRows(R.rows,{src:'BOM',note})}
  catch(x){msg.textContent='Lỗi đọc BOM: '+x.message}finally{btn.disabled=false}};
const thkOf=i=>{const m=sp1(i.dim_t).replace(',','.').match(/\d+(\.\d+)?/);return m?+m[0]:Infinity};
// Gom theo vật liệu (A-Z), trong mỗi vật liệu tăng dần theo Dày (số học), sau đó LSX, PO, Mục
const matCmp=(a,b)=>{const ma=normTxt(sp1(a.material)),mb=normTxt(sp1(b.material));if(!ma!==!mb)return ma?-1:1;
  return ma.localeCompare(mb,'vi',{numeric:true})||thkOf(a)-thkOf(b)||String(a.lsx).localeCompare(String(b.lsx),'vi',{numeric:true})||String(a.po||'').localeCompare(String(b.po||''),'vi',{numeric:true})||String(a.item_no).localeCompare(String(b.item_no),'vi',{numeric:true})};
function dsnFill(){const mx=Math.min(30,Math.max(1,...visItems().map(i=>stepsOf(i).length))),el=$('#dsn');if(S._dsnSig===mx)return;S._dsnSig=mx;const cur=el.value;
  el.innerHTML='<option value="">Mọi bước</option>'+Array.from({length:mx},(_,k)=>`<option value="${k+1}">Bước ${k+1}</option>`).join('');el.value=+cur<=mx?cur:''}
function dstFill(){dsnFill();const SC=S.me.role==='admin'?S.stages:myScope(),sig=SC.join('|');if(S._dstSig===sig)return;S._dstSig=sig;const el=$('#dst'),cur=el.value;
  el.innerHTML='<option value="">Tất cả công đoạn</option>'+SC.map(x=>`<option>${esc(x)}</option>`).join('');el.value=SC.includes(cur)?cur:'';if(el._dd)el.dispatchEvent(new Event('rebuild'));else enhanceSel(el)}
// Bộ lọc tag Lệnh & In QR: cùng cách tính trạng thái với Báo cáo tiến độ / Tổng quan; trạng thái xét đúng công đoạn + bước đang lọc
const DST_L={todo:'Chưa bắt đầu',doing:'Đang thực hiện',late:'Trễ hạn',done:'Hoàn thành'},DDL_L={dl:'Đã giao',wip:'Đang thực hiện',nw:'Chưa thực hiện'};
const dCtx=()=>({t:$('#dq').value.toLowerCase().split(/[,;\n]+/).map(x=>x.trim()).filter(Boolean),sg:$('#dst').value,sn:+$('#dsn').value||0,ss:$('#dss').value,dd:$('#ddl').value,sc:S.me.role==='admin'?S.stages:myScope()});
const dSig=c=>JSON.stringify([c.t,c.sg,c.sn,c.ss,c.dd]);
const dSteps=(i,c)=>stepsOf(i).filter(x=>(!c.sg||x.s===c.sg)&&(!c.sn||x.k+1===c.sn)&&c.sc.includes(x.s));
function dStIs(i,c,ss){const m=new Map();dSteps(i,c).forEach(x=>{(m.get(x.s)||m.set(x.s,[]).get(x.s)).push(stepSt(i,x))});
  for(const k of m.values()){const v=k.every(y=>y==='done')?'done':k.includes('late')?'late':k.some(y=>y!=='todo')?'doing':'todo';if(v===ss)return true}return false}
function filtAll(){const c=dCtx(),v=visItems();
  let r=c.t.length?v.filter(i=>c.t.some(k=>(i.lsx+'|'+i.po+'|'+i.part_code+'|'+(i.part_name||'')+'|'+i.item_no).toLowerCase().includes(k))):v;
  if(c.sg||c.sn)r=r.filter(i=>dSteps(i,c).length);
  const P=pendSet(),g=new Map(),M=new Map();v.forEach(i=>{if(!g.has(i.lsx))g.set(i.lsx,[]);g.get(i.lsx).push(i)});
  const dlL=l=>{if(!M.has(l))M.set(l,dlOf(g.get(l),P));return M.get(l)};
  const okD=i=>!c.dd||dlL(i.lsx)===c.dd,okS=i=>!c.ss||dStIs(i,c,c.ss);
  const cs={};Object.keys(DST_L).forEach(k=>{cs[k]=r.reduce((n,i)=>n+(okD(i)&&dStIs(i,c,k)?1:0),0)});
  const rs=r.filter(okS),ls=new Set(rs.map(i=>i.lsx)),cd={dl:0,wip:0,nw:0};ls.forEach(l=>cd[dlL(l)]++);
  return{rows:rs.filter(okD).sort(matCmp),c,cs,cd}}
const filt=()=>filtAll().rows;
// Số lượng theo từng lựa chọn (đếm theo các bộ lọc còn lại), giống tag Báo cáo tiến độ
function dFacets(F){const at=F.c.sg||F.c.sn?'':' · mọi CĐ';
  [...$('#dss').options].forEach(o=>{o.textContent=o.value?`${DST_L[o.value]} (${fmt(F.cs[o.value]||0)})`:'Mọi trạng thái chi tiết'});
  [...$('#ddl').options].forEach(o=>{o.textContent=o.value?`${DDL_L[o.value]} (${fmt(F.cd[o.value]||0)} LSX)`:'Mọi trạng thái giao hàng'});
  $('#dss').title=F.c.sg||F.c.sn?`Trạng thái tại ${F.c.sg||'mọi công đoạn'}${F.c.sn?' · bước '+F.c.sn:''}`:'Chưa chọn công đoạn: khớp khi có ít nhất một công đoạn của bạn mang trạng thái này'}
function dChips(F){const c=F.c,ch=[],ids=new Set(F.rows.map(i=>i.id)),out=[...S.sel].filter(id=>!ids.has(id)).length;
  if(c.t.length)ch.push(['dq','Tìm: '+$('#dq').value.trim()]);
  if(c.sg)ch.push(['dst','Công đoạn: '+c.sg]);if(c.sn)ch.push(['dsn','Bước '+c.sn]);
  if(c.ss)ch.push(['dss',DST_L[c.ss]+(c.sg||c.sn?'':' (ở công đoạn bất kỳ)')]);if(c.dd)ch.push(['ddl','Giao hàng: '+DDL_L[c.dd]]);
  $('#dChips').innerHTML=`<span class="cnt">Tìm thấy <b>${fmt(F.rows.length)}</b> chi tiết · đã chọn <b>${fmt(S.sel.size)}</b></span>`+
    ch.map(([k,l])=>`<button type="button" class="fchip" data-k="${k}" title="Bỏ bộ lọc này">${esc(l)}<i aria-hidden="true">✕</i></button>`).join('')+
    (ch.length>1?`<button type="button" class="fclr" data-k="*">Xóa tất cả bộ lọc</button>`:'')+
    (out?`<button type="button" class="fclr o" data-k="out" title="Các mục này vẫn được in, sửa, xóa nếu không bỏ chọn">Bỏ chọn ${fmt(out)} mục ngoài bộ lọc</button>`:'')}
$('#dChips').onclick=e=>{const b=e.target.closest('button[data-k]');if(!b)return;const k=b.dataset.k;
  if(k==='out'){const ids=new Set(filt().map(i=>i.id));S.sel=new Set([...S.sel].filter(id=>ids.has(id)));return renderData()}
  (k==='*'?['dq','dst','dsn','dss','ddl']:[k]).forEach(id=>{$('#'+id).value=''});renderData()};
const seqHtml=i=>S.me.role==='admin'?`<div class="seq">${stepsOf(i).map(x=>`<span class="sch" style="${stC(x.s)}">${x.k+1}. ${esc(x.s)}</span>`).join('')}</div>`:esc(stepsOf(i).filter(x=>myScope().includes(x.s)).map(x=>(myScope().length>1?x.s+' ':'')+'bước '+(x.k+1)).join(', '));
function renderData(){dstFill();const F=filtAll(),r=F.rows,adm=S.me.role==='admin';dFacets(F);
  $('#dtab').innerHTML=`<thead><tr><th></th><th title="Số thứ tự theo vật liệu, rồi Dày tăng dần">STT</th><th>LSX</th><th>PO</th><th>Tên đơn hàng</th><th>Mục</th><th>Mã CT</th><th>Tên chi tiết</th><th>Vật liệu / KT</th><th>SL/SP</th><th>SL/ĐH</th><th>Hạn giao</th><th>${adm?'Trình tự công đoạn':'Bước tại '+esc(myScope().join(', ')||'—')}</th><th>Ghi chú kỹ thuật</th><th>Đơn vị nhận</th><th title="Gợi ý = số lượng còn lại của dòng; sửa được tối đa bằng SL/ĐH (in lại nhãn mất). Nhỏ hơn số còn lại thì tự chia thêm nhãn">SL trên nhãn</th><th></th></tr></thead><tbody>`+
  (pg=>pg.rows.map((i,n)=>`<tr><td><input type="checkbox" data-id="${i.id}" ${S.sel.has(i.id)?'checked':''}></td><td>${pg.off+n+1}</td><td class="el" title="${esc(i.lsx)}">${esc(i.lsx)}</td><td class="el e1" title="${esc(i.po)}">${esc(i.po)}</td><td class="el e3" title="${esc(i.order_name)}">${esc(i.order_name)||'—'}</td><td>${esc(i.item_no)}</td><td class="el" title="${esc(i.part_code)}">${esc(i.part_code)}</td><td class="el e3" title="${esc(i.part_name)}">${esc(i.part_name)}</td><td>${specCell(i)||'—'}</td><td>${fmt(spOf(i))}</td><td>${fmt(i.qty_required)}</td><td>${dmy(dueShow(i))||'—'}</td><td>${seqHtml(i)}</td><td class="el e3" title="${esc(i.tech_note)}">${esc(i.tech_note)||'—'}</td><td>${esc(rcvShort(i.receiver))}</td><td><input type="number" class="lq" data-lq="${i.id}" min="1" max="${i.qty_required}" step="1" value="${lqOf(i)}" style="width:76px;padding:5px 6px;border:1px solid var(--line);border-radius:6px;font:inherit;font-size:13px" title="Còn lại: ${remOf(i)} · tối đa ${i.qty_required}"></td><td><span class="rb">${act('import')?`<button data-e="${i.id}">Sửa</button>`:''}${act('delete')?`<button class="d" data-x="${i.id}">Xóa</button>`:''}</span></td></tr>`).join(''))(pgPage('dat',r,dSig(F.c)))+'</tbody>';
  $('#btnAdd').classList.toggle('hide',!act('import'));$('#btnBulk').classList.toggle('hide',!act('import')||!S.sel.size);$('#btnBulk').textContent=`Sửa hàng loạt (${S.sel.size})`;
  pgBar('dat','#dtab',r.length,renderData);
  $('#selCnt').textContent=`Đã chọn ${S.sel.size} · tìm thấy ${fmt(r.length)} dòng`;dChips(F)}
$('#dtab').onchange=e=>{const lq=e.target.dataset.lq;if(lq){const i=S.items.find(x=>x.id===lq),v=Math.floor(+e.target.value);if(!i)return;if(v>0&&v!==lblTot(i))S.lq[lq]=Math.min(v,i.qty_required);else delete S.lq[lq];e.target.value=lqOf(i);return}const id=e.target.dataset.id;if(!id)return;e.target.checked?S.sel.add(id):S.sel.delete(id);renderData()};
$('#dq').oninput=renderData;$('#dst').onchange=$('#dsn').onchange=$('#dss').onchange=$('#ddl').onchange=()=>{renderData()};
$('#btnAll').onclick=()=>{filt().forEach(i=>S.sel.add(i.id));renderData()};
$('#btnNone').onclick=()=>{S.sel.clear();renderData()};
async function delItems(ids,msg){if(!act('delete'))return deny('xóa lệnh');if(!ids.length||!confirm(msg))return;
  const idset=new Set(ids),ls=[...new Set(S.items.filter(i=>idset.has(i.id)).map(i=>i.lsx))].filter(l=>S.items.filter(i=>i.lsx===l).every(itemDone));let n=0;
  for(const l of ls){const a=await sb.rpc('archive_completed_lsx',{p_lsx:l});if(a.error)return toast('Chưa lưu được lịch sử nên chưa xóa: '+a.error.message+' (chạy supabase_patch_history.sql)','e');if(a.data>0)n++}
  for(let k=0;k<ids.length;k+=100){const{error}=await sb.from('items').delete().in('id',ids.slice(k,k+100));if(error)return toast(error.message,'e')}
  ids.forEach(x=>S.sel.delete(x));await loadAll();renderData();toast(n>0?`Đã lưu ${n} LSX vào Lịch sử và xóa ${ids.length} mục`:`Đã xóa ${ids.length} mục`)}
const nProg=ids=>{const st=new Set(ids);return Object.keys(S.P).filter(k=>st.has(k.split('|')[0])&&S.P[k]>0).length};
$('#btnDel').onclick=()=>{const ids=[...S.sel];delItems(ids,`Xóa ${ids.length} mục đã chọn và tiến độ liên quan${nProg(ids)?` (${nProg(ids)} bước đã có tiến độ sẽ mất)`:''}?\nCác LSX đã hoàn thành vẫn được giữ trong tab Lịch sử.`)};
$('#dtab').addEventListener('click',e=>{const x=e.target.closest('[data-x]'),ed=e.target.closest('[data-e]');
  if(ed)return itOpen(ed.dataset.e);
  if(x){const i=S.items.find(v=>v.id===x.dataset.x);if(i)delItems([i.id],`Xóa chi tiết “${i.part_code}” (LSX ${i.lsx}, PO ${i.po||'—'})?${nProg([i.id])?`\nChi tiết đã có tiến độ ở ${nProg([i.id])} bước, số liệu này sẽ mất.`:''}\nNếu cả LSX đã hoàn thành thì vẫn được giữ trong tab Lịch sử.`)}});

/* ---------- Thêm / sửa chi tiết, sửa hàng loạt ---------- */
const stageOpts=()=>'<option value="">— Chọn công đoạn —</option>'+S.stages.map(x=>`<option>${esc(x)}</option>`).join('');
function steEd(box,vals){box.innerHTML='';const num=()=>[...box.querySelectorAll('.stp')].forEach((r,n)=>{r.querySelector('.no').textContent=n+1;r.querySelector('[data-a=up]').disabled=n===0;r.querySelector('[data-a=dn]').disabled=n===box.querySelectorAll('.stp').length-1});
  const add=v=>{const r=document.createElement('div');r.className='stp';r.innerHTML=`<span class="no"></span><select>${stageOpts()}</select><button type="button" class="ib" data-a="up" title="Lên">↑</button><button type="button" class="ib" data-a="dn" title="Xuống">↓</button><button type="button" class="ib x" data-a="x" title="Bỏ bước">✕</button>`;
    box.insertBefore(r,box.querySelector('.ste-add'));const sl=r.querySelector('select');sl.value=v||'';enhanceSel(sl);num()};
  const b=document.createElement('button');b.type='button';b.className='ste-add';b.textContent='＋ Thêm bước';b.onclick=()=>{add('');const l=box.querySelectorAll('.stp select');l[l.length-1]._dd.querySelector('.dd-btn').click()};box.appendChild(b);
  box.onclick=e=>{const k=e.target.closest('[data-a]');if(!k)return;const r=k.closest('.stp');if(k.dataset.a==='x')r.remove();else if(k.dataset.a==='up'&&r.previousElementSibling&&r.previousElementSibling.classList.contains('stp'))r.parentNode.insertBefore(r,r.previousElementSibling);else if(k.dataset.a==='dn'&&r.nextElementSibling&&r.nextElementSibling.classList.contains('stp'))r.parentNode.insertBefore(r.nextElementSibling,r);num()};
  (vals||[]).forEach(add)}
const steGet=box=>[...box.querySelectorAll('.stp select')].map(x=>x.value).filter(Boolean);
function rcvFill(sel,cur){const names=S.units.map(u=>u.name);sel.innerHTML='<option value="">(không)</option>'+(cur&&!names.includes(cur)?`<option>${esc(cur)}</option>`:'')+S.units.map(u=>`<option value="${esc(u.name)}" title="${esc(u.name)}">${esc(u.short||u.name)}</option>`).join('');sel.value=cur||'';enhanceSel(sel)}
let itEd=null;const ITSPEC=[['#itMa','material'],['#itDl','dim_l'],['#itDr','dim_w'],['#itDd','dim_t'],['#itSh','shape'],['#itDn','dn'],['#itDt','dt']];
function itOpen(id){if(!act('import'))return deny('thêm hoặc sửa lệnh');itEd=id?S.items.find(x=>x.id===id):null;if(id&&!itEd)return;
  const i=itEd||{};$('#itT').textContent=itEd?`Sửa chi tiết · ${itEd.part_code}`:'Thêm chi tiết';
  $('#itL').value=i.lsx||'';$('#itP').value=i.po||'';$('#itN').value=i.item_no||'';$('#itC').value=i.part_code||'';$('#itNm').value=i.part_name||'';$('#itOn').value=i.order_name||'';$('#itTn').value=i.tech_note||'';ITSPEC.forEach(([id,k])=>$(id).value=sp1(i[k]));
  $('#itSP').value=itEd?spOf(i):1;$('#itQ').value=i.qty_required||'';$('#itD').value=i.delivery_date?String(i.delivery_date).slice(0,10):'';
  rcvFill($('#itR'),i.receiver||'');steEd($('#itSte'),Array.isArray(i.steps)?i.steps:[]);$('#itDlg').showModal();setTimeout(()=>$('#itL').focus(),30)}
$('#btnAdd').onclick=()=>itOpen(null);
$('#itCancel').onclick=()=>$('#itDlg').close();
$('#itSave').onclick=async()=>{if(!act('import'))return deny('thêm hoặc sửa lệnh');
  const v=id=>$(id).value.trim(),lsx=v('#itL'),pc=v('#itC'),q=+v('#itQ'),sp=v('#itSP')===''?1:+v('#itSP');
  if(!lsx)return toast('Chưa nhập LSX','e');if(!v('#itN'))return toast('Chưa nhập Mục (bắt buộc để không trùng khóa)','e');
  if(!(q>0&&Number.isFinite(q)))return toast('SL/ĐH phải lớn hơn 0','e');if(!(sp>0&&Number.isFinite(sp))||Math.round(sp)<1)return toast('SL/SP phải là số nguyên từ 1 trở lên','e');
  const steps=steGet($('#itSte')),o={lsx,po:v('#itP'),item_no:v('#itN'),part_code:pc,part_name:v('#itNm'),...(v('#itOn')||(itEd&&itEd.order_name)?{order_name:v('#itOn')}:{}),...(v('#itTn')||(itEd&&itEd.tech_note)?{tech_note:v('#itTn')}:{}),qty_required:Math.round(q),qty_per_product:Math.round(sp),receiver:$('#itR').value,delivery_date:$('#itD').value||null,steps:steps.length?steps:null};ITSPEC.forEach(([id,k])=>{const t=v(id);if(t||(itEd&&sp1(itEd[k])))o[k]=t||null});
  if(steps.length)o.due_dates={};else if(!itEd)o.due_dates={};
  const k=keyOf(o);if(S.items.some(x=>x.id!==(itEd&&itEd.id)&&keyOf(x)===k))return toast('Đã có chi tiết trùng LSX, PO, Mục và Mã chi tiết này','e');
  if(itEd&&JSON.stringify(itEd.steps||null)!==JSON.stringify(o.steps)&&nProg([itEd.id])&&!confirm('Chi tiết này đã có tiến độ. Đổi trình tự công đoạn có thể làm số liệu theo từng lần không còn khớp. Tiếp tục?'))return;
  const b=$('#itSave');b.disabled=true;
  try{const r=itEd?await sb.from('items').update(o).eq('id',itEd.id):await sb.from('items').insert(o);if(r.error)throw r.error;
    $('#itDlg').close();await loadAll();renderData();toast(itEd?'Đã cập nhật chi tiết':'Đã thêm chi tiết')}
  catch(x){toast('Không lưu được: '+x.message+(/qty_per_product|steps|delivery_date|schema cache/i.test(x.message)?' (chạy supabase_patch_steps.sql trước)':''),'e')}finally{b.disabled=false}};
$('#btnBulk').onclick=()=>{if(!act('import'))return deny('sửa lệnh');if(!S.sel.size)return toast('Chưa chọn dòng nào','e');
  $('#bkInfo').textContent=`Áp dụng cho ${S.sel.size} chi tiết đã chọn. Chỉ các mục được tick mới bị thay đổi.`;
  $$('#bkDlg .bkr').forEach(r=>{r.classList.remove('on');r.querySelector('input[type=checkbox]').checked=false});$('#bkD').value='';rcvFill($('#bkR'),'');steEd($('#bkSte'),[]);$('#bkDlg').showModal()};
$$('#bkDlg .bkr>label.ck input').forEach(c=>c.onchange=()=>c.closest('.bkr').classList.toggle('on',c.checked));
$('#bkCancel').onclick=()=>$('#bkDlg').close();
$('#bkSave').onclick=async()=>{const on=k=>$(`#bkDlg .bkr[data-k=${k}] input[type=checkbox]`).checked,p={};
  if(on('d'))p.delivery_date=$('#bkD').value||null;if(on('r'))p.receiver=$('#bkR').value;if(on('s')){const st=steGet($('#bkSte'));p.steps=st.length?st:null;if(st.length)p.due_dates={}}
  if(!Object.keys(p).length)return toast('Chưa tick mục nào cần đổi','e');
  const ids=[...S.sel];if('steps' in p&&nProg(ids)&&!confirm(`${nProg(ids)} bước trong các chi tiết đã chọn đã có tiến độ. Đổi trình tự công đoạn có thể làm số liệu theo từng lần không còn khớp. Tiếp tục?`))return;
  if(!confirm(`Cập nhật ${ids.length} chi tiết?`))return;const b=$('#bkSave');b.disabled=true;
  try{for(let k=0;k<ids.length;k+=100){const{error}=await sb.from('items').update(p).in('id',ids.slice(k,k+100));if(error)throw error}
    $('#bkDlg').close();await loadAll();renderData();toast(`Đã cập nhật ${ids.length} chi tiết`)}
  catch(x){toast('Không lưu được: '+x.message,'e')}finally{b.disabled=false}};
/* ---------- Nút hướng dẫn (ẩn/hiện, nhớ trạng thái) ---------- */
$$('.hbtn').forEach(b=>{const box=$('#hp-'+b.dataset.h),k='help.'+b.dataset.h,set=on=>{box.classList.toggle('hide',!on);b.classList.toggle('on',on);b.setAttribute('aria-expanded',on)};
  set(!!LS.get(k,false));b.onclick=()=>{const on=box.classList.contains('hide');set(on);LS.set(k,on)}});
/* ---------- In nhãn QR: hình học theo mm, xem trước, in ---------- */
const MMPX=3.7795,PKEYS=['lw','lh','lq','lp','ldpi','llay','lfs','lfg','lcode','lbh'];
const lcodeUI=()=>{const w=$('#lbhW');if(w)w.classList.toggle('hide',$('#lcode').value!=='bar')};
// thứ tự nội dung trên nhãn: kéo thả để đổi, tick = hiện, bỏ tick = ẩn
const fldLabels=()=>$$('.fld').map(c=>c.closest('label'));
function fldOrder(ord){const ls=fldLabels(),by=new Map(ls.map(l=>[l.querySelector('.fld').value,l])),box=ls[0]&&ls[0].parentNode;if(!box)return;
  const seen=new Set();ord.forEach(k=>{const l=by.get(k);if(l){seen.add(k);box.appendChild(l)}});by.forEach((l,k)=>{if(!seen.has(k))box.appendChild(l)});const hint=box.querySelector('.fldhint');if(hint)box.appendChild(hint)}
(()=>{const ls=fldLabels(),box=ls[0]&&ls[0].parentNode;if(!box)return;
  ls.forEach(l=>{l.classList.add('fl-it');const g=document.createElement('span');g.className='fl-grip';g.title='Kéo để đổi thứ tự';g.textContent='⋮⋮';l.insertBefore(g,l.firstChild)});
  const h=document.createElement('span');h.className='fldhint';h.style.cssText='flex-basis:100%;font-size:12px;color:var(--mute)';h.textContent='Kéo ⋮⋮ để sắp xếp thứ tự hiển thị trên nhãn. Tick = hiển thị, bỏ tick = ẩn.';box.appendChild(h);
  let drag=null;
  box.addEventListener('pointerdown',e=>{const g=e.target.closest('.fl-grip');if(!g)return;e.preventDefault();drag=g.closest('label');drag.classList.add('fl-drag');try{box.setPointerCapture(e.pointerId)}catch(_){}});
  box.addEventListener('pointermove',e=>{if(!drag)return;const t=document.elementFromPoint(e.clientX,e.clientY),o=t&&t.closest&&t.closest('label.fl-it');if(!o||o===drag||o.parentNode!==box)return;const r=o.getBoundingClientRect(),after=(e.clientX-r.left)>r.width/2&&Math.abs(e.clientY-(r.top+r.height/2))<r.height;box.insertBefore(drag,after?o.nextSibling:o)});
  const end=()=>{if(!drag)return;drag.classList.remove('fl-drag');drag=null;savePrint()};box.addEventListener('pointerup',end);box.addEventListener('pointercancel',end);
})();
(()=>{const v=LS.get('print',{});PKEYS.forEach(k=>{if(v[k]!=null)$('#'+k).value=v[k]});if(Array.isArray(v.ord))fldOrder(v.ord);if(Array.isArray(v.fl))$$('.fld').forEach(c=>c.checked=v.fl.includes(c.value));lcodeUI()})();
const savePrint=()=>{const v={fl:$$('.fld:checked').map(x=>x.value),ord:$$('.fld').map(x=>x.value),on:$('#pst').selectedOptions.length>0};PKEYS.forEach(k=>v[k]=$('#'+k).value);LS.set('print',v);
  if(S.me&&S.me.role==='admin')sb.from('app_settings').upsert({key:'label',value:v,updated_at:new Date().toISOString()}).then(r=>{if(r.error)toast('Chưa lưu được cài đặt nhãn cho nhân viên: '+r.error.message,'e')})};
async function loadLbl(){if(S.me.role==='admin'&&S.lblLoaded)return;
  try{const{data,error}=await sb.from('app_settings').select('value').eq('key','label').maybeSingle();if(error)throw error;const v=data&&data.value;S.lblLoaded=true;if(!v)return;
    PKEYS.forEach(k=>{if(v[k]!=null)$('#'+k).value=v[k]});lcodeUI();if(Array.isArray(v.ord))fldOrder(v.ord);if(Array.isArray(v.fl))$$('.fld').forEach(c=>{c.checked=v.fl.includes(c.value)});if(typeof v.on==='boolean'){S.lblOn=v.on;if(S.me.role==='admin')[...$('#pst').options].forEach(o=>{o.selected=v.on})}}catch(e){}}
PKEYS.forEach(k=>$('#'+k).addEventListener('change',savePrint));$('#lcode').addEventListener('change',lcodeUI);$('#pst').addEventListener('change',savePrint);$$('.fld').forEach(c=>c.addEventListener('change',savePrint));
const PN={lsx:'LSX',po:'PO',item_no:'Mục',part_code:'Mã',part_name:'Tên',qty_per_product:'SL/SP',qty_required:'SL/ĐH',receiver:'KH',spec:'QC',tech_note:'GC',order_name:'ĐH'};
const printCfg=()=>({w:+$('#lw').value,h:+$('#lh').value,q:+$('#lq').value,pad:+$('#lp').value,dpi:+$('#ldpi').value,lay:$('#llay').value,fs:+$('#lfs').value||0,fg:+$('#lfg').value||0,code:$('#lcode').value==='bar'?'bar':'qr',bh:+$('#lbh').value||12,stg:S.me.role==='admin'?[...$('#pst').selectedOptions].map(o=>o.value):(S.lblOn===false?[]:S.stages),fl:$$('.fld:checked').map(x=>x.value)});
// QR vẽ trực tiếp bằng đường path; mỗi ô vuông bằng số nguyên chấm in của máy in nên nét sắc, dễ quét
function qrMake(text,qMax,dpi){
  const c=qrcode(0,'M');c.addData(unescape(encodeURIComponent(text)));c.make();const n=c.getModuleCount(),m=2,N=n+2*m,dot=25.4/dpi;
  const md=Math.max(1,Math.floor(qMax/N/dot+1e-6)),size=N*md*dot;let d='';
  for(let y=0;y<n;y++){let x=0;while(x<n){if(c.isDark(y,x)){let k=x;while(k<n&&c.isDark(y,k))k++;d+=`M${x+m} ${y+m}h${k-x}v1h${x-k}z`;x=k}else x++}}
  return{svg:`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${N} ${N}" preserveAspectRatio="none" shape-rendering="crispEdges"><path d="${d}" fill="#000"/></svg>`,size,md,N,dot}}
const C128="212222,222122,222221,121223,121322,131222,122213,122312,132212,221213,221312,231212,112232,122132,122231,113222,123122,123221,223211,221132,221231,213212,223112,312131,311222,321122,321221,312212,322112,322211,212123,212321,232121,111323,131123,131321,112313,132113,132311,211313,231113,231311,112133,112331,132131,113123,113321,133121,313121,211331,231131,213113,213311,213131,311123,311321,331121,312113,312311,332111,314111,221411,431111,111224,111422,121124,121421,141122,141221,112214,112412,122114,122411,142112,142211,241211,221114,413111,241112,134111,111242,121142,121241,114212,124112,124211,411212,421112,421211,212141,214121,412121,111143,111341,131141,114113,114311,411113,411311,113141,114131,311141,411131,211412,211214,211232,2331112".split(',');
// Barcode Code 128 (bộ B); mỗi vạch hẹp = số nguyên chấm in
// Nội dung mã in trên tem: QR = “LSX | Mục | Mã CT | Tên chi tiết | SL/ĐH” (đọc được bằng mắt, không dùng ID ngẫu nhiên)
const qf=v=>String(v==null?'':v).replace(/[|\r\n\t]+/g,' ').replace(/\s+/g,' ').trim();
const qn=v=>{const n=Number(v);return v!==''&&v!=null&&isFinite(n)?String(n):qf(v)};
const QR_F=['LSX','Mục','Mã CT','Tên chi tiết','SL/ĐH'];
// Luôn đúng 5 trường, 4 dấu “ | ”: LSX | Mục | Mã CT | Tên chi tiết | SL/ĐH (dấu | trong dữ liệu được thay bằng khoảng trắng)
const qrFields=i=>[qf(i.lsx),qf(i.item_no),qf(i.part_code),qf(i.part_name),qn(i.qty_required)];
const qrText=i=>qrFields(i).join(' | ');
const qrSplit=t=>String(t||'').split('|').map(x=>x.trim());
// Khung hiển thị nội dung mã: chuỗi gốc + từng trường; raw = chuỗi vừa quét (nếu có) để so với dữ liệu hiện tại
function qrInfoHtml(i,o={}){const bar=o.bar,t=bar?bcText(i):qrText(i),f=bar?null:qrFields(i);
  const raw=o.raw&&o.raw.includes('|')?o.raw.trim():'',rp=raw?qrSplit(raw):null,diff=rp&&!bar?QR_F.map((n,k)=>(rp[k]||'')!==f[k]?n:'').filter(Boolean):[];
  return`<div class="qrinfo"><div class="qh"><b>Nội dung ${bar?'barcode':'mã QR'}</b><small>${bar?'LSX|Mục|Mã CT':'LSX | Mục | Mã CT | Tên chi tiết | SL/ĐH · 4 dấu |'}</small><button type="button" class="qcp" data-t="${esc(t)}">Sao chép</button></div>`+
  `<code>${t.split('|').map(esc).join('<i>|</i>')}</code>`+
  (f?`<dl>${QR_F.map((n,k)=>`<dt>${n}</dt><dd>${esc(f[k])||'<span style="color:var(--late)">(trống)</span>'}</dd>`).join('')}</dl>`:'')+
  (rp&&rp.length!==5?`<div class="qw">Tem vừa quét có ${rp.length-1} dấu |, không đúng chuẩn 4 dấu |. Nên in lại tem.</div>`:diff.length?`<div class="qw">Tem vừa quét khác dữ liệu hiện tại ở: <b>${diff.join(', ')}</b>. Dữ liệu chi tiết đã đổi sau khi in, nên in lại tem.</div>`:'')+`</div>`}
// Scan kiểm tra: không hiện nội dung mã, chỉ cảnh báo khi tem vừa quét khác dữ liệu hiện tại (cần in lại)
function qrStaleHtml(i,raw){raw=String(raw||'').trim();if(!raw.includes('|'))return'';const rp=qrSplit(raw),f=qrFields(i);
  if(rp.length!==5)return`<div class="qrstale">Tem này có ${rp.length-1} dấu |, không đúng chuẩn 4 dấu |. Nên in lại tem.</div>`;
  const d=QR_F.filter((n,k)=>k!==3?(rp[k]||'').toLowerCase()!==f[k].toLowerCase():normTxt(rp[k]).replace(/\s+/g,' ')!==normTxt(f[k]).replace(/\s+/g,' '));
  return d.length?`<div class="qrstale">Tem đang dùng khác dữ liệu hiện tại ở: <b>${d.join(', ')}</b>. Dữ liệu đã đổi sau khi in, nên in lại tem.</div>`:''}
document.addEventListener('click',e=>{const b=e.target.closest('.qcp');if(!b)return;const t=b.dataset.t;(navigator.clipboard?navigator.clipboard.writeText(t):Promise.reject()).then(()=>toast('Đã sao chép nội dung mã')).catch(()=>{prompt('Sao chép nội dung mã:',t)})});
// Barcode Code 128 chỉ có ký tự ASCII, ngắn: “LSX|Mục|Mã CT”; nếu có ký tự ngoài ASCII hoặc quá dài thì dùng mã rút gọn cũ
const bcText=i=>{const t=[i.lsx,i.item_no,i.part_code].map(qf).join('|');return /^[\x20-\x7e]{5,48}$/.test(t)?t:String(i.id).replace(/-/g,'').slice(0,12).toLowerCase()};
function bcMake(text,wMax,hMm,dpi){
  const v=[104];let sum=104;for(let k=0;k<text.length;k++){const c=text.charCodeAt(k)-32;v.push(c);sum+=c*(k+1)}v.push(sum%103,106);
  const seq=v.map(x=>C128[x]).join(''),mod=[...seq].reduce((a,b)=>a+ +b,0),Q=10,N=mod+2*Q,dot=25.4/dpi;
  const md=Math.max(1,Math.floor(wMax/N/dot+1e-6)),w=N*md*dot;let d='',x=Q;
  [...seq].forEach((ch,k)=>{const n=+ch;if(k%2===0)d+=`M${x} 0h${n}v1h${-n}z`;x+=n});
  return{svg:`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${N} 1" preserveAspectRatio="none" shape-rendering="crispEdges"><path d="${d}" fill="#000"/></svg>`,size:w,w,h:hMm,md,N,dot,bar:true}}
const bandH=cfg=>cfg.stg.length?Math.min(7,Math.max(4.5,(cfg.h-2*cfg.pad)*.2)):0;
function geom(cfg,qs,qh){
  const gap=1.5,sh=bandH(cfg),aw=cfg.w-2*cfg.pad,ah=cfg.h-2*cfg.pad-(sh?sh+gap:0);let lay=cfg.lay;
  if(cfg.code==='bar'){const th=Math.max(0,ah-qh-gap);return{lay:'v',qx:cfg.pad+(aw-qs)/2,qy:cfg.pad,tx:cfg.pad,ty:cfg.pad+qh+gap,tw:aw,th,c2:cfg.fl.length>=4,sh,sx:cfg.pad,sy:cfg.h-cfg.pad-sh,sw:aw}}
  if(lay==='auto')lay=(aw-qs-gap>=16||ah-qs-gap<8)?'h':'v';
  const base=lay==='h'?{lay,qx:cfg.pad,qy:cfg.pad+(ah-qs)/2,tx:cfg.pad+qs+gap,ty:cfg.pad,tw:Math.max(0,aw-qs-gap),th:ah}:{lay,qx:cfg.pad+(aw-qs)/2,qy:cfg.pad,tx:cfg.pad,ty:cfg.pad+qs+gap,tw:aw,th:Math.max(0,ah-qs-gap)};
  return{...base,sh,sx:cfg.pad,sy:cfg.h-cfg.pad-sh,sw:aw}}
// dòng công đoạn trên nhãn = toàn bộ luồng (trình tự) của chính QR đó; cài đặt của admin chỉ bật/tắt dòng này
const lblStages=(i,cfg)=>cfg.stg.length?stepsOf(i).map(x=>x.s):[];
/* ---------- Số lượng trên nhãn: gợi ý = số còn lại của bước chưa xong đầu tiên; có thể sửa; tự chia nhãn ---------- */
S.lq=S.lq||{};
const remOf=i=>{const sc=S.me.role==='admin'?null:myScope(),x=stepsOf(i).filter(y=>!sc||sc.includes(y.s)).find(y=>cumS(i,y.s,y.v)<i.qty_required);return x?i.qty_required-cumS(i,x.s,x.v):0};
const lblTot=i=>remOf(i)||i.qty_required;
const lqOf=i=>{const v=Math.floor(+S.lq[i.id]);return Math.max(1,Math.min(i.qty_required,v>0?v:lblTot(i)))};
const lblPlan=i=>{const T=lblTot(i),q=lqOf(i),a=[];if(q>=T)return[q];for(let r=T;r>0;r-=q)a.push(Math.min(q,r));return a};
const lblHTML=(i,cfg,qr,g,fs,amt)=>{const st=lblStages(i,cfg);return`<div class="lbl" style="width:${cfg.w}mm;height:${cfg.h}mm"><span class="qr" style="left:${g.qx}mm;top:${g.qy}mm;width:${qr.size}mm;height:${qr.h||qr.size}mm">${qr.svg}</span><div class="tx${g.c2?' c2':''}" style="left:${g.tx}mm;top:${g.ty}mm;width:${g.tw}mm;height:${g.th}mm;font-size:${fs}pt"><div class="in">${cfg.fl.map(f=>f==='tech_note'||f==='order_name'?(sp1(i[f])?`<div>${PN[f]}: <b>${esc(i[f])}</b></div>`:''):f==='spec'?(hasSpec(i)?`<div>${PN[f]}: <b>${esc(specTxt(i))}</b></div>`:''):`<div>${PN[f]}: <b>${f==='qty_required'?`${fmt(amt==null?i.qty_required:amt)}/${fmt(i.qty_required)}`:esc(f==='qty_per_product'?spOf(i):f==='receiver'?rcvShort(i[f]):i[f])}</b></div>`).join('')}</div></div>${g.sh?`<div class="sg" style="left:${g.sx}mm;top:${g.sy}mm;width:${g.sw}mm;height:${g.sh}mm">${st.length?`<span class="sgt">CĐ:&nbsp;<b>${st.map((x,n)=>`<span class="st">${esc(x)}${n<st.length-1?'&nbsp;→':''}</span>`).join(' ')}</b></span>`:''}</div>`:''}</div>`};
// công đoạn: cỡ chữ riêng, tự co vừa khung đáy (xuống dòng khi cần), không ảnh hưởng chữ nội dung
function fitBands(pa,cfg){let bad=0;pa.querySelectorAll('.sg').forEach(b=>{const t=b.querySelector('.sgt');if(!t)return;
  const lim=()=>t.scrollWidth<=b.clientWidth+1&&t.offsetHeight<=b.clientHeight+1;let z=cfg.fg||12;t.style.fontSize=z+'pt';
  if(!cfg.fg)while(!lim()&&z>4){z-=.25;t.style.fontSize=z+'pt'}if(!lim())bad++});return bad}
const fits=t=>t.scrollHeight<=t.clientHeight+1&&t.scrollWidth<=t.clientWidth+1;
function buildPrint(){
  const its=visItems().filter(i=>S.sel.has(i.id)).sort(matCmp),cfg=printCfg(),W=[];
  if(!its.length)return{err:'Chọn ít nhất 1 mục để in'};
  if(typeof qrcode==='undefined')return{err:'Chưa tải được thư viện tạo QR. Kiểm tra mạng rồi tải lại trang (Ctrl + F5)'};
  if(!(cfg.w>0&&cfg.h>0&&cfg.q>0)||cfg.pad<0||2*cfg.pad>=Math.min(cfg.w,cfg.h))return{err:'Kích thước nhãn, QR và lề chưa hợp lệ'};
  const aw=cfg.w-2*cfg.pad,ah=cfg.h-2*cfg.pad-(bandH(cfg)?bandH(cfg)+1.5:0),bar=cfg.code==='bar',qMax=bar?aw:Math.min(cfg.q,aw,ah),bH=bar?Math.max(3,Math.min(cfg.bh,ah*.6)):0;
  if(bar&&cfg.bh>ah*.6+.01)W.push({m:`Chiều cao barcode ${cfg.bh} mm quá lớn so với nhãn, đã thu còn ${bH.toFixed(1)} mm để chừa chỗ cho chữ.`});
  if(!bar&&cfg.q>qMax+.01)W.push({e:1,m:`QR ${cfg.q} mm lớn hơn vùng in (${aw.toFixed(1)}×${ah.toFixed(1)} mm), đã tự thu nhỏ.`});
  const plan=its.flatMap(i=>lblPlan(i).map(a=>({i,a})));S.pvPlan=plan;
  if(plan.length>1000)return{err:`Sẽ sinh ${fmt(plan.length)} nhãn, quá nhiều. Hãy tăng số lượng trên mỗi nhãn.`};
  const over0=its.filter(i=>remOf(i)>0&&lqOf(i)>remOf(i)).length;if(over0)W.push({m:`${over0} dòng có SL trên nhãn lớn hơn số còn lại (in lại nhãn). Kiểm tra trước khi in.`});
  const done0=its.filter(i=>!remOf(i)).length;if(done0)W.push({m:`${done0} dòng đã hoàn thành hoặc không còn số lượng chờ làm ở bước của bạn, nhãn in đủ SL/ĐH.`});
  const qrs=new Map(its.map(i=>[i.id,bar?bcMake(bcText(i),qMax,bH,cfg.dpi):qrMake(qrText(i),qMax,cfg.dpi)]));
  const q0=qrs.get(its[0].id),g=geom(cfg,q0.size,bar?bH:q0.size);
  if(bar){if(q0.md<2)W.push({e:1,m:`Vạch hẹp của barcode chỉ ${q0.md} chấm (${(q0.md*q0.dot).toFixed(2)} mm), khó quét. Hãy tăng độ rộng nhãn hoặc giảm lề.`});if(new Set(its.map(bcText)).size<its.length)W.push({e:1,m:'Có chi tiết trùng mã barcode rút gọn, hãy dùng QR.'})}
  else if(Math.abs(q0.size-qMax)>.3)W.push({m:`QR được làm tròn còn ${q0.size.toFixed(2)} mm để mỗi ô vuông là ${q0.md} chấm in nguyên (${cfg.dpi} dpi), nét QR sắc và dễ quét.`});
  if(!bar&&q0.md<3)W.push({e:1,m:`Mỗi ô QR chỉ ${q0.md} chấm (${(q0.md*q0.dot).toFixed(2)} mm), máy quét khó đọc. Hãy tăng kích thước QR hoặc giảm lề.`});
  if(g.tw<10&&cfg.fl.length+(cfg.stg.length?1:0)>0)W.push({m:`Vùng chữ chỉ rộng ${g.tw.toFixed(1)} mm, chữ có thể rất nhỏ. Thử bố cục “QR trên, chữ dưới” hoặc nhãn rộng hơn.`});
  const pa=$('#printArea');pa.classList.add('measuring');
  const len=i=>cfg.fl.reduce((a,f)=>a+String(i[f]??'').length,0),sample=its.slice().sort((a,b)=>len(b)-len(a)).slice(0,5);
  let fs=cfg.fs||11,ok=false;
  for(;fs>=4;fs-=.25){pa.innerHTML=sample.map(i=>lblHTML(i,cfg,qrs.get(i.id),g,fs,i.qty_required)).join('');if([...pa.querySelectorAll('.tx')].every(fits)){ok=true;break}if(cfg.fs)break}
  if(!ok&&!cfg.fs){fs=4;W.push({e:1,m:'Chữ không vừa nhãn ngay cả ở cỡ 4 pt. Hãy bớt nội dung hiển thị hoặc tăng kích thước nhãn.'})}
  pa.innerHTML=plan.map(p=>lblHTML(p.i,cfg,qrs.get(p.i.id),g,fs,p.a)).join('');
  const over=[...pa.querySelectorAll('.tx')].filter(t=>!fits(t)).length,badB=fitBands(pa,cfg);
  if(over)W.push({e:1,m:`${over} nhãn có chữ nội dung bị tràn khung${cfg.fs?' (đang đặt cỡ chữ cố định, hãy giảm cỡ hoặc để trống để tự động)':''}.`});
  if(badB)W.push({e:1,m:`${badB} nhãn có dòng công đoạn không vừa khung đáy${cfg.fg?' (hãy giảm cỡ chữ công đoạn)':''}.`});
  return{cfg,its,q0,g,fs,W,n:plan.length}}
const pv={k:0,n:0,z:3,busy:false};
function drawPv(){
  const pa=$('#printArea'),cfg=pv.cfg,box=$('#pvBox');if(!pa.children.length)return;
  pv.k=Math.max(0,Math.min(pv.n-1,pv.k));$('#pvPos').textContent=`${pv.k+1} / ${pv.n}`;
  const el=pa.children[pv.k].cloneNode(true);
  el.style.transform=`scale(${pv.z})`;box.style.width=cfg.w*MMPX*pv.z+'px';box.style.height=cfg.h*MMPX*pv.z+'px';
  box.classList.toggle('guide',$('#pvGuide').checked);box.innerHTML='';box.appendChild(el);
  {const p=S.pvPlan&&S.pvPlan[pv.k];$('#pvQr').innerHTML=p?qrInfoHtml(p.i,{bar:cfg.code==='bar'}):''}}
function autoZoom(){const w=$('.pvwrap').clientWidth-40;if(w>0&&pv.cfg)pv.z=Math.max(1,Math.min(8,Math.floor(Math.min(w/(pv.cfg.w*MMPX),8)*2)/2));$('#pvZoom').value=pv.z}
function pvShow(r){pv.cfg=r.cfg;pv.n=r.n;
  $('#pvInfo').innerHTML=`<b>${r.n}</b> nhãn từ ${r.its.length} dòng · ${r.cfg.w}×${r.cfg.h} mm · ${r.q0.bar?`Barcode ${r.q0.w.toFixed(1)}×${r.q0.h.toFixed(1)} mm (${r.q0.md} chấm/vạch hẹp`:`QR ${r.q0.size.toFixed(2)} mm (${r.q0.md} chấm/ô`}, ${r.cfg.dpi} dpi) · chữ ${r.fs} pt · bố cục ${r.g.lay==='h'?'QR trái, chữ phải':(r.q0.bar?'Barcode trên, chữ dưới':'QR trên, chữ dưới')}`;
  $('#pvWarn').innerHTML=r.W.map(x=>`<div class="warn ${x.e?'e':''}">${esc(x.m)}</div>`).join('');
  $$('#pvQty tr[data-id]').forEach(tr=>{const i=S.items.find(x=>x.id===tr.dataset.id);if(!i)return;const inp=tr.querySelector('input');if(document.activeElement!==inp)inp.value=lqOf(i);tr.querySelector('.pn').textContent=lblPlan(i).length})}
function pvQtyDraw(its){const T=its.length>0;$('#pvQtyW').classList.toggle('hide',!T);
  $('#pvQty').innerHTML='<thead><tr><th>Mã CT</th><th>LSX / PO</th><th>SL/ĐH</th><th>Còn lại</th><th>SL trên mỗi nhãn</th><th>Số nhãn</th></tr></thead><tbody>'+its.map(i=>`<tr data-id="${i.id}"><td><b>${esc(i.part_code)}</b></td><td>${esc(i.lsx)}${i.po?' / '+esc(i.po):''}</td><td>${fmt(i.qty_required)}</td><td>${fmt(lblTot(i))}</td><td><input type="number" min="1" max="${i.qty_required}" step="1" value="${lqOf(i)}"></td><td class="pn">${lblPlan(i).length}</td></tr>`).join('')+'</tbody>'}
function pvRefresh(){try{const r=buildPrint();if(r.err){toast(r.err,'e');return false}pvShow(r);pv.k=Math.min(pv.k,pv.n-1);drawPv();return true}catch(x){toast('Lỗi tạo nhãn: '+x.message,'e');return false}}
$('#pvQty').addEventListener('change',e=>{const inp=e.target.closest('input'),tr=e.target.closest('tr[data-id]');if(!inp||!tr)return;
  const id=tr.dataset.id,old=S.lq[id],v=Math.floor(+inp.value);if(!(v>0)){inp.value=lqOf(S.items.find(x=>x.id===id));return}
  S.lq[id]=v;if(!pvRefresh()){old==null?delete S.lq[id]:S.lq[id]=old;pvRefresh()}});
$('#pvQtyReset').onclick=()=>{$$('#pvQty tr[data-id]').forEach(tr=>{delete S.lq[tr.dataset.id]});pvRefresh()};
$('#btnPrint').onclick=()=>{if(!act('print'))return deny('in nhãn QR');
  try{
    const r=buildPrint();if(r.err){$('#printArea').classList.remove('measuring');return toast(r.err,'e')}
    pv.k=0;pv.busy=false;pvQtyDraw(r.its);pvShow(r);
    $('#pvPrint').disabled=false;
    $('#pvDlg').showModal();autoZoom();drawPv();
  }catch(x){$('#printArea').classList.remove('measuring');toast('Lỗi tạo nhãn: '+x.message,'e')}};
$('#pvPrev').onclick=()=>{pv.k--;drawPv()};$('#pvNext').onclick=()=>{pv.k++;drawPv()};
$('#pvZoom').oninput=e=>{pv.z=+e.target.value;drawPv()};$('#pvGuide').onchange=drawPv;
$('#pvDlg').addEventListener('keydown',e=>{if(e.key==='ArrowRight'){pv.k++;drawPv()}else if(e.key==='ArrowLeft'){pv.k--;drawPv()}});
$('#pvClose').onclick=$('#pvBack').onclick=()=>$('#pvDlg').close();
$('#pvDlg').addEventListener('close',()=>{if(!pv.busy){$('#printArea').classList.remove('measuring');$('#printArea').innerHTML=''}});
$('#pvPrint').onclick=()=>{
  const c=pv.cfg;pv.busy=true;$('#pvDlg').close();
  let ps=document.getElementById('pageStyle');if(!ps){ps=document.createElement('style');ps.id='pageStyle';document.head.appendChild(ps)}
  ps.textContent=`@page{size:${c.w}mm ${c.h}mm;margin:0}`;
  $('#printArea').classList.remove('measuring');toast(`Đang mở hộp thoại in ${pv.n} nhãn…`);
  window.onafterprint=()=>{$('#printArea').innerHTML='';pv.busy=false;window.onafterprint=null};
  setTimeout(()=>window.print(),150)};


/* ---------- TAB 3: Nhân sự ---------- */
const permSummary=u=>{if(u.role==='admin')return'<span class="c s-done" style="display:inline-block;min-width:0">Toàn quyền</span>';
  const p=permsOf(u),a=Object.entries(ACTS).filter(([k])=>p.acts[k]).map(x=>x[1]);
  return`<small>${p.tabs.length}/${ALL_TABS.length-ADMIN_ONLY.length} tab${a.length?' · '+esc(a.join(', ')):''}${u.perms?'':' · mặc định'}${Object.keys(p.groups||{}).length?'<br>Nhóm: '+esc(Object.keys(p.groups).map(subName).filter(Boolean).join(', ')||'—'):''}</small>`};
function openPerm(u){S.permU=u;const adm=u.role==='admin',p=permsOf(u);
  $('#pmT').textContent='Phân quyền: '+(u.email||'').replace(DOM,'')+(u.full_name?' · '+u.full_name:'');
  $('#pmTabs').innerHTML=ALL_TABS.map(([k,n])=>`<label class="pmc"><input type="checkbox" data-t="${k}" ${p.rtabs.includes(k)?'checked':''} ${adm||ADMIN_ONLY.includes(k)?'disabled':''}> <span>${esc(n)}${ADMIN_ONLY.includes(k)?' <small style="color:var(--mute)">(chỉ quản trị viên)</small>':''}</span></label>`).join('');
  $('#pmActs').innerHTML=Object.entries(ACTS).map(([k,n])=>`<label class="pmc"><input type="checkbox" data-a="${k}" ${p.racts[k]?'checked':''} ${adm?'disabled':''}> <span>${esc(n)}</span></label>`).join('');
  const gp=p.groups||{},tabsOpt=(id,on)=>ALL_TABS.filter(([k])=>!ADMIN_ONLY.includes(k)).map(([k,n])=>`<label class="pmc"><input type="checkbox" data-gt="${k}" ${(id in gp?gp[id].tabs.includes(k):DEF_TABS.includes(k))?'checked':''}> <span>${esc(n)}</span></label>`).join(''),
    actsOpt=id=>Object.entries(ACTS).map(([k,n])=>`<label class="pmc"><input type="checkbox" data-ga="${k}" ${(id in gp?gp[id].acts[k]:DEF_ACTS[k])?'checked':''}> <span>${esc(n)}</span></label>`).join('');
  $('#pmGrp').innerHTML=adm?'<span class="sge">Quản trị viên toàn quyền.</span>':S.sg.sub.length?S.sg.sub.map(x=>{const on=x.id in gp;
    return`<div class="pmgb" data-g="${x.id}"><label class="pmc"><input type="checkbox" class="gon" ${on?'checked':''}> <b>${esc(subLabel(x))}</b> <small style="color:var(--mute)">${subStages(x.id).length} công đoạn${subStages(x.id).length?': '+esc(subStages(x.id).slice(0,4).join(', '))+(subStages(x.id).length>4?'…':''):''}</small></label>
      <div class="gdet ${on?'':'hide'}"><h4>Được vào các tab</h4><div class="pmg">${tabsOpt(x.id)}</div><h4>Được thực hiện</h4><div class="pmg">${actsOpt(x.id)}</div></div></div>`}).join(''):'<span class="sge">Chưa có nhóm công đoạn. Tạo ở tab Thiết lập → Nhóm công đoạn.</span>';
  $('#pmNote').textContent=adm?'Quản trị viên luôn có toàn quyền nên không cần phân quyền.':'Thay đổi có hiệu lực khi người này đăng nhập lại hoặc tải lại trang.';
  $('#pmSave').disabled=$('#pmDef').disabled=adm;$('#permDlg').showModal()}
$('#pmGrp').addEventListener('change',e=>{if(!e.target.classList.contains('gon'))return;e.target.closest('.pmgb').querySelector('.gdet').classList.toggle('hide',!e.target.checked)});
$('#pmDef').onclick=()=>{$$('#pmGrp .gon').forEach(c=>{c.checked=false;c.closest('.pmgb').querySelector('.gdet').classList.add('hide')});$$('#pmTabs input').forEach(e=>{if(!e.disabled)e.checked=DEF_TABS.includes(e.dataset.t)});$$('#pmActs input').forEach(e=>e.checked=!!DEF_ACTS[e.dataset.a])};
$('#pmCancel').onclick=()=>$('#permDlg').close();
$('#pmSave').onclick=async()=>{const u=S.permU;if(!u)return;
  const tabs=$$('#pmTabs input:checked').map(e=>e.dataset.t).filter(t=>!ADMIN_ONLY.includes(t)),acts={};$$('#pmActs input').forEach(e=>acts[e.dataset.a]=e.checked);
  const groups={};$$('#pmGrp .pmgb').forEach(b=>{if(!b.querySelector('.gon').checked)return;const ga={};b.querySelectorAll('[data-ga]').forEach(e=>ga[e.dataset.ga]=e.checked);
    groups[b.dataset.g]={tabs:[...b.querySelectorAll('[data-gt]:checked')].map(e=>e.dataset.gt),acts:ga}});
  const hasG=Object.keys(groups).length>0;
  const same=!hasG&&JSON.stringify([...tabs].sort())===JSON.stringify([...DEF_TABS].sort())&&Object.keys(DEF_ACTS).every(k=>!!DEF_ACTS[k]===!!acts[k]);
  $('#pmSave').disabled=true;const{error}=await sb.from('profiles').update({perms:same?null:{tabs,acts,...(hasG?{groups}:{})}}).eq('id',u.id);$('#pmSave').disabled=false;
  if(error)return toast(error.message+(/perms|column|schema/i.test(error.message)?' (chạy supabase_patch_perms.sql)':''),'e');
  $('#permDlg').close();toast('Đã lưu phân quyền');await renderUsers();if(u.id===S.me.id)await refreshMe(true)};
async function renderUsers(){
  S.users=await all(()=>sb.from('profiles').select('*').order('email'));
  const so=u=>{const cur=stagesOf(u);return`<select class="sgsel" multiple data-ph="(chưa gán)" style="min-width:170px">`+S.stages.map(s=>`<option value="${esc(s)}" ${cur.includes(s)?'selected':''}>${esc(s)}</option>`).join('')+`</select>`};
  $('#utab').innerHTML=`<thead><tr><th>Mã NV</th><th>Họ tên</th><th>Vai trò</th><th>Công đoạn</th><th>Quyền truy cập</th><th>Trạng thái</th><th>Thao tác</th></tr></thead><tbody>`+pgPage('usr',S.users).rows.map(u=>{const id=(u.email||'').replace(DOM,''),me=u.id===S.me.id;
   return`<tr data-id="${u.id}" data-un="${esc(id)}"><td><b>${esc(id)}</b></td><td><input class="fn" value="${esc(u.full_name)}"></td>
   <td><select class="rl"><option value="user" ${u.role==='user'?'selected':''}>Nhân viên</option><option value="admin" ${u.role==='admin'?'selected':''}>Quản trị</option></select></td>
   <td>${so(u)}</td>
   <td>${permSummary(u)}</td>
   <td>${u.locked?'<span class="c s-late">Đã khóa</span>':'<span class="c s-done">Hoạt động</span>'}</td>
   <td><div class="row" style="gap:6px;flex-wrap:nowrap"><button class="btn sv" style="padding:5px 10px">Lưu</button><button class="btn ghost pm" style="padding:5px 10px">Phân quyền</button><button class="btn ghost rs" style="padding:5px 10px">Đặt lại MK</button>
   <button class="btn ghost lk" style="padding:5px 10px" ${me?'disabled':''}>${u.locked?'Mở khóa':'Khóa'}</button><button class="btn red dl" style="padding:5px 10px" ${me?'disabled':''}>Xóa</button></div></td></tr>`}).join('')+'</tbody>';
  $$('#utab select.sgsel').forEach(enhanceSel);pgBar('usr','#utab',S.users.length,renderUsers)}
$('#utab').onclick=async e=>{const b=e.target.closest('button');if(!b)return;const tr=b.closest('tr'),id=tr.dataset.id,un=tr.dataset.un,u=S.users.find(x=>x.id===id);
  if(b.classList.contains('pm'))return openPerm(u);
  const run=async(fn,args,ok)=>{b.disabled=true;const{error}=await sb.rpc(fn,args);b.disabled=false;if(error)return toast(error.message+(/function|schema cache/i.test(error.message)?' (chạy supabase_patch_users.sql trước)':''),'e');toast(ok);renderUsers()};
  if(b.classList.contains('sv')){
    const sgs=[...tr.querySelectorAll('select.sgsel option:checked')].map(x=>x.value),base={full_name:tr.querySelector('.fn').value,role:tr.querySelector('.rl').value,stage:sgs[0]||null};
    let{error}=await sb.from('profiles').update({...base,stages:sgs}).eq('id',id);
    if(error&&/stages/i.test(error.message)){if(sgs.length>1){toast('Chưa có cột nhiều công đoạn: chạy supabase_patch_stages.sql rồi lưu lại','e');return}error=(await sb.from('profiles').update(base).eq('id',id)).error}
    if(error)toast(error.message,'e');else{toast('Đã lưu nhân sự');await renderUsers();if(id===S.me.id)await refreshMe(true)}}
  else if(b.classList.contains('rs')){
    const np=prompt(`Đặt lại mật khẩu cho ${un}.\nĐể trống = mật khẩu là mã nhân viên (${un}). Nhân viên sẽ được nhắc đổi khi đăng nhập.`);if(np===null)return;
    const pw=(np||un).trim();if(pw.length<6)return toast('Mật khẩu tối thiểu 6 ký tự','e');
    run('admin_reset_password',{p_uid:id,p_pass:pw},`Đã đặt lại mật khẩu cho ${un}`)}
  else if(b.classList.contains('lk')){
    const lock=!u.locked;if(lock&&!confirm(`Khóa tài khoản ${un}? Người này sẽ không đăng nhập được.`))return;
    run('admin_set_lock',{p_uid:id,p_lock:lock},lock?`Đã khóa ${un}`:`Đã mở khóa ${un}`)}
  else if(b.classList.contains('dl')){
    if(!confirm(`Xóa vĩnh viễn tài khoản ${un}? Lịch sử báo cáo của người này vẫn được giữ lại.`))return;
    run('admin_delete_user',{p_uid:id},`Đã xóa ${un}`)}};
function askDup(title,html,hasDup,updLabel){return new Promise(res=>{const d=$('#dupDlg');$('#dupT').textContent=title;$('#dupB').innerHTML=html;
  $('#dupSkip').classList.toggle('hide',!hasDup);$('#dupUpd').textContent=hasDup?updLabel:'Tiến hành nhập';
  const done=v=>{d.close();res(v)};$('#dupCancel').onclick=()=>done('cancel');$('#dupSkip').onclick=()=>done('skip');$('#dupUpd').onclick=()=>done('update');d.oncancel=()=>res('cancel');d.showModal()})}
const lst=(a,f)=>'<small>'+a.slice(0,6).map(f).join('<br>')+(a.length>6?`<br>… và ${a.length-6} mục nữa`:'')+'</small>';
const tmpClient=()=>supabase.createClient(SUPABASE_URL,SUPABASE_KEY,{auth:{persistSession:false,autoRefreshToken:false,detectSessionInUrl:false,storageKey:'sx-tmp'}});
$('#btnUTpl').onclick=()=>{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['Mã nhân viên','Họ tên','Công đoạn','Vai trò','Mật khẩu (để trống = mã nhân viên)'],['2208001','Nguyễn Văn A',(S.stages[0]||'Hàn')+(S.stages[1]?', '+S.stages[1]:''),'user','']]),'Nhân sự');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['HƯỚNG DẪN'],['Điền dữ liệu ở sheet “Nhân sự”, giữ nguyên dòng tiêu đề; mỗi dòng là một tài khoản.'],['Mã nhân viên: bắt buộc, là tên đăng nhập.'],['Họ tên: tên hiển thị.'],['Công đoạn: ghi đúng tên công đoạn đã tạo ở Thiết lập. Nhiều công đoạn cách nhau bằng dấu phẩy, ví dụ: ED, Hàn. Có thể để trống.'],['Vai trò: admin (quản trị) hoặc user (nhân viên). Để trống = user.'],['Mật khẩu: để trống thì mật khẩu mặc định = mã nhân viên, người dùng được nhắc đổi ở lần đăng nhập đầu.'],['Công đoạn hiện có: '+(S.stages.join(', ')||'(chưa tạo)')]]),'Hướng dẫn');XLSX.writeFile(wb,'mau-import-nhan-su.xlsx')};
$('#ufile').onchange=async e=>{const f=e.target.files[0];if(!f)return;const m=$('#uMsg');
  try{const wb=XLSX.read(await f.arrayBuffer());const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''});
    const PW='Mật khẩu (để trống = mã nhân viên)',list=[],bad=[];
    rows.forEach((r,n)=>{const u=String(r['Mã nhân viên']||r['Tên đăng nhập']||'').trim().toLowerCase().replace(/\s+/g,'');
      if(!u){if(Object.values(r).some(v=>String(v).trim()))bad.push(`dòng ${n+2}: thiếu mã nhân viên`);return}
      list.push({u,p:String(r[PW]||r['Mật khẩu']||'').trim()||u,name:String(r['Họ tên']||'').trim(),st:String(r['Công đoạn']||'').split(/[,;|]+/).map(v=>v.trim()).filter(Boolean),rl:String(r['Vai trò']||'').trim()})});
    const seen=new Map(),dupFile=[];list.forEach(x=>{if(seen.has(x.u))dupFile.push(x.u);seen.set(x.u,x)});
    const U=[...seen.values()];
    const prof=await all(()=>sb.from('profiles').select('*'));const ex=new Map(prof.map(p=>[(p.email||'').split('@')[0].toLowerCase(),p]));
    const dupDb=U.filter(x=>ex.has(x.u)),fresh=U.filter(x=>!ex.has(x.u)),short=fresh.filter(x=>x.p.length<6);
    let mode='update';
    if(bad.length||dupFile.length||dupDb.length||short.length){
      mode=await askDup('Kiểm tra danh sách nhân sự',
        `<p>File có <b>${list.length}</b> dòng, trong đó <b>${fresh.length}</b> mã mới.</p>`+
        (dupDb.length?`<p><b>${dupDb.length}</b> mã đã có tài khoản:<br>${lst(dupDb,x=>esc(x.u))}<br><small>Chọn “Cập nhật” để sửa họ tên, công đoạn, vai trò (không đổi mật khẩu).</small></p>`:'')+
        (dupFile.length?`<p><b>${dupFile.length}</b> mã bị lặp trong file, chỉ giữ dòng cuối:<br>${lst(dupFile,esc)}</p>`:'')+
        (short.length?`<p style="color:var(--late)"><b>${short.length}</b> mã có mật khẩu dưới 6 ký tự nên không tạo được: ${lst(short,x=>esc(x.u))}</p>`:'')+
        (bad.length?`<p style="color:var(--late)">${esc(bad.slice(0,5).join('; '))}</p>`:''),dupDb.length>0,'Cập nhật người đã có');
      if(mode==='cancel'){m.textContent='Đã hủy import';e.target.value='';return}}
    const stPatch=a=>{const v=a.filter(n=>S.stages.includes(n));return v.length>1||S.stagesCol?{stage:v[0]||null,stages:v}:{stage:v[0]||null}};
    const t=tmpClient(),isAd=v=>/^(admin|quản trị)$/i.test(v);let ok=0,upd=0;const fail=[];
    const authMsg=t=>/rate|limit|too many/i.test(t)?'vượt giới hạn đăng ký của Supabase (vào Authentication › Sign In / Providers › Email, tắt “Confirm email”, rồi đợi vài phút và import lại phần còn thiếu)':/signups? (are )?disabled|not allowed/i.test(t)?'Supabase đang tắt đăng ký (bật “Allow new users to sign up” trong Authentication › Sign In / Providers)':/password/i.test(t)?'mật khẩu không đạt chính sách: '+t:t;
    let unconf=0;
    for(const x of fresh){if(x.p.length<6){fail.push(x.u+': mật khẩu < 6 ký tự');continue}
      const{data,error}=await t.auth.signUp({email:uname(x.u),password:x.p});
      if(error){fail.push(x.u+': '+authMsg(error.message));if(/rate|limit|too many/i.test(error.message))break;continue}
      if(!data.user||data.user.identities?.length===0){fail.push(x.u+': đã tồn tại');continue}
      if(!data.session&&!data.user.email_confirmed_at&&!data.user.confirmed_at)unconf++;
      const{data:pr,error:pe}=await sb.from('profiles').update({full_name:x.name||x.u,role:isAd(x.rl)?'admin':'user',...stPatch(x.st)}).eq('id',data.user.id).select('id');
      if(pe||!(pr&&pr.length)){fail.push(x.u+': đã tạo tài khoản nhưng chưa ghi được hồ sơ ('+(pe?pe.message:'bảng profiles không có dòng cho tài khoản này, kiểm tra trigger tạo hồ sơ khi đăng ký')+')');continue}
      ok++;m.textContent=`Đang tạo… ${ok}/${fresh.length}`;await new Promise(r=>setTimeout(r,350))}
    if(unconf)fail.push(`${unconf} tài khoản chưa được xác nhận email nên chưa đăng nhập được: tắt “Confirm email” trong Supabase Authentication rồi xác nhận lại các tài khoản này`);
    if(mode==='update')for(const x of dupDb){const pt={};if(x.name)pt.full_name=x.name;if(x.st.length)Object.assign(pt,stPatch(x.st));
      if(isAd(x.rl))pt.role='admin';else if(/^(user|nhân viên)$/i.test(x.rl))pt.role='user';
      if(Object.keys(pt).length){await sb.from('profiles').update(pt).eq('id',ex.get(x.u).id);upd++}}
    m.textContent=`Đã tạo ${ok} tài khoản`+(upd?`, cập nhật ${upd}`:'')+(mode==='skip'&&dupDb.length?`, bỏ qua ${dupDb.length} mã trùng`:'')+'.'+(fail.length?` Lỗi (${fail.length}): ${fail.slice(0,5).join('; ')}`:'');m.title=fail.join('\n');
    if(fail.length)toast('Import nhân sự có lỗi: '+fail[0],'e');
    renderUsers()}catch(x){m.textContent='Lỗi import: '+x.message;toast('Lỗi import: '+x.message,'e')}e.target.value=''};

['bgSel','bbRcv','rcvPick','pst','stageSel','hoSt','rsg','dsn','dss','ddl'].forEach(id=>enhanceSel($('#'+id)));
/* ---------- Quản lý đơn vị giao nhận (lưu trong app_settings, khóa 'units') ---------- */
S.units=[];S.unOk=true;
const unKey=u=>u.tax?'t:'+u.tax.replace(/\s/g,'').toLowerCase():'n:'+u.name.toLowerCase();
const unLabel=u=>u.short||u.name;
const rcvFull=n=>{const k=String(n||'').trim().toLowerCase();if(!k)return'';const u=S.units.find(x=>x.name.toLowerCase()===k)||S.units.find(x=>x.short&&x.short.toLowerCase()===k);return u?u.name:String(n).trim()};
const rcvShort=n=>{const k=String(n||'').trim().toLowerCase();if(!k)return'';const u=S.units.find(x=>x.name.toLowerCase()===k);return u&&u.short?u.short:String(n).trim()};
const unLabelBB=u=>u.name+(u.tax?' · '+u.tax:'');
async function loadUnits(){
  try{const{data,error}=await sb.from('app_settings').select('value').eq('key','units').maybeSingle();if(error)throw error;
    const l=data&&data.value&&data.value.list;S.units=Array.isArray(l)?l.filter(u=>u&&u.name).map(u=>({short:String(u.short||''),tax:String(u.tax||''),name:String(u.name),address:String(u.address||'')})):[];S.unOk=true}
  catch(e){S.units=[];S.unOk=false}
  fillRcvPick()}
async function saveUnits(){const{error}=await sb.from('app_settings').upsert({key:'units',value:{list:S.units},updated_at:new Date().toISOString()});
  if(error){toast('Không lưu được danh sách đơn vị: '+error.message+' (chạy supabase_patch_steps.sql)','e');await loadUnits();drawUnits();return false}S.unOk=true;return true}
function fillRcvPick(){const el=$('#rcvPick');if(!el)return;el.innerHTML='<option value="">— Chọn đơn vị nhận —</option>'+S.units.map((u,n)=>`<option value="${n}">${esc(unLabel(u))}</option>`).join('')}
function drawUnits(){
  pgHide('unt');
  $('#unHint').innerHTML=S.unOk?'':'<div class="warn e">Chưa đọc/ghi được danh sách đơn vị trong cơ sở dữ liệu. Chạy file <b>supabase_patch_steps.sql</b> trong Supabase › SQL Editor rồi tải lại trang.</div>';
  const q=$('#unQ').value.toLowerCase().trim(),r=S.units.map((u,n)=>({u,n})).filter(x=>!q||(x.u.short+' '+x.u.tax+' '+x.u.name+' '+x.u.address).toLowerCase().includes(q));
  $('#unCnt').textContent=`${fmt(r.length)} / ${fmt(S.units.length)} đơn vị`;
  $('#unTab').innerHTML='<thead><tr><th>Tên viết tắt</th><th>Tên đơn vị</th><th>Địa chỉ</th><th></th></tr></thead><tbody>'+
   (pgPage('unt',r,q).rows.map(x=>`<tr><td><b>${esc(x.u.short)||'—'}</b></td><td><b>${esc(x.u.name)}</b></td><td>${esc(x.u.address)}</td><td><button class="x" data-n="${x.n}" title="Xóa đơn vị">✕</button></td></tr>`).join('')||'<tr><td colspan="4" style="text-align:center;color:var(--mute);padding:20px">Chưa có đơn vị nào. Hãy import file Excel hoặc thêm thủ công.</td></tr>')+'</tbody>';pgBar('unt','#unTab',r.length,drawUnits)}
$('#unQ').oninput=drawUnits;
$('#unTpl').onclick=()=>{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['Tên viết tắt','Mã số thuế','Tên đơn vị','Địa chỉ'],['TACB','4001264725','CÔNG TY TNHH TỔ HỢP CƠ KHÍ THACO','KCN Cơ khí Ô tô Chu Lai Trường Hải - Xã Núi Thành - TP. Đà Nẵng']]),'Đơn vị');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['HƯỚNG DẪN'],['Điền dữ liệu ở sheet “Đơn vị”, giữ nguyên dòng tiêu đề; mỗi dòng là một đơn vị giao nhận.'],['Tên viết tắt: hiện trong mọi danh sách chọn đơn vị (trừ BBGH).'],['Mã số thuế: chỉ dùng cho BBGH, dùng để nhận biết đơn vị; trùng mã số thuế thì cập nhật dòng cũ thay vì thêm mới.'],['Tên đơn vị: bắt buộc, hiện trong danh sách Nơi giao / Nơi nhận.'],['Địa chỉ: in trên biên bản giao hàng (BBGH).'],['Nhập xong có thể tìm kiếm đơn vị trong các ô xổ xuống Nơi giao, Nơi nhận và Gán đơn vị nhận.']]),'Hướng dẫn');XLSX.writeFile(wb,'mau-don-vi-giao-nhan.xlsx')};
$('#unFile').onchange=async e=>{const f=e.target.files[0];if(!f)return;
  try{const wb=XLSX.read(await f.arrayBuffer()),rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''});
    const g=(r,...ks)=>{for(const k of ks)if(k in r)return String(r[k]).trim();return''};
    const by=new Map();S.units.forEach((u,n)=>by.set(unKey(u),n));let add=0,upd=0,bad=[];
    rows.forEach((r,n)=>{const u={short:g(r,'Tên viết tắt','Viết tắt'),tax:g(r,'Mã số thuế','MST','Mã số thuế '),name:g(r,'Tên đơn vị','Tên'),address:g(r,'Địa chỉ')};
      if(!u.name){bad.push(n+2);return}const k=unKey(u);if(by.has(k)){const o=S.units[by.get(k)];S.units[by.get(k)]={short:u.short||o.short||'',tax:u.tax||o.tax||'',name:u.name,address:u.address||o.address||''};upd++}else{by.set(k,S.units.length);S.units.push(u);add++}});
    if(!add&&!upd){$('#unMsg').textContent='Không có dòng hợp lệ (cần cột “Tên đơn vị”; nên có “Tên viết tắt”, “Địa chỉ”)';e.target.value='';return}
    if(await saveUnits()){$('#unMsg').textContent=`Đã thêm ${add}, cập nhật ${upd}`+(bad.length?`, bỏ qua ${bad.length} dòng thiếu tên (dòng ${bad.slice(0,10).join(', ')})`:'');drawUnits();fillRcvPick()}
  }catch(x){toast('Lỗi import: '+x.message,'e')}e.target.value=''};
$('#unAdd').onclick=async()=>{const u={short:$('#unS').value.trim(),tax:$('#unT').value.trim(),name:$('#unN').value.trim(),address:$('#unA').value.trim()};if(!u.name)return toast('Nhập tên đơn vị','e');
  const k=unKey(u),n=S.units.findIndex(x=>unKey(x)===k);n>=0?S.units[n]=u:S.units.push(u);
  if(await saveUnits()){['unS','unT','unN','unA'].forEach(id=>$('#'+id).value='');drawUnits();fillRcvPick();toast(n>=0?'Đã cập nhật đơn vị':'Đã thêm đơn vị')}};
$('#unTab').onclick=async e=>{const b=e.target.closest('button[data-n]');if(!b)return;const u=S.units[+b.dataset.n];if(!u||!confirm(`Xóa đơn vị “${u.name}”?`))return;
  S.units.splice(+b.dataset.n,1);if(await saveUnits()){drawUnits();fillRcvPick()}};
$('#unClr').onclick=async()=>{if(!S.units.length||!confirm(`Xóa toàn bộ ${S.units.length} đơn vị?`))return;S.units=[];if(await saveUnits()){drawUnits();fillRcvPick()}};
$('#rcvApply').onclick=async()=>{if(!act('import'))return deny('cập nhật đơn vị nhận');const u=S.units[+$('#rcvPick').value];
  if(!u)return toast('Chọn đơn vị nhận trong danh sách','e');if(!S.sel.size)return toast('Chọn ít nhất 1 mục','e');
  const ids=[...S.sel];for(let k=0;k<ids.length;k+=100){const{error}=await sb.from('items').update({receiver:u.name}).in('id',ids.slice(k,k+100));if(error)return toast(error.message,'e')}
  await loadAll();renderData();toast(`Đã gán đơn vị nhận cho ${ids.length} mục`)};

/* ---------- Freeze panes tới cột Mục (mọi bảng có cột Mục) ---------- */
function freezeMuc(){$$('table').forEach(t=>{const hr=t.tHead&&t.tHead.rows[0];if(!hr||!t.offsetWidth)return;const idx=[...hr.cells].findIndex(c=>c.textContent.trim()==='Mục');if(idx<0)return;
  let left=0;const L=[];for(let k=0;k<=idx;k++){L.push(left);left+=hr.cells[k].offsetWidth}
  [...t.rows].forEach(r=>{if(r.cells.length<=idx)return;if(r.cells.length===1&&r.cells[0].colSpan>1)return;for(let k=0;k<=idx;k++){const c=r.cells[k];c.classList.add('frz');c.classList.toggle('frz-last',k===idx);c.style.setProperty('--l',L[k]+'px')}})})}
{let tm=0;const sched=()=>{clearTimeout(tm);tm=setTimeout(freezeMuc,40)};new MutationObserver(sched).observe(document.body,{childList:true,subtree:true});addEventListener('resize',sched)}

/* ---------- TAB 4: Thiết lập ---------- */
// Danh sách kéo thả (chuột, cảm ứng; bàn phím: focus vào ⠿ rồi bấm ↑ ↓)
function sortable(ul,onDone){
  ul.onpointerdown=e=>{
    const g=e.target.closest('.grip');if(!g||e.button>0)return;const li=g.closest('li');if(!li||li.parentElement!==ul)return;
    e.preventDefault();const r=li.getBoundingClientRect(),dy=e.clientY-r.top,os=li.getAttribute('style')||'';
    const ph=document.createElement('li');ph.className='ph';ph.style.height=r.height+'px';li.after(ph);
    li.classList.add('drag');li.style.width=r.width+'px';li.style.left=r.left+'px';li.style.top=r.top+'px';g.setPointerCapture(e.pointerId);
    const mv=ev=>{li.style.top=ev.clientY-dy+'px';
      let before=null;for(const s of ul.children){if(s===li||s===ph)continue;const b=s.getBoundingClientRect();if(ev.clientY<b.top+b.height/2){before=s;break}}
      before?ul.insertBefore(ph,before):ul.appendChild(ph);
      if(ev.clientY<80)scrollBy(0,-12);else if(innerHeight-ev.clientY<80)scrollBy(0,12)};
    const up=()=>{g.removeEventListener('pointermove',mv);g.removeEventListener('pointerup',up);g.removeEventListener('pointercancel',up);
      li.classList.remove('drag');os?li.setAttribute('style',os):li.removeAttribute('style');ph.replaceWith(li);onDone([...ul.children].map(x=>x.dataset.k))};
    g.addEventListener('pointermove',mv);g.addEventListener('pointerup',up);g.addEventListener('pointercancel',up)};
  ul.onkeydown=e=>{const g=e.target.closest('.grip');if(!g||(e.key!=='ArrowUp'&&e.key!=='ArrowDown'))return;e.preventDefault();
    const li=g.closest('li'),t=e.key==='ArrowUp'?li.previousElementSibling:li.nextElementSibling;if(!t)return;
    e.key==='ArrowUp'?ul.insertBefore(li,t):ul.insertBefore(t,li);g.focus();onDone([...ul.children].map(x=>x.dataset.k))}}
const gripHtml='<span class="grip" tabindex="0" role="button" aria-label="Kéo để đổi thứ tự (hoặc dùng phím ↑ ↓)" title="Kéo để đổi thứ tự">⠿</span>';

const sgSub=id=>S.sg.sub.find(x=>x.id===id);
const subOf=s=>{const id=S.sg.smap[s];return id&&sgSub(id)?id:''};
const sgOf=s=>{const id=subOf(s);if(id){const f=sgSub(id).f;return f&&S.sg.list.includes(f)?f:''}const g=S.sg.map[s];return g&&S.sg.list.includes(g)?g:''};
const stBase=s=>(S.sg.base&&S.sg.base[s])||s;
const subName=id=>{const x=sgSub(id);return x?x.n:''};
const subLabel=x=>(x.f&&S.sg.list.includes(x.f)?x.f+' · ':'')+x.n;
const subStages=id=>S.stages.filter(s=>subOf(s)===id);
const sgNid=()=>'g'+Date.now().toString(36)+Math.random().toString(36).slice(2,5);
const sgClean=v=>String(v==null?'':v).replace(/\s+/g,' ').trim();
async function loadSg(){
  try{const{data,error}=await sb.from('app_settings').select('value').eq('key','stage_groups').maybeSingle();if(error)throw error;const v=data&&data.value||{};
    S.sg={list:(Array.isArray(v.list)?v.list:[]).map(String).filter(Boolean),map:v.map&&typeof v.map==='object'?v.map:{},
      sub:(Array.isArray(v.sub)?v.sub:[]).filter(x=>x&&x.id&&x.n).map(x=>({id:String(x.id),n:String(x.n),f:x.f?String(x.f):''})),smap:v.smap&&typeof v.smap==='object'?v.smap:{},base:v.base&&typeof v.base==='object'?v.base:{}};S.sgOk=true}
  catch(e){S.sg={list:[],map:{},sub:[],smap:{},base:{}};S.sgOk=false}}
async function saveSg(){const{error}=await sb.from('app_settings').upsert({key:'stage_groups',value:S.sg,updated_at:new Date().toISOString()});
  if(error){toast('Không lưu được nhóm công đoạn: '+error.message,'e');await loadSg();return false}S.sgOk=true;return true}
function drawSg(){
  S.sgView=S.sgView||'*';S.sbView=S.sbView||'*';
  if(S.sgView!=='*'&&S.sgView!=='-'&&!S.sg.list.includes(S.sgView))S.sgView='*';
  if(S.sbView!=='*'&&S.sbView!=='-'&&!sgSub(S.sbView))S.sbView='*';
  $('#sgHint').innerHTML=S.sgOk?'':'<div class="warn e">Chưa lưu được nhà máy/nhóm: bảng cấu hình (app_settings) không truy cập được. Kiểm tra quyền rồi tải lại trang.</div>';
  $('#sgList').innerHTML=S.sg.list.map(g=>{const c=S.stages.filter(s=>sgOf(s)===g).length;
    return`<div class="sgc" data-g="${esc(g)}"><input class="sgn" value="${esc(g)}" aria-label="Tên nhà máy (sửa trực tiếp)" title="Bấm để sửa tên nhà máy" size="${Math.max(6,g.length)}"><span class="c">${S.sg.sub.filter(x=>x.f===g).length} nhóm · ${c} công đoạn</span><button class="x" data-sgdel="${esc(g)}" title="Xóa nhà máy" aria-label="Xóa nhà máy ${esc(g)}">✕</button></div>`}).join('')||'<span class="sge">Chưa có nhà máy nào. Nhập tên (ví dụ THCK) ở dưới rồi bấm “Thêm nhà máy”.</span>';
  const fo=(cur)=>`<option value="">(Chưa gán nhà máy)</option>`+S.sg.list.map(g=>`<option${cur===g?' selected':''}>${esc(g)}</option>`).join('');
  const nf=$('#newSubF'),nv=nf.value;nf.innerHTML=fo(nv);
  $('#subList').innerHTML=S.sg.sub.map(x=>{const c=subStages(x.id).length;
    return`<div class="sgc" data-sub="${x.id}"><input class="subn" value="${esc(x.n)}" aria-label="Tên nhóm công đoạn (sửa trực tiếp)" title="Bấm để sửa tên nhóm" size="${Math.max(6,x.n.length)}"><select class="subf" aria-label="Nhà máy của nhóm ${esc(x.n)}" style="max-width:130px;padding:2px 4px">${fo(x.f)}</select><span class="c">${c} công đoạn</span><button class="x" data-subdel="${x.id}" title="Xóa nhóm" aria-label="Xóa nhóm ${esc(x.n)}">✕</button></div>`}).join('')||'<span class="sge">Chưa có nhóm công đoạn nào. Nhập tên ở dưới rồi bấm “Thêm nhóm công đoạn”, hoặc chọn “＋ Tạo nhóm…” ở ô Nhóm của từng công đoạn.</span>';
  const chip=(att,k,l,c,on)=>`<button class="sgv${on?' on':''}" ${att}="${esc(k)}">${esc(l)} (${c})</button>`;
  const un=S.stages.filter(s=>!sgOf(s)).length;
  $('#sgBar').innerHTML=S.sg.list.length?'<span class="sgl-t">Nhà máy</span>'+chip('data-sgv','*','Tất cả',S.stages.length,S.sgView==='*')+S.sg.list.map(g=>chip('data-sgv',g,g,S.stages.filter(s=>sgOf(s)===g).length,S.sgView===g)).join('')+chip('data-sgv','-','Chưa gán',un,S.sgView==='-'):'';
  const subs=S.sg.sub.filter(x=>S.sgView==='*'||S.sgView==='-'?true:x.f===S.sgView),base=S.stages.filter(s=>S.sgView==='*'?true:S.sgView==='-'?!sgOf(s):sgOf(s)===S.sgView);
  $('#sbBar').innerHTML=S.sg.sub.length?'<span class="sgl-t">Nhóm công đoạn</span>'+chip('data-sbv','*','Tất cả',base.length,S.sbView==='*')+subs.map(x=>chip('data-sbv',x.id,x.n,base.filter(s=>subOf(s)===x.id).length,S.sbView===x.id)).join('')+chip('data-sbv','-','Chưa có nhóm',base.filter(s=>!subOf(s)).length,S.sbView==='-'):''}
$('#sgBar').onclick=e=>{const b=e.target.closest('[data-sgv]');if(!b)return;S.sgView=b.dataset.sgv;S.sbView='*';pgS('stg').p=1;renderSettings()};
$('#sbBar').onclick=e=>{const b=e.target.closest('[data-sbv]');if(!b)return;S.sbView=b.dataset.sbv;pgS('stg').p=1;renderSettings()};
$('#btnAddSg').onclick=async()=>{const n=sgClean($('#newSg').value);if(!n)return;if(S.sg.list.some(x=>x.toLowerCase()===n.toLowerCase()))return toast('Nhà máy này đã tồn tại','e');
  S.sg.list.push(n);if(await saveSg()){$('#newSg').value='';toast('Đã thêm nhà máy “'+n+'”')}renderSettings()};
$('#newSg').onkeydown=e=>{if(e.key==='Enter')$('#btnAddSg').click()};
$('#sgList').onclick=async e=>{const g=e.target.dataset.sgdel;if(!g)return;const c=S.sg.sub.filter(x=>x.f===g).length;
  if(!confirm(`Xóa nhà máy “${g}”?`+(c?`\n${c} nhóm công đoạn thuộc nhà máy này sẽ chuyển về “Chưa gán nhà máy” (không bị xóa).`:'')))return;
  S.sg.list=S.sg.list.filter(x=>x!==g);S.sg.sub.forEach(x=>{if(x.f===g)x.f=''});Object.keys(S.sg.map).forEach(k=>{if(S.sg.map[k]===g)delete S.sg.map[k]});if(S.sgView===g)S.sgView='*';
  if(await saveSg())toast('Đã xóa nhà máy');renderSettings()};
$('#sgList').onchange=async e=>{if(!e.target.classList.contains('sgn'))return;const li=e.target.closest('.sgc'),o=li.dataset.g,n=sgClean(e.target.value);
  if(!n||n===o){e.target.value=o;return n?null:toast('Tên nhà máy không được để trống','e')}
  if(S.sg.list.some(x=>x!==o&&x.toLowerCase()===n.toLowerCase())){e.target.value=o;return toast('Nhà máy này đã tồn tại','e')}
  S.sg.list=S.sg.list.map(x=>x===o?n:x);S.sg.sub.forEach(x=>{if(x.f===o)x.f=n});Object.keys(S.sg.map).forEach(k=>{if(S.sg.map[k]===o)S.sg.map[k]=n});if(S.sgView===o)S.sgView=n;
  if(await saveSg())toast('Đã đổi tên nhà máy');renderSettings()};
// --- nhóm công đoạn (cấp 2)
$('#btnAddSub').onclick=async()=>{const n=sgClean($('#newSub').value);if(!n)return;if(S.sg.sub.some(x=>x.n.toLowerCase()===n.toLowerCase()))return toast('Nhóm công đoạn này đã tồn tại','e');
  S.sg.sub.push({id:sgNid(),n,f:$('#newSubF').value});if(await saveSg()){$('#newSub').value='';toast('Đã thêm nhóm công đoạn “'+n+'”')}renderSettings()};
$('#newSub').onkeydown=e=>{if(e.key==='Enter')$('#btnAddSub').click()};
$('#subList').onclick=async e=>{const id=e.target.dataset.subdel;if(!id)return;const x=sgSub(id);if(!x)return;const c=subStages(id).length;
  const u=(S.users||[]).filter(p=>p.perms&&p.perms.groups&&p.perms.groups[id]).length;
  if(!confirm(`Xóa nhóm công đoạn “${x.n}”?`+(c?`\n${c} công đoạn trong nhóm sẽ chuyển về “Chưa có nhóm” (không bị xóa).`:'')+'\nQuyền của nhân viên theo nhóm này sẽ không còn hiệu lực.'))return;
  S.sg.sub=S.sg.sub.filter(y=>y.id!==id);Object.keys(S.sg.smap).forEach(k=>{if(S.sg.smap[k]===id)delete S.sg.smap[k]});if(S.sbView===id)S.sbView='*';
  if(await saveSg()){await sgDropPerm(id);toast('Đã xóa nhóm công đoạn')}renderSettings()};
async function sgDropPerm(id){try{const us=await all(()=>sb.from('profiles').select('id,perms'));
  for(const p of us){if(p.perms&&p.perms.groups&&p.perms.groups[id]){const g={...p.perms.groups};delete g[id];const np={...p.perms,groups:g};if(!Object.keys(g).length)delete np.groups;await sb.from('profiles').update({perms:np}).eq('id',p.id)}}}catch(e){}}
$('#subList').onchange=async e=>{const el=e.target,box=el.closest('.sgc');if(!box)return;const x=sgSub(box.dataset.sub);if(!x)return;
  if(el.classList.contains('subn')){const n=sgClean(el.value);if(!n||n===x.n){el.value=x.n;return n?null:toast('Tên nhóm không được để trống','e')}
    if(S.sg.sub.some(y=>y.id!==x.id&&y.n.toLowerCase()===n.toLowerCase())){el.value=x.n;return toast('Nhóm công đoạn này đã tồn tại','e')}
    x.n=n;if(await saveSg())toast('Đã đổi tên nhóm công đoạn');renderSettings()}
  else if(el.classList.contains('subf')){x.f=el.value;Object.keys(S.sg.smap).forEach(k=>{if(S.sg.smap[k]===x.id){x.f?S.sg.map[k]=x.f:delete S.sg.map[k]}});
    if(await saveSg())toast(x.f?`Nhóm “${x.n}” thuộc nhà máy ${x.f}`:`Nhóm “${x.n}” bỏ khỏi nhà máy`);renderSettings()}};
// --- gán công đoạn vào nhà máy / nhóm
$('#stList').addEventListener('change',async e=>{const el=e.target,li=el.closest('li');if(!li||!li.dataset.k)return;const st=li.dataset.k;
  if(el.classList.contains('sgs')){const g=el.value;if(subOf(st))return;g?S.sg.map[st]=g:delete S.sg.map[st];
    if(await saveSg())toast(g?`“${st}” thuộc nhà máy ${g}`:`“${st}” bỏ khỏi nhà máy`);return renderSettings()}
  if(!el.classList.contains('sbs'))return;let v=el.value;
  if(v==='\u0001new'){const n=sgClean(prompt('Tên nhóm công đoạn mới (ví dụ Gia công tấm):')||'');if(!n)return renderSettings();
    let ex=S.sg.sub.find(x=>x.n.toLowerCase()===n.toLowerCase());if(!ex){ex={id:sgNid(),n,f:sgOf(st)};S.sg.sub.push(ex)}v=ex.id}
  if(v){const x=sgSub(v);S.sg.smap[st]=v;x.f?S.sg.map[st]=x.f:delete S.sg.map[st]}else delete S.sg.smap[st];
  if(await saveSg())toast(v?`“${st}” thuộc nhóm ${subName(v)}`:`“${st}” bỏ khỏi nhóm công đoạn`);renderSettings()});
// --- import / xuất công đoạn (Nhà máy | Nhóm công đoạn | Công đoạn)
const STH=['Nhà máy','Nhóm công đoạn','Công đoạn'];
$('#stTpl').onclick=()=>{const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([STH,['THCK','Gia công tấm','Cắt tấm'],['THCK','Gia công tấm','Laser'],['THCK','Nhiệt luyện','Nhiệt luyện'],['THCK','Kho','Kho THCK'],['NM Khuôn','','Phay']]),'Công đoạn');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['HƯỚNG DẪN'],['Giữ nguyên dòng tiêu đề; mỗi dòng là một công đoạn.'],['Bắt buộc: cột Công đoạn. Nhà máy và Nhóm công đoạn có thể để trống.'],['Công đoạn mới được thêm vào cuối danh mục theo thứ tự dòng; công đoạn đã có chỉ được cập nhật nhà máy/nhóm (không đổi tên, không xóa).'],['Nhà máy hoặc nhóm chưa có sẽ được tạo mới. Một nhóm chỉ thuộc 1 nhà máy; một công đoạn chỉ thuộc 1 nhóm.'],['Công đoạn trùng tên nhưng khác nhà máy/nhóm: được tạo thành công đoạn riêng, giữ đúng nhà máy/nhóm như file (tên kèm ngữ cảnh, ví dụ Kho (SMRM)). Dòng trùng hoàn toàn: dùng dòng đầu tiên.']]),'Hướng dẫn');
  XLSX.writeFile(wb,'mau-import-cong-doan.xlsx')};
$('#stExp').onclick=()=>{const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([STH,...S.stages.map(s=>[sgOf(s),subName(subOf(s)),stBase(s)])]),'Công đoạn');XLSX.writeFile(wb,'cong-doan-'+new Date().toISOString().slice(0,10)+'.xlsx')};
$('#stFile').onchange=async e=>{const f=e.target.files[0];if(!f)return;
  try{const wb=XLSX.read(await f.arrayBuffer()),ws=wb.Sheets[wb.SheetNames[0]],rows=XLSX.utils.sheet_to_json(ws,{defval:''});await stImport(rows)}
  catch(x){toast('Lỗi import công đoạn: '+x.message,'e')}e.target.value=''};
async function stImport(rows,opt={}){
  if(S.me.role!=='admin')return deny('import công đoạn');
  if(!rows.length)return toast('File không có dòng dữ liệu','e');
  const nk=k=>stNorm(k).replace(/\s+/g,' ').trim(),keys=Object.keys(rows[0]),col=n=>keys.find(k=>nk(k)===n);
  const cF=col('nha may'),cG=col('nhom cong doan'),cS=col('cong doan');
  if(!cS)return toast('Thiếu cột “Công đoạn” (tiêu đề: Nhà máy | Nhóm công đoạn | Công đoạn)','e');
  const seen=new Map(),err=[],dup=[],raw=[];
  rows.forEach((r,n)=>{const st=sgClean(r[cS]),f=cF?sgClean(r[cF]):'',g=cG?sgClean(r[cG]):'';
    if(!st){if(f||g)err.push(`dòng ${n+2}: thiếu tên công đoạn`);return}
    const ck=st.toLowerCase()+'|'+stNorm(f)+'|'+stNorm(g);if(seen.has(ck)){dup.push(`dòng ${n+2} (${st})`);return}seen.set(ck,n+2);
    raw.push({st,f,g,row:n+2})});
  if(!raw.length)return toast('Không có dòng hợp lệ'+(err.length?': '+err[0]:''),'e');
  // mô phỏng trên bản sao để đếm thay đổi
  const G=JSON.parse(JSON.stringify(S.sg));G.base=G.base||{};const nf=new Set(),ns=new Set(),conf=[];let upd=0,same=0;
  const fIdx=n=>G.list.find(x=>x.toLowerCase()===n.toLowerCase()),sIdx=(n,fn)=>G.sub.find(x=>x.n.toLowerCase()===n.toLowerCase()&&(x.f||'')===(fn||''))||(fn?G.sub.find(x=>x.n.toLowerCase()===n.toLowerCase()&&!x.f):null);
  const curSub=st=>{const id=G.smap[st];return id&&G.sub.find(x=>x.id===id)?id:''};
  // ngữ cảnh (nhà máy, nhóm) hiện có của một công đoạn
  const ctxOf=s=>{const id=curSub(s),x=id&&G.sub.find(y=>y.id===id);return x?[x.f||'',x.n]:[(G.map[s]&&G.list.includes(G.map[s])?G.map[s]:''),'']};
  const sameCtx=(s,p)=>{const c=ctxOf(s);return stNorm(c[0])===stNorm(p.f)&&stNorm(c[1])===stNorm(p.g)};
  const baseOf=s=>(G.base[s]||s).toLowerCase();
  const used=new Set(S.stages.map(x=>x.toLowerCase())),plan=[];let amb=0;
  const mkKey=(p,force)=>{const ok=k=>{if(used.has(k.toLowerCase()))return false;used.add(k.toLowerCase());return true};
    if(!force&&ok(p.st))return p.st;
    const c=[];if(p.f)c.push(`${p.st} (${p.f})`);if(p.f||p.g)c.push(`${p.st} (${[p.f,p.g].filter(Boolean).join(' · ')})`);
    for(const k of c)if(ok(k))return k;
    let n=2;while(!ok(`${p.st} (${n})`))n++;return `${p.st} (${n})`};
  const byB=new Map();raw.forEach(p=>{const b=p.st.toLowerCase();if(!byB.has(b))byB.set(b,[]);byB.get(b).push(p)});
  byB.forEach((ps,b)=>{const ex=S.stages.filter(x=>baseOf(x)===b),claimed=new Set();
    // 1 dòng + đúng 1 công đoạn đã có: cập nhật nhà máy/nhóm như trước (trừ khi gọi từ BOM)
    if(ps.length===1&&ex.length===1&&!opt.ctx){plan.push({...ps[0],key:ex[0],isNew:false});return}
    const r1=[];ps.forEach(p=>{const e=ex.find(x=>!claimed.has(x)&&sameCtx(x,p));if(e){claimed.add(e);plan.push({...p,key:e,isNew:false})}else r1.push(p)});
    const r2=[];r1.forEach(p=>{const e=ex.find(x=>{if(claimed.has(x))return false;const c=ctxOf(x);return!c[0]&&!c[1]});if(e){claimed.add(e);plan.push({...p,key:e,isNew:false})}else r2.push(p)});
    r2.forEach(p=>{const force=ps.length>1||ex.length>0;if(force)amb++;plan.push({...p,key:mkKey(p,force),isNew:true})})});
  plan.sort((x,y)=>x.row-y.row);
  plan.forEach(p=>{if(p.isNew&&p.key!==p.st)G.base[p.key]=p.st;
    let fn=p.f?fIdx(p.f):'';if(p.f&&!fn){fn=p.f;G.list.push(fn);nf.add(fn)}
    let before=JSON.stringify([G.map[p.key]||'',curSub(p.key)]);
    if(p.g){let x=sIdx(p.g,fn);if(!x){x={id:sgNid(),n:p.g,f:fn||''};G.sub.push(x);ns.add(x.n)}
      else if(fn&&x.f&&x.f!==fn)conf.push(`dòng ${p.row}: nhóm “${x.n}” đã thuộc nhà máy ${x.f}, giữ nguyên`);
      else if(fn&&!x.f)x.f=fn;
      G.smap[p.key]=x.id;x.f?G.map[p.key]=x.f:delete G.map[p.key]}
    else if(fn&&!curSub(p.key))G.map[p.key]=fn;
    if(!p.isNew&&JSON.stringify([G.map[p.key]||'',curSub(p.key)])!==before)upd++;else if(!p.isNew)same++});
  const news=plan.filter(p=>p.isNew).length;
  if(!news&&!upd&&!nf.size&&!ns.size){toast(`Không có thay đổi (${same} công đoạn đã khớp)`+(err.length?` · ${err.length} dòng lỗi`:''));return !!opt.quiet}
  const msg=`Import công đoạn:\n• ${news} công đoạn mới\n• ${upd} công đoạn đổi nhà máy/nhóm (${same} không đổi)\n• ${nf.size} nhà máy mới, ${ns.size} nhóm công đoạn mới`+
    (err.length?`\n\nBỏ qua ${err.length} dòng lỗi:\n- ${err.slice(0,6).join('\n- ')}${err.length>6?'\n…':''}`:'')+(amb?`\n\n${amb} công đoạn trùng tên ở nhóm/nhà máy khác: tạo riêng, giữ đúng nhà máy/nhóm theo file (tên có kèm ngữ cảnh, ví dụ “Kho (SMRM)”)`:'')+(dup.length?`\n\n${dup.length} dòng trùng hoàn toàn (cùng công đoạn, nhóm, nhà máy; dùng dòng đầu): ${dup.slice(0,5).join(', ')}${dup.length>5?'…':''}`:'')+(conf.length?`\n\n${conf.length} xung đột:\n- ${conf.slice(0,5).join('\n- ')}`:'')+'\n\nTiếp tục?';
  if(!opt.quiet&&!confirm(msg))return toast('Đã hủy import công đoạn');
  const nw=plan.filter(p=>p.isNew);
  if(nw.length){const base=S.stages.length;const{error}=await sb.from('stages').insert(nw.map((p,k)=>({name:p.key,seq:base+k+1})));if(error)return toast('Không thêm được công đoạn: '+error.message,'e')}
  S.sg=G;const ok=await saveSg();await loadAll();renderSettings();
  ok?toast(`Đã thêm ${news} công đoạn mới vào Thiết lập${upd?`, cập nhật ${upd}`:''}`):toast('Đã thêm công đoạn nhưng chưa lưu được nhà máy/nhóm','e');return true}
function renderSettings(){
  drawSg();const V=S.stages.filter(s=>(S.sgView==='*'?true:S.sgView==='-'?!sgOf(s):sgOf(s)===S.sgView)&&(S.sbView==='*'?true:S.sbView==='-'?!subOf(s):subOf(s)===S.sbView)),canSort=S.sgView==='*'&&S.sbView==='*';
  const sp=pgPage('stg',V),off=sp.off;
  $('#stList').innerHTML=sp.rows.map((s,k)=>{const n=off+k,hasSub=!!subOf(s),
    fs=`<select class="sgs" aria-label="Nhà máy" title="${hasSub?'Nhà máy lấy theo nhóm công đoạn':'Nhà máy'}" style="max-width:130px" ${hasSub?'disabled':''}><option value="">(Nhà máy)</option>${S.sg.list.map(g=>`<option${sgOf(s)===g?' selected':''}>${esc(g)}</option>`).join('')}</select>`,
    bs=`<select class="sbs" aria-label="Nhóm công đoạn" style="max-width:170px"><option value="">(Nhóm công đoạn)</option>${S.sg.sub.map(x=>`<option value="${x.id}"${subOf(s)===x.id?' selected':''}>${esc(subLabel(x))}</option>`).join('')}<option value="\u0001new">＋ Tạo nhóm…</option></select>`;
    return`<li class="stl" style="${stC(s)}" data-k="${esc(s)}">${canSort?gripHtml:''}<span class="n">${canSort?n+1:S.stages.indexOf(s)+1}</span><b style="flex:1">${esc(s)}</b>${fs}${bs}${S.stages.length>1?`<button class="x" data-del="${esc(s)}" title="Xóa công đoạn">✕</button>`:''}</li>`}).join('');
  pgBar('stg','#stList',V.length,renderSettings);
  if(canSort)sortable($('#stList'),o=>{const q=pgS('stg'),f=(q.p-1)*q.n;saveStageOrder([...S.stages.slice(0,f),...o,...S.stages.slice(f+o.length)])});drawUnits();bbDraw()}
async function saveStageOrder(order){
  if(order.join('|')===S.stages.join('|'))return;
  // hai bước để không vướng ràng buộc duy nhất của cột seq (nếu có)
  let err=null;
  for(const base of [1000,0]){const rs=await Promise.all(order.map((n,k)=>sb.from('stages').update({seq:base+k+1}).eq('name',n)));err=rs.find(r=>r.error)?.error;if(err)break}
  if(err)toast(err.message,'e');else toast('Đã lưu thứ tự công đoạn');
  await loadAll();renderSettings()}
$('#stList').onclick=async e=>{const s=e.target.dataset.del;if(!s)return;
  if(!confirm(`Xóa công đoạn “${s}” và toàn bộ số liệu đã báo?`))return;
  const{error}=await sb.from('stages').delete().eq('name',s);if(error)toast(error.message,'e');else{if(S.sg.base&&S.sg.base[s]){delete S.sg.base[s];await saveSg()}await loadAll();renderSettings()}};
$('#btnAddSt').onclick=async()=>{const n=$('#newSt').value.trim();if(!n)return;if(S.stages.some(x=>x.toLowerCase()===n.toLowerCase()))return toast('Công đoạn này đã tồn tại','e');
  const{error}=await sb.from('stages').insert({name:n,seq:S.stages.length+1});
  error?toast(error.message,'e'):($('#newSt').value='',await loadAll(),renderSettings())};
$('#newSt').onkeydown=e=>{if(e.key==='Enter')$('#btnAddSt').click()};


function setMask(i){if(i.naturalWidth&&!i.dataset.r&&/logo\.png$/.test(i.currentSrc||i.src)){const w=i.parentElement;w.style.setProperty('--logo','url(logo.png)');w.classList.add('masked')}}
$$('.logo').forEach(i=>{i.addEventListener('load',()=>setMask(i));setMask(i)});

/* Tự gắn nhãn cột (data-label) cho bảng dạng thẻ trên điện thoại */
(()=>{const lab=t=>{const h=[...t.querySelectorAll('thead th')].map(x=>x.textContent.replace(/\s+/g,' ').trim());t.querySelectorAll('tbody tr').forEach(r=>[...r.cells].forEach((c,k)=>{c.dataset.label=h[k]||''}))};
  const ob=new MutationObserver(m=>{const ts=new Set();m.forEach(x=>{const e=x.target.nodeType===1?x.target:x.target.parentElement,t=e&&e.closest('table.stk');if(t)ts.add(t)});ts.forEach(lab)});
  document.querySelectorAll('table.stk').forEach(t=>{lab(t);ob.observe(t,{childList:true,subtree:true})})})();

/* ===== Mobile v2: thanh điều hướng dưới, menu tài khoản, nút hướng dẫn trên thanh tiêu đề, thu gọn ghi chú ===== */
(()=>{const MQ=matchMedia('(max-width:860px)'),MS=matchMedia('(max-width:640px)');
  const SHORT={ovw:'Tổng quan',scan:'Nhập',chk:'Kiểm tra',rep:'Báo cáo',syn:'Đồng bộ',his:'Lịch sử',bb:'BBGH',data:'Lệnh & QR',usr:'Nhân sự',set:'Thiết lập'};
  const PRI=['ovw','scan','chk','rep','data','syn','his','bb','usr','set'];
  const bn=$('#bnav');let sig='';
  function drawBn(){const vis=$$('#nav button[data-t]').filter(b=>!b.classList.contains('hide')),cur=($('#nav button.on')||{}).dataset?.t||'';
    const pick=PRI.filter(t=>vis.some(b=>b.dataset.t===t)).slice(0,vis.length>5?4:5),more=vis.length>pick.length,
      nb=$('#navN'),badge=nb&&!nb.classList.contains('hide')&&+nb.textContent?nb.textContent:'';
    const k=[pick.join(),cur,more,badge].join('|');if(k===sig)return;sig=k;
    bn.innerHTML=pick.map(t=>`<button type="button" data-t="${t}" class="${t===cur?'on':''}" aria-current="${t===cur?'page':'false'}"><span class="pill">${icon(($(`#nav button[data-t="${t}"]`)||{}).dataset?.ic||'grid')}</span><span class="t">${SHORT[t]||t}</span>${t==='scan'&&badge?`<span class="bn">${badge}</span>`:''}</button>`).join('')+
      (more?`<button type="button" data-m="1" class="${cur&&!pick.includes(cur)?'on':''}"><span class="pill">${icon('menu')}</span><span class="t">Thêm</span></button>`:'');
    bn.classList.toggle('hide',!vis.length)}
  bn.onclick=e=>{const b=e.target.closest('button');if(!b)return;if(b.dataset.m)return sideOpen(true);switchTab(b.dataset.t);sideOpen(false);scrollTo({top:0})};
  new MutationObserver(()=>{drawBn();syncHelp()}).observe($('#nav'),{subtree:true,childList:true,attributes:true,attributeFilter:['class'],characterData:true});
  // Thao tác tài khoản trong ngăn kéo menu (điện thoại); nhấn ảnh đại diện để mở menu
  $('#sideActs').onclick=e=>{const b=e.target.closest('button[data-p]');if(!b)return;sideOpen(false);$('#'+b.dataset.p).click()};
  const syncInst=()=>$('#sideActs [data-p="btnInstall"]').classList.toggle('hide',$('#btnInstall').classList.contains('hide'));
  new MutationObserver(syncInst).observe($('#btnInstall'),{attributes:true,attributeFilter:['class']});syncInst();
  $('#me').addEventListener('click',()=>{if(MQ.matches)sideOpen(true)});
  // Nút "?" trên thanh tiêu đề thay cho dòng Hướng dẫn của từng tab
  const hb=$('#tbHelp');
  function syncHelp(){const t=($('#nav button.on')||{}).dataset?.t,h=t&&$(`#t-${t} .hbtn`);hb.classList.toggle('hide',!h);hb.classList.toggle('on',!!h&&h.getAttribute('aria-expanded')==='true')}
  hb.onclick=()=>{const t=($('#nav button.on')||{}).dataset?.t,h=t&&$(`#t-${t} .hbtn`);if(!h)return;h.click();setTimeout(()=>{syncHelp();const bx=$('#'+h.getAttribute('aria-controls'));if(bx&&!bx.classList.contains('hide'))bx.scrollIntoView({behavior:'smooth',block:'start'})},0)};
  document.addEventListener('click',e=>{if(e.target.closest('.hbtn'))setTimeout(syncHelp,0)});
  // Ẩn thanh điều hướng dưới khi bàn phím ảo mở
  if(window.visualViewport){const kb=()=>document.documentElement.classList.toggle('kbd',MQ.matches&&visualViewport.height<innerHeight*.72);visualViewport.addEventListener('resize',kb);kb()}
  // Ô quét: chữ gợi ý ngắn trên điện thoại
  const PH=[[scanEl,'Quét hoặc nhập mã'],[chkEl,'Quét tem để kiểm tra']];
  const ph=()=>PH.forEach(([el,t])=>{if(!el.dataset.ph0)el.dataset.ph0=el.placeholder;el.placeholder=MS.matches?t:el.dataset.ph0});
  (MS.addEventListener?MS.addEventListener('change',ph):MS.addListener(ph));ph();
  // Ghi chú dài dưới bảng / trong thẻ: thu gọn còn 2 dòng, chạm "Xem thêm" để mở
  function clampNotes(){if(!MS.matches)return;$$('main section>p, main .card>p').forEach(p=>{if(p.dataset.cl||p.closest('.hide')&&!p.offsetParent&&p.textContent.length<1)return;
    if(p.textContent.trim().length<150)return;p.dataset.cl=1;p.classList.add('clamp');const b=document.createElement('button');b.type='button';b.className='more-btn';b.textContent='Xem thêm';
    b.onclick=()=>{const o=p.classList.toggle('clamp');b.textContent=o?'Xem thêm':'Thu gọn'};p.after(b)})}
  clampNotes();
  drawBn();syncHelp();
})();


/* ===== Thư viện tải khi cần: Excel (~900 KB) khi nhập/xuất, QR khi in nhãn ===== */
(()=>{const LIB={xlsx:{ok:()=>window.XLSX,u:'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',n:'Excel'},
    qr:{ok:()=>window.qrcode,u:'https://cdn.jsdelivr.net/npm/qrcode-generator@1.4.4/qrcode.js',n:'QR'}};
  const EL={bbXl:'xlsx',ovExp:'xlsx',btnExp:'xlsx',syExp:'xlsx',hExp:'xlsx',btnTpl:'xlsx',file:'xlsx',bomF:'xlsx',bomGo:'xlsx',btnUTpl:'xlsx',ufile:'xlsx',unTpl:'xlsx',unFile:'xlsx',stTpl:'xlsx',stExp:'xlsx',stFile:'xlsx',btnPrint:'qr'};
  const need=k=>{const L=LIB[k];if(L.ok())return Promise.resolve();
    return L.p=L.p||new Promise((ok,no)=>{const e=document.createElement('script');e.src=L.u;e.onload=ok;e.onerror=()=>{L.p=null;e.remove();no(new Error('Không tải được thư viện '+L.n+', kiểm tra kết nối mạng'))};document.head.appendChild(e)})};
  window.needLib=need;
  document.addEventListener('click',e=>{const el=e.target.closest('button[id]');const k=el&&EL[el.id];if(!k||LIB[k].ok())return;
    e.preventDefault();e.stopImmediatePropagation();el.disabled=true;toast('Đang tải thư viện '+LIB[k].n+'…');
    need(k).then(()=>{el.disabled=false;el.click()},x=>{el.disabled=false;toast(x.message,'e')})},true);
  document.addEventListener('change',e=>{const el=e.target;const k=el&&el.id&&EL[el.id];if(!k||LIB[k].ok())return;
    e.stopImmediatePropagation();toast('Đang tải thư viện '+LIB[k].n+'…');need(k).then(()=>el.dispatchEvent(new Event('change',{bubbles:true})),x=>toast(x.message,'e'))},true);
  // Tải trước khi rảnh nếu mở tab Lệnh & In QR (thường sẽ in hoặc nhập)
  const pre=()=>{const t=($('#nav button.on')||{}).dataset?.t;if(t==='data'){const f=()=>{need('qr').catch(()=>{});need('xlsx').catch(()=>{})};window.requestIdleCallback?requestIdleCallback(f,{timeout:4000}):setTimeout(f,1500)}};
  new MutationObserver(pre).observe($('#nav'),{subtree:true,attributes:true,attributeFilter:['class']})})();


/* ===== Kết nối mạng: băng cảnh báo, khóa quét/lưu khi mất mạng, tự thử lại khi có mạng ===== */
function netSet(down){down=!!down;if(NET.down===down)return;NET.down=down;
  $('#netBar').classList.toggle('hide',!down);document.documentElement.classList.toggle('offline',down);
  [scanEl,chkEl].forEach(el=>{if(!el)return;el.disabled=down;if(!el.dataset.phOn)el.dataset.phOn=el.placeholder;el.placeholder=down?'Mất kết nối':el.dataset.phOn});
  $('#bSave').disabled=down;
  if(!down){toast('Đã kết nối lại');if(S.me){syncCheck(true);if(S.tab==='scan')focusScan()}}}
async function netProbe(){try{await sb.from('stages').select('name',{head:true,count:'planned'}).limit(1);netSet(false)}catch(e){netSet(true)}}
window.addEventListener('offline',()=>netSet(true));
window.addEventListener('online',()=>setTimeout(netProbe,800));
$('#netRetry').onclick=netProbe;
setInterval(()=>{if(NET.down)netProbe()},15000);
if(!navigator.onLine)netSet(true);

/* ===== Nhắc LSX đã hoàn thành hơn 7 ngày mà chưa chuyển Lịch sử (cần SQL v7.1) ===== */
const REM={rows:[],ok:true};
const remKey=()=>'remHide:'+new Date().toISOString().slice(0,10);
async function loadReminders(){if(!REM.ok||!S.me)return;
  try{const{data,error}=await sb.rpc('lsx_reminders');if(error){if(syMissing(error))REM.ok=false;return}
    REM.rows=(data&&data.rows)||[]}catch(e){return}
  drawReminders()}
function drawReminders(){const n=REM.rows.length;let hid=false;try{hid=localStorage.getItem(remKey())===String(n)}catch(e){}
  $('#remBar').classList.toggle('hide',!n||hid);
  if(n)$('#remN').textContent=`${fmt(n)} LSX đã hoàn thành hơn 7 ngày nhưng chưa chuyển sang Lịch sử`}
$('#remHide').onclick=()=>{try{localStorage.setItem(remKey(),String(REM.rows.length))}catch(e){}$('#remBar').classList.add('hide')};
$('#remView').onclick=()=>{const bb=can('bb');
  $('#remTab').innerHTML='<thead><tr><th>LSX</th><th>Hoàn thành</th><th>Số ngày</th><th>Lý do</th><th></th></tr></thead><tbody>'+
    REM.rows.map(r=>`<tr><td><b>${esc(r.lsx)}</b></td><td>${dt(r.done_at)}</td><td><span class="rem-d">${fmt(r.days)} ngày</span></td><td>${esc(r.reason)}</td><td>${bb&&/BBGH/.test(r.reason)?`<button type="button" class="btn ghost rem-bb" data-l="${esc(r.lsx)}" style="padding:5px 10px">Lập BBGH</button>`:''}</td></tr>`).join('')+'</tbody>';
  $('#remDlg').showModal()};
$('#remClose').onclick=()=>$('#remDlg').close();
$('#remTab').onclick=e=>{const b=e.target.closest('.rem-bb');if(!b)return;$('#remDlg').close();switchTab('bb');const q=$('#bbQ');if(q){q.value=b.dataset.l;q.dispatchEvent(new Event('input'))}};

boot();
