# -*- coding: utf-8 -*-
import openpyxl, json, urllib.parse
wb=openpyxl.load_workbook('/home/hatch/workspace/your_files/Lo-trinh-TVTS-Da-Nang-cu-21-24-12-2026-v16.xlsx',read_only=True)
ws=wb['Lo trinh 21-24.12']
stops=[]
for r in ws.iter_rows(min_row=4,values_only=True):
    if not r[2]: continue
    stops.append(dict(day=r[0],gio=r[1],ten=r[2],dc=r[3],ht=r[4],sdt=r[5] or '',note=r[6] or ''))
ws2=wb['Phu luc tu thuc']
priv=[]
for r in ws2.iter_rows(min_row=4,values_only=True):
    if not r[1]: continue
    priv.append(dict(ten=r[1],dc=r[2],ht=r[3],sdt=r[4] or '',note=r[5] or ''))

data=json.dumps({'stops':stops,'priv':priv},ensure_ascii=False)
html='''<!DOCTYPE html>
<html lang="vi"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>TVTS Đà Nẵng cũ 21–24/12/2026</title>
<style>
*{box-sizing:border-box}body{margin:0;font-family:system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;background:#eef3f8;color:#1a1a1a}
header{background:#0f2a54;color:#fff;padding:16px;position:sticky;top:0;z-index:10}
header h1{font-size:19px;margin:0 0 4px}header p{margin:0;font-size:13px;color:#bed7f5}
#search{width:100%;margin-top:10px;padding:10px 12px;border:0;border-radius:10px;font-size:15px}
.tabs{display:flex;gap:6px;padding:10px 12px 0;flex-wrap:wrap}
.tabs button{border:0;border-radius:999px;padding:8px 14px;background:#fff;font-size:14px;cursor:pointer;box-shadow:0 1px 3px rgba(0,0,0,.12)}
.tabs button.on{background:#2e75b6;color:#fff;font-weight:700}
.day{margin:14px 12px 4px;font-weight:700;color:#0f2a54;font-size:15px}
.card{background:#fff;border-radius:14px;margin:10px 12px;padding:14px;box-shadow:0 1px 4px rgba(0,0,0,.1)}
.card.done{opacity:.55}
.gio{display:inline-block;background:#e67e22;color:#fff;font-weight:700;border-radius:8px;padding:2px 10px;font-size:14px}
.ten{font-size:17px;font-weight:700;margin:8px 0 4px}
.meta{font-size:14px;color:#444;line-height:1.5}
.note{font-size:13px;color:#8a5a00;background:#fff6e0;border-radius:8px;padding:6px 10px;margin-top:8px}
.warn{color:#b00020;font-weight:700}
.btns{display:flex;gap:8px;margin-top:10px;flex-wrap:wrap}
.btns a,.btns button{text-decoration:none;border:0;border-radius:10px;padding:9px 14px;font-size:14px;font-weight:600;cursor:pointer}
.call{background:#168c4a;color:#fff}.map{background:#2e75b6;color:#fff}.donebtn{background:#eef3f8;color:#0f2a54}
footer{padding:18px 14px 30px;font-size:12.5px;color:#666;line-height:1.6}
</style></head><body>
<header><h1>TVTS Đà Nẵng cũ — 21–24/12/2026</h1>
<p>20 trường (19 công lập + 1 ngoài công lập) · sáng thứ 2 làm Nguyễn Trãi (Liên Chiểu) trước · <span id="prog"></span></p>
<input id="search" placeholder="Tìm trường, hiệu trưởng, địa chỉ..."></header>
<div class="tabs" id="tabs"></div>
<main id="main"></main>
<footer>Hiệu trưởng/địa chỉ kiểm chứng 15/12/2026 (website trường, Sở GD&amp;ĐT Đà Nẵng, báo chính thống). SĐT hiệu trưởng chỉ hiện khi có nguồn chính thống; "chưa xác minh" nghĩa là chưa kiểm chứng được. Đánh dấu "Đã xong" lưu ngay trên điện thoại này.</footer>
<script>
const DATA=__DATA__;
let filter='all',q='';
const done=JSON.parse(localStorage.getItem('tvts-dn-done')||'{}');
const days=[...new Set(DATA.stops.map(s=>s.day))];
const tabs=document.getElementById('tabs');
function mkTab(id,label){const b=document.createElement('button');b.textContent=label;b.onclick=()=>{filter=id;render()};b.dataset.id=id;tabs.appendChild(b)}
mkTab('all','Tất cả');days.forEach((d,i)=>mkTab(d,'Ngày '+(i+1)+' · '+d.split(',')[1].trim().split(' ')[0]));mkTab('priv','Tư thục');
document.getElementById('search').oninput=e=>{q=e.target.value.toLowerCase();render()};
function esc(s){return (s||'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))}
function card(s,idx,isPriv){
 const key=(isPriv?'p':'s')+idx;
 const maps='https://www.google.com/maps/search/?api=1&query='+encodeURIComponent(s.ten+', '+s.dc+', Đà Nẵng');
 const htWarn=/CHƯA XÁC MINH/.test(s.ht||'');
 return `<div class="card ${done[key]?'done':''}">
  ${s.gio?`<span class="gio">${esc(s.gio)}</span>`:''}
  <div class="ten">${esc(s.ten)}</div>
  <div class="meta">📍 ${esc(s.dc)}<br>👤 Hiệu trưởng: <b class="${htWarn?'warn':''}">${esc(s.ht)}</b>${s.sdt?` · <b>${esc(s.sdt)}</b>`:' · SĐT chưa xác minh'}</div>
  ${s.note?`<div class="note">${esc(s.note)}</div>`:''}
  <div class="btns">
   ${s.sdt?`<a class="call" href="tel:${s.sdt}">📞 Gọi HT</a>`:''}
   <a class="map" href="${maps}" target="_blank" rel="noopener">🧭 Chỉ đường</a>
   <button class="donebtn" onclick="toggle('${key}')">${done[key]?'↩ Bỏ đánh dấu':'✓ Đã xong'}</button>
  </div></div>`;
}
function toggle(k){done[k]=!done[k];localStorage.setItem('tvts-dn-done',JSON.stringify(done));render()}
function match(s){return !q||(s.ten+' '+s.dc+' '+s.ht).toLowerCase().includes(q)}
function render(){
 [...tabs.children].forEach(b=>b.classList.toggle('on',b.dataset.id===filter));
 let h='';
 if(filter==='priv'){
   h='<div class="day">Phụ lục — 1 trường THPT tư thục (Khai Trí) (chèn thêm theo cụm nếu cần)</div>';
   DATA.priv.forEach((s,i)=>{if(match(s))h+=card(s,i,true)});
 }else{
   days.forEach(d=>{
     if(filter!=='all'&&filter!==d)return;
     const list=DATA.stops.map((s,i)=>[s,i]).filter(([s])=>s.day===d&&match(s));
     if(!list.length)return;
     h+=`<div class="day">${esc(d)}</div>`;
     list.forEach(([s,i])=>h+=card(s,i,false));
   });
 }
 document.getElementById('main').innerHTML=h||'<div class="day">Không tìm thấy trường phù hợp.</div>';
 const n=DATA.stops.filter((s,i)=>done['s'+i]).length;
 document.getElementById('prog').textContent='đã xong '+n+'/20 trường';
}
render();
</script></body></html>'''
html=html.replace('__DATA__',data)
open('/home/hatch/workspace/app-tvts-da-nang/index.html','w',encoding='utf-8').write(html)
print('stops',len(stops),'priv',len(priv))
