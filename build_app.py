# -*- coding: utf-8 -*-
import openpyxl, json, urllib.parse
wb=openpyxl.load_workbook('/home/hatch/workspace/your_files/Lo-trinh-TVTS-Da-Nang-21-23-12-2026-v26.xlsx',read_only=True)
ws=wb['Lộ trình 20 điểm']
NOTES={
 'THPT Liên Chiểu':'OK — 6h30 sáng thứ 2, trường đầu tiên của chuyến',
 'THPT Nguyễn Thượng Hiền':'OK',
 'THCS-THPT Nguyễn Khuyến':'OK',
 'THPT Hoàng Hoa Thám':'OK',
 'THPT Ngô Quyền':'OK',
 'THPT Phạm Phú Thứ':'CHƯA GỌI ĐƯỢC — chưa chốt hẹn',
 'THPT Trần Phú':'CHƯA CHỐT HẸN — thay Khai Trí; hiệu trưởng Nguyễn Cửu Huy, SĐT là số văn phòng trường',
 'THPT Ông Ích Khiêm':'CV01 chào cờ — OK, 6h30 sáng thứ 3',
 'THPT Quang Trung':'OK',
 'THPT Nguyễn Hiền':'OK',
 'THPT Thanh Khê':'OK',
 'THPT Thái Phiên':'CHƯA GỌI ĐƯỢC — chưa chốt hẹn',
 'THPT Phan Châu Trinh':'CHƯA GỌI ĐƯỢC — chưa chốt hẹn',
 'THPT Phan Thành Tài':'OK',
 'THPT Cẩm Lệ':'OK',
 'THPT Nguyễn Văn Thoại':'OK',
 'THPT Võ Chí Công (Ngũ Hành Sơn)':'OK',
 'THPT Hòa Vang':'Cô chưa biết vào được không, xin ý kiến lại — chưa chốt hẹn',
 'THPT Sơn Trà':'CHƯA GỌI ĐƯỢC — chưa chốt hẹn',
 'THPT Tôn Thất Tùng':'CHƯA GỌI ĐƯỢC — chưa chốt hẹn',
}
stops=[]; day=''
for r in ws.iter_rows(min_row=4,values_only=True):
    if r[0] and isinstance(r[0],str) and r[0].startswith('Thứ'):
        day=r[0]; continue
    if not isinstance(r[0],(int,float)) or not r[2]: continue
    stops.append(dict(day=day,gio=r[1],ten=r[2],dc=r[3],ht=r[4],sdt=(r[5] or '').strip(),note=NOTES.get(r[2],'')))
priv=[]
data=json.dumps({'stops':stops,'priv':priv},ensure_ascii=False)
html='''<!DOCTYPE html>
<html lang="vi"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>TVTS Đà Nẵng 21–23/12/2026</title>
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
.note.ok{color:#0b5a2a;background:#e6f6ec;font-weight:700}
.note.bad{color:#b00020;background:#ffe9ec;font-weight:700}
.warn{color:#b00020;font-weight:700}
.btns{display:flex;gap:8px;margin-top:10px;flex-wrap:wrap}
.btns a,.btns button{text-decoration:none;border:0;border-radius:10px;padding:9px 14px;font-size:14px;font-weight:600;cursor:pointer}
.call{background:#168c4a;color:#fff}.map{background:#2e75b6;color:#fff}.donebtn{background:#eef3f8;color:#0f2a54}
footer{padding:18px 14px 30px;font-size:12.5px;color:#666;line-height:1.6}
</style></head><body>
<header><h1>TVTS Đà Nẵng — 21–23/12/2026</h1>
<p>20 trường · 3 ngày · chào cờ duy nhất Ông Ích Khiêm sáng thứ 3 · <span id="prog"></span></p>
<input id="search" placeholder="Tìm trường, hiệu trưởng, địa chỉ..."></header>
<div class="tabs" id="tabs"></div>
<main id="main"></main>
<footer>Lịch v26 (3 ngày 21–23/12/2026), khung giờ 6h30, 9h00, 10h30, 14h00, 14h30, 15h30, 16h30. Thứ 2 xuất phát từ Huế 4h00–4h15, Liên Chiểu 6h30 đầu tiên; THPT Trần Phú (11 Lê Thánh Tôn, P. Hải Châu, hiệu trưởng Nguyễn Cửu Huy, SĐT văn phòng 02363822851) khung 16h30 thứ 2 thay Khai Trí, chưa chốt hẹn. Thứ 4 Tôn Thất Tùng 16h30 cuối cùng, 17h15 về Huế. Trường chưa chốt hẹn: giờ là khung dự kiến, phải gọi xác nhận trước khi đi. SĐT có dấu * chưa kiểm chứng độc lập — xác nhận danh tính khi gọi lần đầu. Đánh dấu "Đã xong" lưu ngay trên điện thoại này.</footer>
<script>
const DATA=__DATA__;
let filter='all',q='';
const done=JSON.parse(localStorage.getItem('tvts-dn-done')||'{}');
const days=[...new Set(DATA.stops.map(s=>s.day))];
const tabs=document.getElementById('tabs');
function mkTab(id,label){const b=document.createElement('button');b.textContent=label;b.onclick=()=>{filter=id;render()};b.dataset.id=id;tabs.appendChild(b)}
mkTab('all','Tất cả');days.forEach((d,i)=>mkTab(d,'Ngày '+(i+1)+' · '+d.split(',')[1].trim().split(' ')[0]));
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
  ${s.note?`<div class="note ${/^OK|CV01/.test(s.note)?'ok':(/CHƯA|chưa|xin ý kiến/.test(s.note)?'bad':'')}">${esc(s.note)}</div>`:''}
  <div class="btns">
   ${s.sdt?`<a class="call" href="tel:${s.sdt.replace(/[^0-9]/g,'')}">📞 Gọi HT</a>`:''}
   <a class="map" href="${maps}" target="_blank" rel="noopener">🧭 Chỉ đường</a>
   <button class="donebtn" onclick="toggle('${key}')">${done[key]?'↩ Bỏ đánh dấu':'✓ Đã xong'}</button>
  </div></div>`;
}
function toggle(k){done[k]=!done[k];localStorage.setItem('tvts-dn-done',JSON.stringify(done));render()}
function match(s){return !q||(s.ten+' '+s.dc+' '+s.ht).toLowerCase().includes(q)}
function render(){
 [...tabs.children].forEach(b=>b.classList.toggle('on',b.dataset.id===filter));
 let h='';
 {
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
print('stops',len(stops))
assert len(stops)==20, len(stops)
phones=[x['sdt'].replace('*','').strip() for x in stops]
assert len(set(phones))==20, phones
assert any('Hòa Vang' in x['ten'] and 'xin ý kiến lại' in x['note'] for x in stops)
assert stops[0]['ten']=='THPT Liên Chiểu' and stops[0]['gio'].startswith('6h30'), stops[0]
assert stops[-1]['ten']=='THPT Tôn Thất Tùng' and '23/12' in stops[-1]['day'], stops[-1]
assert not any('Nguyễn Trãi' in x['ten'] for x in stops)
assert any('Trần Phú' in x['ten'] and '21/12' in x['day'] and x['gio'].startswith('16h30') for x in stops)
assert not any('Khai Trí' in x['ten'] for x in stops)
assert sum('21/12' in x['day'] for x in stops)==7
assert sum('22/12' in x['day'] for x in stops)==6
assert sum('23/12' in x['day'] for x in stops)==7
print('phones unique ok, Hoa Vang note ok, order ok')
