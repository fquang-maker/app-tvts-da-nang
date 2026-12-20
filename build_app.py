# -*- coding: utf-8 -*-
import openpyxl, json, urllib.parse
wb=openpyxl.load_workbook('/home/hatch/workspace/your_files/Lo-trinh-TVTS-Da-Nang-21-23-12-2026-v35.xlsx',read_only=True)
ws=wb['Lộ trình 20 điểm']
NOTES={
 'THPT Liên Chiểu':'OK — 6h30 sáng thứ 2, trường đầu tiên của chuyến',
 'THPT Nguyễn Thượng Hiền':'OK',
 'THCS-THPT Nguyễn Khuyến':'OK',
 'THPT Hoàng Hoa Thám':'OK',
 'THPT Ngô Quyền':'OK',
 'THPT Phạm Phú Thứ':'OK',
 'THPT Trần Phú':'OK',
 'THPT Ông Ích Khiêm':'CV01 chào cờ — OK, 6h30 sáng thứ 3',
 'THPT Quang Trung':'OK',
 'THPT Nguyễn Hiền':'OK',
 'THPT Thanh Khê':'OK',
 'THPT Thái Phiên':'OK',
 'THPT Phan Châu Trinh':'OK',
 'THPT Phan Thành Tài':'OK',
 'THPT Cẩm Lệ':'OK',
 'THPT Nguyễn Văn Thoại':'OK',
 'THPT Võ Chí Công (Ngũ Hành Sơn)':'OK',
 'THPT Hòa Vang':'OK',
 'THPT Sơn Trà':'OK',
 'THPT Tôn Thất Tùng':'OK',
}
stops=[]; day=''
for r in ws.iter_rows(min_row=4,values_only=True):
    if r[0] and isinstance(r[0],str) and r[0].startswith('Thứ'):
        day=r[0]; continue
    if not isinstance(r[0],(int,float)) or not r[2]: continue
    stops.append(dict(day=day,gio=r[1],ten=r[2],dc=r[3],ht=r[4],sdt=(r[5] or '').strip(),note=NOTES.get(r[2],'')))

ORDER=[
 ('Thứ 2, 21/12/2026','THPT Liên Chiểu','6h30–7h45','CV 02',False),
 ('Thứ 2, 21/12/2026','THPT Phạm Phú Thứ','9h00–10h00','CV 02',False),
 ('Thứ 2, 21/12/2026','THPT Nguyễn Thượng Hiền','10h30–11h30','CV 02',False),
 ('Thứ 2, 21/12/2026','THPT Thanh Khê','','CV 02',False),
 ('Thứ 2, 21/12/2026','THPT Hoàng Hoa Thám','14h30–15h15','CV 02',False),
 ('Thứ 2, 21/12/2026','THPT Ngô Quyền','15h30–16h15','CV 02',False),
 ('Thứ 2, 21/12/2026','THPT Tôn Thất Tùng','15h30–16h15','CV 02',True),
 ('Thứ 2, 21/12/2026','THPT Sơn Trà','16h30–17h15','CV 02',True),
 ('Thứ 3, 22/12/2026','THPT Ông Ích Khiêm','6h30–7h45','CV 01, CV 02',False),
 ('Thứ 3, 22/12/2026','THPT Hòa Vang','','CV 02',True),
 ('Thứ 3, 22/12/2026','THPT Cẩm Lệ','','CV 02',True),
 ('Thứ 3, 22/12/2026','THCS-THPT Nguyễn Khuyến','','CV 02',True),
 ('Thứ 3, 22/12/2026','THPT Nguyễn Hiền','10h30–11h30','CV 02',False),
 ('Thứ 3, 22/12/2026','THPT Quang Trung','','CV 02',False),
 ('Thứ 3, 22/12/2026','THPT Thái Phiên','14h30–15h15','CV 02',False),
 ('Thứ 3, 22/12/2026','THPT Trần Phú','16h30–17h15','CV 02',False),
 ('Thứ 3, 22/12/2026','THPT Phan Châu Trinh','15h30–16h15','CV 02',False),
 ('Thứ 4, 23/12/2026','THPT Phan Thành Tài','6h30–7h45','CV 02',False),
 ('Thứ 4, 23/12/2026','THPT Nguyễn Văn Thoại','9h00–10h00','CV 02',False),
 ('Thứ 4, 23/12/2026','THPT Võ Chí Công (Ngũ Hành Sơn)','15h30–16h15','CV 02',False),
]
by={x['ten']:x for x in stops}
assert set(by)=={o[1] for o in ORDER} and len(ORDER)==20
stops=[]
for day,ten,gio,cv,red in ORDER:
    x=dict(by[ten]); x.update(day=day,gio=gio,cv=cv,red=red); stops.append(x)
priv=[]
data=json.dumps({'stops':stops,'priv':priv},ensure_ascii=False)
html='''<!DOCTYPE html>
<html lang="vi"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>TVTS Đà Nẵng 21–23/12/2026</title>
<link rel="manifest" href="manifest.webmanifest">
<meta name="theme-color" content="#0f2a54">
<link rel="icon" href="icons/icon-192.png">
<link rel="apple-touch-icon" href="icons/icon-192.png">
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
.gio.nogio{background:#888}.ten.red{color:#c00000}.cv{display:inline-block;background:#eef3f8;color:#0f2a54;font-weight:700;border-radius:8px;padding:2px 10px;font-size:13px;margin-left:6px}.ten{font-size:17px;font-weight:700;margin:8px 0 4px}
.meta{font-size:14px;color:#444;line-height:1.5}
.note{font-size:13px;color:#8a5a00;background:#fff6e0;border-radius:8px;padding:6px 10px;margin-top:8px}
.note.ok{color:#0b5a2a;background:#e6f6ec;font-weight:700}
.note.bad{color:#b00020;background:#ffe9ec;font-weight:700}
.warn{color:#b00020;font-weight:700}
.btns{display:flex;gap:8px;margin-top:10px;flex-wrap:wrap}
.btns a,.btns button{text-decoration:none;border:0;border-radius:10px;padding:9px 14px;font-size:14px;font-weight:600;cursor:pointer}
.call{background:#168c4a;color:#fff}.sms{background:#7c3aed;color:#fff}.zalo{background:#0068ff;color:#fff}.map{background:#2e75b6;color:#fff}.donebtn{background:#eef3f8;color:#0f2a54}
footer{padding:18px 14px 30px;font-size:12.5px;color:#666;line-height:1.6}
</style></head><body>
<header><h1>TVTS Đà Nẵng — 21–23/12/2026</h1>
<p>Lịch v41 · 20 trường · 3 ngày · chào cờ duy nhất Ông Ích Khiêm sáng thứ 3 · <span id="prog"></span></p>
<p style="margin-top:8px"><a href="checklist.html" style="color:#ffd166;font-weight:700;font-size:15px">✅ Checklist đồ dùng đi Đà Nẵng</a></p>
<p style="margin-top:8px"><button id="installBtn" style="background:#ffd166;color:#0f2a54;border:0;border-radius:10px;padding:9px 16px;font-size:15px;font-weight:700;cursor:pointer">📲 Cài app lên điện thoại</button></p>
<input id="search" placeholder="Tìm trường, hiệu trưởng, địa chỉ..."></header>
<div class="tabs" id="tabs"></div>
<main id="main"></main>
<script>
const DATA=__DATA__;
let filter='all',q='';
const done=JSON.parse(localStorage.getItem('tvts-dn-done')||'{}');
const days=[...new Set(DATA.stops.map(s=>s.day))];
const tabs=document.getElementById('tabs');
function mkTab(id,label){const b=document.createElement('button');b.textContent=label;b.onclick=()=>{filter=id;render()};b.dataset.id=id;tabs.appendChild(b)}
mkTab('all','Tất cả');days.forEach((d,i)=>mkTab(d,'Ngày '+(i+1)+' · '+d.split(',')[1].trim().split(' ')[0]));
document.getElementById('search').oninput=e=>{q=e.target.value.toLowerCase();render()};
function buoi(gio){const m=(gio||'').match(/^(\d{1,2})h/);if(!m)return 'sáng mai hoặc chiều mai';return parseInt(m[1])<12?'sáng mai':'chiều mai'}
function msgText(t,gio){return 'Dạ em Quang chào '+t+' ah. Đoàn Tư vấn tuyển sinh Trường Đại học Kinh tế Huế xin phép được báo cáo '+t+': do lịch công tác của Trường có điều chỉnh đột xuất theo chỉ đạo của Ban Giám hiệu, Đoàn buộc phải tạm hoãn chuyến thăm quý Trường như dự kiến. Đoàn rất tiếc về sự thay đổi ngoài ý muốn này và thành thật xin lỗi '+t+' cùng quý Trường. Đoàn xin phép được liên hệ lại để sắp xếp lịch thăm vào thời điểm thuận tiện nhất cho quý Trường trong thời gian sớm nhất ạ. Kính mong '+t+' thông cảm và đồng ý ah. Em cảm ơn '+t+' ah.'}
function smsBody(t,gio){return encodeURIComponent(msgText(t,gio))}
async function zalo(t,sdt,gio){const txt=msgText(t,gio);try{await navigator.clipboard.writeText(txt)}catch(e){const ta=document.createElement('textarea');ta.value=txt;document.body.appendChild(ta);ta.select();document.execCommand('copy');ta.remove()}alert('Đã sao chép tin nhắn mẫu. Zalo mở ra, anh dán (nhấn giữ ô nhập tin → Dán) rồi gửi.');window.open('https://zalo.me/'+sdt,'_blank')}
function esc(s){return (s||'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))}
function card(s,idx,isPriv){
 const key=(isPriv?'p':'s')+idx;
 const maps='https://www.google.com/maps/search/?api=1&query='+encodeURIComponent(s.ten+', '+s.dc+', Đà Nẵng');
 const htWarn=/CHƯA XÁC MINH/.test(s.ht||'');
 return `<div class="card ${done[key]?'done':''}">
  ${s.gio?`<span class="gio">${esc(s.gio)}</span>`:`<span class="gio nogio">Chưa ghi giờ</span>`}${s.cv?`<span class="cv">${esc(s.cv)}</span>`:''}
  <div class="ten ${s.red?'red':''}">${esc(s.ten)}</div>
  <div class="meta">📍 ${esc(s.dc)}<br>👤 Hiệu trưởng: <b class="${htWarn?'warn':''}">${esc(s.ht)}</b>${s.sdt?` · <b>${esc(s.sdt)}</b>`:' · SĐT chưa xác minh'}</div>
  ${s.note?`<div class="note ${/^OK|CV01/.test(s.note)?'ok':(/CHƯA|chưa|xin ý kiến/.test(s.note)?'bad':'')}">${esc(s.note)}</div>`:''}
  <div class="btns">
   ${s.sdt?`<a class="call" href="tel:${s.sdt.replace(/[^0-9]/g,'')}">📞 Gọi HT</a><a class="sms" href="sms:${s.sdt.replace(/[^0-9]/g,'')}?&body=${smsBody('Thầy',s.gio)}">💬 SMS Thầy</a><a class="sms" href="sms:${s.sdt.replace(/[^0-9]/g,'')}?&body=${smsBody('Cô',s.gio)}">💬 SMS Cô</a><button class="zalo" onclick="zalo('Thầy','${s.sdt.replace(/[^0-9]/g,'')}','${s.gio}')">Zalo Thầy</button><button class="zalo" onclick="zalo('Cô','${s.sdt.replace(/[^0-9]/g,'')}','${s.gio}')">Zalo Cô</button>`:''}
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
     h+=`<div class="day">${esc(d)}</div>`; if(d.startsWith('Thứ 2'))h+='<div class="card"><span class="gio">4h00–4h15</span><div class="ten">Xuất phát từ Huế đi Đà Nẵng</div></div>';
     list.forEach(([s,i])=>h+=card(s,i,false)); if(d.startsWith('Thứ 4'))h+='<div class="card"><span class="gio">17h00</span><div class="ten">Về Huế</div></div>';
   });
 }
 document.getElementById('main').innerHTML=h||'<div class="day">Không tìm thấy trường phù hợp.</div>';
 const n=DATA.stops.filter((s,i)=>done['s'+i]).length;
 document.getElementById('prog').textContent='đã xong '+n+'/20 trường';
}
let deferredPrompt=null;
window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();deferredPrompt=e});
document.getElementById('installBtn').onclick=async()=>{
 if(deferredPrompt){deferredPrompt.prompt();await deferredPrompt.userChoice;deferredPrompt=null}
 else alert('Cách cài app:\\n• Android/Chrome: bấm menu ⋮ góc trên phải → "Cài đặt ứng dụng" (hoặc "Thêm vào màn hình chính").\\n• iPhone/Safari: bấm Chia sẻ → "Thêm vào MH chính".\\nCài xong mở từ biểu tượng TVTS Đà Nẵng ngoài màn hình chính, dùng được cả khi mất mạng.');
};
if('serviceWorker' in navigator){navigator.serviceWorker.register('sw.js').catch(()=>{})}
render();
</script></body></html>'''
html=html.replace('__DATA__',data)
open('/home/hatch/workspace/app-tvts-da-nang/index.html','w',encoding='utf-8').write(html)
print('stops',len(stops))
assert len(stops)==20, len(stops)
phones=[x['sdt'].replace('*','').strip() for x in stops]
assert len(set(phones))==20, phones
assert any('Hòa Vang' in x['ten'] and x['note']=='OK' for x in stops)
assert stops[0]['ten']=='THPT Liên Chiểu' and stops[0]['gio'].startswith('6h30'), stops[0]
assert stops[-1]['ten'].startswith('THPT Võ Chí Công') and '23/12' in stops[-1]['day'], stops[-1]
assert not any('Nguyễn Trãi' in x['ten'] for x in stops)
assert any('Trần Phú' in x['ten'] and '22/12' in x['day'] and x['gio'].startswith('16h30') for x in stops)
assert not any('Khai Trí' in x['ten'] for x in stops)
assert sum('21/12' in x['day'] for x in stops)==8
assert sum('22/12' in x['day'] for x in stops)==9
assert sum('23/12' in x['day'] for x in stops)==3
assert all(x['note'].startswith('OK') or x['note'].startswith('CV01') for x in stops), [x['note'] for x in stops]
assert any('Trần Phú' in x['ten'] and x['sdt']=='0905107277' and x['note']=='OK' for x in stops)
print('phones unique ok, 20/20 OK, order ok')
