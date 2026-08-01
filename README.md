[index.html](https://github.com/user-attachments/files/30608784/index.html)
<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Phần mềm tính toán Bồi thường, Hỗ trợ GPMB</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&family=Roboto+Mono:wght@400;500;700&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
  :root{
    --navy:#0e2a4a; --navy-deep:#081c33;
    --gold:#b8892b; --gold-light:#e4b45c;
    --paper:#f6f4ee; --ink:#152233; --ink-soft:#4c5a6b;
    --line:#d9d2bf; --red:#a4342a; --white:#ffffff; --radius:6px;
  }
  *{box-sizing:border-box;}
  body{margin:0;background:var(--paper);color:var(--ink);font-family:'Be Vietnam Pro',sans-serif;}
  .nums{font-family:'Roboto Mono',monospace;font-variant-numeric:tabular-nums;}

  html,body{margin:0;padding:0;}
  header.app-head{
    background:linear-gradient(180deg,var(--navy-deep) 0%,var(--navy) 100%);
    color:#f2ecd9;padding:20px 24px 16px;border-bottom:3px solid var(--gold);
    position:sticky;top:0;z-index:20;margin:0;display:block;}
  .head-row{display:flex;align-items:center;gap:14px;flex-wrap:wrap;justify-content:space-between;}
  .brand{display:flex;align-items:center;gap:12px;}
  .brand .seal{width:42px;height:42px;border-radius:50%;border:2px solid var(--gold-light);
    display:flex;align-items:center;justify-content:center;font-weight:800;color:var(--gold-light);
    font-size:12px;flex:none;}
  .brand h1{font-size:16.5px;margin:0;font-weight:700;}
  .brand p{margin:2px 0 0;font-size:11.5px;color:#c8d3e0;font-weight:400;}
  .head-actions{display:flex;gap:8px;flex-wrap:wrap;}
  .btn{border:1px solid rgba(255,255,255,.25);background:rgba(255,255,255,.06);color:#f2ecd9;
    padding:8px 14px;border-radius:var(--radius);font-size:12.5px;font-weight:600;cursor:pointer;
    font-family:inherit;transition:.15s;display:inline-flex;align-items:center;gap:6px;}
  .btn:hover{background:rgba(255,255,255,.14);}
  .btn.gold{background:var(--gold);border-color:var(--gold);color:#241705;font-weight:700;}
  .btn.gold:hover{background:var(--gold-light);}
  .btn.calc{background:var(--red);border-color:var(--red);color:#fff;font-weight:700;font-size:13.5px;padding:9px 18px;}
  .btn.calc:hover{background:#c14336;}

  .proj-line{display:flex;gap:20px;margin-top:12px;flex-wrap:wrap;}
  .proj-field{flex:1;min-width:200px;}
  .proj-field label{display:block;font-size:10.5px;color:#a9b8c9;text-transform:uppercase;letter-spacing:.6px;margin-bottom:4px;}
  .proj-field input{width:100%;background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.2);
    color:#f6f4ee;padding:7px 10px;border-radius:5px;font-family:inherit;font-size:13px;}
  .proj-field input::placeholder{color:#8ea0b5;}

  .layout{display:flex;align-items:flex-start;max-width:1700px;margin:0 auto;padding:0;}
  nav.jumpnav{display:flex;flex-direction:column;gap:2px;background:var(--navy-deep);padding:14px 10px;
    border-right:1px solid #0a1c30;position:sticky;top:96px;z-index:19;width:216px;flex:none;margin:0;
    max-height:calc(100vh - 96px);overflow-y:auto;}
  nav.jumpnav button{background:transparent;color:#a9b8c9;padding:9px 12px;font-family:inherit;border:none;
    border-left:3px solid transparent;border-radius:5px;
    font-size:12.5px;font-weight:600;cursor:pointer;white-space:nowrap;
    display:flex;align-items:center;gap:9px;text-decoration:none;width:100%;text-align:left;}
  nav.jumpnav button .n{background:rgba(255,255,255,.1);border-radius:50%;width:17px;height:17px;font-size:10px;
    display:flex;align-items:center;justify-content:center;color:#cdd8e5;flex:none;}
  nav.jumpnav button:hover{color:#fff;background:rgba(255,255,255,.07);border-left-color:var(--gold-light);}
  nav.jumpnav button.active{color:#fff;background:rgba(255,255,255,.1);border-left-color:var(--gold-light);}
  nav.jumpnav button.active .n{background:var(--gold);color:#241705;}

  main{flex:1;min-width:0;padding:20px 20px 60px;}
  @media (max-width:900px){
    .layout{display:block;}
    nav.jumpnav{position:static;flex-direction:row;width:100%;max-height:none;overflow-x:auto;overflow-y:hidden;
      border-right:none;border-bottom:1px solid #0a1c30;padding:0 12px;}
    nav.jumpnav button{width:auto;border-left:none;border-bottom:3px solid transparent;}
    nav.jumpnav button:hover, nav.jumpnav button.active{border-left-color:transparent;border-bottom-color:var(--gold-light);}
  }
  section.bieu{margin-bottom:34px;scroll-margin-top:150px;}
  section.bieu.hidden{display:none;}

  .panel-head{display:flex;justify-content:space-between;align-items:flex-end;gap:12px;margin-bottom:10px;flex-wrap:wrap;}
  .panel-head h2{font-size:17px;margin:0 0 3px;color:var(--navy);display:flex;align-items:center;gap:8px;}
  .panel-head h2 .tag{background:var(--navy);color:#fff;font-size:11px;border-radius:4px;padding:2px 7px;font-weight:700;}
  .panel-head p{margin:0;font-size:12px;color:var(--ink-soft);}
  .toolbar{display:flex;gap:8px;flex-wrap:wrap;}
  .btn2{border:1px solid var(--navy);background:var(--navy);color:#fff;padding:7px 12px;border-radius:5px;
    font-size:12.5px;font-weight:600;cursor:pointer;font-family:inherit;display:inline-flex;align-items:center;gap:6px;}
  .btn2:hover{background:var(--navy-deep);}
  .btn2.outline{background:#fff;color:var(--navy);}
  .btn2.outline:hover{background:#eef2f6;}
  .btn2.gold{background:var(--gold);border-color:var(--gold);color:#241705;}
  .btn2.gold:hover{background:var(--gold-light);}
  label.btn2{cursor:pointer;}

  .card{background:#fff;border:1px solid var(--line);border-radius:8px;overflow:hidden;box-shadow:0 1px 2px rgba(20,30,45,.04);margin-bottom:16px;}
  .card .cardhead{padding:10px 14px;background:#eef1f5;font-weight:700;color:var(--navy);font-size:13px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;}
  .card .cardbody{padding:14px;}
  .table-wrap{overflow-x:auto;}
  table{border-collapse:collapse;width:100%;font-size:12.5px;table-layout:auto;
    border:2px solid var(--navy);background:#fff;}
  thead th{background:#e7ebf1;color:var(--navy);text-align:center;vertical-align:middle;padding:9px 8px;font-weight:700;
    border:1px solid var(--navy);white-space:normal;font-size:11.5px;letter-spacing:.2px;height:38px;}
  tbody td{padding:7px 8px;border:1px solid #c7cdd6;vertical-align:middle;height:38px;text-align:left;}
  tbody tr:hover{background:#fbfaf6;}
  /* STT / Năm sinh / Số CCCD — center; tiền — right; text mặc định — left (đã set ở trên) */
  td.ctr,th.ctr,input.cell[data-f="byear"],input.cell[data-f="cccd"]{text-align:center;}
  input.cell[data-f="byear"],input.cell[data-f="cccd"]{font-family:'Roboto Mono',monospace;}
  tbody tr.total-row td{background:#fbf1d6;font-weight:700;color:var(--navy);border-top:1.5px solid var(--gold);}
  tbody tr.total-row td.sign-col{font-weight:800;text-align:center;width:34px;}
  tbody tr.grand-row td{background:#fff;font-weight:800;color:var(--navy);border-top:3px double var(--navy);font-size:13.5px;}
  tbody tr.grand-row td.grand-amount{color:var(--red);}
  td.num,th.num{text-align:right;}
  input.cell, select.cell, textarea.cell{width:100%;border:1px solid transparent;background:transparent;padding:6px 8px;
    font-family:inherit;font-size:12.5px;border-radius:4px;color:var(--ink);resize:vertical;}
  input.cell:hover, select.cell:hover, textarea.cell:hover{border-color:#dbe0e6;}
  input.cell:focus, select.cell:focus, textarea.cell:focus{border-color:var(--navy);outline:none;background:#fff;}
  input.cell.num{text-align:right;font-family:'Roboto Mono',monospace;}
  input.cell[readonly]{color:#7a8a9a;background:#f7f7f4;}
  @media print{
    @page{size:A4 landscape;margin:10mm;}
    header.app-head, nav.jumpnav, .toolbar, .head-actions, .btn, .btn2, .rowbtn{display:none !important;}
    .layout{display:block;}
    main{padding:0;}
    .card{box-shadow:none;border-color:#000;break-inside:avoid;}
    table{font-size:10.5px;}
    thead{display:table-header-group;}
    tr{break-inside:avoid;}
  }
  .rowbtn{width:22px;height:22px;border-radius:50%;border:1px solid #e0c4c4;background:#fff;color:var(--red);
    cursor:pointer;font-size:13px;line-height:1;display:flex;align-items:center;justify-content:center;}
  .rowbtn:hover{background:#fbeceb;}

  .kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px;margin-bottom:16px;}
  .kpi{background:#fff;border:1px solid var(--line);border-left:4px solid var(--gold);border-radius:7px;padding:13px 15px;}
  .kpi .lab{font-size:11px;color:var(--ink-soft);text-transform:uppercase;letter-spacing:.4px;margin-bottom:5px;}
  .kpi .val{font-size:19px;font-weight:800;color:var(--navy);}
  .kpi .val small{font-size:11.5px;font-weight:600;color:var(--ink-soft);}

  .note{font-size:12px;color:var(--ink-soft);background:#fbf7ec;border:1px dashed var(--gold);padding:9px 12px;border-radius:6px;margin-top:8px;}
  .formgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:10px 14px;margin-bottom:10px;}
  .formgrid .f label{display:block;font-size:11px;color:var(--ink-soft);text-transform:uppercase;letter-spacing:.4px;margin-bottom:4px;}
  .formgrid .f input, .formgrid .f select{width:100%;border:1px solid var(--line);padding:7px 9px;border-radius:5px;font-family:inherit;font-size:12.5px;}
  footer{text-align:center;padding:26px 10px 40px;color:#93a0ac;font-size:11.5px;}
  .flash{position:fixed;bottom:20px;right:20px;background:var(--navy);color:#fff;padding:11px 18px;border-radius:7px;
    font-size:13px;font-weight:600;box-shadow:0 6px 18px rgba(0,0,0,.2);opacity:0;transform:translateY(8px);
    transition:.25s;pointer-events:none;z-index:50;}
  .flash.show{opacity:1;transform:translateY(0);}
  .pill{display:inline-block;background:#eef1f5;color:var(--navy);border-radius:20px;padding:2px 9px;font-size:11px;font-weight:700;}

  .modal-mask{position:fixed;inset:0;background:rgba(8,20,35,.55);z-index:100;display:flex;align-items:center;justify-content:center;padding:20px;}
  .modal-mask.hidden{display:none;}
  .modal-box{background:#fff;border-radius:10px;max-width:720px;width:100%;max-height:86vh;display:flex;flex-direction:column;box-shadow:0 12px 40px rgba(0,0,0,.3);}
  .modal-box .mh{padding:14px 18px;border-bottom:1px solid var(--line);display:flex;justify-content:space-between;align-items:center;}
  .modal-box .mh h3{margin:0;font-size:15px;color:var(--navy);}
  .modal-box .mb{padding:14px 18px;overflow:auto;}
  .modal-box textarea{width:100%;height:320px;font-family:'Roboto Mono',monospace;font-size:11.5px;border:1px solid var(--line);border-radius:6px;padding:10px;}
  .modal-box .mf{padding:12px 18px;border-top:1px solid var(--line);display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;}
</style>
</head>
<body>

<header class="app-head">
  <div class="head-row">
    <div class="brand">
      <div class="seal">GPMB</div>
      <div>
        <h1>Phần mềm tính toán Bồi thường, Hỗ trợ, GPMB</h1>
        <p>Các biểu tính toán &amp; xuất văn bản • Phạm Mạnh Tùng- 17/01/2026, tỉnh Tuyên Quang</p>
      </div>
    </div>
    <div class="head-actions">
      <button class="btn calc" onclick="tinhToan()">⟳ TÍNH TOÁN</button>
      <button class="btn" onclick="exportJSON()">⬇ Lưu dữ liệu</button>
      <button class="btn" onclick="showJsonModal()">📋 Xem/Sao chép dữ liệu</button>
      <label class="btn" style="cursor:pointer;">⬆ Nạp dữ liệu (.json)
        <input type="file" accept=".json" style="display:none" onchange="importJSON(event)">
      </label>
      <button class="btn gold" onclick="exportExcel()">📊 Xuất Excel</button>
    </div>
  </div>
  <div class="proj-line">
    <div class="proj-field"><label>Tên công trình / dự án</label>
      <input id="proj-name" placeholder="VD: Dự án đường giao thông xã..." oninput="state.project.name=this.value">
    </div>
    <div class="proj-field"><label>Địa điểm công trình</label>
      <input id="proj-loc" placeholder="VD: Thôn..., xã..., tỉnh Tuyên Quang" oninput="state.project.location=this.value">
    </div>
  </div>
</header>

<div class="layout">
  <nav class="jumpnav" id="jumpnav"></nav>
  <main id="main"></main>
</div>
<div class="flash" id="flash">Đã tính toán lại toàn bộ số liệu</div>
<div class="modal-mask hidden" id="jsonModal">
  <div class="modal-box">
    <div class="mh"><h3>📋 Dữ liệu (dự phòng khi không tải được file)</h3><button class="rowbtn" onclick="closeJsonModal()">✕</button></div>
    <div class="mb">
      <p class="note" style="margin-top:0;">Nếu nút "⬇ Lưu dữ liệu" không tự tải file được (do trình xem trước chặn), hãy bấm "Chọn tất cả", copy (Ctrl+C), dán vào Notepad rồi lưu file với đuôi <b>.json</b> (VD: gpmb-du-lieu.json). Dùng file này để "⬆ Nạp dữ liệu" lại sau.</p>
      <textarea id="jsonModalText" readonly></textarea>
    </div>
    <div class="mf">
      <button class="btn2 outline" onclick="selectJsonText()">Chọn tất cả</button>
      <button class="btn2" onclick="copyJsonText()">📋 Copy vào clipboard</button>
      <button class="btn2 outline" onclick="closeJsonModal()">Đóng</button>
    </div>
  </div>
</div>
<footer>Công cụ tính toán tham khảo — vui lòng đối chiếu với quy định hiện hành của tỉnh Tuyên Quang và văn bản pháp luật đất đai (Luật Đất đai 2024, Nghị định 151/2025/NĐ-CP và các văn bản sửa đổi) trước khi phê duyệt, ban hành chính thức. Các mẫu văn bản xuất ra (Thông báo thu hồi đất, Quyết định, Biểu 3B...) là bản tham khảo theo cấu trúc phổ biến, cần đối chiếu với mẫu hiện hành trước khi sử dụng.</footer>

<script>
/* ===================== TAB DEFINITIONS ===================== */
const TABS = [
  {id:'sec-tongquan', n:'∑', label:'Tổng hợp'},
  {id:'sec-legal', n:'CC', label:'Căn cứ pháp lý'},
  {id:'sec-land', n:'1', label:'Biểu đất'},
  {id:'sec-job', n:'2', label:'Hỗ trợ chuyển đổi nghề'},
  {id:'sec-reward', n:'3', label:'HT thưởng'},
  {id:'sec-crops', n:'4', label:'Hoa màu'},
  {id:'sec-vkt', n:'5', label:'Biểu VKT'},
  {id:'sec-othersupport', n:'6', label:'HT đời sống/SX/mồ mả'},
  {id:'sec-landprice', n:'7', label:'Bảng giá đất'},
  {id:'sec-cropprice', n:'8', label:'Bảng giá hoa màu'},
  {id:'sec-staff', n:'9', label:'Chấm công công việc'},
  {id:'sec-mapsurvey', n:'10', label:'Đo vẽ bản đồ'},
  {id:'sec-household', n:'11', label:'Biểu tổng theo hộ'},
  {id:'sec-export', n:'12', label:'Xuất văn bản'},
];
let currentTab = 'sec-tongquan';
function showSection(id){
  currentTab = id;
  document.querySelectorAll('section.bieu').forEach(s=>s.classList.toggle('hidden', s.id!==id));
  document.querySelectorAll('#jumpnav button').forEach(b=>b.classList.toggle('active', b.getAttribute('data-target')===id));
  document.getElementById('main').scrollIntoView({behavior:'smooth', block:'start'});
}
function renderNav(){
  document.getElementById('jumpnav').innerHTML = TABS.map(t=>
    `<button data-target="${t.id}" onclick="showSection('${t.id}')" class="${t.id===currentTab?'active':''}"><span class="n">${t.n}</span>${t.label}</button>`
  ).join('');
}

/* ===================== STATE ===================== */
let uid = 1;
const newId = () => uid++;

const state = {
  project: { name:'', location:'' },
  docInfo: {
    org:'ỦY BAN NHÂN DÂN XÃ .....................',
    province:'Tuyên Quang',
    place:'.....................',
    noticeNo:'', noticeDate:'',
    decisionNo:'', decisionDate:'',
    signerTitle:'CHỦ TỊCH', signerName:'',
    reason:'thực hiện dự án đầu tư vì lợi ích quốc gia, công cộng',
    boardName:'HỘI ĐỒNG BỒI THƯỜNG - GPMB',
    slipNo:'', slipDate:'',
    investorLabel:'ĐẠI DIỆN CHỦ ĐẦU TƯ',
  },
  legalBasis: [
    { id:newId(), text:'Luật Đất đai số 31/2024/QH15 ngày 18/01/2024;' },
    { id:newId(), text:'Nghị định số 151/2025/NĐ-CP ngày 12/6/2025 của Chính phủ quy định về phân định thẩm quyền của chính quyền địa phương 02 cấp, phân quyền, phân cấp trong lĩnh vực đất đai (được sửa đổi, bổ sung bởi Nghị định 226/2025/NĐ-CP);' },
    { id:newId(), text:'Nghị định số 102/2024/NĐ-CP ngày 30/7/2024 của Chính phủ quy định chi tiết thi hành một số điều của Luật Đất đai;' },
    { id:newId(), text:'Quyết định số 05/QĐ-UBND ngày 17/01/2026 của UBND tỉnh Tuyên Quang;' },
  ],
  landPrices: [
    { id:newId(), code:'HNK', name:'Đất trồng cây hàng năm khác', p1:50000, p2:50000, p3:50000, p4:50000 },
    { id:newId(), code:'NHK', name:'', p1:50000, p2:50000, p3:50000, p4:50000 },
    { id:newId(), code:'BHK', name:'', p1:50000, p2:50000, p3:50000, p4:50000 },
    { id:newId(), code:'LUK', name:'', p1:50000, p2:50000, p3:50000, p4:50000 },
    { id:newId(), code:'RSX', name:'', p1:50000, p2:50000, p3:50000, p4:50000 },
    { id:newId(), code:'TSN', name:'', p1:50000, p2:50000, p3:50000, p4:50000 },
  ],
  cropPrices: [ { id:newId(), name:'', unit:'cây', price:0 } ],
  land: [],
  jobSupport: [],
  reward: [],
  crops: [],
  vkt: [],
  staffCost: [
    { id:newId(), section:'I', code:'', desc:'Chi tổ chức thực hiện bồi thường GPMB', unit:'', rate:null, days:null, header:true },
    { id:newId(), section:'I', code:'1', desc:'Chi tổ chức họp với người có đất', unit:'người/ngày', rate:260000, days:0 },
    { id:newId(), section:'I', code:'2', desc:'Chi phát tờ khai, hướng dẫn người có đất, chủ sở hữu tài sản kê khai', unit:'người/ngày', rate:200000, days:0 },
    { id:newId(), section:'I', code:'3', desc:'Chi đo đạc địa chính, xác định diện tích thực tế; kiểm kê nhà, công trình, cây trồng, vật nuôi và tài sản khác', unit:'người/ngày', rate:300000, days:0 },
    { id:newId(), section:'I', code:'4', desc:'Chi kiểm tra, đối chiếu tờ khai với kết quả kiểm kê, tính toán giá trị thiệt hại', unit:'người/ngày', rate:260000, days:0 },
    { id:newId(), section:'I', code:'5', desc:'Chi lập, thẩm định, phê duyệt, công khai phương án bồi thường, hỗ trợ, tái định cư', unit:'người/ngày', rate:260000, days:0 },
    { id:newId(), section:'I', code:'6', desc:'Chi tổ chức chi trả tiền bồi thường, hỗ trợ, tái định cư', unit:'người/ngày', rate:200000, days:0 },
    { id:newId(), section:'I', code:'7', desc:'Chi phục vụ hướng dẫn thực hiện, giải quyết vướng mắc trong tổ chức thực hiện phương án', unit:'người/ngày', rate:260000, days:0 },
    { id:newId(), section:'I', code:'8', desc:'Chi thuê nhân công thực hiện công tác bồi thường, hỗ trợ, tái định cư (nếu có)', unit:'người/ngày', rate:390000, days:0 },
    { id:newId(), section:'I', code:'9', desc:'Chi thuê nhà làm việc, mua sắm thiết bị, in ấn, văn phòng phẩm, thông tin liên lạc... (thanh toán theo thực tế)', unit:'thực tế', rate:0, days:0 },
    { id:newId(), section:'II', code:'', desc:'Mức chi tổ chức thực hiện cưỡng chế kiểm đếm, cưỡng chế thu hồi đất', unit:'', rate:null, days:null, header:true },
    { id:newId(), section:'II', code:'1', desc:'Chi thông báo, tuyên truyền vận động thực hiện quyết định cưỡng chế kiểm đếm/thu hồi đất', unit:'người/ngày', rate:260000, days:0 },
    { id:newId(), section:'II', code:'2', desc:'Chi phục vụ công tác tổ chức thi hành quyết định cưỡng chế kiểm đếm, cưỡng chế thu hồi đất', unit:'người/ngày', rate:260000, days:0 },
    { id:newId(), section:'II', code:'3', desc:'Chi phí bảo vệ, chống tái chiếm đất sau khi cưỡng chế thu hồi đất', unit:'người/ngày', rate:330000, days:0 },
    { id:newId(), section:'II', code:'4', desc:'Chi mua nguyên liệu, thuê phương tiện, thiết bị bảo vệ, y tế, PCCC... (thanh toán theo thực tế)', unit:'thực tế', rate:0, days:0 },
  ],
  mapSurveyVat: 8,
  otherSupport: [],
  landMarkers: [],
  mapSurvey: [
    { id:newId(), level:0, leaf:false, code:'I', name:'CHI PHÍ CHỈNH LÝ BẢN ĐỒ ĐỊA CHÍNH - TỶ LỆ 1/1000', unit:'', qty:'', difficulty:'', unitPrice:'', zoneAllow:'', wageIncrease:'', note:'' },
    { id:newId(), level:1, leaf:false, code:'1', name:'Chỉnh lý bản đồ địa chính thửa đất', unit:'', qty:'', difficulty:'', unitPrice:'', zoneAllow:'', wageIncrease:'', note:'' },
    { id:newId(), level:2, leaf:true,  code:'-', name:'Ngoại nghiệp', unit:'thửa', qty:0, difficulty:3, unitPrice:192098, zoneAllow:21896, wageIncrease:100560, note:'' },
    { id:newId(), level:2, leaf:true,  code:'-', name:'Nội nghiệp', unit:'thửa', qty:0, difficulty:3, unitPrice:28881, zoneAllow:2786, wageIncrease:11292, note:'' },
    { id:newId(), level:1, leaf:false, code:'2', name:'Chi phí kiểm tra nghiệm thu - Tỷ lệ 1/1000', unit:'', qty:'', difficulty:'', unitPrice:'', zoneAllow:'', wageIncrease:'', note:'' },
    { id:newId(), level:2, leaf:true,  code:'-', name:'Ngoại nghiệp', unit:'thửa', qty:0, difficulty:3, unitPrice:7684, zoneAllow:876, wageIncrease:4022, note:'' },
    { id:newId(), level:2, leaf:true,  code:'-', name:'Nội nghiệp', unit:'thửa', qty:0, difficulty:3, unitPrice:866, zoneAllow:84, wageIncrease:339, note:'' },
    { id:newId(), level:0, leaf:false, code:'II', name:'CẮM MỐC GIẢI PHÓNG MẶT BẰNG', unit:'', qty:'', difficulty:'', unitPrice:'', zoneAllow:'', wageIncrease:'', note:'' },
    { id:newId(), level:1, leaf:true,  code:'-', name:'Cấp địa hình III', unit:'Mốc', qty:0, difficulty:'', unitPrice:1623299, zoneAllow:0, wageIncrease:0, note:'' },
  ],
};
for(let i=0;i<3;i++){ state.land.push(blankLand()); state.jobSupport.push(blankJob()); state.reward.push(blankReward()); state.crops.push(blankCrop()); state.vkt.push(blankVkt()); }
for(let i=0;i<2;i++){ state.otherSupport.push(blankOtherSupport('life')); state.otherSupport.push(blankOtherSupport('production')); state.otherSupport.push(blankOtherSupport('grave')); }

function blankLand(){ return { id:newId(), name:'', byear:'', cccd:'', mapSheet:'', plot:'', area:0, areaTaken:0, landType:'HNK', pos:'1', note:'' }; }
function blankJob(){ return { id:newId(), name:'', byear:'', cccd:'', areaTaken:0, landType:'HNK', pos:'1', rate:2, note:'' }; }
function blankReward(){ return { id:newId(), name:'', byear:'', cccd:'', mapSheet:'', plot:'', area:0, areaTaken:0, landType:'HNK', pos:'1', unitReward:0, note:'' }; }
function blankCrop(){ return { id:newId(), name:'', byear:'', cccd:'', mapSheet:'', plot:'', areaTaken:0, landType:'HNK', cropName:'', note:'' }; }
function blankVkt(){ return { id:newId(), name:'', byear:'', cccd:'', workName:'', unit:'m2', qty:0, price:0, heso:1, note:'' }; }
function blankMarker(){ return { id:newId(), name:'', qty:0, price:0, note:'' }; }
function blankMapRow(level, leaf){
  if(leaf===undefined) leaf = true;
  return { id:newId(), level, leaf,
    code: leaf ? '-' : (level===0?'':String(level+1)),
    name:'', unit: leaf?'thửa':'', qty: leaf?0:'', difficulty: leaf?3:'',
    unitPrice: leaf?0:'', zoneAllow: leaf?0:'', wageIncrease: leaf?0:'', note:'' };
}
function blankOtherSupport(category){
  const base = { id:newId(), category, name:'', byear:'', cccd:'', note:'' };
  if(category==='life')       return { ...base, landPct:'30-70%', ricePrice:15000, riceKg:15, months:0, persons:0 };
  if(category==='production') return { ...base, areaTaken:0 };
  return { ...base, content:'Di chuyển, cải táng mộ', unit:'ngôi', qty:0, price:0 }; // grave
}
const OTHER_SUPPORT_LABELS = { life:'Hỗ trợ ổn định đời sống', production:'Hỗ trợ ổn định sản xuất', grave:'Hỗ trợ di chuyển mồ mả' };
const LAND_PCT_OPTIONS = ['<30%','30-70%','>70%'];
const PRODUCTION_SUPPORT_AMOUNT = 11000000; // mức hỗ trợ cố định khi diện tích thu hồi của hộ từ 1.000 m2 trở lên
const PRODUCTION_SUPPORT_THRESHOLD = 1000; // m2

/* ===================== HELPERS ===================== */
const fmt = n => (Math.round((Number(n)||0))).toLocaleString('vi-VN');
const num = v => { const n = parseFloat(String(v).replace(/,/g,'')); return isNaN(n) ? 0 : n; };
function landPriceByCode(code){ return state.landPrices.find(p=>p.code===code); }
function unitPriceFor(code,pos){ const p = landPriceByCode(code); if(!p) return 0; return num(p['p'+pos]) || 0; }
function cropPriceByName(name){ const c = state.cropPrices.find(c=>c.name===name); return c ? num(c.price) : 0; }
function landAmount(r){ return num(r.areaTaken) * unitPriceFor(r.landType, r.pos); }
function jobAmount(r){ return num(r.areaTaken) * unitPriceFor(r.landType, r.pos) * num(r.rate); }
function rewardAmount(r){ return num(r.areaTaken) * num(r.unitReward); }
function cropAmount(r){ return num(r.areaTaken) * cropPriceByName(r.cropName); }
function vktAmount(r){ return num(r.qty) * num(r.price) * (r.heso===''||r.heso===undefined||r.heso===null ? 1 : num(r.heso)); }
function markerAmount(r){ return num(r.qty) * num(r.price); }
function markerTotal(){ return sumBy(state.landMarkers, markerAmount); }
function otherSupportAmount(r){
  if(r.category==='life') return num(r.ricePrice) * num(r.riceKg) * num(r.months) * num(r.persons);
  if(r.category==='production') return num(r.areaTaken) >= PRODUCTION_SUPPORT_THRESHOLD ? PRODUCTION_SUPPORT_AMOUNT : 0;
  if(r.category==='grave') return num(r.qty) * num(r.price);
  return num(r.amount);
}
function otherSupportRows(category){ return state.otherSupport.filter(r=>r.category===category); }
function addOtherSupportRow(category){ state.otherSupport.push(blankOtherSupport(category)); tinhToan(); }
function mapRowCalc(r){
  const sp = num(r.unitPrice), pc = num(r.zoneAllow);
  const cong = sp + pc;
  const tang = num(r.wageIncrease);
  const tong = cong + tang;
  const amount = tong * num(r.qty);
  return { cong, tong, amount };
}
function computeMapSurveyAmounts(){
  const rows = state.mapSurvey;
  const n = rows.length;
  const amt = new Array(n).fill(0), sp = new Array(n).fill(0), pc = new Array(n).fill(0),
        cong = new Array(n).fill(0), tang = new Array(n).fill(0), tong = new Array(n).fill(0);
  const calc = new Array(n).fill(null);
  rows.forEach((r,i)=>{
    if(r.leaf){
      const c = mapRowCalc(r); calc[i]=c; amt[i]=c.amount;
      sp[i]=num(r.unitPrice); pc[i]=num(r.zoneAllow); cong[i]=c.cong; tang[i]=num(r.wageIncrease); tong[i]=c.tong;
    }
  });
  const maxLevel = rows.reduce((m,r)=>Math.max(m,r.level),0);
  for(let lvl=maxLevel-1; lvl>=0; lvl--){
    rows.forEach((r,i)=>{
      if(r.level===lvl && !r.leaf){
        let s={amt:0,sp:0,pc:0,cong:0,tang:0,tong:0};
        for(let j=i+1;j<rows.length;j++){
          if(rows[j].level<=lvl) break;
          if(rows[j].level===lvl+1){ s.amt+=amt[j]; s.sp+=sp[j]; s.pc+=pc[j]; s.cong+=cong[j]; s.tang+=tang[j]; s.tong+=tong[j]; }
        }
        amt[i]=s.amt; sp[i]=s.sp; pc[i]=s.pc; cong[i]=s.cong; tang[i]=s.tang; tong[i]=s.tong;
      }
    });
  }
  return { amt, calc, sp, pc, cong, tang, tong };
}
function mapSurveyTotal(){ // B = CỘNG (I+II) = tổng các dòng cấp 0
  const { amt } = computeMapSurveyAmounts();
  let sum=0;
  state.mapSurvey.forEach((r,i)=>{ if(r.level===0) sum += amt[i]; });
  return sum;
}
function mapSurveyVatAmount(){ return mapSurveyTotal() * (num(state.mapSurveyVat)/100); }
function mapSurveyGrandTotal(){ return mapSurveyTotal() + mapSurveyVatAmount() + markerTotal(); }
function mapSubtreeEnd(idx){
  const lvl = state.mapSurvey[idx].level;
  let end = idx;
  for(let j=idx+1;j<state.mapSurvey.length;j++){
    if(state.mapSurvey[j].level<=lvl) break;
    end = j;
  }
  return end;
}
function addMapChild(parentId){
  const idx = state.mapSurvey.findIndex(r=>r.id===parentId);
  if(idx<0) return;
  const parentLevel = state.mapSurvey[idx].level;
  const end = mapSubtreeEnd(idx);
  state.mapSurvey.splice(end+1, 0, blankMapRow(parentLevel+1, true));
  tinhToan();
}
function addMapSibling(id){
  const idx = state.mapSurvey.findIndex(r=>r.id===id);
  if(idx<0) return;
  const lvl = state.mapSurvey[idx].level;
  const leaf = state.mapSurvey[idx].leaf;
  const end = mapSubtreeEnd(idx);
  state.mapSurvey.splice(end+1, 0, blankMapRow(lvl, leaf));
  tinhToan();
}
function addMapSection(){ state.mapSurvey.push(blankMapRow(0, false)); tinhToan(); }
function delMapRow(id){
  const idx = state.mapSurvey.findIndex(r=>r.id===id);
  if(idx<0) return;
  const end = mapSubtreeEnd(idx);
  state.mapSurvey.splice(idx, end-idx+1);
  tinhToan();
}
function staffAmount(r){ return r.header ? 0 : num(r.days) * num(r.rate); }
function sumBy(arr, fn){ return arr.reduce((s,r)=>s+fn(r),0); }
function esc(s){ return (s===undefined||s===null) ? '' : String(s).replace(/"/g,'&quot;'); }
function escHtml(s){ return (s===undefined||s===null) ? '' : String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }

/* ===================== OWNER GROUPING (dùng cho Biểu tổng theo hộ & In phiếu) ===================== */
function ownerKey(r){ return (r.name||'').trim().toLowerCase()+'|'+(r.cccd||'').trim(); }
function buildOwners(){
  const map = new Map();
  function ensure(r){
    const key = ownerKey(r);
    if(!map.has(key)) map.set(key, { key, name:r.name, byear:r.byear, cccd:r.cccd,
      land:[], job:[], reward:[], crops:[], vkt:[], life:[], production:[], grave:[],
      totalLand:0, totalJob:0, totalReward:0, totalCrop:0, totalVkt:0, totalLife:0, totalProduction:0, totalGrave:0 });
    return map.get(key);
  }
  state.land.forEach(r=>{ if(!r.name) return; const o=ensure(r); const amt=landAmount(r); o.land.push({...r,amount:amt}); o.totalLand+=amt; });
  state.jobSupport.forEach(r=>{ if(!r.name) return; const o=ensure(r); const amt=jobAmount(r); o.job.push({...r,amount:amt}); o.totalJob+=amt; });
  state.reward.forEach(r=>{ if(!r.name) return; const o=ensure(r); const amt=rewardAmount(r); o.reward.push({...r,amount:amt}); o.totalReward+=amt; });
  state.crops.forEach(r=>{ if(!r.name) return; const o=ensure(r); const amt=cropAmount(r); o.crops.push({...r,amount:amt}); o.totalCrop+=amt; });
  state.vkt.forEach(r=>{ if(!r.name) return; const o=ensure(r); const amt=vktAmount(r); o.vkt.push({...r,amount:amt}); o.totalVkt+=amt; });
  state.otherSupport.forEach(r=>{
    if(!r.name) return; const o=ensure(r); const amt=otherSupportAmount(r);
    if(r.category==='life'){ o.life.push({...r,amount:amt}); o.totalLife+=amt; }
    else if(r.category==='production'){ o.production.push({...r,amount:amt}); o.totalProduction+=amt; }
    else if(r.category==='grave'){ o.grave.push({...r,amount:amt}); o.totalGrave+=amt; }
  });
  const arr = Array.from(map.values()).map(o=>({...o,
    grandTotal:o.totalLand+o.totalJob+o.totalReward+o.totalCrop+o.totalVkt,
    mainTotal:o.totalLand+o.totalJob+o.totalLife+o.totalProduction+o.totalCrop+o.totalVkt+o.totalGrave }));
  arr.sort((a,b)=> (a.name||'').localeCompare(b.name||'','vi'));
  return arr;
}

/* Gộp dữ liệu Biểu đất theo hộ (Họ tên + CCCD) — dùng để lấy sang các biểu HT đời sống/SX/mồ mả */
function landOwnerSummary(){
  const map = new Map();
  state.land.forEach(r=>{
    if(!r.name) return;
    const key = ownerKey(r);
    if(!map.has(key)) map.set(key, { name:r.name, byear:r.byear, cccd:r.cccd, area:0, areaTaken:0 });
    const o = map.get(key);
    o.area += num(r.area);
    o.areaTaken += num(r.areaTaken);
  });
  return Array.from(map.values()).map(o=>({ ...o, pct: o.area>0 ? (o.areaTaken/o.area*100) : 0 }))
    .sort((a,b)=>(a.name||'').localeCompare(b.name||'','vi'));
}
function landPctBracket(pct){ return pct>70 ? '>70%' : (pct>=30 ? '30-70%' : '<30%'); }

/* ===================== FULL PAGE RENDER ===================== */
function renderMain(){
  renderNav();
  document.getElementById('main').innerHTML =
    `<section class="bieu ${currentTab==='sec-tongquan'?'':'hidden'}" id="sec-tongquan">${viewSummary()}</section>` +
    `<section class="bieu ${currentTab==='sec-legal'?'':'hidden'}" id="sec-legal">${viewLegal()}</section>` +
    `<section class="bieu ${currentTab==='sec-land'?'':'hidden'}" id="sec-land">${viewLand()}</section>` +
    `<section class="bieu ${currentTab==='sec-job'?'':'hidden'}" id="sec-job">${viewJob()}</section>` +
    `<section class="bieu ${currentTab==='sec-reward'?'':'hidden'}" id="sec-reward">${viewReward()}</section>` +
    `<section class="bieu ${currentTab==='sec-crops'?'':'hidden'}" id="sec-crops">${viewCrops()}</section>` +
    `<section class="bieu ${currentTab==='sec-vkt'?'':'hidden'}" id="sec-vkt">${viewVkt()}</section>` +
    `<section class="bieu ${currentTab==='sec-othersupport'?'':'hidden'}" id="sec-othersupport">${viewOtherSupport()}</section>` +
    `<section class="bieu ${currentTab==='sec-landprice'?'':'hidden'}" id="sec-landprice">${viewLandPrice()}</section>` +
    `<section class="bieu ${currentTab==='sec-cropprice'?'':'hidden'}" id="sec-cropprice">${viewCropPrice()}</section>` +
    `<section class="bieu ${currentTab==='sec-staff'?'':'hidden'}" id="sec-staff">${viewStaff()}</section>` +
    `<section class="bieu ${currentTab==='sec-mapsurvey'?'':'hidden'}" id="sec-mapsurvey">${viewMapSurvey()}</section>` +
    `<section class="bieu ${currentTab==='sec-household'?'':'hidden'}" id="sec-household">${viewHousehold()}</section>` +
    `<section class="bieu ${currentTab==='sec-export'?'':'hidden'}" id="sec-export">${viewExport()}</section>`;
  document.getElementById('proj-name').value = state.project.name || '';
  document.getElementById('proj-loc').value = state.project.location || '';
  bindEvents();
}
function tinhToan(){
  const scrollY = window.scrollY;
  renderMain();
  window.scrollTo(0, scrollY);
  const f = document.getElementById('flash');
  f.classList.add('show');
  setTimeout(()=>f.classList.remove('show'), 1600);
}

/* ===================== SUMMARY ===================== */
function viewSummary(){
  const totalLand = sumBy(state.land, landAmount);
  const totalJob = sumBy(state.jobSupport, jobAmount);
  const totalReward = sumBy(state.reward, rewardAmount);
  const totalCrop = sumBy(state.crops, cropAmount);
  const totalVkt = sumBy(state.vkt, vktAmount);
  const totalStaff = sumBy(state.staffCost, staffAmount);
  const totalMapSurvey = mapSurveyGrandTotal();
  const totalCompensation = totalLand + totalJob + totalReward + totalCrop + totalVkt;
  const grandTotal = totalCompensation + totalStaff + totalMapSurvey;
  return `
  <div class="panel-head"><div><h2><span class="tag">∑</span>Tổng hợp kinh phí</h2>
    <p>${esc(state.project.name) || 'Chưa nhập tên công trình'} — ${esc(state.project.location) || 'Chưa nhập địa điểm'}</p></div></div>
  <div class="kpis">
    <div class="kpi"><div class="lab">Tiền bồi thường đất</div><div class="val nums">${fmt(totalLand)} <small>đ</small></div></div>
    <div class="kpi"><div class="lab">Hỗ trợ chuyển đổi nghề</div><div class="val nums">${fmt(totalJob)} <small>đ</small></div></div>
    <div class="kpi"><div class="lab">Hỗ trợ thưởng</div><div class="val nums">${fmt(totalReward)} <small>đ</small></div></div>
    <div class="kpi"><div class="lab">Bồi thường hoa màu</div><div class="val nums">${fmt(totalCrop)} <small>đ</small></div></div>
    <div class="kpi"><div class="lab">Bồi thường vật kiến trúc (VKT)</div><div class="val nums">${fmt(totalVkt)} <small>đ</small></div></div>
    <div class="kpi"><div class="lab">Đo vẽ, chỉnh lý bản đồ (gồm VAT)</div><div class="val nums">${fmt(totalMapSurvey)} <small>đ</small></div></div>
  </div>
  <div class="kpis">
    <div class="kpi" style="border-left-color:var(--navy)"><div class="lab">Tổng bồi thường, hỗ trợ (A)</div><div class="val nums">${fmt(totalCompensation)} <small>đ</small></div></div>
    <div class="kpi" style="border-left-color:var(--navy)"><div class="lab">Chi phí tổ chức thực hiện (B)</div><div class="val nums">${fmt(totalStaff)} <small>đ</small></div></div>
    <div class="kpi" style="border-left-color:var(--navy)"><div class="lab">Chi phí đo vẽ bản đồ (C)</div><div class="val nums">${fmt(totalMapSurvey)} <small>đ</small></div></div>
    <div class="kpi" style="border-left-color:var(--red)"><div class="lab">Tổng dự toán kinh phí (A+B+C)</div><div class="val nums" style="color:var(--red)">${fmt(grandTotal)} <small>đ</small></div></div>
    <div class="kpi"><div class="lab">Số hộ có đất/tài sản bị ảnh hưởng</div><div class="val nums">${buildOwners().length} <small>hộ</small></div></div>
  </div>
  <div class="card"><div class="cardhead">Chi tiết theo biểu</div>
    <div class="table-wrap"><table>
      <thead><tr><th>Biểu</th><th class="num">Số dòng</th><th class="num">Thành tiền (đ)</th></tr></thead>
      <tbody>
        <tr><td>1. Biểu đất — tiền bồi thường đất</td><td class="num nums">${state.land.filter(r=>r.name).length}</td><td class="num nums">${fmt(totalLand)}</td></tr>
        <tr><td>2. Hỗ trợ chuyển đổi nghề</td><td class="num nums">${state.jobSupport.filter(r=>r.name).length}</td><td class="num nums">${fmt(totalJob)}</td></tr>
        <tr><td>3. HT thưởng</td><td class="num nums">${state.reward.filter(r=>r.name).length}</td><td class="num nums">${fmt(totalReward)}</td></tr>
        <tr><td>4. Hoa màu</td><td class="num nums">${state.crops.filter(r=>r.name).length}</td><td class="num nums">${fmt(totalCrop)}</td></tr>
        <tr><td>5. Vật kiến trúc (VKT)</td><td class="num nums">${state.vkt.filter(r=>r.name).length}</td><td class="num nums">${fmt(totalVkt)}</td></tr>
        <tr><td>6. Chấm công công việc (tổ chức thực hiện)</td><td class="num nums">${state.staffCost.filter(r=>!r.header).length}</td><td class="num nums">${fmt(totalStaff)}</td></tr>
        <tr><td>7. Đo vẽ, chỉnh lý bản đồ địa chính (đã gồm VAT)</td><td class="num nums">${state.mapSurvey.filter(r=>r.leaf).length}</td><td class="num nums">${fmt(totalMapSurvey)}</td></tr>
        <tr class="total-row"><td>TỔNG CỘNG</td><td></td><td class="num nums">${fmt(grandTotal)}</td></tr>
      </tbody>
    </table></div>
  </div>
  <p class="note">Bấm nút <b>TÍNH TOÁN</b> ở góc trên để cập nhật lại toàn bộ số liệu và bảng tổng hợp sau khi nhập/sửa dữ liệu ở các biểu bên dưới. Dùng thanh biểu phía trên (Tổng hợp, Căn cứ pháp lý, Biểu đất...) để chuyển nhanh giữa các biểu.</p>
  `;
}

/* ===================== CĂN CỨ PHÁP LÝ ===================== */
function viewLegal(){
  const rows = state.legalBasis.map((r,i)=>`
    <tr data-table="legalBasis" data-id="${r.id}">
      <td class="ctr nums" style="width:36px">${i+1}</td>
      <td><textarea class="cell" data-f="text" rows="1" style="min-height:34px">${escHtml(r.text)}</textarea></td>
      <td><button class="rowbtn" onclick="delRow('legalBasis',${r.id})">✕</button></td>
    </tr>`).join('');
  return `
  <div class="panel-head"><div><h2><span class="tag">CC</span>Danh mục căn cứ (các quyết định, văn bản pháp lý)</h2>
    <p>Danh sách các căn cứ pháp lý sẽ được chèn tự động vào phần "Căn cứ..." của Thông báo thu hồi đất, Quyết định khi xuất văn bản</p></div>
    <div class="toolbar"><button class="btn2 outline" onclick="addRow('legalBasis')">+ Thêm căn cứ</button><button class="btn2 gold" onclick="exportLegalExcel()">📊 Xuất Excel</button></div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr><th>STT</th><th>Nội dung căn cứ</th><th></th></tr></thead>
    <tbody>${rows}</tbody>
  </table></div></div>
  <p class="note">Mỗi dòng là một căn cứ (Luật, Nghị định, Quyết định...), sẽ được liệt kê theo thứ tự "Căn cứ ...; Căn cứ ...;" trong văn bản xuất ra.</p>
  `;
}

/* ===================== BIỂU ĐẤT ===================== */
function landTypeOptions(sel){ return state.landPrices.map(p=>`<option value="${p.code}" ${p.code===sel?'selected':''}>${p.code}${p.name?' - '+esc(p.name):''}</option>`).join(''); }
function posOptions(sel){ return [1,2,3,4].map(p=>`<option value="${p}" ${String(p)===String(sel)?'selected':''}>Vị trí ${p}</option>`).join(''); }
function importBtn(table){
  return `<label class="btn2 outline">⬆ Nạp Excel<input type="file" accept=".xlsx,.xls,.csv" style="display:none" onchange="importExcelToTable('${table}',event)"></label>`;
}

function viewLand(){
  const rows = state.land.map((r,i)=>{
    const remain = num(r.area) - num(r.areaTaken);
    const price = unitPriceFor(r.landType, r.pos);
    const amount = landAmount(r);
    return `<tr data-table="land" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên chủ sử dụng" style="min-width:170px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><input class="cell" data-f="mapSheet" value="${esc(r.mapSheet)}" style="width:60px"></td>
      <td><input class="cell" data-f="plot" value="${esc(r.plot)}" style="width:60px"></td>
      <td><input class="cell num" data-f="area" value="${r.area}" style="width:85px"></td>
      <td><input class="cell num" data-f="areaTaken" value="${r.areaTaken}" style="width:85px"></td>
      <td><input class="cell num nums" value="${remain}" readonly style="width:85px"></td>
      <td><select class="cell" data-f="landType">${landTypeOptions(r.landType)}</select></td>
      <td><select class="cell" data-f="pos">${posOptions(r.pos)}</select></td>
      <td><input class="cell num nums" value="${fmt(price)}" readonly style="width:80px"></td>
      <td><input class="cell num nums" value="${fmt(amount)}" readonly style="width:100px;font-weight:700;color:var(--navy)"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:110px"></td>
      <td><button class="rowbtn" onclick="delRow('land',${r.id})">✕</button></td>
    </tr>`;
  }).join('');
  const total = sumBy(state.land, landAmount);
  return `
  <div class="panel-head"><div><h2><span class="tag">1</span>Biểu đất</h2>
    <p>Danh sách thửa đất thu hồi và tiền bồi thường đất (Diện tích thu hồi × Đơn giá theo vị trí)</p></div>
    <div class="toolbar">${importBtn('land')}<button class="btn2 outline" onclick="addRow('land')">+ Thêm dòng</button><button class="btn2 gold" onclick="exportLandExcel()">📊 Xuất Excel</button></div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr>
      <th>STT</th><th>Chủ sử dụng</th><th>Năm sinh</th><th>Số CCCD</th><th>Tờ bản đồ</th><th>Số thửa</th>
      <th class="num">Diện tích (m²)</th><th class="num">DT thu hồi (m²)</th><th class="num">DT còn lại (m²)</th>
      <th>Loại đất</th><th>Vị trí</th><th class="num">Đơn giá (đ/m²)</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th>
    </tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="12">TỔNG TIỀN BỒI THƯỜNG ĐẤT</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div></div>
  <p class="note">Nạp Excel: tệp cần có các cột (không phân biệt hoa/thường) tương ứng: Chủ sử dụng/Họ tên, Năm sinh, Số CCCD, Tờ bản đồ, Số thửa, Diện tích, DT thu hồi, Loại đất, Vị trí, Ghi chú.</p>
  `;
}

/* ============= HỖ TRỢ CHUYỂN ĐỔI NGHỀ ============= */
function viewJob(){
  const rows = state.jobSupport.map((r,i)=>{
    const price = unitPriceFor(r.landType, r.pos);
    const amount = jobAmount(r);
    return `<tr data-table="jobSupport" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên" style="min-width:170px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><input class="cell num" data-f="areaTaken" value="${r.areaTaken}" style="width:90px"></td>
      <td><select class="cell" data-f="landType">${landTypeOptions(r.landType)}</select></td>
      <td><select class="cell" data-f="pos">${posOptions(r.pos)}</select></td>
      <td><input class="cell num nums" value="${fmt(price)}" readonly style="width:80px"></td>
      <td><select class="cell" data-f="rate" style="width:95px" title="Mức hỗ trợ (hệ số lần)">
        <option value="2" ${String(r.rate)==='2'?'selected':''}>2 lần</option>
        <option value="3" ${String(r.rate)==='3'?'selected':''}>3 lần</option>
      </select></td>
      <td><input class="cell num nums" value="${fmt(amount)}" readonly style="width:110px;font-weight:700;color:var(--navy)"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:120px"></td>
      <td><button class="rowbtn" onclick="delRow('jobSupport',${r.id})">✕</button></td>
    </tr>`;
  }).join('');
  const total = sumBy(state.jobSupport, jobAmount);
  return `
  <div class="panel-head"><div><h2><span class="tag">2</span>Hỗ trợ chuyển đổi nghề</h2>
    <p>Thành tiền = Diện tích thu hồi × Đơn giá vị trí × Mức hỗ trợ (hệ số lần theo văn bản của tỉnh)</p></div>
    <div class="toolbar">
      ${importBtn('jobSupport')}
      <button class="btn2 outline" onclick="copyFromLand('jobSupport')">⇩ Lấy dữ liệu từ Biểu đất</button>
      <button class="btn2 outline" onclick="addRow('jobSupport')">+ Thêm dòng</button>
      <button class="btn2 gold" onclick="exportJobExcel()">📊 Xuất Excel</button>
    </div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr>
      <th>STT</th><th>Chủ sử dụng</th><th>Năm sinh</th><th>Số CCCD</th><th class="num">DT thu hồi (m²)</th>
      <th>Loại đất</th><th>Vị trí</th><th class="num">Đơn giá (đ/m²)</th><th class="num">Mức hỗ trợ (lần)</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th>
    </tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="9">TỔNG HỖ TRỢ CHUYỂN ĐỔI NGHỀ</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div></div>
  `;
}

/* ============= HT THƯỞNG ============= */
function viewReward(){
  const rows = state.reward.map((r,i)=>{
    const remain = num(r.area)-num(r.areaTaken);
    const amount = rewardAmount(r);
    return `<tr data-table="reward" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên" style="min-width:170px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><input class="cell" data-f="mapSheet" value="${esc(r.mapSheet)}" style="width:60px"></td>
      <td><input class="cell" data-f="plot" value="${esc(r.plot)}" style="width:60px"></td>
      <td><input class="cell num" data-f="area" value="${r.area}" style="width:80px"></td>
      <td><input class="cell num" data-f="areaTaken" value="${r.areaTaken}" style="width:85px"></td>
      <td><input class="cell num nums" value="${remain}" readonly style="width:85px"></td>
      <td><select class="cell" data-f="landType">${landTypeOptions(r.landType)}</select></td>
      <td><select class="cell" data-f="pos">${posOptions(r.pos)}</select></td>
      <td><input class="cell num" data-f="unitReward" value="${r.unitReward}" style="width:90px" title="Mức thưởng (đ/m²)"></td>
      <td><input class="cell num nums" value="${fmt(amount)}" readonly style="width:110px;font-weight:700;color:var(--navy)"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:110px"></td>
      <td><button class="rowbtn" onclick="delRow('reward',${r.id})">✕</button></td>
    </tr>`;
  }).join('');
  const total = sumBy(state.reward, rewardAmount);
  return `
  <div class="panel-head"><div><h2><span class="tag">3</span>HT thưởng</h2>
    <p>Hỗ trợ thưởng bàn giao mặt bằng sớm/đúng tiến độ — Thành tiền = Diện tích thu hồi × Mức thưởng (đ/m²)</p></div>
    <div class="toolbar">
      ${importBtn('reward')}
      <button class="btn2 outline" onclick="copyFromLand('reward')">⇩ Lấy dữ liệu từ Biểu đất</button>
      <button class="btn2 outline" onclick="addRow('reward')">+ Thêm dòng</button>
      <button class="btn2 gold" onclick="exportRewardExcel()">📊 Xuất Excel</button>
    </div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr>
      <th>STT</th><th>Chủ sử dụng</th><th>Năm sinh</th><th>Số CCCD</th><th>Tờ bản đồ</th><th>Số thửa</th>
      <th class="num">Diện tích (m²)</th><th class="num">DT thu hồi (m²)</th><th class="num">DT còn lại (m²)</th>
      <th>Loại đất</th><th>Vị trí</th><th class="num">Mức thưởng (đ/m²)</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th>
    </tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="12">TỔNG HỖ TRỢ THƯỞNG</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div></div>
  `;
}

/* ============= HOA MÀU ============= */
function cropOptions(sel){ return `<option value=""></option>` + state.cropPrices.filter(c=>c.name).map(c=>`<option value="${esc(c.name)}" ${c.name===sel?'selected':''}>${esc(c.name)}</option>`).join(''); }
function viewCrops(){
  const rows = state.crops.map((r,i)=>{
    const price = cropPriceByName(r.cropName);
    const amount = cropAmount(r);
    return `<tr data-table="crops" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên" style="min-width:170px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><input class="cell" data-f="mapSheet" value="${esc(r.mapSheet)}" style="width:60px"></td>
      <td><input class="cell" data-f="plot" value="${esc(r.plot)}" style="width:60px"></td>
      <td><input class="cell num" data-f="areaTaken" value="${r.areaTaken}" style="width:90px" title="Diện tích / số lượng"></td>
      <td><select class="cell" data-f="landType">${landTypeOptions(r.landType)}</select></td>
      <td><select class="cell" data-f="cropName">${cropOptions(r.cropName)}</select></td>
      <td><input class="cell num nums" value="${fmt(price)}" readonly style="width:85px"></td>
      <td><input class="cell num nums" value="${fmt(amount)}" readonly style="width:110px;font-weight:700;color:var(--navy)"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:110px"></td>
      <td><button class="rowbtn" onclick="delRow('crops',${r.id})">✕</button></td>
    </tr>`;
  }).join('');
  const total = sumBy(state.crops, cropAmount);
  return `
  <div class="panel-head"><div><h2><span class="tag">4</span>Hoa màu</h2>
    <p>Bồi thường cây cối, hoa màu — Thành tiền = Diện tích/số lượng × Đơn giá (theo Bảng giá hoa màu)</p></div>
    <div class="toolbar">
      ${importBtn('crops')}
      <button class="btn2 outline" onclick="copyFromLand('crops')">⇩ Lấy dữ liệu từ Biểu đất (tên, năm sinh, CCCD, tờ bản đồ, số thửa, DT thu hồi, loại đất)</button>
      <button class="btn2 outline" onclick="addRow('crops')">+ Thêm dòng</button>
      <button class="btn2 gold" onclick="exportCropsExcel()">📊 Xuất Excel</button>
    </div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr>
      <th>STT</th><th>Chủ sử dụng</th><th>Năm sinh</th><th>Số CCCD</th><th>Tờ bản đồ</th><th>Số thửa</th>
      <th class="num">DT / Số lượng</th><th>Loại đất</th><th>Loại cây, hoa màu</th><th class="num">Đơn giá (đ)</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th>
    </tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="9">TỔNG BỒI THƯỜNG HOA MÀU</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div></div>
  <p class="note">Thêm loại cây và đơn giá tại biểu "Bảng giá hoa màu" bên dưới trước — sau đó chọn loại cây tương ứng tại đây.</p>
  `;
}

/* ============= BIỂU VKT (VẬT KIẾN TRÚC) ============= */
function viewVkt(){
  const rows = state.vkt.map((r,i)=>{
    const amount = vktAmount(r);
    return `<tr data-table="vkt" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên chủ sở hữu" style="min-width:170px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><input class="cell" data-f="workName" value="${esc(r.workName)}" placeholder="Tên công trình / hạng mục VKT" style="width:180px"></td>
      <td><input class="cell" data-f="unit" value="${esc(r.unit)}" style="width:80px" placeholder="m2/md/cái"></td>
      <td><input class="cell num" data-f="qty" value="${r.qty}" style="width:80px"></td>
      <td><input class="cell num" data-f="price" value="${r.price}" style="width:100px"></td>
      <td><input class="cell num" data-f="heso" value="${r.heso===undefined||r.heso===''?1:r.heso}" style="width:70px" title="Hệ số điều chỉnh (VD chất lượng còn lại, hệ số khu vực...)"></td>
      <td><input class="cell num nums" value="${fmt(amount)}" readonly style="width:110px;font-weight:700;color:var(--navy)"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:110px"></td>
      <td><button class="rowbtn" onclick="delRow('vkt',${r.id})">✕</button></td>
    </tr>`;
  }).join('');
  const total = sumBy(state.vkt, vktAmount);
  return `
  <div class="panel-head"><div><h2><span class="tag">5</span>Biểu VKT (vật kiến trúc, công trình trên đất)</h2>
    <p>Bồi thường nhà, công trình, vật kiến trúc — Thành tiền = Khối lượng × Đơn giá × Hệ số</p></div>
    <div class="toolbar">${importBtn('vkt')}<button class="btn2 outline" onclick="addRow('vkt')">+ Thêm dòng</button><button class="btn2 gold" onclick="exportVktExcel()">📊 Xuất Excel</button></div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr>
      <th>STT</th><th>Chủ sở hữu</th><th>Năm sinh</th><th>Số CCCD</th><th>Tên công trình</th>
      <th>Đơn vị tính</th><th class="num">Khối lượng</th><th class="num">Đơn giá (đ)</th><th class="num">Hệ số</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th>
    </tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="9">TỔNG BỒI THƯỜNG VẬT KIẾN TRÚC</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div></div>
  <p class="note">Hệ số dùng để điều chỉnh theo tỷ lệ chất lượng còn lại, hệ số khu vực... theo quy định hiện hành (mặc định = 1 nếu không điều chỉnh).</p>
  `;
}

/* ============= ĐO VẼ BẢN ĐỒ (DỰ TOÁN LẬP/CHỈNH LÝ BẢN ĐỒ ĐỊA CHÍNH) ============= */
function viewMapSurvey(){
  const { amt, calc, sp, pc, cong, tang, tong } = computeMapSurveyAmounts();
  const rows = state.mapSurvey.map((r,i)=>{
    const isLeaf = r.leaf;
    const amount = amt[i];
    const indent = 14 * r.level;
    const rowStyle = !isLeaf ? `font-weight:700;${r.level===0?'text-transform:uppercase;':''}background:${r.level===0?'#eef1f5':'#f6f4ee'};` : '';
    const nameField = isLeaf
      ? `<input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Nội dung công việc" style="padding-left:${indent}px;min-width:150px">`
      : `<input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Tên hạng mục" style="padding-left:${indent}px;font-weight:700;min-width:170px">`;
    const aggStyle = !isLeaf ? 'font-weight:700;' : '';
    return `<tr data-table="mapSurvey" data-id="${r.id}" style="${rowStyle}">
      <td><input class="cell" data-f="code" value="${esc(r.code)}" style="width:44px;text-align:center;font-weight:700"></td>
      <td>${nameField}</td>
      <td>${isLeaf ? `<input class="cell" data-f="unit" value="${esc(r.unit)}" style="width:64px">` : ''}</td>
      <td>${isLeaf ? `<input class="cell num" data-f="qty" value="${r.qty}" style="width:60px">` : ''}</td>
      <td>${isLeaf ? `<input class="cell num" data-f="difficulty" value="${esc(r.difficulty)}" style="width:50px">` : ''}</td>
      <td>${isLeaf ? `<input class="cell num" data-f="unitPrice" value="${r.unitPrice}" style="width:90px">` : `<span class="num nums" style="${aggStyle}">${fmt(sp[i])}</span>`}</td>
      <td>${isLeaf ? `<input class="cell num" data-f="zoneAllow" value="${r.zoneAllow}" style="width:90px">` : `<span class="num nums" style="${aggStyle}">${fmt(pc[i])}</span>`}</td>
      <td class="num nums" style="${aggStyle}">${fmt(cong[i])}</td>
      <td>${isLeaf ? `<input class="cell num" data-f="wageIncrease" value="${r.wageIncrease}" style="width:90px">` : `<span class="num nums" style="${aggStyle}">${fmt(tang[i])}</span>`}</td>
      <td class="num nums" style="${aggStyle}">${fmt(tong[i])}</td>
      <td class="num nums" style="${!isLeaf?'font-weight:700;color:var(--navy)':''}">${fmt(amount)}</td>
      <td>${isLeaf ? `<input class="cell" data-f="note" value="${esc(r.note)}" style="width:110px">` : ''}</td>
      <td style="white-space:nowrap">
        ${!isLeaf ? `<button class="rowbtn" title="Thêm dòng con" onclick="addMapChild(${r.id})" style="color:var(--navy);border-color:#cfd8e2">+</button>` : `<button class="rowbtn" title="Thêm dòng" onclick="addMapSibling(${r.id})" style="color:var(--navy);border-color:#cfd8e2">+</button>`}
        <button class="rowbtn" title="Xoá" onclick="delMapRow(${r.id})">✕</button>
      </td>
    </tr>`;
  }).join('');
  const B = mapSurveyTotal(), C = mapSurveyVatAmount(), T = mapSurveyGrandTotal();
  return `
  <div class="panel-head"><div><h2><span class="tag">10</span>Dự toán đo đạc, lập/chỉnh lý bản đồ địa chính</h2>
    <p>Chi phí đo vẽ, chỉnh lý bản đồ trích đo thu hồi đất và cắm mốc GPMB — Thành tiền dòng chi tiết = Tổng cộng đơn giá × Khối lượng; các dòng mục lớn tự cộng từ các dòng con bên dưới</p></div>
    <div class="toolbar"><button class="btn2 outline" onclick="addMapSection()">+ Thêm hạng mục lớn</button><button class="btn2 gold" onclick="exportMapSurveyExcel()">📊 Xuất Excel</button></div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr>
      <th>TT</th><th>Nội dung công việc</th><th>ĐVT</th><th class="num">Khối lượng</th><th class="num">Khó khăn</th>
      <th class="num">Đơn giá sản phẩm</th><th class="num">PC khu vực 0,7</th><th class="num">Cộng đơn giá SP</th>
      <th class="num">Lương cơ sở từ (hệ số 0,683)</th><th class="num">Tổng cộng đơn giá</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th>
    </tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="10">B. CỘNG (I+II)</td><td class="num nums">${fmt(B)}</td><td colspan="2"></td></tr>
      <tr><td colspan="10">C. Thuế VAT (<input class="cell num" style="width:44px;display:inline-block" value="${num(state.mapSurveyVat)}" onchange="state.mapSurveyVat=this.value;tinhToan()">%)</td><td class="num nums">${fmt(C)}</td><td colspan="2"></td></tr>
      <tr class="total-row"><td colspan="10">TỔNG CỘNG = B + C</td><td class="num nums" style="color:var(--red)">${fmt(T)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div></div>
  <p class="note">Cấu trúc mặc định gồm: <b>I</b> (chi phí chỉnh lý bản đồ, gồm mục 1 chỉnh lý và mục 2 kiểm tra nghiệm thu, mỗi mục có dòng Ngoại nghiệp/Nội nghiệp) và <b>II</b> (cắm mốc giải phóng mặt bằng theo cấp địa hình). Dùng nút "+" trên mỗi dòng để thêm dòng con/dòng cùng cấp, nút "✕" để xoá dòng (xoá luôn các dòng con bên dưới nếu có). Sau khi sửa số liệu, bấm ra ngoài ô hoặc bấm nút TÍNH TOÁN để cập nhật các dòng tổng.</p>
  `;
}

/* ============= HT ỔN ĐỊNH ĐỜI SỐNG / SẢN XUẤT / MỒ MẢ ============= */
function pctOptions(sel){ return LAND_PCT_OPTIONS.map(p=>`<option value="${p}" ${p===sel?'selected':''}>${p}</option>`).join(''); }
function graveUnitOptions(sel){ return ['ngôi','hộ'].map(u=>`<option value="${u}" ${u===sel?'selected':''}>${u}</option>`).join(''); }

/* --- 6.1 Hỗ trợ ổn định đời sống = Giá gạo × Số kg hỗ trợ × Số tháng × Số khẩu --- */
function lifeSupportTable(){
  const list = otherSupportRows('life');
  const rows = list.map((r,i)=>`
    <tr data-table="otherSupport" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên chủ hộ" style="min-width:160px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><select class="cell" data-f="landPct" style="width:90px">${pctOptions(r.landPct)}</select></td>
      <td><input class="cell num" data-f="ricePrice" value="${r.ricePrice}" style="width:90px" title="Giá gạo (đ/kg)"></td>
      <td><input class="cell num" data-f="riceKg" value="${r.riceKg}" style="width:70px" title="Số kg gạo hỗ trợ/khẩu/tháng"></td>
      <td><input class="cell num" data-f="months" value="${r.months}" style="width:60px" title="Số tháng hỗ trợ"></td>
      <td><input class="cell num" data-f="persons" value="${r.persons}" style="width:60px" title="Số khẩu"></td>
      <td><input class="cell num os-amount" value="${fmt(otherSupportAmount(r))}" readonly style="width:110px"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:100px"></td>
      <td><button class="rowbtn" onclick="delRow('otherSupport',${r.id})">✕</button></td>
    </tr>`).join('');
  const total = sumBy(list, otherSupportAmount);
  return `
  <div class="card"><div class="cardhead">${OTHER_SUPPORT_LABELS.life}
    <div class="toolbar">
      <button class="btn2 outline" onclick="copyFromLandToOtherSupport('life')">⬇ Lấy dữ liệu từ Biểu đất</button>
      <button class="btn2 outline" onclick="addOtherSupportRow('life')">+ Thêm dòng</button>
      <button class="btn2 gold" onclick="exportOtherSupportExcel('life')">📊 Xuất Excel</button>
    </div></div>
    <div class="cardbody"><div class="table-wrap"><table>
    <thead><tr><th>STT</th><th>Họ tên</th><th>Năm sinh</th><th>Số CCCD</th><th>Thu hồi đất</th>
      <th class="num">Giá gạo (đ/kg)</th><th class="num">Số kg HT</th><th class="num">Số tháng</th><th class="num">Số khẩu</th>
      <th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th></tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="9">TỔNG ${OTHER_SUPPORT_LABELS.life.toUpperCase()}</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div>
  <p class="note">Thành tiền = Giá gạo × Số kg hỗ trợ × Số tháng × Số khẩu. Cột "Thu hồi đất" (từ Biểu đất: &lt;30% / 30-70% / &gt;70% diện tích đất nông nghiệp bị thu hồi) chỉ mang tính tham chiếu để xác định số tháng hỗ trợ theo quy định hiện hành — vui lòng đối chiếu quy định của tỉnh để nhập đúng "Số tháng".</p>
  </div></div>`;
}

/* --- 6.2 Hỗ trợ ổn định sản xuất: diện tích thu hồi của hộ ≥ 1.000 m² thì hỗ trợ 11.000.000 đ --- */
function productionSupportTable(){
  const list = otherSupportRows('production');
  const rows = list.map((r,i)=>`
    <tr data-table="otherSupport" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên chủ hộ" style="min-width:160px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><input class="cell num" data-f="areaTaken" value="${r.areaTaken}" style="width:100px" title="Tổng diện tích thu hồi của hộ (m²)"></td>
      <td><input class="cell os-rule" value="${num(r.areaTaken)>=PRODUCTION_SUPPORT_THRESHOLD?'Đủ ĐK (≥1.000 m²)':'Chưa đủ ĐK (<1.000 m²)'}" readonly style="width:150px"></td>
      <td><input class="cell num os-amount" value="${fmt(otherSupportAmount(r))}" readonly style="width:110px"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:110px"></td>
      <td><button class="rowbtn" onclick="delRow('otherSupport',${r.id})">✕</button></td>
    </tr>`).join('');
  const total = sumBy(list, otherSupportAmount);
  return `
  <div class="card"><div class="cardhead">${OTHER_SUPPORT_LABELS.production}
    <div class="toolbar">
      <button class="btn2 outline" onclick="copyFromLandToOtherSupport('production')">⬇ Lấy dữ liệu từ Biểu đất</button>
      <button class="btn2 outline" onclick="addOtherSupportRow('production')">+ Thêm dòng</button>
      <button class="btn2 gold" onclick="exportOtherSupportExcel('production')">📊 Xuất Excel</button>
    </div></div>
    <div class="cardbody"><div class="table-wrap"><table>
    <thead><tr><th>STT</th><th>Họ tên</th><th>Năm sinh</th><th>Số CCCD</th><th class="num">Diện tích thu hồi (m²)</th>
      <th>Điều kiện áp dụng</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th></tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="6">TỔNG ${OTHER_SUPPORT_LABELS.production.toUpperCase()}</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div>
  <p class="note">Diện tích thu hồi lấy theo tổng diện tích thu hồi của hộ tại Biểu đất. Hộ có diện tích thu hồi từ ${fmt(PRODUCTION_SUPPORT_THRESHOLD)} m² trở lên: hỗ trợ ${fmt(PRODUCTION_SUPPORT_AMOUNT)} đ/hộ; dưới mức này tạm tính = 0 đ — cần đối chiếu quy định hiện hành nếu địa phương có thêm mức hỗ trợ theo tỷ lệ diện tích.</p>
  </div></div>`;
}

/* --- 6.3 Hỗ trợ di chuyển mồ mả = Số ngôi (hoặc hộ) × Đơn giá --- */
function graveSupportTable(){
  const list = otherSupportRows('grave');
  const rows = list.map((r,i)=>`
    <tr data-table="otherSupport" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Họ tên chủ hộ" style="min-width:160px"></td>
      <td><input class="cell num" data-f="byear" value="${esc(r.byear)}" style="width:70px"></td>
      <td><input class="cell" data-f="cccd" value="${esc(r.cccd)}" style="width:110px"></td>
      <td><input class="cell" data-f="content" value="${esc(r.content)}" placeholder="Nội dung" style="min-width:160px"></td>
      <td><select class="cell" data-f="unit" style="width:70px">${graveUnitOptions(r.unit)}</select></td>
      <td><input class="cell num" data-f="qty" value="${r.qty}" style="width:70px" title="Số ngôi / số hộ"></td>
      <td><input class="cell num" data-f="price" value="${r.price}" style="width:100px" title="Đơn giá (đ)"></td>
      <td><input class="cell num os-amount" value="${fmt(otherSupportAmount(r))}" readonly style="width:110px"></td>
      <td><input class="cell" data-f="note" value="${esc(r.note)}" style="width:100px"></td>
      <td><button class="rowbtn" onclick="delRow('otherSupport',${r.id})">✕</button></td>
    </tr>`).join('');
  const total = sumBy(list, otherSupportAmount);
  return `
  <div class="card"><div class="cardhead">${OTHER_SUPPORT_LABELS.grave}
    <div class="toolbar">
      <button class="btn2 outline" onclick="copyFromLandToOtherSupport('grave')">⬇ Lấy dữ liệu từ Biểu đất</button>
      <button class="btn2 outline" onclick="addOtherSupportRow('grave')">+ Thêm dòng</button>
      <button class="btn2 gold" onclick="exportOtherSupportExcel('grave')">📊 Xuất Excel</button>
    </div></div>
    <div class="cardbody"><div class="table-wrap"><table>
    <thead><tr><th>STT</th><th>Họ tên</th><th>Năm sinh</th><th>Số CCCD</th><th>Nội dung</th><th>ĐVT</th>
      <th class="num">Số lượng</th><th class="num">Đơn giá (đ)</th><th class="num">Thành tiền (đ)</th><th>Ghi chú</th><th></th></tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="7">TỔNG ${OTHER_SUPPORT_LABELS.grave.toUpperCase()}</td><td class="num nums">${fmt(total)}</td><td colspan="2"></td></tr>
    </tbody>
  </table></div>
  <p class="note">Thành tiền = Số lượng (ngôi/hộ) × Đơn giá.</p>
  </div></div>`;
}

function viewOtherSupport(){
  return `
  <div class="panel-head"><div><h2><span class="tag">6</span>Hỗ trợ ổn định đời sống / sản xuất / mồ mả</h2>
    <p>Dùng nút "⬇ Lấy dữ liệu từ Biểu đất" để lấy Họ tên, Năm sinh, Số CCCD (và diện tích/% thu hồi tương ứng) từ Biểu đất sang từng biểu bên dưới, sau đó nhập bổ sung các thông số còn lại — số tiền được tính tự động và gộp theo Họ tên + Số CCCD vào Biểu tổng theo hộ</p></div></div>
  ${lifeSupportTable()}
  ${productionSupportTable()}
  ${graveSupportTable()}
  `;
}

/* ============= BẢNG GIÁ ĐẤT ============= */
function viewLandPrice(){
  const rows = state.landPrices.map((r,i)=>`
    <tr data-table="landPrices" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Tên loại đất"></td>
      <td><input class="cell" data-f="code" value="${esc(r.code)}" style="width:80px;font-weight:700"></td>
      <td><input class="cell num" data-f="p1" value="${r.p1}" style="width:100px"></td>
      <td><input class="cell num" data-f="p2" value="${r.p2}" style="width:100px"></td>
      <td><input class="cell num" data-f="p3" value="${r.p3}" style="width:100px"></td>
      <td><input class="cell num" data-f="p4" value="${r.p4}" style="width:100px"></td>
      <td><button class="rowbtn" onclick="delRow('landPrices',${r.id})">✕</button></td>
    </tr>`).join('');
  return `
  <div class="panel-head"><div><h2><span class="tag">7</span>Bảng giá đất</h2>
    <p>Đơn giá đất (đ/m²) theo loại đất và vị trí — dùng để tính "Biểu đất", "Hỗ trợ chuyển đổi nghề"</p></div>
    <div class="toolbar">${importBtn('landPrices')}<button class="btn2 outline" onclick="addRow('landPrices')">+ Thêm loại đất</button><button class="btn2 gold" onclick="exportLandPriceExcel()">📊 Xuất Excel</button></div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr><th>STT</th><th>Loại đất</th><th>Mã đất</th><th class="num">Vị trí 1</th><th class="num">Vị trí 2</th><th class="num">Vị trí 3</th><th class="num">Vị trí 4</th><th></th></tr></thead>
    <tbody>${rows}</tbody>
  </table></div></div>
  `;
}

/* ============= BẢNG GIÁ HOA MÀU ============= */
function viewCropPrice(){
  const rows = state.cropPrices.map((r,i)=>`
    <tr data-table="cropPrices" data-id="${r.id}">
      <td class="ctr nums">${i+1}</td>
      <td><input class="cell" data-f="name" value="${esc(r.name)}" placeholder="Tên cây cối"></td>
      <td><input class="cell" data-f="unit" value="${esc(r.unit)}" style="width:110px" placeholder="cây / m² / khóm"></td>
      <td><input class="cell num" data-f="price" value="${r.price}" style="width:120px"></td>
      <td><button class="rowbtn" onclick="delRow('cropPrices',${r.id})">✕</button></td>
    </tr>`).join('');
  return `
  <div class="panel-head"><div><h2><span class="tag">8</span>Bảng giá hoa màu</h2>
    <p>Đơn giá cây cối, hoa màu — dùng để tính biểu "Hoa màu"</p></div>
    <div class="toolbar">${importBtn('cropPrices')}<button class="btn2 outline" onclick="addRow('cropPrices')">+ Thêm loại cây</button><button class="btn2 gold" onclick="exportCropPriceExcel()">📊 Xuất Excel</button></div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr><th>STT</th><th>Tên cây cối</th><th>Đơn vị tính</th><th class="num">Đơn giá (đ)</th><th></th></tr></thead>
    <tbody>${rows}</tbody>
  </table></div></div>
  `;
}

/* ============= CHẤM CÔNG CÔNG VIỆC ============= */
function viewStaff(){
  const rows = state.staffCost.map(r=>{
    if(r.header){ return `<tr><td colspan="6" style="background:#eef1f5;font-weight:700;color:var(--navy);padding-top:9px;padding-bottom:9px;">${r.section}. ${esc(r.desc)}</td></tr>`; }
    const amount = staffAmount(r);
    return `<tr data-table="staffCost" data-id="${r.id}">
      <td class="num nums" style="width:30px">${r.code}</td>
      <td>${esc(r.desc)}</td>
      <td style="width:90px">${esc(r.unit)}</td>
      <td class="num"><input class="cell num" data-f="rate" value="${r.rate}" style="width:100px"></td>
      <td class="num"><input class="cell num" data-f="days" value="${r.days}" style="width:80px" title="Số người-ngày công"></td>
      <td class="num nums" style="width:120px;font-weight:700;color:var(--navy)">${fmt(amount)}</td>
    </tr>`;
  }).join('');
  const total = sumBy(state.staffCost, staffAmount);
  return `
  <div class="panel-head"><div><h2><span class="tag">9</span>Chấm công công việc</h2>
    <p>Chi phí tổ chức thực hiện bồi thường, hỗ trợ, tái định cư và cưỡng chế thu hồi đất (QĐ 05/QĐ-UBND, 17/01/2026, tỉnh Tuyên Quang)</p></div>
    <div class="toolbar"><button class="btn2 outline" onclick="addStaffRow()">+ Thêm khoản chi</button><button class="btn2 gold" onclick="exportStaffExcel()">📊 Xuất Excel</button></div>
  </div>
  <div class="card"><div class="table-wrap"><table>
    <thead><tr><th>Mục</th><th>Nội dung chi</th><th>Đơn vị tính</th><th class="num">Mức chi (đ)</th><th class="num">Số ngày công</th><th class="num">Thành tiền (đ)</th></tr></thead>
    <tbody>${rows}
      <tr class="total-row"><td colspan="5">TỔNG CHI PHÍ TỔ CHỨC THỰC HIỆN</td><td class="num nums">${fmt(total)}</td></tr>
    </tbody>
  </table></div></div>
  <p class="note">Các khoản "thanh toán theo thực tế" cần chứng từ, hóa đơn hợp pháp — sửa mức chi nếu văn bản áp dụng có thay đổi.</p>
  `;
}
function addStaffRow(){ state.staffCost.push({ id:newId(), section:'', code:'+', desc:'Khoản chi mới', unit:'người/ngày', rate:0, days:0 }); tinhToan(); }

/* ============= BIỂU TỔNG THEO HỘ ============= */
function viewHousehold(){
  const owners = buildOwners();
  const totalStaff = sumBy(state.staffCost, staffAmount);
  const totalMapSurvey = mapSurveyGrandTotal();
  const A = sumBy(owners, o=>o.mainTotal);
  const B = totalStaff;
  const C = totalMapSurvey;
  const rows = owners.map((o,i)=>`
    <tr>
      <td class="ctr nums">${i+1}</td>
      <td>${escHtml(o.name)}</td>
      <td class="ctr nums">${escHtml(o.byear)}</td>
      <td class="ctr">${escHtml(o.cccd)}</td>
      <td class="num nums">${fmtOrDash(o.totalLand)}</td>
      <td class="num nums">${fmtOrDash(o.totalJob)}</td>
      <td class="num nums">${fmtOrDash(o.totalLife)}</td>
      <td class="num nums">${fmtOrDash(o.totalProduction)}</td>
      <td class="num nums">${fmtOrDash(o.totalCrop)}</td>
      <td class="num nums">${fmtOrDash(o.totalVkt)}</td>
      <td class="num nums">${fmtOrDash(o.totalGrave)}</td>
      <td class="num nums" style="font-weight:700;color:var(--navy)">${fmt(o.mainTotal)}</td>
      <td></td>
    </tr>`).join('');
  const d = state.docInfo;
  return `
  <div class="panel-head"><div><h2><span class="tag">11</span>Biểu tổng theo hộ</h2>
    <p>Biểu tổng hợp kinh phí bồi thường, hỗ trợ, tái định cư theo từng chủ sử dụng — mỗi người/hộ 1 dòng, số liệu gộp tự động theo Họ tên + Số CCCD</p></div>
    <div class="toolbar"><button class="btn2 gold" onclick="exportHouseholdExcel()">📊 Xuất Excel</button><button class="btn2 outline" onclick="exportHouseholdWord()">📄 Xuất Word</button></div>
  </div>
  <div class="card"><div class="cardbody">
    <div class="formgrid" style="margin-bottom:6px;">
      <div class="f"><label>Cơ quan / Hội đồng (dòng 1-2 góc trái)</label><input value="${esc(d.org)}" oninput="state.docInfo.org=this.value"></div>
      <div class="f"><label>Hội đồng BT&amp;GPMB (dòng 2 góc trái)</label><input value="${esc(d.boardName)}" oninput="state.docInfo.boardName=this.value"></div>
      <div class="f"><label>Số quyết định kèm theo</label><input value="${esc(d.decisionNo)}" oninput="state.docInfo.decisionNo=this.value" placeholder="VD: 45/QĐ-UBND"></div>
      <div class="f"><label>Ngày ban hành quyết định</label><input value="${esc(d.decisionDate)}" oninput="state.docInfo.decisionDate=this.value" placeholder="VD: ngày 05 tháng 8 năm 2026"></div>
    </div>
  </div></div>
  <div class="card" style="overflow:hidden;">
    <div style="padding:14px 16px 0;">
      <table style="border:none;width:100%;font-size:12px;margin-bottom:6px;">
        <tr>
          <td style="border:none;text-align:center;font-weight:700;width:50%;">${escHtml(d.org||'ỦY BAN NHÂN DÂN XÃ .....................')}<br>${escHtml(d.boardName||'HỘI ĐỒNG BỒI THƯỜNG - GPMB')}</td>
          <td style="border:none;text-align:center;font-weight:700;width:50%;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM<br><span style="font-weight:400;">Độc lập - Tự do - Hạnh phúc</span></td>
        </tr>
      </table>
      <h2 style="text-align:center;margin:6px 0 0;color:var(--navy);font-size:15px;">BIỂU TỔNG HỢP KINH PHÍ BỒI THƯỜNG, ĐẤT, HỖ TRỢ, TÁI ĐỊNH CƯ</h2>
      <h3 style="text-align:center;margin:2px 0 6px;color:var(--navy);font-size:13.5px;">THỰC HIỆN DỰ ÁN${state.project.name?': '+escHtml(state.project.name):''}</h3>
      <p style="text-align:center;font-style:italic;margin:0 0 10px;font-size:12px;">(Kèm theo Quyết định số: ${escHtml(d.decisionNo||'..... /QĐ-UBND')} ${escHtml(d.decisionDate||'ngày ..... tháng ..... năm .....')} của ${escHtml(d.org||'UBND .....................')})</p>
      <p style="text-align:right;margin:0 0 8px;font-size:11.5px;color:var(--ink-soft);">ĐVT: vnđ</p>
    </div>
    <div class="table-wrap"><table>
    <thead><tr>
      <th rowspan="2">STT</th><th rowspan="2">Tên chủ sử dụng</th><th rowspan="2">Năm sinh</th><th rowspan="2">Số căn cước</th>
      <th class="num" rowspan="2">Về đất</th><th class="num" rowspan="2">HT chuyển đổi nghề TKVL</th><th class="num" rowspan="2">HT ổn định đời sống</th>
      <th class="num" rowspan="2">Hỗ trợ ổn định sản xuất</th><th class="num" rowspan="2">Cây trồng vật nuôi</th><th class="num" rowspan="2">Vật kiến trúc</th>
      <th class="num" rowspan="2">Mồ mả</th><th class="num" rowspan="2">Tổng</th><th rowspan="2">Ghi chú</th>
    </tr></thead>
    <tbody>
      <tr style="background:#f6f4ee;font-weight:700;color:var(--ink-soft);font-size:11px;">
        <td>(1)</td><td>(2)</td><td>(3)</td><td>(4)</td><td class="num">(5)</td><td class="num">(6)</td><td class="num">(7)</td>
        <td class="num">(8)</td><td class="num">(9)</td><td class="num">(10)</td><td class="num">(11)</td><td class="num">(12=5+..+11)</td><td>(13)</td>
      </tr>
      ${rows}
      <tr class="total-row"><td class="sign-col">A</td><td colspan="10">Kinh phí người sử dụng đất</td><td class="num nums">${fmt(A)}</td><td style="font-size:11px;color:var(--ink-soft);">= Tổng</td></tr>
      <tr class="total-row"><td class="sign-col">B</td><td colspan="10">Kinh phí tổ chức thực hiện BTGPMB</td><td class="num nums">${fmt(B)}</td><td style="font-size:11px;color:var(--ink-soft);">= biểu chấm công công việc</td></tr>
      <tr class="total-row"><td class="sign-col">C</td><td colspan="10">Kinh phí công tác đo vẽ bản đồ địa chính</td><td class="num nums">${fmt(C)}</td><td style="font-size:11px;color:var(--ink-soft);">= table đo vẽ bản đồ</td></tr>
      <tr class="grand-row"><td class="sign-col"></td><td colspan="10">TỔNG KINH PHÍ (A+B+C)</td><td class="num nums grand-amount">${fmt(A+B+C)}</td><td style="font-size:11px;color:var(--ink-soft);">=A+B+C</td></tr>
    </tbody>
  </table></div></div>
  <p class="note">Cột "Về đất" lấy từ Biểu đất; "HT chuyển đổi nghề TKVL" từ biểu Hỗ trợ chuyển đổi nghề; "HT ổn định đời sống/sản xuất" và "Mồ mả" từ biểu HT đời sống/SX/mồ mả; "Cây trồng vật nuôi" từ biểu Hoa màu; "Vật kiến trúc" từ Biểu VKT. Việc gộp dữ liệu theo hộ dựa trên cặp "Họ tên + Số CCCD" giống hệt nhau ở các biểu — vui lòng nhập đầy đủ, chính xác Số CCCD để tránh gộp nhầm hai người trùng tên.</p>
  `;
}

/* ============= XUẤT VĂN BẢN ============= */
function ownerSelectOptions(){
  return buildOwners().map(o=>`<option value="${esc(o.key)}">${esc(o.name)}${o.cccd?' - '+esc(o.cccd):''}</option>`).join('');
}
function viewExport(){
  return `
  <div class="panel-head"><div><h2><span class="tag">12</span>Xuất văn bản</h2>
    <p>Xuất các biểu, phiếu và văn bản hành chính liên quan sang định dạng Word (.doc) / Excel để in ấn, trình ký</p></div>
  </div>

  <div class="card">
    <div class="cardhead">10.1 Tổng hợp diện tích &amp; kinh phí theo loại đất</div>
    <div class="cardbody">
      <p style="font-size:12.5px;color:var(--ink-soft);margin:0 0 10px;">Gộp toàn bộ "Biểu đất" theo từng mã loại đất (VD: HNK = tổng diện tích + tổng tiền của tất cả các thửa loại HNK...) rồi điền vào bảng Word.</p>
      <button class="btn2 outline" onclick="exportLandTypeSummaryWord()">📄 Xuất Word</button>
    </div>
  </div>

  <div class="card">
    <div class="cardhead">10.2 In phiếu bồi thường, hỗ trợ theo hộ (mẫu "Bảng thanh toán kinh phí bồi thường")</div>
    <div class="cardbody">
      <div class="formgrid">
        <div class="f"><label>Hội đồng bồi thường</label><input value="${esc(state.docInfo.boardName)}" oninput="state.docInfo.boardName=this.value"></div>
        <div class="f"><label>Số phiếu (VD: 06/TTKP-BT)</label><input value="${esc(state.docInfo.slipNo)}" oninput="state.docInfo.slipNo=this.value"></div>
        <div class="f"><label>Ngày lập phiếu (VD: ngày 05 tháng 8 năm 2026)</label><input value="${esc(state.docInfo.slipDate)}" oninput="state.docInfo.slipDate=this.value"></div>
        <div class="f"><label>Đơn vị chủ đầu tư</label><input value="${esc(state.docInfo.investorLabel)}" oninput="state.docInfo.investorLabel=this.value"></div>
        <div class="f"><label>Chọn hộ / chủ sử dụng</label>
          <select id="ownerPick">${ownerSelectOptions()}</select>
        </div>
      </div>
      <div class="toolbar">
        <button class="btn2 outline" onclick="exportOneSlip()">📄 In phiếu (hộ đã chọn)</button>
        <button class="btn2 outline" onclick="exportAllSlips()">📄 Xuất tất cả phiếu (mỗi hộ 1 trang)</button>
      </div>
      <p class="note">Mỗi hộ chỉ xuất hiện tên 1 lần trên phiếu, kèm danh sách đầy đủ các thửa đất / khoản hỗ trợ của hộ đó. Phiếu xuất theo mẫu "Bảng thanh toán kinh phí bồi thường" — mục nào không có số liệu sẽ hiển thị dấu "-".</p>
    </div>
  </div>

  <div class="card">
    <div class="cardhead">10.3 Biểu 3B — Tổng hợp dự toán kinh phí (theo mẫu Sở Tài chính)</div>
    <div class="cardbody">
      <div class="toolbar">
        <button class="btn2 outline" onclick="export3BWord()">📄 Xuất Word</button>
        <button class="btn2 gold" onclick="export3BExcel()">📊 Xuất Excel</button>
      </div>
      <p class="note">Biểu dựng theo cấu trúc phổ biến của Biểu 3B (Sở Tài chính) — vui lòng đối chiếu, chỉnh số mục/nội dung theo mẫu hiện hành của địa phương trước khi trình ký chính thức.</p>
    </div>
  </div>

  <div class="card">
    <div class="cardhead">10.4 Thông tin văn bản hành chính</div>
    <div class="cardbody">
      <div class="formgrid">
        <div class="f"><label>Cơ quan ban hành</label><input id="di-org" value="${esc(state.docInfo.org)}" oninput="state.docInfo.org=this.value"></div>
        <div class="f"><label>Địa danh ghi ngày tháng</label><input id="di-place" value="${esc(state.docInfo.place)}" oninput="state.docInfo.place=this.value"></div>
        <div class="f"><label>Lý do thu hồi đất</label><input id="di-reason" value="${esc(state.docInfo.reason)}" oninput="state.docInfo.reason=this.value"></div>
        <div class="f"><label>Chức vụ người ký</label><input id="di-signertitle" value="${esc(state.docInfo.signerTitle)}" oninput="state.docInfo.signerTitle=this.value"></div>
        <div class="f"><label>Họ tên người ký</label><input id="di-signername" value="${esc(state.docInfo.signerName)}" oninput="state.docInfo.signerName=this.value"></div>
      </div>
    </div>
  </div>

  <div class="card">
    <div class="cardhead">10.5 Thông báo thu hồi đất (theo Nghị định 151/2025/NĐ-CP)</div>
    <div class="cardbody">
      <div class="formgrid">
        <div class="f"><label>Số thông báo</label><input id="di-noticeno" value="${esc(state.docInfo.noticeNo)}" oninput="state.docInfo.noticeNo=this.value" placeholder="VD: 12/TB-UBND"></div>
        <div class="f"><label>Ngày ban hành</label><input id="di-noticedate" value="${esc(state.docInfo.noticeDate)}" oninput="state.docInfo.noticeDate=this.value" placeholder="VD: 29/07/2026"></div>
      </div>
      <button class="btn2 outline" onclick="exportNoticeWord()">📄 Xuất Word</button>
    </div>
  </div>

  <div class="card">
    <div class="cardhead">10.6 Quyết định (thu hồi đất / phê duyệt phương án bồi thường, hỗ trợ) theo Nghị định 151/2025/NĐ-CP</div>
    <div class="cardbody">
      <div class="formgrid">
        <div class="f"><label>Số quyết định</label><input id="di-decno" value="${esc(state.docInfo.decisionNo)}" oninput="state.docInfo.decisionNo=this.value" placeholder="VD: 45/QĐ-UBND"></div>
        <div class="f"><label>Ngày ban hành</label><input id="di-decdate" value="${esc(state.docInfo.decisionDate)}" oninput="state.docInfo.decisionDate=this.value" placeholder="VD: 29/07/2026"></div>
      </div>
      <button class="btn2 outline" onclick="exportDecisionWord()">📄 Xuất Word</button>
    </div>
  </div>
  `;
}

/* ===================== EVENTS / CRUD ===================== */
function addRow(table){
  const makers = { land:blankLand, jobSupport:blankJob, reward:blankReward, crops:blankCrop, vkt:blankVkt, landMarkers:blankMarker,
    legalBasis:()=>({id:newId(),text:''}),
    landPrices:()=>({id:newId(),code:'',name:'',p1:0,p2:0,p3:0,p4:0}),
    cropPrices:()=>({id:newId(),name:'',unit:'',price:0}) };
  state[table].push(makers[table]());
  tinhToan();
}
function delRow(table,id){ state[table] = state[table].filter(r=>r.id!==id); tinhToan(); }
function copyFromLand(target){
  const filled = state.land.filter(r=>r.name);
  if(!filled.length){ alert('Chưa có dữ liệu ở Biểu đất để lấy sang.'); return; }
  filled.forEach(l=>{
    if(target==='jobSupport'){ state.jobSupport.push({ id:newId(), name:l.name, byear:l.byear, cccd:l.cccd, areaTaken:l.areaTaken, landType:l.landType, pos:l.pos, rate:2.5, note:'' }); }
    if(target==='reward'){ state.reward.push({ id:newId(), name:l.name, byear:l.byear, cccd:l.cccd, mapSheet:l.mapSheet, plot:l.plot, area:l.area, areaTaken:l.areaTaken, landType:l.landType, pos:l.pos, unitReward:0, note:'' }); }
    if(target==='crops'){ state.crops.push({ id:newId(), name:l.name, byear:l.byear, cccd:l.cccd, mapSheet:l.mapSheet, plot:l.plot, areaTaken:l.areaTaken, landType:l.landType, cropName:'', note:'' }); }
  });
  state[target] = state[target].filter(r=>r.name);
  tinhToan();
}
function copyFromLandToOtherSupport(category){
  const owners = landOwnerSummary();
  if(!owners.length){ alert('Chưa có dữ liệu ở Biểu đất để lấy sang.'); return; }
  owners.forEach(o=>{
    if(category==='life'){
      state.otherSupport.push({ id:newId(), category:'life', name:o.name, byear:o.byear, cccd:o.cccd,
        landPct:landPctBracket(o.pct), ricePrice:15000, riceKg:15, months:0, persons:0, note:'' });
    }
    if(category==='production'){
      state.otherSupport.push({ id:newId(), category:'production', name:o.name, byear:o.byear, cccd:o.cccd,
        areaTaken:o.areaTaken, note:'' });
    }
    if(category==='grave'){
      state.otherSupport.push({ id:newId(), category:'grave', name:o.name, byear:o.byear, cccd:o.cccd,
        content:'Di chuyển, cải táng mộ', unit:'ngôi', qty:0, price:0, note:'' });
    }
  });
  state.otherSupport = state.otherSupport.filter(r=> r.category!==category || r.name);
  tinhToan();
}

function bindEvents(){
  document.querySelectorAll('[data-table]').forEach(tr=>{
    const table = tr.getAttribute('data-table');
    const id = Number(tr.getAttribute('data-id'));
    tr.querySelectorAll('[data-f]').forEach(inp=>{
      inp.addEventListener('input', e=>{
        const field = inp.getAttribute('data-f');
        const row = state[table].find(r=>r.id===id);
        if(!row) return;
        row[field] = e.target.value;
        updateRowComputed(table, tr, row);
      });
      inp.addEventListener('change', ()=>{ tinhToan(); });
    });
  });
}
function updateRowComputed(table, tr, row){
  const tds = tr.querySelectorAll('td');
  if(table==='land'){
    tds[8].querySelector('input').value = num(row.area)-num(row.areaTaken);
    tds[11].querySelector('input').value = fmt(unitPriceFor(row.landType,row.pos));
    tds[12].querySelector('input').value = fmt(landAmount(row));
  }
  if(table==='jobSupport'){
    tds[7].querySelector('input').value = fmt(unitPriceFor(row.landType,row.pos));
    tds[9].querySelector('input').value = fmt(jobAmount(row));
  }
  if(table==='reward'){
    tds[8].querySelector('input').value = num(row.area)-num(row.areaTaken);
    tds[12].querySelector('input').value = fmt(rewardAmount(row));
  }
  if(table==='crops'){
    tds[9].querySelector('input').value = fmt(cropPriceByName(row.cropName));
    tds[10].querySelector('input').value = fmt(cropAmount(row));
  }
  if(table==='vkt'){
    tds[9].querySelector('input').value = fmt(vktAmount(row));
  }
  if(table==='landMarkers'){
    tds[3].querySelector('input').value = fmt(markerAmount(row));
  }
  if(table==='staffCost'){ tds[5].textContent = fmt(staffAmount(row)); }
  if(table==='otherSupport'){
    const amtInput = tr.querySelector('.os-amount');
    if(amtInput) amtInput.value = fmt(otherSupportAmount(row));
    const ruleInput = tr.querySelector('.os-rule');
    if(ruleInput) ruleInput.value = num(row.areaTaken)>=PRODUCTION_SUPPORT_THRESHOLD ? 'Đủ ĐK (≥1.000 m²)' : 'Chưa đủ ĐK (<1.000 m²)';
  }
}

/* ===================== EXCEL IMPORT (per-table) ===================== */
const IMPORT_MAPS = {
  land:      {name:['chủ sử dụng','họ tên','tên'], byear:['năm sinh'], cccd:['cccd','căn cước'], mapSheet:['tờ bản đồ'], plot:['số thửa','thửa'], area:['diện tích (m2)','diện tích(m2)','diện tích'], areaTaken:['dt thu hồi','thu hồi'], landType:['loại đất','mã đất'], pos:['vị trí'], note:['ghi chú']},
  jobSupport:{name:['chủ sử dụng','họ tên','tên'], byear:['năm sinh'], cccd:['cccd','căn cước'], areaTaken:['dt thu hồi','thu hồi'], landType:['loại đất','mã đất'], pos:['vị trí'], rate:['mức hỗ trợ','hệ số'], note:['ghi chú']},
  reward:    {name:['chủ sử dụng','họ tên','tên'], byear:['năm sinh'], cccd:['cccd','căn cước'], mapSheet:['tờ bản đồ'], plot:['số thửa','thửa'], area:['diện tích (m2)','diện tích'], areaTaken:['dt thu hồi','thu hồi'], landType:['loại đất','mã đất'], pos:['vị trí'], unitReward:['mức thưởng'], note:['ghi chú']},
  crops:     {name:['chủ sử dụng','họ tên','tên'], byear:['năm sinh'], cccd:['cccd','căn cước'], mapSheet:['tờ bản đồ'], plot:['số thửa','thửa'], areaTaken:['dt / số lượng','số lượng','diện tích'], landType:['loại đất'], cropName:['loại cây','tên cây'], note:['ghi chú']},
  vkt:       {name:['chủ sở hữu','họ tên','tên'], byear:['năm sinh'], cccd:['cccd','căn cước'], workName:['tên công trình','công trình','hạng mục'], unit:['đơn vị tính','đơn vị'], qty:['khối lượng','số lượng'], price:['đơn giá'], heso:['hệ số','he so'], note:['ghi chú']},
  landMarkers:{name:['nội dung','tên'], qty:['số mốc','số lượng'], price:['đơn giá'], note:['ghi chú']},
  landPrices:{name:['loại đất','tên'], code:['mã đất','mã'], p1:['vị trí 1'], p2:['vị trí 2'], p3:['vị trí 3'], p4:['vị trí 4']},
  cropPrices:{name:['tên cây','tên'], unit:['đơn vị tính','đơn vị'], price:['đơn giá']},
};
function normHeader(h){ return String(h||'').toLowerCase().trim(); }
function findColIndex(headers, candidates){
  for(let i=0;i<headers.length;i++){
    const h = normHeader(headers[i]);
    if(candidates.some(c=>h.includes(c))) return i;
  }
  return -1;
}
function importExcelToTable(table, evt){
  const file = evt.target.files[0]; if(!file) return;
  const reader = new FileReader();
  reader.onload = e=>{
    try{
      const wb = XLSX.read(e.target.result, {type:'array'});
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, {header:1, defval:''});
      if(!rows.length){ alert('Tệp không có dữ liệu.'); return; }
      const headers = rows[0];
      const map = IMPORT_MAPS[table];
      const colIdx = {};
      Object.keys(map).forEach(field=>{ colIdx[field] = findColIndex(headers, map[field]); });
      const makers = { land:blankLand, jobSupport:blankJob, reward:blankReward, crops:blankCrop, vkt:blankVkt, landMarkers:blankMarker,
        landPrices:()=>({id:newId(),code:'',name:'',p1:0,p2:0,p3:0,p4:0}),
        cropPrices:()=>({id:newId(),name:'',unit:'',price:0}) };
      let added = 0;
      for(let r=1;r<rows.length;r++){
        const raw = rows[r];
        if(!raw || raw.every(c=>String(c).trim()==='')) continue;
        const obj = makers[table]();
        Object.keys(colIdx).forEach(field=>{
          const idx = colIdx[field];
          if(idx>=0 && raw[idx]!==undefined && raw[idx]!==''){ obj[field] = raw[idx]; }
        });
        state[table].push(obj);
        added++;
      }
      state[table] = state[table].filter(r=>{
        const hasName = 'name' in r; return hasName ? true : true;
      });
      tinhToan();
      alert(`Đã nạp ${added} dòng từ Excel vào bảng.`);
    }catch(err){ alert('Không đọc được tệp Excel. Vui lòng kiểm tra định dạng file.'); }
  };
  reader.readAsArrayBuffer(file);
  evt.target.value = '';
}

/* ===================== EXPORT / IMPORT (JSON, Excel toàn bộ) ===================== */
function exportJSON(){
  try{
    const blob = new Blob([JSON.stringify(state,null,2)], {type:'application/json'});
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = 'gpmb-du-lieu.json';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(()=>URL.revokeObjectURL(url), 4000);
  }catch(err){
    alert('Trình duyệt/khung xem trước đang chặn tải file tự động. Sẽ mở bảng dữ liệu để bạn sao chép thủ công.');
  }
  // Luôn chuẩn bị sẵn dữ liệu dự phòng — phòng trường hợp file không thực sự được tải xuống dù không báo lỗi
  showJsonModal();
}
function showJsonModal(){
  document.getElementById('jsonModalText').value = JSON.stringify(state, null, 2);
  document.getElementById('jsonModal').classList.remove('hidden');
}
function closeJsonModal(){ document.getElementById('jsonModal').classList.add('hidden'); }
function selectJsonText(){ const t = document.getElementById('jsonModalText'); t.focus(); t.select(); }
function copyJsonText(){
  const t = document.getElementById('jsonModalText'); t.focus(); t.select();
  try{
    if(navigator.clipboard && navigator.clipboard.writeText){ navigator.clipboard.writeText(t.value); }
    else { document.execCommand('copy'); }
    alert('Đã copy dữ liệu vào clipboard. Dán vào Notepad và lưu với đuôi .json.');
  }catch(err){
    try{ document.execCommand('copy'); alert('Đã copy dữ liệu vào clipboard.'); }
    catch(err2){ alert('Không tự copy được — vui lòng bấm "Chọn tất cả" rồi tự nhấn Ctrl+C.'); }
  }
}
function importJSON(evt){
  const file = evt.target.files[0]; if(!file) return;
  const reader = new FileReader();
  reader.onload = e=>{
    try{ const data = JSON.parse(e.target.result); Object.assign(state, data); tinhToan(); }
    catch(err){ alert('File JSON không hợp lệ.'); }
  };
  reader.readAsText(file);
}
function sheetWithTitle(dataRows, extraTitleLines){
  extraTitleLines = extraTitleLines || [];
  const titleLines = [
    `Dự án: ${state.project.name || '.....'}`,
    `Địa chỉ: ${state.project.location || '.....'}`,
  ].concat(extraTitleLines);
  const ncols = dataRows.length ? Object.keys(dataRows[0]).length : 6;
  const startRow = titleLines.length + 1;
  const ws = XLSX.utils.json_to_sheet(dataRows, {origin:{r:startRow, c:0}});
  XLSX.utils.sheet_add_aoa(ws, titleLines.map(t=>[t]), {origin:{r:0,c:0}});
  ws['!merges'] = ws['!merges'] || [];
  titleLines.forEach((t,i)=>{ ws['!merges'].push({s:{r:i,c:0}, e:{r:i,c:Math.max(ncols-1,0)}}); });
  return ws;
}
/* ===================== XUẤT EXCEL RIÊNG CHO TỪNG BẢNG BIỂU ===================== */
function safeFileName(s){ return String(s||'').replace(/[\\/:*?"<>|]/g,'').trim(); }
function projectPrefix(){ return safeFileName(state.project.name) || 'GPMB'; }
function downloadSheet(rows, sheetName, suffix, extraTitleLines){
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(rows, extraTitleLines), String(sheetName).slice(0,31));
  XLSX.writeFile(wb, `${projectPrefix()} - ${suffix}.xlsx`);
}
function exportLegalExcel(){
  const rows = state.legalBasis.filter(r=>r.text).map((r,i)=>({STT:i+1,'Nội dung căn cứ':r.text}));
  downloadSheet(rows, 'Can cu phap ly', 'CC. Can cu phap ly');
}
function exportLandExcel(){
  const rows = state.land.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tờ bản đồ':r.mapSheet,'Số thửa':r.plot,
    'Diện tích (m2)':num(r.area),'DT thu hồi (m2)':num(r.areaTaken),'DT còn lại (m2)':num(r.area)-num(r.areaTaken),
    'Loại đất':r.landType,'Vị trí':r.pos,'Đơn giá (đ/m2)':unitPriceFor(r.landType,r.pos),'Thành tiền (đ)':landAmount(r),'Ghi chú':r.note }));
  downloadSheet(rows, 'Bieu dat', '1. Bieu dat');
}
function exportJobExcel(){
  const rows = state.jobSupport.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'DT thu hồi (m2)':num(r.areaTaken),
    'Loại đất':r.landType,'Vị trí':r.pos,'Đơn giá (đ/m2)':unitPriceFor(r.landType,r.pos),'Mức hỗ trợ (lần)':num(r.rate),'Thành tiền (đ)':jobAmount(r),'Ghi chú':r.note }));
  downloadSheet(rows, 'Ho tro chuyen doi nghe', '2. Ho tro chuyen doi nghe');
}
function exportRewardExcel(){
  const rows = state.reward.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tờ bản đồ':r.mapSheet,'Số thửa':r.plot,
    'Diện tích (m2)':num(r.area),'DT thu hồi (m2)':num(r.areaTaken),'Loại đất':r.landType,'Vị trí':r.pos,
    'Mức thưởng (đ/m2)':num(r.unitReward),'Thành tiền (đ)':rewardAmount(r),'Ghi chú':r.note }));
  downloadSheet(rows, 'HT thuong', '3. HT thuong');
}
function exportCropsExcel(){
  const rows = state.crops.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tờ bản đồ':r.mapSheet,'Số thửa':r.plot,
    'DT/Số lượng':num(r.areaTaken),'Loại đất':r.landType,'Loại cây':r.cropName,'Đơn giá (đ)':cropPriceByName(r.cropName),
    'Thành tiền (đ)':cropAmount(r),'Ghi chú':r.note }));
  downloadSheet(rows, 'Hoa mau', '4. Hoa mau');
}
function exportVktExcel(){
  const rows = state.vkt.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sở hữu':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tên công trình':r.workName,
    'Đơn vị tính':r.unit,'Khối lượng':num(r.qty),'Đơn giá (đ)':num(r.price),'Hệ số':(r.heso===''||r.heso===undefined?1:num(r.heso)),
    'Thành tiền (đ)':vktAmount(r),'Ghi chú':r.note }));
  downloadSheet(rows, 'Bieu VKT', '5. Bieu VKT');
}
function exportOtherSupportExcel(category){
  const list = otherSupportRows(category);
  let rows;
  if(category==='life'){
    rows = list.map((r,i)=>({STT:i+1,'Họ tên':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Thu hồi đất':r.landPct,
      'Giá gạo (đ/kg)':num(r.ricePrice),'Số kg HT':num(r.riceKg),'Số tháng':num(r.months),'Số khẩu':num(r.persons),
      'Thành tiền (đ)':otherSupportAmount(r),'Ghi chú':r.note}));
  } else if(category==='production'){
    rows = list.map((r,i)=>({STT:i+1,'Họ tên':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'DT thu hồi (m2)':num(r.areaTaken),
      'Thành tiền (đ)':otherSupportAmount(r),'Ghi chú':r.note}));
  } else {
    rows = list.map((r,i)=>({STT:i+1,'Họ tên':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Nội dung':r.content,'ĐVT':r.unit,
      'Số lượng':num(r.qty),'Đơn giá (đ)':num(r.price),'Thành tiền (đ)':otherSupportAmount(r),'Ghi chú':r.note}));
  }
  downloadSheet(rows, OTHER_SUPPORT_LABELS[category], '6. ' + OTHER_SUPPORT_LABELS[category]);
}
function exportLandPriceExcel(){
  const rows = state.landPrices.map((r,i)=>({STT:i+1,'Loại đất':r.name,'Mã đất':r.code,'Vị trí 1':num(r.p1),'Vị trí 2':num(r.p2),'Vị trí 3':num(r.p3),'Vị trí 4':num(r.p4)}));
  downloadSheet(rows, 'Bang gia dat', '7. Bang gia dat');
}
function exportCropPriceExcel(){
  const rows = state.cropPrices.filter(r=>r.name).map((r,i)=>({STT:i+1,'Tên cây cối':r.name,'Đơn vị tính':r.unit,'Đơn giá (đ)':num(r.price)}));
  downloadSheet(rows, 'Bang gia hoa mau', '8. Bang gia hoa mau');
}
function exportStaffExcel(){
  const rows = state.staffCost.map(r=>r.header
    ? ({'Mục':r.section,'Nội dung chi':r.desc,'Đơn vị tính':'','Mức chi':'','Số ngày công':'','Thành tiền':''})
    : ({'Mục':r.code,'Nội dung chi':r.desc,'Đơn vị tính':r.unit,'Mức chi (đ)':num(r.rate),'Số ngày công':num(r.days),'Thành tiền (đ)':staffAmount(r)}));
  downloadSheet(rows, 'Cham cong cong viec', '9. Cham cong cong viec');
}
function exportMapSurveyExcel(){
  const { amt, sp, pc, cong, tang, tong } = computeMapSurveyAmounts();
  const rows = state.mapSurvey.map((r,i)=>({
    'TT':r.code, 'Nội dung công việc':(r.level?'  '.repeat(r.level):'')+r.name, 'ĐVT':r.unit,
    'Khối lượng':r.leaf?num(r.qty):'', 'Khó khăn':r.leaf?r.difficulty:'',
    'Đơn giá sản phẩm':sp[i], 'PC khu vực':pc[i],
    'Cộng đơn giá SP':cong[i], 'Lương cơ sở từ':tang[i],
    'Tổng cộng đơn giá':tong[i], 'Thành tiền (đ)':amt[i], 'Ghi chú':r.note }));
  rows.push({'TT':'B','Nội dung công việc':'CỘNG (I+II)','Thành tiền (đ)':mapSurveyTotal()});
  rows.push({'TT':'C','Nội dung công việc':`Thuế VAT (${num(state.mapSurveyVat)}%)`,'Thành tiền (đ)':mapSurveyVatAmount()});
  rows.push({'TT':'','Nội dung công việc':'TỔNG CỘNG = B + C','Thành tiền (đ)':mapSurveyGrandTotal()});
  downloadSheet(rows, 'Do ve ban do', '10. Do ve ban do');
}
function exportMarkersExcel(){
  const rows = state.landMarkers.map((r,i)=>({STT:i+1,'Nội dung':r.name,'Số mốc':num(r.qty),'Đơn giá (đ/mốc)':num(r.price),'Thành tiền (đ)':markerAmount(r),'Ghi chú':r.note}));
  downloadSheet(rows, 'Cam moc GPMB', '10b. Cam moc GPMB');
}
function exportExcel(){
  const wb = XLSX.utils.book_new();
  const landRows = state.land.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tờ bản đồ':r.mapSheet,'Số thửa':r.plot,
    'Diện tích (m2)':num(r.area),'DT thu hồi (m2)':num(r.areaTaken),'DT còn lại (m2)':num(r.area)-num(r.areaTaken),
    'Loại đất':r.landType,'Vị trí':r.pos,'Đơn giá (đ/m2)':unitPriceFor(r.landType,r.pos),'Thành tiền (đ)':landAmount(r),'Ghi chú':r.note }));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(landRows), 'Biểu đất');
  const jobRows = state.jobSupport.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'DT thu hồi (m2)':num(r.areaTaken),
    'Loại đất':r.landType,'Vị trí':r.pos,'Đơn giá (đ/m2)':unitPriceFor(r.landType,r.pos),'Mức hỗ trợ (lần)':num(r.rate),'Thành tiền (đ)':jobAmount(r),'Ghi chú':r.note }));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(jobRows), 'Ho tro chuyen doi nghe');
  const rewardRows = state.reward.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tờ bản đồ':r.mapSheet,'Số thửa':r.plot,
    'Diện tích (m2)':num(r.area),'DT thu hồi (m2)':num(r.areaTaken),'Loại đất':r.landType,'Vị trí':r.pos,
    'Mức thưởng (đ/m2)':num(r.unitReward),'Thành tiền (đ)':rewardAmount(r),'Ghi chú':r.note }));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(rewardRows), 'HT thuong');
  const cropRows = state.crops.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sử dụng':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tờ bản đồ':r.mapSheet,'Số thửa':r.plot,
    'DT/Số lượng':num(r.areaTaken),'Loại đất':r.landType,'Loại cây':r.cropName,'Đơn giá (đ)':cropPriceByName(r.cropName),
    'Thành tiền (đ)':cropAmount(r),'Ghi chú':r.note }));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(cropRows), 'Hoa mau');
  const vktRows = state.vkt.filter(r=>r.name).map((r,i)=>({
    STT:i+1,'Chủ sở hữu':r.name,'Năm sinh':r.byear,'Số CCCD':r.cccd,'Tên công trình':r.workName,
    'Đơn vị tính':r.unit,'Khối lượng':num(r.qty),'Đơn giá (đ)':num(r.price),'Hệ số':(r.heso===''||r.heso===undefined?1:num(r.heso)),
    'Thành tiền (đ)':vktAmount(r),'Ghi chú':r.note }));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(vktRows), 'Bieu VKT');
  const markerRows = state.landMarkers.map((r,i)=>({STT:i+1,'Nội dung':r.name,'Số mốc':num(r.qty),'Đơn giá (đ/mốc)':num(r.price),'Thành tiền (đ)':markerAmount(r),'Ghi chú':r.note}));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(markerRows), 'Cam moc GPMB');
  { const { amt, sp, pc, cong, tang, tong } = computeMapSurveyAmounts();
    const msRows = state.mapSurvey.map((r,i)=>({
      'TT':r.code, 'Nội dung công việc':(r.level?'  '.repeat(r.level):'')+r.name, 'ĐVT':r.unit,
      'Khối lượng':r.leaf?num(r.qty):'', 'Khó khăn':r.leaf?r.difficulty:'',
      'Đơn giá sản phẩm':sp[i], 'PC khu vực':pc[i],
      'Cộng đơn giá SP':cong[i], 'Lương cơ sở từ':tang[i],
      'Tổng cộng đơn giá':tong[i], 'Thành tiền (đ)':amt[i], 'Ghi chú':r.note }));
    msRows.push({'TT':'B','Nội dung công việc':'CỘNG (I+II)','Thành tiền (đ)':mapSurveyTotal()});
    msRows.push({'TT':'C','Nội dung công việc':`Thuế VAT (${num(state.mapSurveyVat)}%)`,'Thành tiền (đ)':mapSurveyVatAmount()});
    msRows.push({'TT':'','Nội dung công việc':'TỔNG CỘNG = B + C','Thành tiền (đ)':mapSurveyGrandTotal()});
    XLSX.utils.book_append_sheet(wb, sheetWithTitle(msRows), 'Do ve ban do');
  }
  const lp = state.landPrices.map((r,i)=>({stt:i+1,'Loại đất':r.name,'Mã đất':r.code,'Vị trí 1':r.p1,'Vị trí 2':r.p2,'Vị trí 3':r.p3,'Vị trí 4':r.p4}));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(lp), 'Bang Gia');
  const cp = state.cropPrices.filter(r=>r.name).map((r,i)=>({STT:i+1,'Tên cây cối':r.name,'Đơn vị tính':r.unit,'Đơn giá':r.price}));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cp), 'Bang gia hoa mau');
  const sc = state.staffCost.map(r=>r.header
    ? ({'Mục':r.section,'Nội dung chi':r.desc,'Đơn vị tính':'','Mức chi':'','Số ngày công':'','Thành tiền':''})
    : ({'Mục':r.code,'Nội dung chi':r.desc,'Đơn vị tính':r.unit,'Mức chi':num(r.rate),'Số ngày công':num(r.days),'Thành tiền':staffAmount(r)}));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sc), 'Cham cong cong viec');
  const owners = buildOwners();
  const hh = owners.map((o,i)=>({STT:i+1,'Họ tên':o.name,'Năm sinh':o.byear,'Số CCCD':o.cccd,
    'Tiền đất':o.totalLand,'HT chuyển đổi nghề':o.totalJob,'HT thưởng':o.totalReward,'Hoa màu':o.totalCrop,'VKT':o.totalVkt,'TỔNG CỘNG':o.grandTotal}));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(hh), 'Bieu tong theo ho');
  const totalLand = sumBy(state.land, landAmount), totalJob = sumBy(state.jobSupport, jobAmount),
        totalReward = sumBy(state.reward, rewardAmount), totalCrop = sumBy(state.crops, cropAmount),
        totalVkt = sumBy(state.vkt, vktAmount), totalStaff = sumBy(state.staffCost, staffAmount);
  const summary = [
    {'Nội dung':'Tên công trình', 'Giá trị':state.project.name},
    {'Nội dung':'Địa điểm', 'Giá trị':state.project.location},
    {'Nội dung':'Tiền bồi thường đất', 'Giá trị':totalLand},
    {'Nội dung':'Hỗ trợ chuyển đổi nghề', 'Giá trị':totalJob},
    {'Nội dung':'Hỗ trợ thưởng', 'Giá trị':totalReward},
    {'Nội dung':'Bồi thường hoa màu', 'Giá trị':totalCrop},
    {'Nội dung':'Bồi thường vật kiến trúc', 'Giá trị':totalVkt},
    {'Nội dung':'Chi phí tổ chức thực hiện', 'Giá trị':totalStaff},
    {'Nội dung':'Chi phí đo vẽ, chỉnh lý bản đồ (đã gồm VAT + cắm mốc GPMB)', 'Giá trị':mapSurveyGrandTotal()},
    {'Nội dung':'TỔNG CỘNG', 'Giá trị':totalLand+totalJob+totalReward+totalCrop+totalVkt+totalStaff+mapSurveyGrandTotal()},
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summary), 'Tong hop');
  XLSX.writeFile(wb, `${projectPrefix()} - Tong hop tat ca bieu.xlsx`);
}
function exportHouseholdExcel(){
  const wb = XLSX.utils.book_new();
  const owners = buildOwners();
  const d = state.docInfo;
  const NCOLS = 13;
  const blankRow = ()=> new Array(NCOLS).fill('');
  const aoa = [];

  let r = blankRow(); r[0] = d.org || 'ỦY BAN NHÂN DÂN XÃ .....................'; r[7] = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'; aoa.push(r);
  r = blankRow(); r[0] = d.boardName || 'HỘI ĐỒNG BỒI THƯỜNG - GPMB'; r[7] = 'Độc lập - Tự do - Hạnh phúc'; aoa.push(r);
  aoa.push(blankRow());
  r = blankRow(); r[0] = 'BIỂU TỔNG HỢP KINH PHÍ BỒI THƯỜNG, ĐẤT, HỖ TRỢ, TÁI ĐỊNH CƯ'; aoa.push(r);
  r = blankRow(); r[0] = `THỰC HIỆN DỰ ÁN${state.project.name ? ': ' + state.project.name : ''}`; aoa.push(r);
  r = blankRow(); r[0] = `(Kèm theo Quyết định số: ${d.decisionNo || '..... /QĐ-UBND'} ${d.decisionDate || 'ngày ..... tháng ..... năm .....'} của ${d.org || 'UBND .....................'})`; aoa.push(r);
  r = blankRow(); r[12] = 'ĐVT: vnđ'; aoa.push(r);
  aoa.push(blankRow());
  aoa.push(['STT','Tên chủ sử dụng','Năm sinh','Số căn cước','Về đất','HT chuyển đổi nghề TKVL','HT ổn định đời sống','Hỗ trợ ổn định sản xuất','Cây trồng vật nuôi','Vật kiến trúc','Mồ mả','Tổng','Ghi chú']);
  aoa.push(['(1)','(2)','(3)','(4)','(5)','(6)','(7)','(8)','(9)','(10)','(11)','(12=5+..+11)','(13)']);
  const headerRows = aoa.length;

  owners.forEach((o,i)=>{
    aoa.push([i+1, o.name, o.byear, o.cccd, num(o.totalLand), num(o.totalJob), num(o.totalLife), num(o.totalProduction), num(o.totalCrop), num(o.totalVkt), num(o.totalGrave), num(o.mainTotal), '']);
  });

  const A = sumBy(owners, o=>o.mainTotal);
  const B = sumBy(state.staffCost, staffAmount);
  const C = mapSurveyGrandTotal();
  r = blankRow(); r[0]='A'; r[1]='Kinh phí người sử dụng đất'; r[11]=A; r[12]=''; aoa.push(r);
  r = blankRow(); r[0]='B'; r[1]='Kinh phí tổ chức thực hiện BTGPMB'; r[11]=B; r[12]=''; aoa.push(r);
  r = blankRow(); r[0]='C'; r[1]='Kinh phí công tác đo vẽ bản đồ địa chính'; r[11]=C; r[12]=''; aoa.push(r);
  r = blankRow(); r[1]='Tổng kinh phí (A+B+C)'; r[11]=A+B+C; r[12]='=A+B+C'; aoa.push(r);

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = [
    {s:{r:0,c:0}, e:{r:0,c:6}}, {s:{r:0,c:7}, e:{r:0,c:12}},
    {s:{r:1,c:0}, e:{r:1,c:6}}, {s:{r:1,c:7}, e:{r:1,c:12}},
    {s:{r:3,c:0}, e:{r:3,c:12}},
    {s:{r:4,c:0}, e:{r:4,c:12}},
    {s:{r:5,c:0}, e:{r:5,c:12}},
  ];
  ws['!cols'] = [{wch:5},{wch:24},{wch:9},{wch:15},{wch:12},{wch:15},{wch:15},{wch:15},{wch:15},{wch:12},{wch:10},{wch:15},{wch:18}];
  XLSX.utils.book_append_sheet(wb, ws, 'Bieu tong theo ho');
  XLSX.writeFile(wb, `${projectPrefix()} - 11. Bieu tong theo ho.xlsx`);
}
function export3BExcel(){
  const wb = XLSX.utils.book_new();
  const data = build3BRows();
  const sheet = data.map(r=>({'STT':r.stt,'Nội dung':r.label,'Đơn vị tính':r.unit||'','Khối lượng':r.qty!==undefined?r.qty:'','Đơn giá':r.price!==undefined?r.price:'','Thành tiền (đ)':r.amount!==undefined?r.amount:''}));
  XLSX.utils.book_append_sheet(wb, sheetWithTitle(sheet), 'Bieu 3B');
  XLSX.writeFile(wb, `${projectPrefix()} - 12. Bieu 3B.xlsx`);
}

/* ===================== WORD (.doc) EXPORT ===================== */
function wordExport(title, bodyHtml, filename){
  const html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
  <head><meta charset="utf-8"><title>${escHtml(title)}</title>
  <style>
    @page Section1{size:29.7cm 21cm;mso-page-orientation:landscape;margin:1.5cm;}
    div.Section1{page:Section1;}
    body{font-family:'Times New Roman',serif;font-size:13pt;line-height:1.35;}
    table{border-collapse:collapse;width:100%;margin:8px 0;border:2px solid #000;}
    td,th{border:1px solid #000;padding:6px 8px;font-size:12pt;vertical-align:middle;}
    th{text-align:center;background:#eef1f5;}
    h1{text-align:center;font-size:15pt;}
    h2{text-align:center;font-size:14pt;}
    .center{text-align:center;} .right{text-align:right;}
    .no-border, .no-border td{border:none !important;}
    .bold{font-weight:bold;}
    .italic{font-style:italic;}
    .small{font-size:11pt;}
  </style></head><body><div class="Section1">${bodyHtml}</div></body></html>`;
  const blob = new Blob(['\ufeff', html], {type:'application/msword'});
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; a.click();
}
function legalBasisHtml(){
  return state.legalBasis.filter(r=>r.text && r.text.trim()).map(r=>`<p>Căn cứ ${escHtml(r.text.replace(/;\s*$/,''))};</p>`).join('');
}
function headerBlock(soHieu){
  const d = state.docInfo;
  return `
  <table class="no-border"><tr>
    <td class="no-border" style="width:46%;text-align:center;">
      <span class="bold">${escHtml(d.org || 'ỦY BAN NHÂN DÂN')}</span><br>-------
    </td>
    <td class="no-border" style="width:54%;text-align:center;">
      <span class="bold">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</span><br>
      <span class="bold">Độc lập - Tự do - Hạnh phúc</span><br>---------------
    </td>
  </tr><tr>
    <td class="no-border center">Số: ${escHtml(soHieu||'.../...')}</td>
    <td class="no-border center italic">${escHtml(d.place||'.....')}, ngày ..... tháng ..... năm .....</td>
  </tr></table>`;
}
function signBlock(){
  const d = state.docInfo;
  return `
  <table class="no-border"><tr>
    <td class="no-border" style="width:50%;"></td>
    <td class="no-border center" style="width:50%;">
      <span class="bold">${escHtml(d.signerTitle||'CHỦ TỊCH')}</span><br><br><br><br>
      ${escHtml(d.signerName||'.....................')}
    </td>
  </tr></table>`;
}

/* --- 10.1 Tổng hợp theo loại đất --- */
function exportLandTypeSummaryWord(){
  const groups = {};
  state.land.forEach(r=>{
    if(!r.name) return;
    const code = r.landType || '(khác)';
    if(!groups[code]) groups[code] = {area:0, amount:0, count:0};
    groups[code].area += num(r.areaTaken);
    groups[code].amount += landAmount(r);
    groups[code].count += 1;
  });
  const rows = Object.keys(groups).map(code=>{
    const p = landPriceByCode(code);
    const name = p ? p.name : '';
    return `<tr><td>${escHtml(code)}${name?' - '+escHtml(name):''}</td><td class="right">${groups[code].count}</td><td class="right">${fmt(groups[code].area)}</td><td class="right">${fmt(groups[code].amount)}</td></tr>`;
  }).join('');
  const totalArea = Object.values(groups).reduce((s,g)=>s+g.area,0);
  const totalAmount = Object.values(groups).reduce((s,g)=>s+g.amount,0);
  const body = `
    <h1>BẢNG TỔNG HỢP DIỆN TÍCH VÀ KINH PHÍ BỒI THƯỜNG ĐẤT THEO LOẠI ĐẤT</h1>
    <p class="center italic">Dự án/công trình: ${escHtml(state.project.name||'.....')} — Địa điểm: ${escHtml(state.project.location||'.....')}</p>
    <table><thead><tr><th>Loại đất</th><th>Số thửa</th><th>Diện tích thu hồi (m²)</th><th>Thành tiền (đ)</th></tr></thead>
    <tbody>${rows}<tr class="bold"><td>TỔNG CỘNG</td><td></td><td class="right">${fmt(totalArea)}</td><td class="right">${fmt(totalAmount)}</td></tr></tbody></table>
    <p class="small italic">Ghi chú: Số liệu được tổng hợp tự động từ "Biểu đất" theo mã loại đất (VD: HNK = tổng diện tích, tổng tiền của toàn bộ các thửa được khai báo loại đất HNK).</p>
  `;
  wordExport('Bang tong hop loai dat', body, 'GPMB-Tong-hop-loai-dat.doc');
}

/* --- Đọc số tiền bằng chữ (tiếng Việt) --- */
const VN_DIGITS = ['không','một','hai','ba','bốn','năm','sáu','bảy','tám','chín'];
function readThreeVN(n, forceHundred){
  n = Math.round(n);
  let str = '';
  const hundred = Math.floor(n/100), ten = Math.floor((n%100)/10), unit = n%10;
  if(hundred>0 || forceHundred){ str += VN_DIGITS[hundred] + ' trăm '; }
  if(ten===0){ if(unit>0 && (hundred>0||forceHundred)) str += 'lẻ '; }
  else if(ten===1){ str += 'mười '; }
  else { str += VN_DIGITS[ten] + ' mươi '; }
  if(unit===1 && ten>=2){ str += 'mốt '; }
  else if(unit===5 && ten>=1){ str += 'lăm '; }
  else if(unit>0){ str += VN_DIGITS[unit] + ' '; }
  return str.trim();
}
function numberToWordsVN(amount){
  let n = Math.round(Number(amount)||0);
  if(n<=0) return 'Không đồng';
  const scaleUnits = ['','nghìn','triệu','tỷ','nghìn tỷ','triệu tỷ'];
  const groups = [];
  while(n>0){ groups.push(n%1000); n = Math.floor(n/1000); }
  let out = '';
  for(let i=groups.length-1;i>=0;i--){
    if(groups[i]===0) continue;
    out += readThreeVN(groups[i], i<groups.length-1) + ' ' + scaleUnits[i] + ' ';
  }
  out = out.replace(/\s+/g,' ').trim();
  out = out.charAt(0).toUpperCase() + out.slice(1);
  return out + ' đồng';
}
function fmtOrDash(n){ n = Math.round(Number(n)||0); return n!==0 ? fmt(n) : '-'; }

/* --- 10.2 Phiếu hộ (theo mẫu "Bảng thanh toán kinh phí bồi thường") --- */
function ownerSlipBody(o){
  const d = state.docInfo;
  const items = [
    ['Bồi thường về đất', o.totalLand],
    ['Hỗ trợ chuyển đổi nghề và tìm kiếm việc làm', o.totalJob],
    ['Thưởng bàn giao mặt bằng', o.totalReward],
    ['Bồi thường về cây trồng, vật nuôi', o.totalCrop],
    ['Hỗ trợ ổn định đời sống', o.totalLife],
    ['Bồi thường về tài sản, vật kiến trúc trên đất', o.totalVkt],
    ['Hỗ trợ ổn định sản xuất', o.totalProduction],
    ['Hỗ trợ di chuyển mồ mả', o.totalGrave],
  ];
  const total = items.reduce((s,it)=>s+it[1],0);
  const rowsHtml = items.map((it,i)=>`<tr><td class="center">${i+1}</td><td>${escHtml(it[0])}</td><td class="right">${fmtOrDash(it[1])}</td><td class="center">Đồng</td><td></td></tr>`).join('');
  return `
  <table class="no-border"><tr>
    <td class="no-border" style="width:50%;">
      <span class="bold">${escHtml(d.org||'ỦY BAN NHÂN DÂN XÃ .....................')}</span><br>
      <span class="bold">${escHtml(d.boardName||'HỘI ĐỒNG BỒI THƯỜNG - GPMB')}</span><br>
      Số: ${escHtml(d.slipNo||'..... /TTKP-BT')}
    </td>
    <td class="no-border center" style="width:50%;">
      <span class="bold" style="text-decoration:underline;">CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM</span><br>
      <span class="bold" style="text-decoration:underline;">Độc lập - Tự do - Hạnh phúc</span><br>
      <span class="italic">${escHtml(d.place||'.....')}, ${escHtml(d.slipDate||'ngày ..... tháng ..... năm .....')}</span>
    </td>
  </tr></table>
  <h1 style="text-decoration:underline;">BẢNG THANH TOÁN KINH PHÍ BỒI THƯỜNG</h1>
  <p><b>Dự án:</b> ${escHtml(state.project.name||'.....')}</p>
  <p><b>Địa chỉ:</b> ${escHtml(state.project.location||'.....')}</p>
  <p class="italic">(Kèm theo Quyết định số: ${escHtml(d.decisionNo||'..... /QĐ-UBND')} ngày ..... tháng ..... năm ..... của ${escHtml(d.org||'UBND .....................')})</p>
  <p><b>Họ và tên chủ hộ:</b> ${escHtml(o.name)}</p>
  <p><b>Địa chỉ:</b> ${escHtml(state.project.location||'.....')}</p>
  <table><thead><tr><th>Stt</th><th>Nội dung thanh toán</th><th>Số tiền</th><th>Đơn vị tính</th><th>Ghi chú</th></tr></thead>
  <tbody>${rowsHtml}
    <tr class="bold"><td colspan="2" class="center">Tổng cộng:</td><td class="right">${fmt(total)}</td><td colspan="2"></td></tr>
  </tbody></table>
  <p><b>Số tiền bằng chữ:</b> ${escHtml(numberToWordsVN(total))}.</p>
  <table class="no-border"><tr><td class="no-border small" style="border:1.5px solid #2f7a3d !important;padding:8px;">
    Hộ gia đình, cá nhân sau khi đã đồng ý, nhất trí với kết quả kiểm đếm, tính toán bồi thường theo quy định của Nhà nước, ký biên bản và nhận tiền bồi thường. Không khiếu nại, thắc mắc về kết quả bồi thường. Với những hộ gia đình đã nhận tiền bồi thường xong, vẫn tiếp tục thắc mắc khiếu kiện, ${escHtml(d.boardName||'Hội đồng BT&GPMB xã')} sẽ tiến hành thu hồi số tiền bồi thường nộp ngân sách và thực hiện xác minh lại kết quả của hộ gia đình đó. Gia đình nào vi phạm cam kết chịu hoàn toàn trách nhiệm trước pháp luật./.
  </td></tr></table>
  <table class="no-border" style="margin-top:24px;"><tr>
    <td class="no-border center" style="width:50%;"><span class="bold">HỘI ĐỒNG BT&amp;GPMB XÃ</span><br><span class="italic">(Ký, ghi rõ họ tên, đóng dấu)</span></td>
    <td class="no-border center" style="width:50%;"><span class="bold">${escHtml(d.investorLabel||'ĐẠI DIỆN CHỦ ĐẦU TƯ')}</span><br><span class="italic">(Ký, ghi rõ họ tên, đóng dấu)</span></td>
  </tr></table>
  `;
}
function exportOneSlip(){
  const key = document.getElementById('ownerPick').value;
  const owners = buildOwners();
  const o = owners.find(x=>x.key===key);
  if(!o){ alert('Chưa có dữ liệu hộ nào — vui lòng nhập Biểu đất trước.'); return; }
  wordExport('Phieu boi thuong', ownerSlipBody(o), `Phieu-GPMB-${(o.name||'ho').replace(/\s+/g,'-')}.doc`);
}
function exportAllSlips(){
  const owners = buildOwners();
  if(!owners.length){ alert('Chưa có dữ liệu hộ nào — vui lòng nhập Biểu đất trước.'); return; }
  const body = owners.map(o=>ownerSlipBody(o)).join('<div style="page-break-before:always;"></div>');
  wordExport('Phieu boi thuong tat ca ho', body, 'GPMB-Phieu-tat-ca-ho.doc');
}

/* --- 10.3 Biểu 3B --- */
function build3BRows(){
  const totalLand = sumBy(state.land, landAmount);
  const totalJob = sumBy(state.jobSupport, jobAmount);
  const totalReward = sumBy(state.reward, rewardAmount);
  const totalCrop = sumBy(state.crops, cropAmount);
  const totalVkt = sumBy(state.vkt, vktAmount);
  const totalStaff = sumBy(state.staffCost, staffAmount);
  const rows = [
    {stt:'I', label:'Chi phí bồi thường, hỗ trợ về đất', amount:totalLand},
    {stt:'II', label:'Chi phí hỗ trợ khác (chuyển đổi nghề, thưởng)', amount:totalJob+totalReward},
    {stt:'', label:'  1. Hỗ trợ chuyển đổi nghề', amount:totalJob},
    {stt:'', label:'  2. Hỗ trợ thưởng', amount:totalReward},
    {stt:'III', label:'Bồi thường tài sản, cây cối, hoa màu, vật kiến trúc', amount:totalCrop+totalVkt},
    {stt:'', label:'  1. Cây cối, hoa màu', amount:totalCrop},
    {stt:'', label:'  2. Vật kiến trúc, công trình trên đất', amount:totalVkt},
    {stt:'IV', label:'Chi phí tổ chức thực hiện bồi thường, hỗ trợ, tái định cư', amount:totalStaff},
    {stt:'', label:'TỔNG CỘNG (I+II+III+IV)', amount:totalLand+totalJob+totalReward+totalCrop+totalVkt+totalStaff, bold:true},
  ];
  return rows;
}
function export3BWord(){
  const rows = build3BRows();
  const tr = rows.map(r=>`<tr${r.bold?' class="bold"':''}><td>${escHtml(r.stt)}</td><td>${escHtml(r.label)}</td><td class="right">${fmt(r.amount)}</td></tr>`).join('');
  const body = `
    <h1>BIỂU 3B</h1>
    <h2>TỔNG HỢP DỰ TOÁN KINH PHÍ BỒI THƯỜNG, HỖ TRỢ, TÁI ĐỊNH CƯ</h2>
    <p class="center italic">(Kèm theo Phương án bồi thường, hỗ trợ, tái định cư dự án: ${escHtml(state.project.name||'.....')})</p>
    <table><thead><tr><th>Mục</th><th>Nội dung</th><th>Thành tiền (đ)</th></tr></thead><tbody>${tr}</tbody></table>
    <p class="small italic">Ghi chú: Biểu dựng theo cấu trúc phổ biến của Biểu 3B (Sở Tài chính) — cần đối chiếu, điều chỉnh mục/nội dung theo mẫu hiện hành của địa phương trước khi trình duyệt.</p>
    ${signBlock()}
  `;
  wordExport('Bieu 3B', body, 'GPMB-Bieu-3B.doc');
}

/* --- 10.5 Thông báo thu hồi đất --- */
function exportNoticeWord(){
  const owners = buildOwners().filter(o=>o.land.length);
  const rows = owners.map((o,i)=>`<tr><td class="center">${i+1}</td><td>${escHtml(o.name)}</td><td class="center">${escHtml(o.byear)}</td><td class="center">${escHtml(o.cccd)}</td><td class="right">${fmt(sumBy(o.land,r=>num(r.areaTaken)))}</td></tr>`).join('');
  const totalArea = sumBy(state.land, r=>num(r.areaTaken));
  const body = `
    ${headerBlock(state.docInfo.noticeNo)}
    <h1>THÔNG BÁO</h1>
    <h2>Về việc thu hồi đất để ${escHtml(state.docInfo.reason)}</h2>
    <p class="center italic">Dự án/công trình: ${escHtml(state.project.name||'.....')} — Địa điểm: ${escHtml(state.project.location||'.....')}</p>
    ${legalBasisHtml()}
    <p>${escHtml(state.docInfo.org)} thông báo về việc thu hồi đất để thực hiện dự án nêu trên như sau:</p>
    <p><b>1. Diện tích đất dự kiến thu hồi:</b> ${fmt(totalArea)} m², của ${owners.length} người/hộ có đất thu hồi (danh sách chi tiết kèm theo).</p>
    <p><b>2. Dự kiến kế hoạch điều tra, khảo sát, đo đạc, kiểm đếm:</b> theo kế hoạch tổ chức thực hiện của Hội đồng bồi thường, hỗ trợ, tái định cư.</p>
    <p><b>3. Đề nghị người có đất thu hồi</b> phối hợp với đơn vị, tổ chức thực hiện nhiệm vụ bồi thường, hỗ trợ, tái định cư trong việc điều tra, khảo sát, đo đạc, kiểm đếm để xây dựng phương án bồi thường, hỗ trợ, tái định cư.</p>
    <p class="bold">DANH SÁCH NGƯỜI CÓ ĐẤT THU HỒI</p>
    <table><thead><tr><th>STT</th><th>Họ và tên</th><th>Năm sinh</th><th>Số CCCD</th><th>Diện tích thu hồi (m²)</th></tr></thead><tbody>${rows}</tbody></table>
    ${signBlock()}
  `;
  wordExport('Thong bao thu hoi dat', body, 'GPMB-Thong-bao-thu-hoi-dat.doc');
}

/* --- 10.6 Quyết định --- */
function exportDecisionWord(){
  const owners = buildOwners();
  const totalArea = sumBy(state.land, r=>num(r.areaTaken));
  const grand = sumBy(owners, o=>o.grandTotal);
  const rows = owners.map((o,i)=>`<tr><td class="center">${i+1}</td><td>${escHtml(o.name)}</td><td class="center">${escHtml(o.byear)}</td><td class="center">${escHtml(o.cccd)}</td><td class="right">${fmt(sumBy(o.land,r=>num(r.areaTaken)))}</td><td class="right">${fmt(o.grandTotal)}</td></tr>`).join('');
  const body = `
    ${headerBlock(state.docInfo.decisionNo)}
    <h1>QUYẾT ĐỊNH</h1>
    <h2>Về việc thu hồi đất và phê duyệt phương án bồi thường, hỗ trợ, tái định cư</h2>
    <p class="center italic">Dự án/công trình: ${escHtml(state.project.name||'.....')} — Địa điểm: ${escHtml(state.project.location||'.....')}</p>
    <p class="center bold">${escHtml((state.docInfo.signerTitle||'CHỦ TỊCH')+' '+ (state.docInfo.org||''))}</p>
    ${legalBasisHtml()}
    <p><b>QUYẾT ĐỊNH:</b></p>
    <p><b>Điều 1.</b> Thu hồi ${fmt(totalArea)} m² đất của ${owners.length} người/hộ có đất thu hồi để ${escHtml(state.docInfo.reason)}, thực hiện dự án ${escHtml(state.project.name||'.....')} tại ${escHtml(state.project.location||'.....')} (có danh sách kèm theo).</p>
    <p><b>Điều 2.</b> Phê duyệt phương án bồi thường, hỗ trợ, tái định cư với tổng kinh phí là <b>${fmt(grand)} đồng</b> (chi tiết theo Biểu tổng theo hộ và Biểu 3B kèm theo).</p>
    <p><b>Điều 3.</b> Đơn vị, tổ chức thực hiện nhiệm vụ bồi thường, hỗ trợ, tái định cư, Ủy ban nhân dân cấp xã nơi có đất thu hồi và các cơ quan, tổ chức, cá nhân có liên quan chịu trách nhiệm thi hành Quyết định này.</p>
    <p class="bold">DANH SÁCH NGƯỜI CÓ ĐẤT THU HỒI KÈM THEO QUYẾT ĐỊNH</p>
    <table><thead><tr><th>STT</th><th>Họ và tên</th><th>Năm sinh</th><th>Số CCCD</th><th>Diện tích thu hồi (m²)</th><th>Số tiền được bồi thường, hỗ trợ (đ)</th></tr></thead><tbody>${rows}<tr class="bold"><td colspan="5">TỔNG CỘNG</td><td class="right">${fmt(grand)}</td></tr></tbody></table>
    <p class="small italic">Nơi nhận: Như Điều 3; Lưu: VT.</p>
    ${signBlock()}
  `;
  wordExport('Quyet dinh thu hoi dat', body, 'GPMB-Quyet-dinh.doc');
}
function exportHouseholdWord(){
  const owners = buildOwners();
  const d = state.docInfo;
  const rows = owners.map((o,i)=>`<tr><td class="center">${i+1}</td><td>${escHtml(o.name)}</td><td class="center">${escHtml(o.byear)}</td><td class="center">${escHtml(o.cccd)}</td><td class="right">${fmtOrDash(o.totalLand)}</td><td class="right">${fmtOrDash(o.totalJob)}</td><td class="right">${fmtOrDash(o.totalLife)}</td><td class="right">${fmtOrDash(o.totalProduction)}</td><td class="right">${fmtOrDash(o.totalCrop)}</td><td class="right">${fmtOrDash(o.totalVkt)}</td><td class="right">${fmtOrDash(o.totalGrave)}</td><td class="right bold">${fmt(o.mainTotal)}</td><td></td></tr>`).join('');
  const A = sumBy(owners, o=>o.mainTotal);
  const B = sumBy(state.staffCost, staffAmount);
  const C = mapSurveyGrandTotal();
  const body = `
    <table class="no-border"><tr>
      <td class="no-border center bold" style="width:50%;">${escHtml(d.org||'ỦY BAN NHÂN DÂN XÃ .....................')}<br>${escHtml(d.boardName||'HỘI ĐỒNG BỒI THƯỜNG - GPMB')}</td>
      <td class="no-border center bold" style="width:50%;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM<br>Độc lập - Tự do - Hạnh phúc</td>
    </tr></table>
    <h1>BIỂU TỔNG HỢP KINH PHÍ BỒI THƯỜNG, ĐẤT, HỖ TRỢ, TÁI ĐỊNH CƯ</h1>
    <h2>THỰC HIỆN DỰ ÁN${state.project.name?': '+escHtml(state.project.name):''}</h2>
    <p class="center italic">(Kèm theo Quyết định số: ${escHtml(d.decisionNo||'..... /QĐ-UBND')} ${escHtml(d.decisionDate||'ngày ..... tháng ..... năm .....')} của ${escHtml(d.org||'UBND .....................')})</p>
    <p class="right small">ĐVT: vnđ</p>
    <table><thead><tr><th>STT</th><th>Tên chủ sử dụng</th><th>Năm sinh</th><th>Số căn cước</th><th>Về đất</th><th>HT chuyển đổi nghề TKVL</th><th>HT ổn định đời sống</th><th>Hỗ trợ ổn định sản xuất</th><th>Cây trồng vật nuôi</th><th>Vật kiến trúc</th><th>Mồ mả</th><th>Tổng</th><th>Ghi chú</th></tr></thead>
    <tbody>${rows}
    <tr><td class="center bold">A</td><td colspan="10">Kinh phí người sử dụng đất</td><td class="right bold">${fmt(A)}</td><td class="small">= Tổng</td></tr>
    <tr><td class="center bold">B</td><td colspan="10">Kinh phí tổ chức thực hiện BTGPMB</td><td class="right bold">${fmt(B)}</td><td class="small">= biểu chấm công công việc</td></tr>
    <tr><td class="center bold">C</td><td colspan="10">Kinh phí công tác đo vẽ bản đồ địa chính</td><td class="right bold">${fmt(C)}</td><td class="small">= table đo vẽ bản đồ</td></tr>
    <tr class="bold"><td class="center"></td><td colspan="10">TỔNG KINH PHÍ (A+B+C)</td><td class="right">${fmt(A+B+C)}</td><td class="small">=A+B+C</td></tr>
    </tbody></table>
    ${signBlock()}
  `;
  wordExport('Bieu tong theo ho', body, 'GPMB-Bieu-tong-theo-ho.doc');
}

/* ===================== INIT ===================== */
renderMain();
</script>
</body>
</html>
