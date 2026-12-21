<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Sổ thi đua 11A2 V1.9 — Duyệt thành viên trang chính</title>
<script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.8.0/mammoth.browser.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<style>
*{box-sizing:border-box}html{font-family:'Segoe UI',Arial,sans-serif}body{margin:0;background:#f3f7fb;color:#18324a;font:14px 'Segoe UI',Arial,sans-serif;-webkit-font-smoothing:antialiased}button,input,select,textarea{font:inherit;font-family:'Segoe UI',Arial,sans-serif}
header{background:linear-gradient(135deg,#075985,#0f766e);color:#fff;padding:22px 25px}
header h1{margin:0 0 5px;font-size:25px}.wrap{max-width:1450px;margin:auto;padding:18px}
.tabs{display:flex;gap:9px;flex-wrap:wrap;justify-content:center;align-items:center;margin:0 auto 16px;max-width:1200px}.tab,.btn{border:0;border-radius:9px;padding:10px 14px;font-weight:bold;cursor:pointer}
.tab{background:#fff;color:#17324d;box-shadow:0 2px 8px #0001}.tab.active,.primary{background:#2563eb;color:#fff}.green{background:#059669;color:#fff}.red{background:#dc2626;color:#fff}.gray{background:#e8eef5}
.card{background:#fff;border-radius:14px;padding:17px;margin-bottom:16px;box-shadow:0 3px 15px #0001}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px}.stat{background:#eef7ff;padding:15px;border-radius:12px}.stat b{display:block;font-size:26px;margin-top:4px}
.toolbar{display:flex;gap:10px;flex-wrap:wrap;align-items:end}.field{flex:1;min-width:170px}label{font-weight:bold;font-size:12px}
input,select{width:100%;padding:9px;border:1px solid #ccd8e5;border-radius:8px;margin-top:4px}
table{width:100%;border-collapse:collapse}th,td{padding:8px;border-bottom:1px solid #e3e9ef;text-align:left;vertical-align:top}th{background:#f5f8fb}
.scroll{overflow:auto;max-height:62vh}.violation-list{min-width:240px;line-height:1.45}.hidden{display:none}.notice{padding:12px;background:#eff6ff;border-left:4px solid #2563eb;border-radius:8px}
.good{color:#087443;font-weight:bold}.bad{color:#b91c1c;font-weight:bold}.badge{display:inline-block;padding:5px 9px;border-radius:18px;font-weight:bold}.sort-group{display:inline-flex;gap:3px;margin-left:5px;vertical-align:middle}.sort-group button{border:0;background:#e8eef5;color:#17324d;border-radius:5px;padding:2px 5px;font-size:11px;font-weight:bold;cursor:pointer;line-height:1.2}.sort-group button:hover{background:#cbdff5}.sort-group button.active{background:#2563eb;color:#fff}
.tot{background:#dcfce7;color:#166534}.kha{background:#e0f2fe;color:#075985}.dat{background:#fef3c7;color:#92400e}.chua{background:#fee2e2;color:#991b1b}
.quick{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:8px}.quick button{text-align:left}
@media(max-width:700px){.wrap{padding:9px}header h1{font-size:20px}}

.head-grid{max-width:1450px;margin:auto;display:grid;grid-template-columns:180px 1fr 230px;align-items:center;gap:20px}
.school-logo{text-align:left;min-height:105px;display:flex;flex-direction:column;align-items:flex-start;justify-content:center}
.school-logo img{width:95px;height:95px;object-fit:contain;background:#fff;border-radius:12px;padding:5px;display:none}
.logo-upload{margin-top:6px;background:#fff;color:#075985;padding:6px 9px;border-radius:7px;font-size:11px;font-weight:bold;cursor:pointer}
#logoFile{display:none}
.head-title{text-align:center}
.head-title h1{margin:0 0 5px;font-size:28px;letter-spacing:.3px}
.head-title>div{font-size:19px;font-weight:bold}
.head-title small{display:block;margin-top:7px;opacity:.92}
.teacher-box{text-align:left;background:#ffffff1c;border:1px solid #ffffff55;border-radius:12px;padding:14px 17px;font-size:17px}
.teacher-box strong{display:block;margin-top:5px;font-size:19px}
@media(max-width:800px){.head-grid{grid-template-columns:90px 1fr;gap:10px}.teacher-box{grid-column:1/-1;text-align:center}.head-title h1{font-size:20px}.head-title>div{font-size:15px}.school-logo img{width:75px;height:75px}}


.plan-wrap{max-width:1250px;margin:0 auto}
.plan-title{text-align:center;margin-bottom:18px}
.plan-title h2{margin:0 0 6px;font-size:25px}
.plan-title p{margin:0;color:#647789}
.plan-nav{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:18px}
.plan-card{position:relative;min-height:170px;border:0;border-radius:18px;overflow:hidden;cursor:pointer;background:#fff;box-shadow:0 5px 18px #0002;transition:.2s;display:flex;flex-direction:column;justify-content:flex-end;text-align:left;padding:0}
.plan-card:hover{transform:translateY(-4px);box-shadow:0 10px 25px #0003}
.plan-img{height:105px;display:flex;align-items:center;justify-content:center;font-size:54px;background:linear-gradient(135deg,#e0f2fe,#dbeafe)}
.plan-card:nth-child(2) .plan-img{background:linear-gradient(135deg,#dcfce7,#ccfbf1)}
.plan-card:nth-child(3) .plan-img{background:linear-gradient(135deg,#fef3c7,#ffedd5)}
.plan-card:nth-child(4) .plan-img{background:linear-gradient(135deg,#fce7f3,#f3e8ff)}
.plan-card:nth-child(5) .plan-img{background:linear-gradient(135deg,#e0e7ff,#dbeafe)}
.plan-card:nth-child(6) .plan-img{background:linear-gradient(135deg,#cffafe,#ccfbf1)}
.plan-body{padding:12px 14px 15px}.plan-body b{display:block;font-size:16px}.plan-body span{display:block;color:#647789;font-size:12px;margin-top:4px}
.plan-content{margin-top:20px}
.plan-panel{display:none}.plan-panel.active{display:block}
.plan-empty{text-align:center;padding:30px;color:#647789;background:#f8fafc;border-radius:12px}
@media(max-width:700px){.plan-nav{grid-template-columns:repeat(2,1fr)}.plan-card{min-height:145px}.plan-img{height:80px;font-size:42px}}

/* ===== MOBILE RESPONSIVE ===== */
*{box-sizing:border-box}
html,body{width:100%;max-width:100%;overflow-x:hidden}
body{margin:0}
img{max-width:100%;height:auto}
button,input,select,textarea{font-size:16px;max-width:100%}
@media (max-width:768px){
  body{font-size:14px}
  .container,.wrap,.main,.content{width:100%!important;max-width:100%!important;padding-left:10px!important;padding-right:10px!important}
  header,.header,.topbar{padding:10px!important}
  h1{font-size:22px!important;line-height:1.25}
  h2{font-size:18px!important}
  h3{font-size:16px!important}
  .grid{grid-template-columns:1fr!important}
  .grid-2,.grid-3,.grid-4{grid-template-columns:1fr!important}
  .cards,.stats,.stat-grid{grid-template-columns:repeat(2,minmax(0,1fr))!important;gap:8px!important}
  .tabs,.nav,.nav-tabs,.toolbar{display:flex!important;flex-wrap:wrap!important;gap:6px!important;justify-content:center!important}
  .tabs button,.nav button,.nav-tabs button,.toolbar button{flex:1 1 auto;min-height:42px}
  .card{padding:10px!important}
  .table-wrap,.table-responsive,.scroll{width:100%;overflow-x:auto!important;-webkit-overflow-scrolling:touch}
  table{min-width:760px}
  th,td{padding:7px 8px!important;white-space:nowrap}
  .form-row{display:flex!important;flex-direction:column!important;gap:8px!important}
  .form-row>*{width:100%!important}
  input,select,textarea,button{min-height:42px}
  textarea{min-height:90px}
  .modal{width:calc(100vw - 20px)!important;max-width:calc(100vw - 20px)!important;margin:10px}
  .modal-content{width:100%!important}
  .logo,.logo-img{max-width:90px!important;max-height:90px!important}
  .dashboard-actions{display:grid!important;grid-template-columns:1fr 1fr!important;gap:7px}
  .dashboard-actions button{width:100%}
  .hide-mobile{display:none!important}
}
@media (max-width:420px){
  .cards,.stats,.stat-grid{grid-template-columns:1fr!important}
  h1{font-size:20px!important}
  .dashboard-actions{grid-template-columns:1fr!important}
  table{min-width:700px}
}
/* Safe-area support for phones with a notch */
@supports(padding:max(0px)){
  body{padding-bottom:max(8px,env(safe-area-inset-bottom))}
}

.semester-rating{min-width:110px;padding:5px;border-radius:6px;border:1px solid #b8c5d5;background:#fff;font-weight:600}.muted{display:block;color:#667085;font-size:10px;margin-top:3px}.student-status{min-width:120px;padding:5px;border:1px solid #b8c5d5;border-radius:6px;background:#fff;font-weight:600}</style>
<style>
#authGate label{display:block;font-weight:600;color:#334155}#authGate button{cursor:pointer}
</style>
</head>
<body>
<div id="authGate" style="position:fixed;inset:0;z-index:99999;background:linear-gradient(135deg,#e0f2fe,#d1fae5);display:flex;align-items:center;justify-content:center;padding:18px">
 <div style="background:#fff;width:min(440px,100%);padding:26px;border-radius:18px;box-shadow:0 20px 60px #1234">
 <h2 style="margin-top:0;color:#075985;text-align:center">🔐 Đăng nhập Sổ thi đua 11A2</h2>
 <div style="display:flex;gap:8px;margin-bottom:14px"><button class="btn primary" onclick="authView('login')">Đăng nhập</button><button class="btn gray" onclick="authView('register')">Đăng ký tài khoản</button></div>
 <div id="authLogin">
 <label>Tài khoản</label><input id="authUser" style="width:100%;padding:11px;margin:5px 0 12px;border:1px solid #cbd5e1;border-radius:8px" autocomplete="username" placeholder="Tên đăng nhập">
 <label>Mật khẩu</label><input id="authPass" type="password" style="width:100%;padding:11px;margin:5px 0 14px;border:1px solid #cbd5e1;border-radius:8px" autocomplete="current-password" placeholder="Mật khẩu">
 <button class="btn primary" style="width:100%" onclick="authLogin()">Đăng nhập</button>
 </div>
 <div id="authRegister" style="display:none">
 <label>Tên tài khoản muốn đăng ký</label><input id="regUser" style="width:100%;padding:11px;margin:5px 0 10px;border:1px solid #cbd5e1;border-radius:8px" placeholder="Tên đăng nhập (không dấu cách)">
 <label>Mật khẩu</label><input id="regPass" type="password" style="width:100%;padding:11px;margin:5px 0 10px;border:1px solid #cbd5e1;border-radius:8px" placeholder="Tối thiểu 6 ký tự">
 <label>Nhập lại mật khẩu</label><input id="regPass2" type="password" style="width:100%;padding:11px;margin:5px 0 14px;border:1px solid #cbd5e1;border-radius:8px">
 <button class="btn green" style="width:100%" onclick="authRegister()">Gửi đăng ký để Admin duyệt</button>
 <p class="muted" style="font-size:12px">Tài khoản chỉ đăng nhập được sau khi Admin phê duyệt.</p>
 </div>
 <p id="authMsg" style="color:#b91c1c;font-weight:600"></p>
 <div id="authAdminPanel" style="display:none;border-top:1px solid #e2e8f0;margin-top:15px;padding-top:12px">
 <b>👑 Duyệt đăng ký tài khoản (Admin)</b><div id="pendingAccounts" style="margin-top:8px"></div>
 </div>
 <div style="border-top:1px solid #e2e8f0;margin-top:15px;padding-top:12px">
 <b>Đổi mật khẩu đăng nhập</b>
 <div id="changePassFields" style="display:none">
 <input id="oldAuthPass" type="password" placeholder="Mật khẩu hiện tại" style="width:100%;padding:10px;margin:7px 0;border:1px solid #cbd5e1;border-radius:8px">
 <input id="newAuthPass" type="password" placeholder="Mật khẩu mới (tối thiểu 6 ký tự)" style="width:100%;padding:10px;margin:4px 0;border:1px solid #cbd5e1;border-radius:8px">
 <input id="newAuthPass2" type="password" placeholder="Nhập lại mật khẩu mới" style="width:100%;padding:10px;margin:4px 0 8px;border:1px solid #cbd5e1;border-radius:8px">
 <button class="btn gray" onclick="authChangePass()">Cập nhật mật khẩu</button>
 </div><p id="changePassNote" class="muted">Đăng nhập trước để đổi mật khẩu.</p>
 </div>
 <p style="font-size:11px;color:#64748b;margin-bottom:0">Lưu ý: ứng dụng HTML lưu tài khoản trên trình duyệt hiện tại; đây không phải hệ thống xác thực máy chủ.</p>
 </div>
</div>

<!-- Mã nguồn đã được chuẩn hóa: cấu trúc, liên kết và chức năng sắp xếp theo Tổ. -->
<header><div class="head-grid">
<div class="school-logo"><img id="schoolLogo" alt="Logo trường"><label class="logo-upload" for="logoFile">📷 Chọn logo</label><input id="logoFile" type="file" accept="image/*"></div>
<div class="head-title">
<div class="school">TRƯỜNG THPT PHẠM VĂN ĐỒNG - PHƯỚC HẬU</div>
<h1>THEO DÕI THI ĐUA HỌC SINH 11A2</h1>
<div class="year">NĂM HỌC 2026–2027</div>
<small>“Giá trị của anh đối với thế giới thường được tính bằng điều còn lại sau khi đem tật xấu trừ khỏi điểm tốt” — Benjamin Franklin</small></div>
<div class="teacher-box">
<b><center>Quảng Đại Tiến</center></b>
</div>
</div>
</header>
<div class="wrap">
<div class="tabs">
<button class="tab active" data-tab="dashboard">🏠 Tổng quan</button>
<button class="tab" data-tab="entry">⚡ Nhập nhanh</button>
<button class="tab" data-tab="students">👥 Học sinh</button>
<button class="tab" data-tab="day">📅 Ngày</button>
<button class="tab" data-tab="week">📊 Tuần</button>
<button class="tab" data-tab="month">🗓️ Tháng</button>
<button class="tab" data-tab="semester">🎓 Học kỳ</button>
<button class="tab" data-tab="charts">📈 Biểu đồ</button>
<button class="tab" data-tab="reports">📑 Báo cáo vi phạm</button>
<button class="tab" data-tab="comments">📝 Nhận xét</button>
<button class="tab" data-tab="rules">📚 Thang điểm</button>
<button class="tab" data-tab="plan">🗂️ Kế hoạch</button>
<button class="tab" data-tab="groups">🏅 Xếp loại 4 tổ</button>
<button class="tab" data-tab="backup">🔐 Sao lưu</button>
<a href="https://truong.khanhhoa.edu.vn/C3/NhapDiemDiaPhuong.aspx" target="_blank">
<button class="tab" data-tab="CSDL KH">📅 CSDL Khánh Hòa</button>
</a>
<a href="https://qlvb.khanhhoa.gov.vn/app-view/theme/admin-ex/pages/main.zul" target="_blank">
<button class="tab" data-tab="CSDL KH">📅 V-Office</button>
</a>
</div>
</div>

<section id="dashboard">
<div id="adminApprovalHome" class="card" style="display:none;border:2px solid #0f766e;background:linear-gradient(135deg,#ecfdf5,#f0fdfa)">
 <div class="toolbar" style="justify-content:space-between;align-items:center">
  <div><h2 style="margin:0;color:#065f46">👑 Quản lý duyệt thành viên</h2><p style="margin:5px 0 0;color:#047857">Admin có thể duyệt hoặc từ chối tài khoản đăng ký ngay trên trang chính.</p></div>
  <button class="btn green" onclick="toggleAdminApprovalHome()">🔐 Mở duyệt thành viên <span id="pendingCountHome">0</span></button>
 </div>
 <div id="adminApprovalHomeContent" style="display:none;margin-top:14px;border-top:1px solid #a7f3d0;padding-top:12px">
  <b>📋 Danh sách tài khoản đang chờ duyệt</b>
  <div id="pendingAccountsHome" style="margin-top:8px"></div>
  <hr style="margin:16px 0;border:0;border-top:1px solid #a7f3d0">
  <b>👥 Danh sách thành viên đã được duyệt</b>
  <p style="margin:5px 0;color:#047857">Admin có thể xóa tài khoản thành viên không còn sử dụng. Tài khoản Admin được bảo vệ.</p>
  <div id="approvedMembersHome" style="margin-top:8px"></div>
 </div>
</div>
<div class="card"><div class="toolbar"><div class="field"><label>Tuần hiện tại</label><select id="dashWeek"></select></div><button class="btn green" id="dashExcel">📗 Xuất Excel</button><button class="btn primary" id="dashPrint">🖨️ In báo cáo</button></div></div>
<div class="grid"><div class="stat"><span>👥 Số học sinh</span><b id="nHS">0</b></div><div class="stat"><span>📊 Điểm TB tuần</span><b id="avgW">100</b></div><div class="stat"><span>🏆 Tốt</span><b id="cntGood">0</b></div><div class="stat"><span>⭐ Khá</span><b id="cntKha">0</b></div><div class="stat"><span>✓ Đạt</span><b id="cntDat">0</b></div><div class="stat"><span>⚠️ Chưa đạt</span><b id="cntBad">0</b></div></div>
<div class="card"><h2>🏆 Xếp hạng thi đua tuần</h2><div class="scroll"><table><thead><tr><th>STT</th><th>Mã học sinh</th><th>Họ và tên</th><th>Tổ <span class="sort-group"><button title="Tổ tăng dần" aria-label="Sắp xếp Tổ tăng dần" onclick="sortByGroup('dash','asc')">▲</button><button title="Tổ giảm dần" aria-label="Sắp xếp Tổ giảm dần" onclick="sortByGroup('dash','desc')">▼</button></span></th><th>Điểm tuần</th><th>Trừ</th><th>Cộng</th><th>Xếp loại</th><th>Nội dung vi phạm</th><th>Nhận xét của GVCN</th></tr></thead><tbody id="dashTable"></tbody></table></div></div>
</section>

<section id="entry" class="hidden"><div class="card"><h2>⚡ Nhập điểm cực nhanh</h2><div class="toolbar"><div class="field"><label>Tuần</label><select id="eWeek"></select></div><div class="field"><label>Ngày</label><select id="eDay"><option>Thứ 2</option><option>Thứ 3</option><option>Thứ 4</option><option>Thứ 5</option><option>Thứ 6</option><option>Thứ 7</option></select></div><div class="field"><label>Học sinh</label><select id="eStudent"></select></div></div>
<p class="notice"><b>Điểm tuần = 100 − tổng điểm trừ + tổng điểm cộng.</b> Xếp loại: Tốt ≥80; Khá ≥70; Đạt ≥50; Chưa đạt &lt;50.</p>
<h3>➖ Lỗi vi phạm</h3><div class="quick" id="dedBtns"></div><h3>➕ Thành tích / điểm cộng</h3><div class="quick" id="addBtns"></div>
<h3>📋 Nhật ký trong ngày</h3><div class="scroll"><table><thead><tr><th>Ngày</th><th>Nhóm</th><th>Nội dung</th><th>Điểm</th><th></th></tr></thead><tbody id="elog"></tbody></table></div></div></section>

<section id="students" class="hidden"><div class="card"><h2>👥 Quản lý danh sách học sinh</h2><div class="notice">Excel/CSV hỗ trợ các cột: <b>STT, Họ và tên, Mã HS, Tổ, Ghi chú</b>. Bắt buộc có <b>Họ và tên</b>. Khi nhập lại, phần mềm ưu tiên ghép theo <b>Mã HS</b>, nếu không có thì ghép theo <b>Họ tên</b>, đồng thời giữ nguyên ID cũ để không mất dữ liệu thi đua.</div>
<div class="toolbar"><div class="field"><label>Tệp Excel/CSV</label><input id="excelFile" type="file" accept=".xlsx,.xls,.csv" title="Chọn tệp .xlsx, .xls hoặc .csv"></div><button class="btn primary" id="importBtn">📥 Nhập Excel</button><button class="btn gray" id="templateBtn">📄 Tải mẫu</button><button class="btn green" id="exportStudents">📤 Xuất danh sách</button></div><br>
<div class="toolbar"><div class="field"><label>Thêm học sinh</label><input id="newName" placeholder="Nguyễn Văn A"></div><div class="field"><label>Mã HS</label><input id="newCode" placeholder="HS001"></div><div class="field"><label>Tổ</label><input id="newGroup" placeholder="1"></div><button class="btn green" id="addStudentBtn">+ Thêm</button></div>
<div class="scroll" style="margin-top:12px"><table><thead><tr><th>STT</th><th>Mã HS</th><th>Họ tên</th><th>Tổ <span class="sort-group"><button title="Tổ tăng dần" aria-label="Sắp xếp Tổ tăng dần" onclick="sortByGroup('students','asc')">▲</button><button title="Tổ giảm dần" aria-label="Sắp xếp Tổ giảm dần" onclick="sortByGroup('students','desc')">▼</button></span></th><th>Trạng thái học tập</th><th>Ghi chú</th><th>Thao tác</th></tr></thead><tbody id="studentTable"></tbody></table></div></div></section>

<section id="day" class="hidden"><div class="card"><h2>📅 Báo cáo thi đua theo ngày</h2><div class="toolbar"><div class="field"><label>Tuần</label><select id="dayWeek"></select></div><div class="field"><label>Ngày</label><select id="daySel"><option>Thứ 2</option><option>Thứ 3</option><option>Thứ 4</option><option>Thứ 5</option><option>Thứ 6</option><option>Thứ 7</option></select></div><button class="btn green" id="dayExcel">📗 Excel</button><button class="btn primary" id="dayPrint">🖨️ In</button></div><div id="dayInfo" class="notice" style="margin-top:12px"></div><div class="scroll"><table><thead><tr><th>STT</th><th>Mã HS</th><th>Học sinh</th><th>Tổ <span class="sort-group"><button title="Tổ tăng dần" aria-label="Sắp xếp Tổ tăng dần" onclick="sortByGroup('day','asc')">▲</button><button title="Tổ giảm dần" aria-label="Sắp xếp Tổ giảm dần" onclick="sortByGroup('day','desc')">▼</button></span></th><th>Điểm trừ trong tuần</th><th>Điểm cộng trong tuần</th><th>Điểm tuần</th><th>Nội dung phát sinh trong ngày</th></tr></thead><tbody id="dayTable"></tbody></table></div></div></section>

<section id="week" class="hidden"><div class="card"><h2>📊 Báo cáo thi đua theo tuần</h2><div class="toolbar"><div class="field"><label>Tuần</label><select id="wSel"></select></div><button class="btn green" id="weekExcel">📗 Excel</button><button class="btn primary" id="weekPrint">🖨️ In</button></div><div id="weekInfo" class="notice" style="margin-top:12px"></div><div class="scroll"><table><thead><tr><th>Hạng</th><th>Mã HS</th><th>Học sinh</th><th>Tổ <span class="sort-group"><button title="Tổ tăng dần" aria-label="Sắp xếp Tổ tăng dần" onclick="sortByGroup('week','asc')">▲</button><button title="Tổ giảm dần" aria-label="Sắp xếp Tổ giảm dần" onclick="sortByGroup('week','desc')">▼</button></span></th><th>Điểm</th><th>Xếp loại</th><th>Trừ</th><th>Cộng</th><th>Số lần</th></tr></thead><tbody id="weekTable"></tbody></table></div></div></section>

<section id="month" class="hidden"><div class="card"><h2>🗓️ Báo cáo thi đua theo tháng</h2><div class="toolbar"><div class="field"><label>Tháng</label><input type="month" id="monthSel"></div><button class="btn green" id="monthExcel">📗 Excel</button><button class="btn primary" id="monthPrint">🖨️ In</button></div><p class="notice">Tuần được tự động phân vào tháng theo ngày bắt đầu tuần (năm học 2026–2027, tuần 1 bắt đầu 07/09/2026). Có thể chọn lại tuần nếu lịch thực tế của trường khác.</p><div class="toolbar"><div class="field"><label>Tuần thuộc tháng đang chọn</label><select id="monthWeeks" multiple style="min-height:110px"></select></div><button class="btn purple" id="saveMonthWeeks">💾 Lưu tuần cho tháng</button></div><div class="scroll"><table><thead><tr><th>Hạng</th><th>Mã HS</th><th>Học sinh</th><th>Tổ <span class="sort-group"><button title="Tổ tăng dần" aria-label="Sắp xếp Tổ tăng dần" onclick="sortByGroup('month','asc')">▲</button><button title="Tổ giảm dần" aria-label="Sắp xếp Tổ giảm dần" onclick="sortByGroup('month','desc')">▼</button></span></th><th>Điểm TB tháng</th><th>Xếp loại</th><th>Tổng trừ</th><th>Tổng cộng</th></tr></thead><tbody id="monthTable"></tbody></table></div></div></section>

<section id="semester" class="hidden"><div class="card"><h2>🎓 Báo cáo thi đua theo học kỳ</h2><div class="toolbar"><div class="field"><label>Học kỳ</label><select id="semSel"><option value="1">Học kỳ I — tuần 1–18</option><option value="2">Học kỳ II — tuần 19–35</option></select></div><button class="btn green" id="semExcel">📗 Excel</button><button class="btn primary" id="semPrint">🖨️ In</button></div><p class="notice">Điểm HK = trung bình các điểm tuần có dữ liệu trong học kỳ. Xếp loại được gợi ý tự động theo điểm; GVCN có thể chọn lại xếp loại cho từng học sinh, dữ liệu được lưu riêng theo từng học kỳ.</p><div class="scroll"><table><thead><tr><th>Hạng</th><th>Mã HS</th><th>Học sinh</th><th>Tổ <span class="sort-group"><button title="Tổ tăng dần" aria-label="Sắp xếp Tổ tăng dần" onclick="sortByGroup('semester','asc')">▲</button><button title="Tổ giảm dần" aria-label="Sắp xếp Tổ giảm dần" onclick="sortByGroup('semester','desc')">▼</button></span></th><th>Điểm TB HK</th><th>Xếp loại</th><th>Số tuần</th><th>Tổng trừ</th><th>Tổng cộng</th></tr></thead><tbody id="semTable"></tbody></table></div></div></section>

<section id="charts" class="hidden"><div class="card"><h2>📈 Biểu đồ thi đua</h2><div class="toolbar"><div class="field"><label>Tuần</label><select id="chartWeek"></select></div><div class="field"><label>Loại biểu đồ</label><select id="chartType"><option value="bar">Điểm theo học sinh</option><option value="pie">Cơ cấu xếp loại</option><option value="group">Điểm TB theo tổ</option></select></div></div><canvas id="chart" height="120"></canvas></div></section>

<section id="reports" class="hidden"><div class="card"><h2>📑 Báo cáo học sinh vi phạm theo tuần / tháng</h2><div class="toolbar"><div class="field"><label>Loại báo cáo</label><select id="violationScope"><option value="week">Theo tuần</option><option value="month">Theo tháng</option></select></div><div class="field"><label>Tuần</label><select id="violationWeek"></select></div><div class="field"><label>Tháng</label><select id="violationMonth"><option value="9">Tháng 9/2026</option><option value="10">Tháng 10/2026</option><option value="11">Tháng 11/2026</option><option value="12">Tháng 12/2026</option><option value="1">Tháng 1/2027</option><option value="2">Tháng 2/2027</option><option value="3">Tháng 3/2027</option><option value="4">Tháng 4/2027</option><option value="5">Tháng 5/2027</option></select></div><button class="btn primary" id="buildViolationReport">🔎 Lập báo cáo</button><button class="btn green" id="exportViolationReport">📤 Xuất CSV</button><button class="btn gray" id="printViolationReport">🖨️ In báo cáo</button></div><div class="grid"><div class="stat"><span>👥 Học sinh vi phạm</span><b id="reportStudents">0</b></div><div class="stat"><span>⚠️ Tổng lượt vi phạm</span><b id="reportEvents">0</b></div><div class="stat"><span>🔁 Vi phạm nhiều lần</span><b id="reportRepeat">0</b></div></div><p class="notice" id="reportCaption">Chọn tuần hoặc tháng để lập báo cáo.</p><div class="scroll"><table><thead><tr><th>STT</th><th>Mã HS</th><th>Họ và tên</th><th>Tổ</th><th>Số lượt</th><th>Nội dung vi phạm</th><th>Ngày / thứ</th><th>Tổng điểm trừ</th></tr></thead><tbody id="violationReportTable"></tbody></table></div><h3>Nhận xét và hướng khắc phục</h3><textarea id="violationReportNote" placeholder="Nhận xét tình hình, học sinh cần quan tâm, biện pháp giáo dục và phối hợp phụ huynh..."></textarea></div></section>

<section id="comments" class="hidden"><div class="card"><h2>📝 Nhận xét GVCN</h2><div class="toolbar"><div class="field"><label>Phạm vi</label><select id="commentScope"><option value="week">Theo tuần</option><option value="month">Theo tháng</option><option value="semester">Theo học kỳ</option></select></div><div class="field"><label>Đối tượng</label><select id="commentStudent"></select></div></div><textarea id="commentText" placeholder="Nhập nhận xét, ưu điểm, hạn chế, hướng khắc phục..."></textarea><div class="actions" style="margin-top:8px"><button class="btn primary" id="saveComment">💾 Lưu nhận xét</button><button class="btn gray" id="printComment">🖨️ In nhận xét</button></div><hr><div class="notice">Các nhận xét được lưu cục bộ trên thiết bị. Có thể sao lưu toàn bộ dữ liệu ở mục 🔐 Sao lưu.</div></div></section>

<section id="rules" class="hidden"><div class="card"><h2>📚 Thang điểm</h2><p class="notice">Dùng nút ✏️ Sửa để điều chỉnh nhóm, nội dung và mức điểm. Các lần ghi nhận đã có trong nhật ký được giữ nguyên; thay đổi áp dụng cho những lần ghi nhận mới.</p><h3>I. Điểm trừ</h3><div class="scroll"><table><thead><tr><th>Nhóm</th><th>Nội dung</th><th>Điểm</th><th>Thao tác</th></tr></thead><tbody id="rD"></tbody></table></div><h3>II. Điểm cộng</h3><div class="scroll"><table><thead><tr><th>Nhóm</th><th>Nội dung</th><th>Mức</th><th>Thao tác</th></tr></thead><tbody id="rA"></tbody></table></div><h3>III. Mục cộng/trừ tùy chỉnh</h3><div class="toolbar"><div class="field"><label>Loại</label><select id="customType"><option value="add">➕ Cộng</option><option value="ded">➖ Trừ</option></select></div><div class="field"><label>Nội dung</label><input id="customName"></div><div class="field"><label>Điểm</label><input id="customScore" type="number" min="1" step="1"></div><button class="btn primary" id="addRule">+ Thêm</button></div><div class="scroll"><table><thead><tr><th>Loại</th><th>Nội dung</th><th>Điểm</th><th></th></tr></thead><tbody id="customRules"></tbody></table></div></div></section>

<section id="plan" class="hidden"><div class="card"><h2 style="text-align:center">🗂️ KẾ HOẠCH CHỦ NHIỆM 11A2</h2><p class="muted" style="text-align:center">Mẫu kế hoạch năm học, tháng, tuần, công tác chủ nhiệm và hoạt động giáo dục.</p>
<div class="plan-nav"><button class="plan-card" data-plan="year"><div class="plan-img">📅</div><div class="plan-body"><b>Kế hoạch năm học</b><span>Mục tiêu, chỉ tiêu, nhiệm vụ</span></div></button><button class="plan-card" data-plan="month"><div class="plan-img">🗓️</div><div class="plan-body"><b>Kế hoạch tháng</b><span>Nhiệm vụ và chỉ tiêu từng tháng</span></div></button><button class="plan-card" data-plan="week"><div class="plan-img">📋</div><div class="plan-body"><b>Kế hoạch tuần</b><span>Công việc trọng tâm từng tuần</span></div></button><button class="plan-card" data-plan="class"><div class="plan-img">🏫</div><div class="plan-body"><b>Công tác chủ nhiệm</b><span>Nề nếp, học tập, phụ huynh</span></div></button><button class="plan-card" data-plan="activity"><div class="plan-img">🎯</div><div class="plan-body"><b>Hoạt động giáo dục</b><span>Trải nghiệm, phong trào, Đoàn</span></div></button><button class="plan-card" data-plan="drive"><div class="plan-img">☁️</div><div class="plan-body"><b>Google Drive</b><span>Liên kết thư mục kế hoạch</span></div></button></div>
<div class="plan-panel active" id="plan-year"><div class="two"><div class="card"><h3>🎯 Mục tiêu năm học</h3><textarea data-plan-key="year_goal" placeholder="Mục tiêu về nền nếp, học tập, thi đua, kỹ năng..."></textarea></div><div class="card"><h3>📌 Chỉ tiêu</h3><textarea data-plan-key="year_target" placeholder="Chỉ tiêu học tập, hạnh kiểm, thi đua..."></textarea></div></div></div>
<div class="plan-panel" id="plan-month"><div class="card"><h3>🗓️ Kế hoạch tháng</h3><input type="month" id="planMonth"><textarea data-plan-key="month" placeholder="Nội dung công việc, chỉ tiêu, phối hợp phụ huynh..."></textarea></div></div>
<div class="plan-panel" id="plan-week"><div class="card"><h3>📋 Kế hoạch tuần</h3><div class="toolbar"><div class="field"><label>Tuần</label><select id="planWeek"></select></div>
<div class="field"><label>Import kế hoạch tuần của trường (tệp giáo viên cung cấp)</label><input id="schoolWeekFile" type="file" multiple accept=".docx,.pdf,.txt,.html,.htm,.csv"></div>
<button class="btn green" id="importSchoolWeek">📥 Import nội dung tệp</button></div>
<p class="notice">Chọn một hoặc nhiều tệp kế hoạch tuần của trường để trích xuất nội dung và bổ sung vào kế hoạch tuần đang chọn. Hỗ trợ DOCX, PDF, TXT, HTML và CSV. Nội dung import sẽ được ghép vào ô kế hoạch; kiểm tra rồi bấm “Lưu kế hoạch tuần”.</p>
<textarea id="planWeekText" placeholder="1. Nền nếp...&#10;2. Học tập...&#10;3. Thi đua...&#10;4. Hoạt động Đoàn...&#10;5. Phối hợp phụ huynh..."></textarea><button class="btn primary" id="saveWeekPlan" style="margin-top:8px">💾 Lưu kế hoạch tuần</button></div></div>
<div class="plan-panel" id="plan-class"><div class="card"><h3>🏫 Công tác chủ nhiệm</h3><textarea data-plan-key="class" placeholder="Theo dõi sĩ số; nền nếp; học tập; đạo đức; kỹ năng sống; phối hợp cha mẹ học sinh; công tác Đoàn..."></textarea></div></div>
<div class="plan-panel" id="plan-activity"><div class="card"><h3>🎯 Hoạt động giáo dục</h3><textarea data-plan-key="activity" placeholder="Hoạt động tập thể, trải nghiệm, hướng nghiệp, phong trào, lao động..."></textarea></div></div>
<div class="plan-panel" id="plan-drive"><div class="card"><h3>☁️ Google Drive</h3><p class="notice">Phiên bản HTML chạy độc lập không thể tự đăng nhập và ghi file trực tiếp vào Drive. Bạn có thể lưu liên kết thư mục Drive, mở nhanh, đồng thời sao lưu JSON để tải lên Drive.</p><input id="driveUrl" type="url" placeholder="https://drive.google.com/drive/folders/..."><div class="actions" style="margin-top:8px"><button class="btn primary" id="saveDrive">💾 Lưu liên kết</button><button class="btn green" id="openDrive">📂 Mở Drive</button></div><div id="driveStatus" class="notice" style="margin-top:10px"></div></div></div>

</div></section>


<section id="groups" class="hidden">
<div class="card">
<h2>🏅 Xếp loại thi đua 4 tổ và tổng hợp toàn lớp</h2>
<p class="notice">Chọn tuần cần đánh giá, phân công tổ trưởng cho từng tổ. Danh sách thành viên lấy theo cột “Tổ” trong mục Học sinh. Xếp loại cá nhân theo thang điểm hiện hành: Tốt ≥ 80; Khá ≥ 70; Đạt ≥ 50; Chưa đạt &lt; 50.</p>
<div class="toolbar">
 <div class="field"><label>Tuần xếp loại</label><select id="groupWeek"></select></div>
 <button class="btn green" id="groupExcel">📗 Xuất Excel (4 tổ + toàn lớp)</button>
 <button class="btn primary" id="groupPrint">🖨️ In danh sách tổng hợp</button>
</div>
<div id="groupLeaderSettings" class="grid" style="margin-top:12px"></div>
<div id="groupReports"></div>
</div>
</section>
<section id="backup" class="hidden"><div class="card"><h2>🔐 Sao lưu & khôi phục dữ liệu</h2><div class="grid"><div class="card"><h3>💾 Sao lưu</h3><p>Xuất toàn bộ học sinh, điểm, nhận xét, kế hoạch, logo và cấu hình thành tệp JSON.</p><button class="btn primary" id="backupBtn">⬇️ Tải bản sao lưu</button></div><div class="card"><h3>♻️ Khôi phục</h3><p>Chọn tệp JSON đã sao lưu. Dữ liệu hiện tại sẽ được thay thế sau khi xác nhận.</p><input id="restoreFile" type="file" accept=".json"><button class="btn orange" id="restoreBtn" style="margin-top:8px">♻️ Khôi phục</button></div><div class="card"><h3>🗑️ Xóa dữ liệu</h3><p>Chỉ dùng khi muốn tạo sổ mới. Nên sao lưu trước.</p><button class="btn red" id="resetBtn">Xóa toàn bộ dữ liệu</button></div></div></div></section>
</div>

<script>
const initial = {"students":[],"events":[],"schoolYear":"2026-2027","currentWeek":1,"deductions":[["Tác phong","Đồng phục không đúng quy định; quần áo sai thiết kế; không mang giày/sandal; đạp quai hậu; không có bảng tên; không đeo huy hiệu Đoàn đối với Đoàn viên.",10],["Tác phong","Không nghiêm túc: không bỏ áo vào trong quần.",5],["Chuyên cần","Sinh hoạt 15 phút không nghiêm túc/không đúng chủ đề; làm việc riêng; đối phó.",3],["Chuyên cần","Tập trung thể dục giữa giờ chậm; TDGG không nghiêm túc/tập đối phó.",5],["Chuyên cần","Trốn TDGG; không chào cờ; không tập trung khi có hiệu lệnh đột xuất.",10],["Chuyên cần","Vắng không phép trong các buổi lễ do nhà trường tổ chức.",20],["Chuyên cần","Không nộp sổ cờ đỏ, sổ đầu bài, sổ theo dõi.",5],["Chuyên cần","Vắng học có phép.",3],["Chuyên cần","Vắng học không phép (kể cả thể dục).",10],["Chuyên cần","Trốn học.",10],["Chuyên cần","Đi học trễ; vào lớp trễ; ngồi dưới căntin/tập trung ngoài lan can khi có hiệu lệnh vào lớp.",7],["Trật tự","Lớp bị xếp loại TB trong sổ đầu bài.",10],["Trật tự","Lớp bị xếp loại Yếu trong sổ đầu bài.",20],["Vệ sinh","HS xả rác/khạc nhổ bừa bãi; trực nhật chậm.",50],["Vệ sinh","Mang đồ ăn, nước uống vào lớp; ăn/uống trong lớp; mang đồ ăn/uống hoặc rác vào nhà vệ sinh.",50],["Vệ sinh","Lớp/hành lang/vị trí phân công không sạch; không đổ rác; hộc bàn có rác; bàn ghế không ngay ngắn; không hoàn thành trực tuần; lớp đứng cuối không làm lao động.",25],["Vệ sinh","Thiếu dụng cụ trong lớp học (khăn bàn, bình hoa, thước, sọt rác, chổi, khăn lau bảng…).",5],["Quy định cấm","Nói tục, chửi thề; thái độ không tốt với bạn bè, cờ đỏ.",20],["Quy định cấm","Vẽ bậy lên tường, bàn ghế, lan can…",20],["Quy định cấm","Nhuộm tóc/cắt tóc không phù hợp; sơn móng; khuyên mũi; nam đeo khuyên tai; nữ mang nhiều trang sức; tô son đậm.",30],["Quy định cấm","Xúc phạm, vô lễ với CB-GV-CNV trong và ngoài nhà trường.",40],["Quy định cấm","Ra ngoài phạm vi trường học khi chưa được phép.",20],["Quy định cấm","Tham gia đánh nhau trong và ngoài nhà trường.",40],["Quy định cấm","Vi phạm luật giao thông: đi xe máy; xe đạp điện không đội mũ BH; chở người quá quy định.",50],["Quy định cấm","Ngồi trên bàn học, bàn giáo viên, lan can.",20],["Quy định cấm","Uống rượu, bia trong và ngoài trường.",40],["Quy định cấm","Mang hoặc sử dụng thuốc hút, singum vào lớp/trường.",50],["Quy định cấm","Sử dụng/lưu trữ văn hoá phẩm không phục vụ mục đích học tập, không lành mạnh.",50],["Quy định cấm","Sử dụng điện thoại di động trong giờ học khi không được GV cho phép; sạc điện thoại trong nhà trường.",50],["Quy định cấm","Làm hỏng tài sản nhà trường, phá hoại cây xanh, gây cháy.",50],["Quy định cấm","Mang tài sản nhà trường ra khỏi khuôn viên khi chưa được phép.",50],["Quy định cấm","Không khóa cửa hoặc không tắt quạt, điện khi ra về.",50],["Quy định cấm","Cờ đỏ theo dõi không chính xác, bỏ qua lỗi vi phạm.",20],["Quy định cấm","Trèo tường, chui rào.",50],["Quy định cấm","Không thực hiện tổng vệ sinh lớp mỗi tháng 1 lần vào tuần cuối tháng.",100]],"additions":[["Cộng – trừ","Nhặt được của rơi trả lại. Trường hợp cố ý sắp xếp để được cộng điểm: trừ 20 và cảnh cáo.",20],["Cộng – trừ","Có công báo giám thị thông tin có lợi sau khi xác minh đúng; bao che/giả dối: trừ 30.",30],["Cộng – trừ","Clip giới thiệu sách đạt yêu cầu: +30 điểm/clip, tối đa 2 clip/tuần.",30],["Cộng – trừ","Các nội dung khác tùy thực tế để cộng/trừ điểm.",0]],"schoolName":"Trường THPT Phạm Văn Đồng - Phước Hậu","teacher":"Quảng Đại Tiến","customRules":[],"comments":{},"plans":{},"logo":"data:image/jpeg;base64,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","drivePlanUrl":""};
const KEY='so_thi_dua_11A2_2026_2027_pro';
let db=JSON.parse(localStorage.getItem(KEY)||'null')||initial;
if(!db.logo){db.logo=initial.logo;save();}
db.students ||= []; db.events ||= []; db.customRules ||= []; db.comments ||= {}; db.plans ||= {}; db.monthWeeks ||= {}; db.currentWeek ||= 1;
db.groupLeaders ||= {'1':'','2':'','3':'','4':''};
defaultMonthWeeks();
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));
function save(){localStorage.setItem(KEY,JSON.stringify(db))}
function classifyText(x){return x>=80?'Tốt':x>=70?'Khá':x>=50?'Đạt':'Chưa đạt'}
function classify(x){let c=classifyText(x);return '<span class="badge '+(c==='Tốt'?'tot':c==='Khá'?'kha':c==='Đạt'?'dat':'chua')+'">'+c+'</span>'}
function weekDateRange(w){const start=new Date(2026,8,7);start.setDate(start.getDate()+(Number(w)-1)*7);const end=new Date(start);end.setDate(end.getDate()+6);const fmt=d=>String(d.getDate()).padStart(2,'0')+'/'+String(d.getMonth()+1).padStart(2,'0');return fmt(start)+'–'+fmt(end)}
function weekOptions(){return Array.from({length:35},(_,i)=>'<option value="'+(i+1)+'">Tuần '+(i+1)+' ('+weekDateRange(i+1)+')</option>').join('')}
function defaultMonthWeeks(){const map={};for(let w=1;w<=35;w++){const start=new Date(2026,8,7);start.setDate(start.getDate()+(w-1)*7);const key=String(start.getMonth()+1);(map[key] ||= []).push(w)}Object.entries(map).forEach(([m,weeks])=>{if(!Array.isArray(db.monthWeeks[m])||!db.monthWeeks[m].length)db.monthWeeks[m]=weeks});save()}
function fillWeeks(){['dashWeek','eWeek','wSel','dayWeek','chartWeek','planWeek'].forEach(id=>{if($(id)){$(id).innerHTML=weekOptions();$(id).value=db.currentWeek||1}})}
function fillStudents(){let opts=db.students.map(s=>'<option value="'+s.id+'">'+esc(s.name)+(s.code?' — '+esc(s.code):'')+'</option>').join('');['eStudent','commentStudent'].forEach(id=>{if($(id))$(id).innerHTML=opts})}
function stats(sid,w){
  let ev=db.events.filter(e=>+e.sid===+sid&&+e.week===+w),ded=0,add=0;
  ev.forEach(e=>e.v<0?ded+=-e.v:add+=e.v);
  return {ded,add,score:100-ded+add,count:ev.length,has:true};
}
function rankWeek(w){return db.students.map(s=>({s,t:stats(s.id,w)})).sort((a,b)=>b.t.score-a.t.score||a.s.name.localeCompare(b.s.name,'vi'))}
function aggregate(range){return db.students.map(s=>{let vals=[],ded=0,add=0;range.forEach(w=>{let t=stats(s.id,w);if(t.has){vals.push(t.score);ded+=t.ded;add+=t.add}});return{s,avg:vals.length?vals.reduce((a,b)=>a+b,0)/vals.length:100,ded,add,n:vals.length}}).sort((a,b)=>b.avg-a.avg||a.s.name.localeCompare(b.s.name,'vi'))}
function tab(id){document.querySelectorAll('section').forEach(s=>s.classList.toggle('hidden',s.id!==id));document.querySelectorAll('.tab').forEach(b=>b.classList.toggle('active',b.dataset.tab===id));render()}
document.querySelectorAll('.tab').forEach(b=>b.onclick=()=>tab(b.dataset.tab));
function loadLogo(){
  const img=$('schoolLogo');
  if(!img)return;
  if(db.logo){
    img.onload=()=>{img.style.display='block';};
    img.onerror=()=>{
      img.style.display='none';
      alert('Không thể hiển thị logo. Vui lòng chọn lại ảnh logo.');
    };
    img.src=db.logo;
  }else{
    img.removeAttribute('src');
    img.style.display='none';
  }
}
$('logoFile').onchange=function(e){
  const f=e.target.files && e.target.files[0];
  if(!f)return;
  if(!f.type || !f.type.startsWith('image/')){
    alert('Vui lòng chọn tệp ảnh PNG, JPG, JPEG hoặc WEBP.');
    e.target.value='';
    return;
  }
  const reader=new FileReader();
  reader.onload=function(ev){
    const test=new Image();
    test.onload=function(){
      db.logo=ev.target.result;
      save();
      loadLogo();
      e.target.value='';
    };
    test.onerror=function(){
      alert('Ảnh logo không hợp lệ.');
      e.target.value='';
    };
    test.src=ev.target.result;
  };
  reader.onerror=function(){alert('Không đọc được tệp logo.');};
  reader.readAsDataURL(f);
};
// ============================================================
// SẮP XẾP THEO TỔ
// ============================================================
// null = thứ tự mặc định; asc = tăng dần; desc = giảm dần.
const groupSort = {
  dash: null,
  students: null,
  day: null,
  week: null,
  month: null,
  semester: null
};

/** So sánh hai bản ghi theo giá trị "Tổ". */
function groupCompare(a, b) {
  const groupA = String(a?.s?.group ?? '').trim();
  const groupB = String(b?.s?.group ?? '').trim();
  const numberA = Number(groupA);
  const numberB = Number(groupB);

  if (
    groupA !== '' &&
    groupB !== '' &&
    !Number.isNaN(numberA) &&
    !Number.isNaN(numberB) &&
    numberA !== numberB
  ) {
    return numberA - numberB;
  }

  return groupA.localeCompare(groupB, 'vi', {
    numeric: true,
    sensitivity: 'base'
  });
}

/** Sắp xếp bản sao của dữ liệu để không làm thay đổi mảng gốc. */
function sortGroupData(data, key) {
  const direction = groupSort[key];
  if (!direction) return data;

  const factor = direction === 'asc' ? 1 : -1;

  return [...data].sort((a, b) => {
    const result = groupCompare(a, b);
    if (result !== 0) return factor * result;

    // Khi cùng Tổ, giữ thứ tự theo họ tên để kết quả ổn định.
    return String(a?.s?.name ?? '').localeCompare(
      String(b?.s?.name ?? ''),
      'vi',
      { sensitivity: 'base' }
    );
  });
}

/** Đổi hướng sắp xếp và render lại đúng tab. */
function sortByGroup(key, direction) {
  if (
    !(key in groupSort) ||
    !['asc', 'desc'].includes(direction)
  ) {
    return;
  }

  groupSort[key] = direction;

  const renderers = {
    dash: renderDash,
    students: renderStudents,
    day: renderDay,
    week: renderWeek,
    month: renderMonth,
    semester: renderSemester
  };

  renderers[key]?.();
}

function renderDash(){let w=+$('dashWeek').value||1,a=sortGroupData(rankWeek(w),'dash');$('nHS').textContent=db.students.length;$('avgW').textContent=(a.length?a.reduce((x,y)=>x+y.t.score,0)/a.length:100).toFixed(1);$('cntGood').textContent=a.filter(x=>x.t.score>=80).length;$('cntKha').textContent=a.filter(x=>x.t.score>=70&&x.t.score<80).length;$('cntDat').textContent=a.filter(x=>x.t.score>=50&&x.t.score<70).length;$('cntBad').textContent=a.filter(x=>x.t.score<50).length;$('dashTable').innerHTML=a.map((x,i)=>{let violations=db.events.filter(e=>+e.sid===+x.s.id&&+e.week===+w&&e.v<0).map(e=>{let r=e.type==='D'?db.deductions[e.index]:e.type==='C'?['',db.customRules.find(q=>q.id===e.customId)?.name||'Mục khác']:['',''];return esc(r[1])}).filter(Boolean).join('<br>');return '<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td><b>'+esc(x.s.name)+'</b></td><td>'+esc(x.s.group||'')+'</td><td><b>'+x.t.score.toFixed(1)+'</b></td><td class="bad">−'+x.t.ded+'</td><td class="good">+'+x.t.add+'</td><td>'+classify(x.t.score)+'</td><td class="violation-list">'+violations+'</td><td><textarea rows="2" style="min-width:210px;width:100%;box-sizing:border-box" placeholder="Nhập nhận xét GVCN..." onchange="saveGvcnComment('+x.s.id+',this.value)">'+esc(x.s.gvcNComment||'')+'</textarea></td></tr>'}).join('')||'<tr><td colspan="10">Chưa có học sinh.</td></tr>'}
function saveGvcnComment(id,value){let st=db.students.find(x=>String(x.id)===String(id));if(!st)return;st.gvcNComment=value;save()}
function renderQuick(){let d=db.deductions||[],a=db.additions||[];$('dedBtns').innerHTML=d.map((r,i)=>'<button class="btn gray" onclick="addEvent(\'D\','+i+')">−'+r[2]+' | '+esc(r[1])+'</button>').join('');$('addBtns').innerHTML=a.map((r,i)=>'<button class="btn gray" onclick="addEvent(\'A\','+i+')">+'+(r[2]||'…')+' | '+esc(r[1])+'</button>').join('');db.customRules.forEach(r=>{let b='<button class="btn gray" onclick="addCustomEvent('+r.id+')">'+(r.type==='add'?'➕ +':'➖ −')+r.score+' | '+esc(r.name)+'</button>';if(r.type==='add')$('addBtns').innerHTML+=b;else $('dedBtns').innerHTML+=b})}
function renderLog(){let sid=+$('eStudent').value,w=+$('eWeek').value,d=$('eDay').value,arr=db.events.filter(e=>+e.sid===sid&&+e.week===w&&e.day===d);$('elog').innerHTML=arr.map(e=>{let r=e.type==='D'?db.deductions[e.index]:e.type==='A'?db.additions[e.index]:['Mục khác',(db.customRules.find(x=>x.id===e.customId)||{name:'Mục đã xóa'}).name];return '<tr><td>'+e.day+'</td><td>'+esc(r[0])+'</td><td>'+esc(r[1])+'</td><td class="'+(e.v>0?'good':'bad')+'">'+(e.v>0?'+':'')+e.v+'</td><td><button class="btn red mini" onclick="removeEvent('+e.id+')">X</button></td></tr>'}).join('')||'<tr><td colspan="5" class="empty">Chưa có phát sinh.</td></tr>'}
function addEvent(type,i){let sid=+$('eStudent').value,w=+$('eWeek').value,d=$('eDay').value,r=type==='D'?db.deductions[i]:db.additions[i];let v=type==='D'?-r[2]:r[2];if(type==='A'&&r[2]===0){v=Number(prompt('Nhập điểm cộng thực tế:','10')||0);if(!v)return}db.events.push({id:Date.now()+Math.random(),sid,week:w,day:d,type,index:i,v});save();render()}
function removeEvent(id){db.events=db.events.filter(e=>e.id!==id);save();render()}
function addCustomEvent(id){let r=db.customRules.find(x=>x.id===id);if(!r)return;db.events.push({id:Date.now()+Math.random(),sid:+$('eStudent').value,week:+$('eWeek').value,day:$('eDay').value,type:'C',customId:id,v:r.type==='add'?r.score:-r.score});save();render()}
function setStudentStatus(id,status){let s=db.students.find(x=>+x.id===+id);if(!s)return;s.status=status;save();renderDash();renderStudents();renderSemester()}
function renderStudents(){let a=sortGroupData(db.students.map(s=>({s})),'students').map(x=>x.s);$('studentTable').innerHTML=a.map((s,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(s.code||'')+'</td><td><b>'+esc(s.name)+'</b></td><td>'+esc(s.group||'')+'</td><td><select class="student-status" onchange="setStudentStatus('+s.id+',this.value)"><option value="Đang học"'+((s.status||'Đang học')==='Đang học'?' selected':'')+'>Đang học</option><option value="Đã nghỉ học"'+(s.status==='Đã nghỉ học'?' selected':'')+'>Đã nghỉ học</option></select></td><td>'+esc(s.note||'')+'</td><td><div class="actions"><button class="btn gray mini" onclick="editStudent('+s.id+')">✏️ Sửa</button><button class="btn red mini" onclick="delStudent('+s.id+')">Xóa</button></div></td></tr>').join('')||'<tr><td colspan="7" class="empty">Chưa có danh sách.</td></tr>'}

function addStudent(){let n=$('newName').value.trim();if(!n)return alert('Nhập họ tên.');db.students.push({id:Date.now()+Math.random(),name:n,code:$('newCode').value.trim(),group:$('newGroup').value.trim(),note:''});$('newName').value=$('newCode').value=$('newGroup').value='';save();render()}
function editStudent(id){let s=db.students.find(x=>x.id===id);if(!s)return;let n=prompt('Họ và tên:',s.name);if(n===null)return;let c=prompt('Mã HS:',s.code||'');if(c===null)return;let g=prompt('Tổ:',s.group||'');if(g===null)return;let note=prompt('Ghi chú:',s.note||'');if(note===null)return;Object.assign(s,{name:n.trim(),code:c.trim(),group:g.trim(),note:note.trim()});save();render()}
function delStudent(id){if(confirm('Xóa học sinh và toàn bộ dữ liệu thi đua liên quan?')){db.students=db.students.filter(s=>s.id!==id);db.events=db.events.filter(e=>+e.sid!==+id);delete db.comments[id];save();render()}}
function importExcel(){
  const f=$('excelFile').files[0];
  if(!f)return alert('Hãy chọn tệp Excel/CSV.');

  const normalize=s=>String(s??'')
    .replace(/^\\uFEFF/,'')
    .normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .toLowerCase().replace(/đ/g,'d')
    .replace(/[“”‘’`]/g,'')
    .replace(/[^a-z0-9\s]/g,' ')
    .replace(/\s+/g,' ').trim();

  const findKey=(headers,patterns)=>headers.find(h=>patterns.some(p=>p.test(normalize(h))));

  const r=new FileReader();
  r.onload=e=>{
    try{
      const wb=XLSX.read(new Uint8Array(e.target.result),{
        type:'array',
        cellDates:false,
        raw:false
      });
      if(!wb.SheetNames.length)throw Error('Không tìm thấy trang tính.');

      const ws=wb.Sheets[wb.SheetNames[0]];
      const rows=XLSX.utils.sheet_to_json(ws,{defval:'',raw:false});
      if(!rows.length)return alert('Tệp không có dữ liệu.');

      const headers=Object.keys(rows[0]);
      const nk=findKey(headers,[
        /ho\s*va\s*ten/,/ho\s*ten/,/name/,/full\\s*name/
      ]);
      if(!nk)return alert('Không tìm thấy cột “Họ và tên”.\\n\\nCác cột đã đọc: '+headers.join(', ')+'\\n\\nCột bắt buộc: Họ và tên.');

      const ck=findKey(headers,[/ma\s*hs/,/ma\s*hoc\s*sinh/,/student\s*id/,/^id$/]);
      const gk=findKey(headers,[/to\\b/,/group/,/nhom/]);
      const notek=findKey(headers,[/ghi\s*chu/,/note/,/remark/]);
      const stk=findKey(headers,[/^stt$/, /so\s*thu\s*tu/,/^no$/]);

      const clean=v=>String(v??'').replace(/\u00a0/g,' ').trim();

      const imported=[];
      rows.forEach((row,i)=>{
        const name=clean(row[nk]);
        if(!name)return;
        imported.push({
          _row:i+2,
          stt:stk?clean(row[stk]):'',
          name,
          code:ck?clean(row[ck]):'',
          group:gk?clean(row[gk]):'',
          note:notek?clean(row[notek]):''
        });
      });

      if(!imported.length)return alert('Không có học sinh hợp lệ trong tệp.');

      // Ghép với dữ liệu cũ: ưu tiên Mã HS, sau đó Họ tên.
      const byCode=new Map(), byName=new Map();
      db.students.forEach(s=>{
        const code=normalize(s.code);
        const name=normalize(s.name);
        if(code)byCode.set(code,s);
        if(name)byName.set(name,s);
      });

      const usedOld=new Set();
      let added=0,updated=0;
      const imp=imported.map((x,idx)=>{
        const old=(x.code&&byCode.get(normalize(x.code)))||byName.get(normalize(x.name));

        if(old && !usedOld.has(old.id)){
          usedOld.add(old.id);
          updated++;
          // QUAN TRỌNG: giữ nguyên old.id để các sự kiện/điểm thi đua vẫn liên kết đúng.
          return {
            ...old,
            name:x.name,
            code:x.code,
            group:x.group,
            note:x.note
          };
        }

        added++;
        return {
          id:Date.now()+idx+Math.random(),
          name:x.name,
          code:x.code,
          group:x.group,
          note:x.note
        };
      });

      const duplicateCodes=new Set();
      const seenCodes=new Set();
      imp.forEach(s=>{
        const c=normalize(s.code);
        if(c){
          if(seenCodes.has(c))duplicateCodes.add(s.code);
          seenCodes.add(c);
        }
      });

      let msg='Đã đọc '+imp.length+' học sinh.\\n\\n'+
        '• Cập nhật: '+updated+'\\n'+
        '• Thêm mới: '+added+'\\n'+
        '• Giữ nguyên liên kết điểm/thi đua theo Mã HS hoặc Họ tên.';

      if(duplicateCodes.size){
        msg+='\\n\\n⚠️ Mã HS bị trùng: '+[...duplicateCodes].join(', ')+
          '. Nên kiểm tra lại tệp Excel.';
      }

      msg+='\\n\\nDanh sách hiện tại sẽ được thay thế bằng dữ liệu trong tệp.';

      if(!confirm(msg+'\\n\\nTiếp tục nhập?'))return;

      db.students=imp;
      save();
      render();
      $('excelFile').value='';
      alert('Nhập Excel thành công.');
    }catch(err){
      console.error(err);
      alert('Không thể đọc tệp Excel/CSV.\\n\\nChi tiết: '+err.message);
    }
  };

  r.onerror=()=>alert('Không thể đọc tệp.');
  r.readAsArrayBuffer(f);
}
function downloadTemplate(){let ws=XLSX.utils.aoa_to_sheet([['STT','Mã HS','Họ và tên','Tổ','Ghi chú'],[1,'HS001','Nguyễn Văn A','1',''],[2,'HS002','Trần Thị B','1','']]),wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'DanhSach');XLSX.writeFile(wb,'Mau_Danh_Sach_Hoc_Sinh_11A2.xlsx')}
function dayData(w,d){return db.students.map(s=>{let weekEv=db.events.filter(e=>+e.sid===+s.id&&+e.week===+w),ev=weekEv.filter(e=>e.day===d),ded=weekEv.filter(e=>e.v<0).reduce((a,e)=>a-e.v,0),add=weekEv.filter(e=>e.v>0).reduce((a,e)=>a+e.v,0);return{s,ev,ded,add,score:100-ded+add}}).sort((a,b)=>b.score-a.score||a.s.name.localeCompare(b.s.name,'vi'))}
function renderDay(){let w=+$('dayWeek').value||1,d=$('daySel').value,a=sortGroupData(dayData(w,d),'day');$('dayInfo').innerHTML='Tuần '+w+' — nhật ký '+d+'. Điểm chính thức là <b>điểm tuần = 100 − tổng điểm trừ trong tuần + tổng điểm cộng trong tuần</b>. Ngày chỉ dùng để xem nội dung phát sinh.';$('dayTable').innerHTML=a.map((x,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td>'+esc(x.s.name)+'</td><td>'+esc(x.s.group||'')+'</td><td class="bad">−'+x.ded+'</td><td class="good">+'+x.add+'</td><td><b>'+x.score.toFixed(1)+'</b></td><td>'+x.ev.map(e=>{let r=e.type==='D'?db.deductions[e.index]:e.type==='A'?db.additions[e.index]:['',db.customRules.find(q=>q.id===e.customId)?.name||''];return esc(r[1])+' ('+(e.v>0?'+':'')+e.v+')'}).join('<br>')+'</td></tr>').join('')||'<tr><td colspan="8" class="empty">Chưa có học sinh.</td></tr>'}
function renderWeek(){let w=+$('wSel').value||1,a=sortGroupData(rankWeek(w),'week');$('weekInfo').innerHTML='Tuần '+w+' — Điểm cá nhân = <b>100 − tổng trừ + tổng cộng</b>.';$('weekTable').innerHTML=a.map((x,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td>'+esc(x.s.name)+'</td><td>'+esc(x.s.group||'')+'</td><td><b>'+x.t.score.toFixed(1)+'</b></td><td>'+classify(x.t.score)+'</td><td class="bad">−'+x.t.ded+'</td><td class="good">+'+x.t.add+'</td><td>'+x.t.count+'</td></tr>').join('')||'<tr><td colspan="9" class="empty">Chưa có học sinh.</td></tr>'}
function selectedMonthWeeks(){let v=$('monthSel').value;if(!v)return [];return db.monthWeeks[v]||[]}
function renderMonthWeeks(){let val=$('monthSel').value;if(!val)return;$('monthWeeks').innerHTML=weekOptions();[...(db.monthWeeks[val]||[])].forEach(w=>{let o=[...$('monthWeeks').options].find(x=>+x.value===+w);if(o)o.selected=true})}
function renderMonth(){let weeks=selectedMonthWeeks();let a=sortGroupData(aggregate(weeks.length?weeks:Array.from({length:35},(_,i)=>i+1)),'month');$('monthTable').innerHTML=a.map((x,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td>'+esc(x.s.name)+'</td><td>'+esc(x.s.group||'')+'</td><td><b>'+x.avg.toFixed(1)+'</b></td><td>'+classify(x.avg)+'</td><td class="bad">−'+x.ded+'</td><td class="good">+'+x.add+'</td></tr>').join('')}
function semesterRatingKey(){return String($('semSel').value)}
function semesterRating(sid,avg){db.semesterRatings ||= {};let k=semesterRatingKey()+'_'+sid;return db.semesterRatings[k]||classifyText(avg)}
function setSemesterRating(sid,value){db.semesterRatings ||= {};db.semesterRatings[semesterRatingKey()+'_'+sid]=value;save()}
function renderSemester(){let sem=semesterRatingKey(),start=sem==='1'?1:19,end=sem==='1'?18:35,a=sortGroupData(aggregate(Array.from({length:end-start+1},(_,i)=>start+i)),'semester');$('semTable').innerHTML=a.map((x,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td>'+esc(x.s.name)+'</td><td>'+esc(x.s.group||'')+'</td><td><b>'+x.avg.toFixed(1)+'</b></td><td><select class="semester-rating" data-sid="'+x.s.id+'" title="Chọn xếp loại học kỳ"><option value="Tốt"'+(semesterRating(x.s.id,x.avg)==='Tốt'?' selected':'')+'>Tốt</option><option value="Khá"'+(semesterRating(x.s.id,x.avg)==='Khá'?' selected':'')+'>Khá</option><option value="Đạt"'+(semesterRating(x.s.id,x.avg)==='Đạt'?' selected':'')+'>Đạt</option><option value="Chưa đạt"'+(semesterRating(x.s.id,x.avg)==='Chưa đạt'?' selected':'')+'>Chưa đạt</option></select><small class="muted">Tự động: '+classifyText(x.avg)+'</small></td><td>'+x.n+'</td><td class="bad">−'+x.ded+'</td><td class="good">+'+x.add+'</td></tr>').join('')||'<tr><td colspan="9" class="empty">Chưa có học sinh.</td></tr>'}

function groupNumber(s){let g=String(s.group||'').trim().replace(/^tổ\s*/i,'');return ['1','2','3','4'].includes(g)?g:''}
function addMemberToGroup(g){
 const select=$('addMember_'+g), id=select?.value;
 if(!id)return alert('Vui lòng chọn học sinh cần thêm vào Tổ '+g+'.');
 const student=db.students.find(s=>String(s.id)===String(id));
 if(!student)return alert('Không tìm thấy học sinh.');
 const oldGroup=groupNumber(student);
 if(oldGroup===g)return alert('Học sinh này đã thuộc Tổ '+g+'.');
 if(oldGroup && !confirm('Học sinh '+student.name+' hiện thuộc '+student.group+'. Chuyển sang Tổ '+g+'?'))return;
 student.group='Tổ '+g;
 // Nếu học sinh đang là tổ trưởng của tổ cũ, bỏ phân công tổ trưởng đó.
 if(oldGroup && String(db.groupLeaders?.[oldGroup]||'')===String(student.id))db.groupLeaders[oldGroup]='';
 save();
 render();
 alert('Đã thêm '+student.name+' vào Tổ '+g+'.');
}

function renderGroupReports(){
 const w=+($('groupWeek')?.value||db.currentWeek||1);
 const settings=$('groupLeaderSettings');
 settings.innerHTML=['1','2','3','4'].map(g=>{
   const members=db.students.filter(s=>groupNumber(s)===g);
   const opts='<option value="">-- Chọn tổ trưởng --</option>'+members.map(s=>'<option value="'+s.id+'" '+(String(db.groupLeaders[g]||'')===String(s.id)?'selected':'')+'>'+esc(s.name)+'</option>').join('');
   const available=db.students.filter(s=>groupNumber(s)!==g);
   const addOpts='<option value="">-- Chọn học sinh cần thêm --</option>'+available.map(s=>'<option value="'+s.id+'">'+esc(s.name)+(s.group?' (hiện tại: '+esc(s.group)+')':' (chưa xếp tổ)')+'</option>').join('');
   return '<div class="stat"><b style="font-size:16px">Tổ '+g+'</b><label>Tổ trưởng</label><select data-leader="'+g+'">'+opts+'</select><div style="margin-top:6px">Thành viên: <b>'+members.length+'</b></div><label style="margin-top:9px">Thêm thành viên</label><select id="addMember_'+g+'">'+addOpts+'</select><button class="btn green mini" style="margin-top:7px" onclick="addMemberToGroup(&quot;'+g+'&quot;)">＋ Thêm vào Tổ '+g+'</button></div>';
 }).join('');
 settings.querySelectorAll('[data-leader]').forEach(el=>el.onchange=()=>{db.groupLeaders[el.dataset.leader]=el.value;save();renderGroupReports()});
 const makeRows=(members)=>members.map(s=>({s,t:stats(s.id,w)})).sort((a,b)=>b.t.score-a.t.score||a.s.name.localeCompare(b.s.name,'vi'));
 const table=(arr,showGroup=false)=>'<div class="scroll"><table><thead><tr><th>STT</th><th>Mã HS</th><th>Họ và tên</th>' +(showGroup?'<th>Tổ</th>':'')+'<th>Vai trò</th><th>Điểm tuần '+w+'</th><th>Xếp loại</th><th>Điểm trừ</th><th>Điểm cộng</th></tr></thead><tbody>'+arr.map((x,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td>'+esc(x.s.name)+'</td>' +(showGroup?'<td>Tổ '+(groupNumber(x.s)||'—')+'</td>':'')+'<td>'+(String(db.groupLeaders[groupNumber(x.s)]||'')===String(x.s.id)?'<b>Tổ trưởng</b>':'Thành viên')+'</td><td><b>'+x.t.score.toFixed(1)+'</b></td><td>'+classify(x.t.score)+'</td><td class="bad">−'+x.t.ded+'</td><td class="good">+'+x.t.add+'</td></tr>').join('')+'</tbody></table></div>';
 let html='';
 ['1','2','3','4'].forEach(g=>{
   const members=db.students.filter(s=>groupNumber(s)===g), leader=db.students.find(s=>String(s.id)===String(db.groupLeaders[g]));
   html+='<div class="card"><h3>TỔ '+g+' — '+members.length+' thành viên</h3><p>Tổ trưởng: <b>'+esc(leader?.name||'Chưa phân công')+'</b></p>'+table(makeRows(members))+'</div>';
 });
 const all=makeRows(db.students);
 html+='<div class="card"><h3>🏆 DANH SÁCH XẾP LOẠI CHUNG TOÀN LỚP</h3>'+table(all,true)+'</div>';
 $('groupReports').innerHTML=html;
}
function groupExportRows(members,w){
 const arr=members.map(s=>({s,t:stats(s.id,w)})).sort((a,b)=>b.t.score-a.t.score||a.s.name.localeCompare(b.s.name,'vi'));
 return [['STT','Mã HS','Họ và tên','Tổ','Vai trò','Điểm tuần','Xếp loại','Điểm trừ','Điểm cộng'],...arr.map((x,i)=>[i+1,x.s.code||'',x.s.name,'Tổ '+(groupNumber(x.s)||''),String(db.groupLeaders[groupNumber(x.s)]||'')===String(x.s.id)?'Tổ trưởng':'Thành viên',x.t.score,classifyText(x.t.score),x.t.ded,x.t.add])];
}
function exportGroupReports(){
 const w=+($('groupWeek').value||1),wb=XLSX.utils.book_new();
 ['1','2','3','4'].forEach(g=>{let ws=XLSX.utils.aoa_to_sheet(groupExportRows(db.students.filter(s=>groupNumber(s)===g),w));XLSX.utils.book_append_sheet(wb,ws,'To_'+g)});
 XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(groupExportRows(db.students,w)),'Tong_hop_toan_lop');
 XLSX.writeFile(wb,'Xep_loai_4_to_va_toan_lop_tuan_'+w+'.xlsx');
}
function printGroupReports(){
 const w=+($('groupWeek').value||1),body=$('groupReports').innerHTML;
 const win=window.open('','_blank');if(!win)return alert('Trình duyệt đã chặn cửa sổ in.');
 win.document.write('<html><head><title>Xếp loại 4 tổ</title><style>body{font:12px Arial;padding:20px}h2,h3{text-align:center}table{width:100%;border-collapse:collapse;margin-bottom:15px}th,td{border:1px solid #999;padding:5px;text-align:left}th{background:#eee}.card{margin-bottom:20px}p{margin:5px}</style></head><body><h2>TRƯỜNG THPT PHẠM VĂN ĐỒNG - PHƯỚC HẬU</h2><h3>XẾP LOẠI THI ĐUA 4 TỔ VÀ TOÀN LỚP 11A2 — TUẦN '+w+'</h3>'+body+'</body></html>');
 win.document.close();setTimeout(()=>win.print(),300);
}

// Đăng nhập và quản lý tài khoản hoạt động ngoại tuyến.
(function(){
 const AUTH_KEY='so_thi_dua_11a2_auth_v1';
 let authCache={users:{},pending:[]};
 function normalizeAuth(a){
   a=a&&typeof a==='object'?a:{};
   a.users=a.users&&typeof a.users==='object'?a.users:{};
   a.pending=Array.isArray(a.pending)?a.pending:[];
   if(!a.users.admin||typeof a.users.admin.password!=='string'){
     a.users.admin={password:'Daitien@1234',approved:true,role:'admin'};
   }else{a.users.admin.approved=true;a.users.admin.role='admin'}
   return a;
 }
 function getAuth(){
   try{const saved=localStorage.getItem(AUTH_KEY);authCache=normalizeAuth(saved?JSON.parse(saved):authCache)}
   catch(e){authCache=normalizeAuth(authCache)}
   return authCache;
 }
 function putAuth(a){
   authCache=normalizeAuth(a);
   try{localStorage.setItem(AUTH_KEY,JSON.stringify(authCache))}
   catch(e){/* fallback lưu trong bộ nhớ phiên hiện tại nếu trình duyệt chặn storage */}
 }
 let auth=getAuth(),current=null;putAuth(auth);
 window.authView=function(v){
   document.getElementById('authLogin').style.display=v==='login'?'block':'none';
   document.getElementById('authRegister').style.display=v==='register'?'block':'none';
   document.getElementById('authMsg').style.color='#b91c1c';
   document.getElementById('authMsg').textContent='';
 };
 window.authLogin=function(){
   try{
     auth=getAuth();
     const u=document.getElementById('authUser').value.trim().toLowerCase();
     const pass=document.getElementById('authPass').value,acc=auth.users[u];
     if(!acc||!acc.approved||acc.password!==pass){
       document.getElementById('authMsg').textContent='Tên đăng nhập/mật khẩu không đúng hoặc tài khoản chưa được Admin duyệt.';return;
     }
     current={user:u,role:acc.role||'user'};
     document.getElementById('authGate').style.display='none';
     document.getElementById('changePassFields').style.display='block';
     document.getElementById('changePassNote').textContent='Đã đăng nhập: '+u;
     if(current.role==='admin'){document.getElementById('authAdminPanel').style.display='block';document.getElementById('adminApprovalHome').style.display='block';window.authRenderPending();window.authRenderMembers()}
   }catch(e){document.getElementById('authMsg').textContent='Không thể đăng nhập. Hãy mở tệp HTML trực tiếp bằng Chrome hoặc Edge.'}
 };
 window.authRegister=function(){
   auth=getAuth();
   const u=document.getElementById('regUser').value.trim().toLowerCase(),
         pass=document.getElementById('regPass').value,pass2=document.getElementById('regPass2').value;
   if(!/^[a-zA-Z0-9_.-]{3,24}$/.test(u)){document.getElementById('authMsg').textContent='Tên tài khoản 3–24 ký tự, chỉ gồm chữ, số, dấu chấm, gạch ngang hoặc gạch dưới.';return}
   if(u==='admin'||auth.users[u]||auth.pending.some(x=>x.user===u)){document.getElementById('authMsg').textContent='Tên tài khoản đã tồn tại hoặc đang chờ duyệt.';return}
   if(pass.length<6||pass!==pass2){document.getElementById('authMsg').textContent='Mật khẩu phải từ 6 ký tự và hai lần nhập phải trùng nhau.';return}
   auth.pending.push({user:u,password:pass,created:new Date().toLocaleString('vi-VN')});putAuth(auth);if(window.authRenderPending)window.authRenderPending();
   document.getElementById('authMsg').style.color='#047857';
   document.getElementById('authMsg').textContent='Đã gửi đăng ký. Vui lòng chờ Admin phê duyệt.';
 };
 window.toggleAdminApprovalHome=function(){
   if(!current||current.role!=='admin'){alert('Chỉ Admin mới được duyệt tài khoản.');return}
   const panel=document.getElementById('adminApprovalHomeContent');
   panel.style.display=panel.style.display==='none'?'block':'none';
   authRenderPending();
 };
 window.authRenderPending=function(){
   auth=getAuth();
   const boxes=[document.getElementById('pendingAccounts'),document.getElementById('pendingAccountsHome')].filter(Boolean);
   const title=document.getElementById('pendingAccountsTitle');
   const count=document.getElementById('pendingCountHome');
   if(title)title.textContent='Tài khoản chờ duyệt ('+auth.pending.length+')';
   if(count)count.textContent='('+auth.pending.length+')';
   const empty='<div style="padding:12px;border:1px dashed #94a3b8;border-radius:8px;color:#64748b">Hiện không có tài khoản nào chờ duyệt.</div>';
   const list=auth.pending.length?auth.pending.map((x,i)=>
     '<div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;border:1px solid #cbd5e1;background:#f8fafc;padding:12px;border-radius:10px;margin:8px 0">'
     +'<span><b style="font-size:16px">'+String(x.user).replace(/[&<>"]/g,'')+'</b><small style="display:block;color:#64748b;margin-top:4px">Đăng ký lúc: '+String(x.created||'Chưa rõ')+'</small><small style="display:block;color:#b45309">Trạng thái: Chờ Admin duyệt</small></span>'
     +'<span><button class="btn green" onclick="authApprove('+i+')">✓ Duyệt tài khoản</button> <button class="btn red" onclick="authReject('+i+')">✕ Từ chối</button></span></div>'
   ).join(''):empty;
   boxes.forEach(box=>box.innerHTML=list);
   authRenderMembers();
 };
 window.authRenderMembers=function(){
   auth=getAuth();
   const box=document.getElementById('approvedMembersHome');
   if(!box)return;
   if(!current||current.role!=='admin'){
     box.innerHTML='<div style="padding:10px;color:#64748b">Chỉ Admin mới được xem và quản lý danh sách thành viên.</div>';
     return;
   }
   const members=Object.keys(auth.users).filter(u=>u!=='admin'&&auth.users[u]&&auth.users[u].approved).sort();
   box.innerHTML=members.length?members.map(u=>
     '<div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;border:1px solid #cbd5e1;background:#fff;padding:12px;border-radius:10px;margin:8px 0">'
     +'<span><b style="font-size:15px">'+String(u).replace(/[&<>"]/g,'')+'</b><small style="display:block;color:#64748b;margin-top:4px">Trạng thái: Đã được duyệt</small></span>'
     +'<button class="btn red" onclick="authDeleteMember('+JSON.stringify(u)+')">🗑️ Xóa thành viên</button></div>'
   ).join(''):'<div style="padding:12px;border:1px dashed #94a3b8;border-radius:8px;color:#64748b">Chưa có thành viên nào được duyệt (ngoài Admin).</div>';
 };
 window.authDeleteMember=function(user){
   if(!current||current.role!=='admin'){alert('Chỉ Admin mới được xóa thành viên.');return}
   if(!user||user==='admin'){alert('Không thể xóa tài khoản Admin.');return}
   auth=getAuth();
   if(!auth.users[user]){alert('Tài khoản không còn tồn tại.');authRenderMembers();return}
   if(!confirm('Bạn có chắc muốn xóa tài khoản thành viên "'+user+'" không? Thành viên này sẽ không thể đăng nhập bằng tài khoản đã xóa.'))return;
   delete auth.users[user];
   putAuth(auth);
   authRenderMembers();
   alert('Đã xóa tài khoản thành viên '+user+'.');
 };
 window.authApprove=function(i){if(!current||current.role!=='admin'){alert('Chỉ Admin mới được duyệt tài khoản.');return}auth=getAuth();const x=auth.pending.splice(i,1)[0];if(x){auth.users[x.user]={password:x.password,approved:true,role:'user'};putAuth(auth);authRenderPending();authRenderMembers();alert('Đã duyệt tài khoản '+x.user+'. Thành viên có thể đăng nhập ngay.')}};
 window.authReject=function(i){if(!current||current.role!=='admin'){alert('Chỉ Admin mới được từ chối tài khoản.');return}auth=getAuth();const x=auth.pending.splice(i,1)[0];putAuth(auth);authRenderPending();if(x)alert('Đã từ chối đăng ký '+x.user)};
 window.authChangePass=function(){
   if(!current)return;auth=getAuth();
   const old=document.getElementById('oldAuthPass').value,n=document.getElementById('newAuthPass').value,
         n2=document.getElementById('newAuthPass2').value,acc=auth.users[current.user];
   if(!acc||acc.password!==old){alert('Mật khẩu hiện tại không đúng.');return}
   if(n.length<6||n!==n2){alert('Mật khẩu mới phải từ 6 ký tự và hai lần nhập trùng nhau.');return}
   acc.password=n;putAuth(auth);
   ['oldAuthPass','newAuthPass','newAuthPass2'].forEach(id=>document.getElementById(id).value='');
   alert('Đã đổi mật khẩu đăng nhập.');
 };
 ['authUser','authPass'].forEach(id=>document.getElementById(id).addEventListener('keydown',e=>{if(e.key==='Enter')window.authLogin()}));
})();
let chartObj=null;
function renderChart(){let w=+$('chartWeek').value||1,type=$('chartType').value,ctx=$('chart');if(chartObj)chartObj.destroy();let data,labels,ds; if(type==='bar'){let a=rankWeek(w).slice(0,15);labels=a.map(x=>x.s.name);ds={label:'Điểm tuần',data:a.map(x=>x.t.score)}}else if(type==='pie'){let a=rankWeek(w);labels=['Tốt','Khá','Đạt','Chưa đạt'];ds={label:'Số học sinh',data:labels.map(c=>a.filter(x=>x.t.has&&classifyText(x.t.score)===c).length)}}else{let groups={};db.students.forEach(s=>{let g=s.group||'Chưa tổ';(groups[g]??=[]).push(stats(s.id,w).score)});labels=Object.keys(groups);ds={label:'Điểm TB theo tổ',data:labels.map(g=>groups[g].reduce((a,b)=>a+b,0)/groups[g].length)}}chartObj=new Chart(ctx,{type:type==='pie'?'pie':'bar',data:{labels,datasets:[ds]},options:{responsive:true,plugins:{legend:{display:type==='pie'}}}})}
function commentKey(){return $('commentScope').value+'_'+$('commentStudent').value}
function renderComments(){let k=commentKey();$('commentText').value=db.comments[k]||''}
function saveComment(){db.comments[commentKey()]=$('commentText').value;save();alert('Đã lưu nhận xét GVCN.')}
function savePlanData(){document.querySelectorAll('[data-plan-key]').forEach(x=>db.plans[x.dataset.planKey]=x.value);db.plans.planMonth=$('planMonth').value;save()}
function loadPlans(){document.querySelectorAll('[data-plan-key]').forEach(x=>x.value=db.plans[x.dataset.planKey]||'');$('planMonth').value=db.plans.planMonth||'';loadWeekPlan()}
function loadWeekPlan(){$('planWeekText').value=(db.plans.week||{})[$('planWeek').value]||''}
async function readSchoolPlanFile(file){
 const ext=(file.name.split('.').pop()||'').toLowerCase();
 if(ext==='txt'||ext==='csv')return await file.text();
 if(ext==='html'||ext==='htm'){let t=await file.text();let d=new DOMParser().parseFromString(t,'text/html');return (d.body.innerText||d.body.textContent||'').trim()}
 if(ext==='docx'){
  if(!window.mammoth)throw Error('Chưa tải được thư viện đọc DOCX. Cần kết nối Internet.');
  let r=await mammoth.extractRawText({arrayBuffer:await file.arrayBuffer()});return r.value;
 }
 if(ext==='pdf'){
  if(!window.pdfjsLib)throw Error('Chưa tải được thư viện đọc PDF. Cần kết nối Internet.');
  pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  let pdf=await pdfjsLib.getDocument({data:await file.arrayBuffer()}).promise,parts=[];
  for(let i=1;i<=pdf.numPages;i++){let page=await pdf.getPage(i),c=await page.getTextContent();parts.push(c.items.map(x=>x.str).join(' '))}
  return parts.join('\n');
 }
 throw Error('Định dạng chưa hỗ trợ: '+ext);
}
async function importSchoolWeek(){
 const files=[...$('schoolWeekFile').files];if(!files.length)return alert('Vui lòng chọn tệp kế hoạch tuần của trường.');
 let out=[],errors=[];
 for(const f of files){try{let text=(await readSchoolPlanFile(f)).trim();if(text)out.push('===== KẾ HOẠCH NHÀ TRƯỜNG: '+f.name+' =====\n'+text);else errors.push(f.name+': không trích xuất được văn bản (có thể là PDF scan/ảnh).')}catch(e){errors.push(f.name+': '+e.message)}}
 if(out.length){let current=$('planWeekText').value.trim();$('planWeekText').value=(current?current+'\n\n':'')+out.join('\n\n');}
 alert((out.length?'Đã import '+out.length+' tệp vào kế hoạch tuần '+$('planWeek').value+'.\n':'')+(errors.length?'Một số tệp chưa import được:\n'+errors.join('\n'):'')+'\nKiểm tra nội dung và bấm “Lưu kế hoạch tuần”.');
}
function saveWeekPlan(){db.plans.week ||= {};db.plans.week[$('planWeek').value]=$('planWeekText').value;save();alert('Đã lưu kế hoạch tuần '+$('planWeek').value)}
function exportData(rows,name,sheet='BaoCao'){let ws=XLSX.utils.aoa_to_sheet(rows),wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,sheet);XLSX.writeFile(wb,name+'.xlsx')}
function exportDashboard(){let w=+$('dashWeek').value||1,rows=[['STT','Mã HS','Họ và tên','Tổ','Điểm tuần','Trừ','Cộng','Xếp loại','Nội dung vi phạm','Nhận xét của GVCN']];sortGroupData(rankWeek(w),'dash').forEach((x,i)=>{let v=db.events.filter(e=>+e.sid===+x.s.id&&+e.week===w&&e.v<0).map(e=>e.type==='D'?db.deductions[e.index]?.[1]:e.type==='C'?db.customRules.find(q=>q.id===e.customId)?.name:'').filter(Boolean).join('; ');rows.push([i+1,x.s.code||'',x.s.name,x.s.group||'',x.t.score,x.t.ded,x.t.add,classifyText(x.t.score),v,x.s.gvcNComment||''])});exportData(rows,'Tong_quan_thi_dua_tuan_'+w,'TongQuan')}
function printDashboard(){let w=window.open('','_blank');if(!w)return alert('Trình duyệt đã chặn cửa sổ in.');let card=$('dashboard').querySelectorAll('.card')[1];w.document.write('<html><head><title>Tổng quan thi đua</title><style>body{font:12px Arial;padding:18px}h2{text-align:center}table{width:100%;border-collapse:collapse}th,td{border:1px solid #999;padding:5px;vertical-align:top}th{background:#eee}textarea{border:0;resize:none;font:inherit;width:100%}</style></head><body><h2>TỔNG QUAN THI ĐUA LỚP 11A2 — TUẦN '+($('dashWeek').value||1)+'</h2>'+card.innerHTML+'</body></html>');w.document.close();setTimeout(()=>w.print(),300)}
function exportReport(kind){let rows=[['STT','Mã HS','Họ và tên','Tổ','Điểm','Xếp loại','Tổng trừ','Tổng cộng']];if(kind==='day'){let a=dayData(+$('dayWeek').value,$('daySel').value);a.forEach((x,i)=>rows.push([i+1,x.s.code||'',x.s.name,x.s.group||'',x.score,classifyText(x.score),x.ded,x.add]));exportData(rows,'Bao_cao_nhat_ky_tuan_'+$('dayWeek').value)}else if(kind==='week'){rankWeek(+$('wSel').value).forEach((x,i)=>rows.push([i+1,x.s.code||'',x.s.name,x.s.group||'',x.t.score,classifyText(x.t.score),x.t.ded,x.t.add]));exportData(rows,'Bao_cao_thi_dua_tuan_'+$('wSel').value)}else if(kind==='month'){aggregate(selectedMonthWeeks().length?selectedMonthWeeks():Array.from({length:35},(_,i)=>i+1)).forEach((x,i)=>rows.push([i+1,x.s.code||'',x.s.name,x.s.group||'',x.avg,classifyText(x.avg),x.ded,x.add]));exportData(rows,'Bao_cao_thi_dua_thang_'+($('monthSel').value||'all'))}else{let st=$('semSel').value==='1'?1:19,en=$('semSel').value==='1'?18:35;aggregate(Array.from({length:en-st+1},(_,i)=>st+i)).forEach((x,i)=>rows.push([i+1,x.s.code||'',x.s.name,x.s.group||'',x.avg,semesterRating(x.s.id,x.avg),x.ded,x.add]));exportData(rows,'Bao_cao_thi_dua_hoc_ky_'+$('semSel').value)}}
function printReport(kind){let title=kind==='day'?'NHẬT KÝ PHÁT SINH — ĐIỂM TUẦN':kind==='week'?'BÁO CÁO THI ĐUA THEO TUẦN':kind==='month'?'BÁO CÁO THI ĐUA THEO THÁNG':'BÁO CÁO THI ĐUA THEO HỌC KỲ';let sec=$(kind);let w=window.open('','_blank');w.document.write('<html><head><title>'+title+'</title><style>body{font:13px Arial;padding:25px}h1{text-align:center}table{width:100%;border-collapse:collapse}th,td{border:1px solid #aaa;padding:6px}th{background:#eef3f8}.head{text-align:center;margin-bottom:15px}</style></head><body><div class="head"><b>TRƯỜNG THPT PHẠM VĂN ĐỒNG - PHƯỚC HẬU</b><h1>'+title+'</h1><div>GVCN: Quảng Đại Tiến — Lớp 11A2 — Năm học 2026–2027</div></div>'+sec.querySelector('.card').innerHTML+'</body></html>');w.document.close();setTimeout(()=>w.print(),300)}
function backup(){let blob=new Blob([JSON.stringify(db,null,2)],{type:'application/json'}),a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='Sao_luu_so_thi_dua_11A2_2026_2027_'+new Date().toISOString().slice(0,10)+'.json';a.click()}
function restore(){let f=$('restoreFile').files[0];if(!f)return alert('Chọn tệp JSON sao lưu.');if(!confirm('Khôi phục sẽ thay thế dữ liệu hiện tại. Tiếp tục?'))return;let r=new FileReader();r.onload=e=>{try{let x=JSON.parse(e.target.result);if(!x.students||!x.events)throw Error('Không đúng định dạng sổ thi đua');db=x;save();render();alert('Khôi phục thành công.')}catch(err){alert('Không thể khôi phục: '+err.message)}};r.readAsText(f)}
function renderRules(){
 $('rD').innerHTML=(db.deductions||[]).map((r,i)=>'<tr><td>'+esc(r[0])+'</td><td>'+esc(r[1])+'</td><td class="bad">−'+r[2]+'</td><td><button class="btn primary mini" onclick="editBaseRule(\'ded\','+i+')">✏️ Sửa</button></td></tr>').join('');
 $('rA').innerHTML=(db.additions||[]).map((r,i)=>'<tr><td>'+esc(r[0])+'</td><td>'+esc(r[1])+'</td><td>'+(r[2]?'+'+r[2]:'Theo thực tế')+'</td><td><button class="btn primary mini" onclick="editBaseRule(\'add\','+i+')">✏️ Sửa</button></td></tr>').join('');
 $('customRules').innerHTML=db.customRules.map(r=>'<tr><td>'+(r.type==='add'?'➕ Cộng':'➖ Trừ')+'</td><td>'+esc(r.name)+'</td><td class="'+(r.type==='add'?'good':'bad')+'">'+(r.type==='add'?'+':'−')+r.score+'</td><td><button class="btn primary mini" onclick="editCustomRule('+r.id+')">✏️ Sửa</button> <button class="btn red mini" onclick="delRule('+r.id+')">Xóa</button></td></tr>').join('')
}
function editBaseRule(kind,index){
 const arr=kind==='ded'?db.deductions:db.additions, r=arr&&arr[index];if(!r)return;
 const group=prompt('Chỉnh sửa nhóm:',r[0]);if(group===null)return;
 const name=prompt('Chỉnh sửa nội dung:',r[1]);if(name===null)return;
 const scoreText=prompt(kind==='ded'?'Điểm trừ (số nguyên > 0):':'Điểm cộng (nhập 0 nếu tính theo thực tế):',String(r[2]));if(scoreText===null)return;
 const score=Number(scoreText);
 if(!group.trim()||!name.trim()||!Number.isFinite(score)||!Number.isInteger(score)||score<0||(kind==='ded'&&score===0))return alert('Thông tin chưa hợp lệ. Điểm phải là số nguyên; điểm trừ phải lớn hơn 0.');
 r[0]=group.trim();r[1]=name.trim();r[2]=score;save();render();
}
function editCustomRule(id){
 const r=db.customRules.find(x=>x.id===id);if(!r)return;
 const type=prompt('Loại mục: nhập "add" để cộng hoặc "ded" để trừ:',r.type);if(type===null)return;
 const normalized=type.trim().toLowerCase();if(!['add','ded'].includes(normalized))return alert('Loại chỉ nhận add hoặc ded.');
 const name=prompt('Nội dung:',r.name);if(name===null)return;
 const scoreText=prompt('Số điểm (số nguyên > 0):',String(r.score));if(scoreText===null)return;
 const score=Number(scoreText);if(!name.trim()||!Number.isInteger(score)||score<=0)return alert('Nội dung không được trống và điểm phải là số nguyên lớn hơn 0.');
 r.type=normalized;r.name=name.trim();r.score=score;save();render();
}
function delRule(id){if(!confirm('Xóa mục cộng/trừ tùy chỉnh này?'))return;db.customRules=db.customRules.filter(r=>r.id!==id);save();render()}

function getViolationReportData(){
 const scope=$('violationScope').value,week=+$('violationWeek').value||1,month=+$('violationMonth').value;
 let weeks=scope==='week'?[week]:(db.monthWeeks[String(month)]||[]);
 if(scope==='month'&&!weeks.length){alert('Chưa gán tuần cho tháng '+month+'. Vào mục Tháng để chọn các tuần thuộc tháng, sau đó lập lại báo cáo.');return null;}
 const ev=db.events.filter(e=>weeks.includes(+e.week)&&e.v<0);
 const rows=db.students.map(s=>{const own=ev.filter(e=>+e.sid===+s.id);const details=own.map(e=>{let r=e.type==='D'?db.deductions[e.index]:e.type==='C'?['',db.customRules.find(q=>q.id===e.customId)?.name||'Mục khác']:['',''];return {name:r[1]||'Vi phạm đã ghi nhận',day:e.day||'',week:e.week,v:-e.v}});return {s,details,count:details.length,ded:details.reduce((a,e)=>a+e.v,0)}}).filter(x=>x.count).sort((a,b)=>b.count-a.count||b.ded-a.ded||a.s.name.localeCompare(b.s.name,'vi'));
 return {scope,week,month,weeks,ev,rows};
}
function renderViolationReport(){const d=getViolationReportData();if(!d)return;$('reportStudents').textContent=d.rows.length;$('reportEvents').textContent=d.ev.length;$('reportRepeat').textContent=d.rows.filter(x=>x.count>1).length;$('reportCaption').textContent=d.scope==='week'?'Báo cáo tuần '+d.week+' – năm học '+db.schoolYear:'Báo cáo tháng '+d.month+' – năm học '+db.schoolYear+' (các tuần: '+d.weeks.join(', ')+')';$('violationReportTable').innerHTML=d.rows.map((x,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td><b>'+esc(x.s.name)+'</b></td><td>'+esc(x.s.group||'')+'</td><td>'+x.count+'</td><td>'+x.details.map(e=>esc(e.name)).join('<br>')+'</td><td>'+x.details.map(e=>'Tuần '+e.week+' – '+esc(e.day)).join('<br>')+'</td><td class="bad">−'+x.ded+'</td></tr>').join('')||'<tr><td colspan="8" class="empty">Không có học sinh vi phạm trong phạm vi đã chọn.</td></tr>';}
function exportViolationReport(){const d=getViolationReportData();if(!d)return;let rows=[['STT','Mã HS','Họ tên','Tổ','Số lượt vi phạm','Nội dung','Tuần/Ngày','Tổng điểm trừ']];d.rows.forEach((x,i)=>rows.push([i+1,x.s.code||'',x.s.name,x.s.group||'',x.count,x.details.map(e=>e.name).join('; '),x.details.map(e=>'Tuần '+e.week+' '+e.day).join('; '),x.ded]));exportData(rows,'Bao_cao_vi_pham_'+(d.scope==='week'?'tuan_'+d.week:'thang_'+d.month),'BaoCaoViPham');}
function printViolationReport(){const d=getViolationReportData();if(!d)return;const title=d.scope==='week'?'BÁO CÁO VI PHẠM TUẦN '+d.week:'BÁO CÁO VI PHẠM THÁNG '+d.month;const w=window.open('','_blank');if(!w)return alert('Trình duyệt đã chặn cửa sổ in.');w.document.write('<html><head><title>'+title+'</title><style>body{font:14px Arial;padding:24px}h2{text-align:center}table{width:100%;border-collapse:collapse}th,td{border:1px solid #777;padding:6px;text-align:left}th{background:#eee}</style></head><body><h2>'+title+'</h2><p>Lớp 11A2 – Năm học '+esc(db.schoolYear)+' | Học sinh vi phạm: '+d.rows.length+' | Tổng lượt: '+d.ev.length+'</p><table><tr><th>STT</th><th>Mã HS</th><th>Họ tên</th><th>Tổ</th><th>Lượt</th><th>Nội dung</th><th>Tuần/Ngày</th><th>Điểm trừ</th></tr>'+d.rows.map((x,i)=>'<tr><td>'+(i+1)+'</td><td>'+esc(x.s.code||'')+'</td><td>'+esc(x.s.name)+'</td><td>'+esc(x.s.group||'')+'</td><td>'+x.count+'</td><td>'+x.details.map(e=>esc(e.name)).join('<br>')+'</td><td>'+x.details.map(e=>'Tuần '+e.week+' '+esc(e.day)).join('<br>')+'</td><td>−'+x.ded+'</td></tr>').join('')+'</table><p><b>Nhận xét và hướng khắc phục:</b><br>'+esc($('violationReportNote').value)+'</p><p>GVCN: Quảng Đại Tiến</p></body></html>');w.document.close();w.print();}

function render(){fillWeeks();if($('groupWeek'))$('groupWeek').value=$('groupWeek').value||db.currentWeek||1;fillStudents();loadLogo();renderQuick();renderDash();renderLog();renderStudents();renderDay();renderWeek();renderMonthWeeks();renderMonth();renderSemester();renderComments();loadPlans();renderRules();renderChart();if($('groupWeek'))renderGroupReports();$('driveUrl').value=db.drivePlanUrl||'';$('driveStatus').innerHTML=db.drivePlanUrl?'✅ Đã lưu liên kết thư mục Google Drive.':'⚠️ Chưa thiết lập liên kết.'}
$('violationWeek').innerHTML=weekOptions();$('violationWeek').value=db.currentWeek||1;$('violationScope').onchange=()=>{const m=$('violationScope').value==='month';$('violationMonth').disabled=!m;$('violationWeek').disabled=m};$('buildViolationReport').onclick=renderViolationReport;$('exportViolationReport').onclick=exportViolationReport;$('printViolationReport').onclick=printViolationReport;
$('dashWeek').onchange=()=>{db.currentWeek=+$('dashWeek').value;save();renderDash()};$('eWeek').onchange=renderLog;$('eDay').onchange=renderLog;$('eStudent').onchange=renderLog;$('wSel').onchange=renderWeek;$('dayWeek').onchange=renderDay;$('daySel').onchange=renderDay;$('semSel').onchange=renderSemester;document.addEventListener('change',e=>{if(e.target.matches('.semester-rating'))setSemesterRating(e.target.dataset.sid,e.target.value)});$('chartWeek').onchange=renderChart;$('chartType').onchange=renderChart;$('commentScope').onchange=renderComments;$('commentStudent').onchange=renderComments;$('monthSel').onchange=()=>{renderMonthWeeks();renderMonth()};$('planWeek').onchange=loadWeekPlan;
$('dashExcel').onclick=exportDashboard;$('dashPrint').onclick=printDashboard;$('importBtn').onclick=importExcel;$('templateBtn').onclick=downloadTemplate;$('addStudentBtn').onclick=addStudent;$('exportStudents').onclick=()=>{let rows=[['STT','Mã HS','Họ và tên','Tổ','Ghi chú']];db.students.forEach((s,i)=>rows.push([i+1,s.code||'',s.name,s.group||'',s.note||'']));exportData(rows,'Danh_sach_hoc_sinh_11A2','DanhSach')};$('dayExcel').onclick=()=>exportReport('day');$('dayPrint').onclick=()=>printReport('day');$('weekExcel').onclick=()=>exportReport('week');$('weekPrint').onclick=()=>printReport('week');$('monthExcel').onclick=()=>exportReport('month');$('monthPrint').onclick=()=>printReport('month');$('semExcel').onclick=()=>exportReport('semester');$('semPrint').onclick=()=>printReport('semester');$('saveComment').onclick=saveComment;$('backupBtn').onclick=backup;$('restoreBtn').onclick=restore;
$('saveMonthWeeks').onclick=()=>{let v=$('monthSel').value;if(!v)return alert('Chọn tháng.');db.monthWeeks[v]=[...$('monthWeeks').selectedOptions].map(o=>+o.value);save();renderMonth();alert('Đã lưu các tuần cho tháng '+v)};
$('addRule').onclick=()=>{let name=$('customName').value.trim(),score=+$('customScore').value;if(!name||score<=0)return alert('Nhập nội dung và điểm > 0.');db.customRules.push({id:Date.now()+Math.random(),name,type:$('customType').value,score});$('customName').value='';$('customScore').value='';save();render()};
document.querySelectorAll('.plan-card').forEach(b=>b.onclick=()=>{document.querySelectorAll('.plan-panel').forEach(p=>p.classList.remove('active'));$('plan-'+b.dataset.plan).classList.add('active')});
document.querySelectorAll('[data-plan-key]').forEach(x=>x.onchange=savePlanData);$('planMonth').onchange=savePlanData;$('saveWeekPlan').onclick=saveWeekPlan;$('importSchoolWeek').onclick=importSchoolWeek;$('saveDrive').onclick=()=>{let u=$('driveUrl').value.trim();if(!/^https:\/\/drive\.google\.com\//i.test(u))return alert('Nhập đúng liên kết Google Drive.');db.drivePlanUrl=u;save();render()};$('openDrive').onclick=()=>{if(db.drivePlanUrl)window.open(db.drivePlanUrl,'_blank','noopener');else alert('Chưa có liên kết Drive.')};$('resetBtn').onclick=()=>{if(confirm('XÓA TOÀN BỘ dữ liệu? Hãy sao lưu trước.')){localStorage.removeItem(KEY);location.reload()}};
$('groupWeek').innerHTML=weekOptions();$('groupWeek').value=db.currentWeek||1;
$('groupWeek').onchange=renderGroupReports;
$('groupExcel').onclick=exportGroupReports;
$('groupPrint').onclick=printGroupReports;
render();
$('violationMonth').disabled=true;
</script>
</body></html>
