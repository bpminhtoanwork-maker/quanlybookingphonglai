Chart.register(ChartDataLabels);
let bookings = JSON.parse(localStorage.getItem('homestayData')) || [];
let slideStartDate = new Date();
let reportMode = 'date';
const HOLIDAYS = ["2026-04-30", "2026-05-01", "2026-09-02", "2026-12-31"];

// --- HÀM DỊCH VỤ & HÓA ĐƠN ---
function openServiceModal(index) {
    const b = bookings[index];
    if(!b.extraServices) b.extraServices = { food: 0, drink: 0, bike: 0, other: 0 };
    
    document.getElementById('modal-content').innerHTML = `
        <div class="form-group-modal">
            <h3>⚙️ Dịch vụ - ${b.room}</h3>
            <p>Khách: <b>${b.name}</b></p>
            <label>Tiền ăn uống</label><input type="number" id="srv-food" value="${b.extraServices.food}">
            <label>Tiền nước</label><input type="number" id="srv-drink" value="${b.extraServices.drink}">
            <label>Thuê xe</label><input type="number" id="srv-bike" value="${b.extraServices.bike}">
            <label>Khác</label><input type="number" id="srv-other" value="${b.extraServices.other}">
            <button class="btn-save" onclick="saveServices(${index})">Cập Nhật</button>
        </div>`;
    document.getElementById('modal-overlay').style.display = 'flex';
}

function saveServices(index) {
    const food = parseFloat(document.getElementById('srv-food').value) || 0;
    const drink = parseFloat(document.getElementById('srv-drink').value) || 0;
    const bike = parseFloat(document.getElementById('srv-bike').value) || 0;
    const other = parseFloat(document.getElementById('srv-other').value) || 0;

    bookings[index].extraServices = { food, drink, bike, other };
    bookings[index].total = bookings[index].roomPrice + food + drink + bike + other;
    
    localStorage.setItem('homestayData', JSON.stringify(bookings));
    closeModal();
    updateReport();
}

function openInvoice(index) {
    const b = bookings[index];
    const s = b.extraServices || { food: 0, drink: 0, bike: 0, other: 0 };
    document.getElementById('modal-content').innerHTML = `
        <div class="invoice-box">
            <center><h2 style="color:#1a73e8">HÓA ĐƠN THANH TOÁN</h2></center>
            <div style="font-size:14px; margin:15px 0;">
                <p>Khách: <b>${b.name}</b> | Phòng: <b>${b.room}</b></p>
                <p>Thời gian: ${b.in} ➜ ${b.out} (${b.n} đêm)</p>
            </div>
            <table class="invoice-table">
                <tr><td>Tiền phòng</td><td align="right">${b.roomPrice.toLocaleString()}đ</td></tr>
                <tr><td>Ăn uống</td><td align="right">${s.food.toLocaleString()}đ</td></tr>
                <tr><td>Nước uống</td><td align="right">${s.drink.toLocaleString()}đ</td></tr>
                <tr><td>Thuê xe</td><td align="right">${s.bike.toLocaleString()}đ</td></tr>
                <tr><td>Dịch vụ khác</td><td align="right">${s.other.toLocaleString()}đ</td></tr>
                <tr class="total-row"><td>TỔNG CỘNG</td><td align="right">${b.total.toLocaleString()}đ</td></tr>
            </table>
            <button class="btn-save" style="margin-top:20px" onclick="window.print()">In Hóa Đơn (PDF)</button>
        </div>`;
    document.getElementById('modal-overlay').style.display = 'flex';
}

// --- XUẤT EXCEL (FIXED) ---
function exportExcel() {
    if (bookings.length === 0) return alert("Không có dữ liệu!");
    const excelData = bookings.map(b => ({
        "Phòng": b.room, "Khách": b.name, "Ngày Vào": b.in, "Ngày Ra": b.out,
        "Tiền Phòng": b.roomPrice, "Dịch Vụ": (b.total - b.roomPrice), "Tổng Thu": b.total
    }));
    const ws = XLSX.utils.json_to_sheet(excelData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Bookings");
    XLSX.writeFile(wb, `Homestay_Report_${new Date().toISOString().slice(0,10)}.xlsx`);
}

// --- LOGIC ĐẶT PHÒNG ---
document.getElementById('bookingForm').onsubmit = function(e) {
    e.preventDefault();
    const room = document.getElementById('roomNumber').value, cin = document.getElementById('checkIn').value, cout = document.getElementById('checkOut').value;
    if(new Date(cin) >= new Date(cout)) return alert("Ngày trả phòng phải sau ngày nhận!");
    if(bookings.some(b => b.room === room && cin < b.out && cout > b.in)) return alert("Phòng đã có khách đặt!");

    let tRoom = 0, n = 0, d = new Date(cin), end = new Date(cout);
    const manual = parseFloat(document.getElementById('manualPrice').value) || 0;

    while(d < end) {
        let ds = d.toISOString().split('T')[0];
        if(manual > 0) tRoom += manual;
        else if(HOLIDAYS.includes(ds)) tRoom += 2000000;
        else if(d.getDay() === 6) tRoom += 1500000;
        else tRoom += 1200000;
        d.setDate(d.getDate() + 1); n++;
    }

    bookings.push({
        name: document.getElementById('guestName').value, source: document.getElementById('guestSource').value,
        room, in: cin, out: cout, n, roomPrice: tRoom, total: tRoom,
        extraServices: { food: 0, drink: 0, bike: 0, other: 0 }
    });
    localStorage.setItem('homestayData', JSON.stringify(bookings));
    this.reset(); renderSlideGrid(); alert("Lưu thành công!");
};

// --- GIAO DIỆN ---
function showTab(t) {
    document.querySelectorAll('.tab-pane, .nav-btn').forEach(el => el.classList.remove('active'));
    document.getElementById(`tab-${t}`).classList.add('active');
    document.getElementById(`btn-${t}`).classList.add('active');
    document.getElementById('view-title').innerText = (t==='input'?'Nhập Booking':'Báo Cáo');
    if(t==='input') renderSlideGrid(); else updateReport();
}

function updateReport() {
    const tbody = document.getElementById('reportTableBody'); tbody.innerHTML = '';
    const dateVal = document.getElementById('reportDate').value;
    const monthVal = document.getElementById('reportMonth').value;
    let rev = 0, nights = 0;

    bookings.forEach((b, i) => {
        let match = (reportMode === 'month') ? b.in.startsWith(monthVal) : (b.in === dateVal);
        if(match) {
            rev += b.total; nights += b.n;
            tbody.innerHTML += `<tr>
                <td><b>${b.room}</b></td>
                <td><a href="javascript:void(0)" class="guest-link" onclick="openInvoice(${i})">${b.name}</a></td>
                <td>${b.in.slice(5)}➜${b.out.slice(5)}</td>
                <td><button class="btn-srv" onclick="openServiceModal(${i})">⚙️ Dịch vụ</button></td>
                <td>${b.total.toLocaleString()}đ</td>
                <td><button onclick="delB(${i})" class="btn-exit">✕</button></td>
            </tr>`;
        }
    });
    document.getElementById('totalR').innerText = rev.toLocaleString() + 'đ';
    const days = (reportMode === 'month') ? 30 : 1;
    document.getElementById('totalO').innerText = (Math.round((nights/(10*days))*100)||0) + "%";
}

// Slider (Giữ nguyên cấu trúc v5.0 nhưng tối ưu hóa hiển thị)
function moveSlide(days) { slideStartDate.setDate(slideStartDate.getDate() + days); renderSlideGrid(); }
function renderSlideGrid() {
    const header = document.getElementById('gridHeader'), body = document.getElementById('gridBody');
    header.innerHTML = '<th>Phòng</th>'; body.innerHTML = '';
    let dates = [];
    for(let i=0; i<7; i++) {
        let d = new Date(slideStartDate); d.setDate(d.getDate() + i);
        let ds = d.toISOString().split('T')[0]; dates.push(ds);
        header.innerHTML += `<th>${d.getDate()}/${d.getMonth()+1}</th>`;
    }
    for(let r=1; r<=10; r++) {
        let room = 'R' + r;
        let row = `<tr><td class="grid-room-head">${room}</td>`;
        dates.forEach(date => {
            let b = bookings.find(x => x.room === room && date >= x.in && date < x.out);
            row += b ? `<td class="busy">${b.name}</td>` : `<td class="free">Trống</td>`;
        });
        body.innerHTML += row + '</tr>';
    }
}

// Khởi tạo & Auth
function handleAuth() { if(document.getElementById('auth-pass').value === '123') showApp(); else alert("Sai mật khẩu!"); }
function showApp() { 
    document.getElementById('auth-overlay').style.display='none'; document.getElementById('main-content').style.display='block';
    const now = new Date();
    document.getElementById('reportDate').value = now.toISOString().split('T')[0];
    document.getElementById('reportMonth').value = now.toISOString().slice(0, 7);
    initSlideSelectors(); renderSlideGrid(); updateReport();
}
function initSlideSelectors() {
    const monthSel = document.getElementById('slideMonth'); monthSel.innerHTML = '';
    for(let i=0; i<6; i++) {
        let d = new Date(); d.setMonth(d.getMonth() + i);
        let val = `${d.getFullYear()}-${(d.getMonth()+1).toString().padStart(2,'0')}`;
        monthSel.innerHTML += `<option value="${val}">Tháng ${d.getMonth()+1}/${d.getFullYear()}</option>`;
    }
}
function jumpToDate() {
    const [y, m] = document.getElementById('slideMonth').value.split('-').map(Number);
    slideStartDate = new Date(y, m-1, 1);
    slideStartDate.setDate(slideStartDate.getDate() + (parseInt(document.getElementById('slideWeek').value)-1)*7);
    renderSlideGrid();
}
function setReportMode(m, btn) {
    reportMode = m;
    document.querySelectorAll('.f-type-btn').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById('reportDate').style.display = (m === 'month') ? 'none' : 'block';
    document.getElementById('reportMonth').style.display = (m === 'month') ? 'block' : 'none';
    updateReport();
}
function closeModal() { document.getElementById('modal-overlay').style.display = 'none'; }
function logout() { sessionStorage.clear(); location.reload(); }
function resetData() { if(confirm("Xóa toàn bộ dữ liệu?")) { localStorage.clear(); location.reload(); } }
function delB(i) { if(confirm("Xóa booking?")) { bookings.splice(i,1); localStorage.setItem('homestayData', JSON.stringify(bookings)); updateReport(); } }
window.onload = () => { if(sessionStorage.getItem('isLoggedIn')) showApp(); };