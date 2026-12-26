/* Cọc khoan nhồi: cột của bảng thông số cọc, ô tự tính, so với yêu cầu, dựng biên bản từng cọc và bảng tổng hợp.
   Không đụng giao diện; sheets.js gọi vào đây. Mỗi cọc là một dòng của bang.coc, thông số chung nằm ở proj.data.coc_yc. */
(function () {
  const ISO = /^\d{4}-\d\d-\d\d/, FULL = /^\d{4}-\d\d-\d\dT\d\d:\d\d/;
  const DOT = '……………………', NB = '\u00a0';

  // [tên nhóm, màu tiêu đề, [[khóa = mã trộn trong mẫu Word, tên đầy đủ, tên ngắn ở bảng, rộng, kiểu (n số, d ngày, dt ngày giờ)]]]
  const GROUPS = [
    ['', '', [['so_hieu_coc', 'Số hiệu cọc', '', 92], ['truc_vi_tri', 'Trục/vị trí', '', 92], ['loai_coc', 'Loại cọc', '', 82]]],
    ['Thiết kế', 'b', [['duong_kinh_tk', 'Đường kính thiết kế (mm)', 'Đường kính (mm)', 66, 'n'], ['cao_do_mat_bang', 'Cao độ mặt bằng thi công (m)', 'Cao độ mặt bằng', 72, 'n'], ['cao_do_cat_dau_coc', 'Cao độ cắt đầu cọc (m)', 'Cao độ cắt đầu cọc', 78, 'n'],
      ['cao_do_mui_coc_tk', 'Cao độ mũi cọc thiết kế (m)', 'Cao độ mũi cọc', 66, 'n'], ['chieu_sau_tk', 'Chiều sâu khoan thiết kế (m)', 'Sâu khoan (m)', 62, 'n'], ['chieu_dai_coc', 'Chiều dài cọc (m)', 'Dài cọc (m)', 62, 'n']]],
    ['Khoan tạo lỗ (thực tế)', 'p', [['may_khoan', 'Máy khoan/thiết bị', 'Máy khoan', 120], ['khoan_bd', 'Khoan: bắt đầu', 'Bắt đầu', 116, 'dt'], ['khoan_kt', 'Khoan: kết thúc', 'Kết thúc', 116, 'dt'], ['ong_vach', 'Ống vách', 'Ống vách', 90],
      ['duong_kinh_tt', 'Đường kính lỗ khoan thực tế (mm)', 'Đường kính (mm)', 66, 'n'], ['chieu_sau_tt', 'Chiều sâu khoan thực tế (m)', 'Sâu khoan (m)', 62, 'n'], ['cao_do_mui_coc_tt', 'Cao độ mũi cọc thực tế (m)', 'Cao độ mũi cọc', 66, 'n'],
      ['lech_tim', 'Lệch tim cọc (mm)', 'Lệch tim (mm)', 60, 'n'], ['do_nghieng', 'Độ nghiêng lỗ khoan (%)', 'Độ nghiêng (%)', 62, 'n'], ['dia_tang', 'Địa tầng thực tế', 'Địa tầng (0-5 Cát; 5-12 Sét)', 190]]],
    ['Dung dịch khi khoan', 'r', [['dd_ty_trong', 'Tỷ trọng dung dịch (g/cm³)', 'Tỷ trọng (g/cm³)', 62, 'n'], ['dd_do_nhot', 'Độ nhớt dung dịch (giây)', 'Độ nhớt (giây)', 58, 'n'], ['dd_cat', 'Hàm lượng cát (%)', 'Cát (%)', 50, 'n'], ['dd_ph', 'Độ pH', 'pH', 44, 'n']]],
    ['Vệ sinh đáy, trước khi đổ bê tông', 'p', [['chieu_sau_vs', 'Chiều sâu sau vệ sinh (m)', 'Sâu sau vệ sinh (m)', 66, 'n'], ['can_lang', 'Cặn lắng đáy (cm)', 'Cặn lắng (cm)', 58, 'n'], ['dd2_ty_trong', 'Tỷ trọng trước khi đổ (g/cm³)', 'Tỷ trọng (g/cm³)', 62, 'n'],
      ['dd2_do_nhot', 'Độ nhớt trước khi đổ (giây)', 'Độ nhớt (giây)', 58, 'n'], ['dd2_cat', 'Hàm lượng cát trước khi đổ (%)', 'Cát (%)', 50, 'n']]],
    ['Lồng thép (thực tế)', 'b', [['lt_thep_chu', 'Cốt thép chủ thực tế', 'Cốt thép chủ', 104], ['lt_so_doan', 'Số đoạn lồng thép thực tế', 'Số đoạn', 50, 'n'], ['lt_dai', 'Chiều dài lồng thép thực tế (m)', 'Dài (m)', 56, 'n'], ['lt_ong_sa', 'Ống siêu âm thực tế', 'Ống siêu âm', 96]]],
    ['Đổ bê tông (thực tế)', 'r', [['bt_bd', 'Đổ bê tông: bắt đầu', 'Bắt đầu', 116, 'dt'], ['bt_kt', 'Đổ bê tông: kết thúc', 'Kết thúc', 116, 'dt'], ['bt_do_sut', 'Độ sụt thực tế (cm)', 'Độ sụt (cm)', 58, 'n'], ['bt_do_ngap', 'Độ ngập ống đổ nhỏ nhất (m)', 'Ngập ống đổ (m)', 60, 'n'],
      ['bt_cao_do', 'Cao độ đỉnh bê tông (m)', 'Cao độ đỉnh bê tông', 78, 'n'], ['bt_xe', 'Chi tiết xe bê tông', 'Từng xe (giờ/phiếu/sụt/m³; …)', 200], ['bt_ly_thuyet', 'Khối lượng bê tông lý thuyết (m³)', 'KL lý thuyết (m³)', 66, 'n'],
      ['bt_thuc_te', 'Khối lượng bê tông thực tế (m³)', 'KL thực tế (m³)', 66, 'n'], ['bt_he_so', 'Hệ số khối lượng bê tông', 'Hệ số', 50, 'n'], ['bt_so_to', 'Số tổ mẫu bê tông', 'Số tổ mẫu', 50, 'n']]],
    ['Thời gian nghiệm thu', 'p', [['nt_01', 'Nghiệm thu khoan tạo lỗ', '1. Khoan tạo lỗ', 116, 'dt'], ['nt_02', 'Kiểm tra dung dịch khoan', '2. Dung dịch', 116, 'dt'], ['nt_03', 'Nghiệm thu vệ sinh đáy', '3. Vệ sinh đáy', 116, 'dt'], ['nt_04', 'Nghiệm thu lồng thép', '4. Lồng thép', 116, 'dt'],
      ['nt_05', 'Nghiệm thu trước khi đổ bê tông', '5. Trước khi đổ', 116, 'dt'], ['nt_06', 'Xác nhận đổ bê tông', '6. Đổ bê tông', 116, 'dt'], ['nt_07', 'Nghiệm thu hoàn thành cọc', '7. Hoàn thành', 116, 'dt']]],
    ['Thí nghiệm', 'b', [['nen_ngay', 'Ngày nén mẫu bê tông', 'Ngày nén mẫu', 84, 'd'], ['nen_kq', 'Cường độ nén (MPa)', 'Cường độ nén (MPa)', 66, 'n'], ['sa_ngay', 'Ngày siêu âm', 'Ngày siêu âm', 84, 'd'], ['sa_kq', 'Kết quả siêu âm', 'Kết quả siêu âm', 110],
      ['sct_ngay', 'Ngày thử tải', 'Ngày thử tải', 84, 'd'], ['sct_tai', 'Tải trọng thử lớn nhất (tấn)', 'Tải lớn nhất (tấn)', 66, 'n'], ['sct_lun', 'Độ lún lớn nhất (mm)', 'Lún lớn nhất (mm)', 66, 'n'], ['sct_kq', 'Kết quả thử tải', 'Kết quả thử tải', 110]]],
    ['', '', [['su_co', 'Sự cố và xử lý', '', 180], ['ket_luan_coc', 'Kết luận (Đạt / Có điều kiện / Không đạt)', '', 110], ['ghi_chu', 'Ghi chú', '', 150]]],
  ];
  const COLS = GROUPS.flatMap(([title, cls, list]) => list.map(([k, label, short, w, type]) => (title ? [k, label, w, cls, type || '', title, short, cls] : [k, label, w, '', type || ''])));

  // Thông số chung (nút "Thông số chung"): [nhóm, [[khóa, nhãn, giá trị mặc định]]]. Trị số yêu cầu mặc định theo TCVN 9395:2012, sửa được theo hồ sơ thiết kế.
  const COMMON = [
    ['Thiết kế cọc', [['duong_kinh_tk', 'Đường kính (mm)', ''], ['cao_do_mat_bang', 'Cao độ mặt bằng thi công (m)', ''], ['cao_do_cat_dau_coc', 'Cao độ cắt đầu cọc (m)', ''], ['cao_do_mui_coc_tk', 'Cao độ mũi cọc (m)', ''],
      ['chieu_sau_tk', 'Chiều sâu khoan (m), nếu không có cao độ', ''], ['chieu_dai_coc', 'Chiều dài cọc (m), nếu không có cao độ', ''], ['may_khoan', 'Máy khoan/thiết bị', '']]],
    ['Lồng thép, bê tông theo thiết kế', [['long_thep_chu', 'Cốt thép chủ', ''], ['long_thep_dai_tang_cuong', 'Thép đai, thép tăng cường', ''], ['long_thep_so_doan', 'Số đoạn lồng thép', ''], ['long_thep_dai', 'Chiều dài lồng thép (m)', ''], ['long_thep_duong_kinh', 'Đường kính lồng thép (mm)', ''],
      ['con_ke', 'Con kê, lớp bảo vệ', ''], ['ong_sieu_am', 'Ống siêu âm', ''], ['bt_mac', 'Mác/cấp độ bền bê tông', ''], ['bt_do_sut_yc', 'Độ sụt (cm)', '18–20'], ['bt_so_to_yc', 'Số tổ mẫu mỗi cọc', '3'], ['ong_do', 'Ống đổ bê tông', '']]],
    ['Trị số yêu cầu khi nghiệm thu', [['lech_tim_yc', 'Lệch tim cọc (mm)', '≤ 100'], ['do_nghieng_yc', 'Độ nghiêng lỗ khoan (%)', '≤ 1'], ['dd_loai', 'Loại dung dịch khoan', ''], ['dd_ty_trong_yc', 'Tỷ trọng dung dịch (g/cm³)', '1,05–1,15'], ['dd_do_nhot_yc', 'Độ nhớt (giây)', '18–45'],
      ['dd_cat_yc', 'Hàm lượng cát (%)', '< 6'], ['dd_ph_yc', 'Độ pH', '7–9'], ['can_lang_yc', 'Cặn lắng đáy (cm)', '≤ 10'], ['dd2_ty_trong_yc', 'Trước khi đổ: tỷ trọng (g/cm³)', '≤ 1,25'], ['dd2_do_nhot_yc', 'Trước khi đổ: độ nhớt (giây)', '≤ 28'], ['dd2_cat_yc', 'Trước khi đổ: cát (%)', '≤ 8'],
      ['bt_do_ngap_yc', 'Ống đổ ngập trong bê tông (m)', '≥ 1,5'], ['bt_he_so_yc', 'Hệ số khối lượng bê tông', '1–1,2']]],
    ['Căn cứ ghi trên biên bản', [['can_cu_ban_ve_so', 'Bản vẽ thiết kế được duyệt số', ''], ['can_cu_chi_dan_kt', 'Chỉ dẫn kỹ thuật, biện pháp thi công', ''], ['can_cu_tieu_chuan', 'Tiêu chuẩn áp dụng', 'TCVN 9395:2012 Cọc khoan nhồi – Thi công và nghiệm thu'],
      ['can_cu_ho_so_vat_lieu', 'Hồ sơ vật liệu', ''], ['dot_thi_cong', 'Đợt thi công', '']]],
  ];
  const DEFAULTS = Object.fromEntries(COMMON.flatMap(([, list]) => list.map(([k, , v]) => [k, v])));
  const common = (data) => ({ ...DEFAULTS, ...((data || {}).coc_yc || {}) });

  // Biểu mẫu theo trình tự hồ sơ một cọc; nhóm "all": mỗi biểu một bản cho cả công trình
  const STEPS = [['NK-CKN-01', 'Nhật ký từng cọc'], ['NT-CKN-01', '1. NT khoan tạo lỗ'], ['NT-CKN-02', '2. KT dung dịch khoan'], ['NT-CKN-03', '3. NT vệ sinh đáy'], ['NT-CKN-04', '4. NT lồng thép, ống siêu âm'], ['NT-CKN-05', '5. NT trước khi đổ bê tông'],
    ['NT-CKN-06', '6. Xác nhận đổ bê tông'], ['BBLM-BT', 'Lấy mẫu bê tông'], ['NT-CKN-07', '7. NT hoàn thành cọc']];
  const TOTALS = [['TN-CKN-01', 'Theo dõi nén mẫu bê tông'], ['TN-CKN-02', 'Tổng hợp siêu âm cọc'], ['TN-CKN-03', 'Tổng hợp thử tải cọc'], ['TH-CKN-01', 'Tổng hợp thông số cọc'], ['PL-CKN-QUYMO', 'Phụ lục danh sách cọc'], ['HS-CKN-01', 'Danh mục kiểm soát hồ sơ']];
  const FORMS = [...STEPS, ...TOTALS];

  // ---------- số, ngày ----------
  function num(v) {
    const s = String(v == null ? '' : v).trim().replace(/−/g, '-').replace(/\s/g, '').replace(',', '.');
    return /^[+-]?\d+(\.\d+)?$/.test(s) ? Number(s) : null;
  }
  const fmt = (x, dec = 2) => (x == null || !Number.isFinite(x) ? '' : String(Math.round(x * 10 ** dec) / 10 ** dec).replace('.', ','));
  const ms = (v) => (FULL.test(v || '') ? Date.parse(v.slice(0, 16) + 'Z') : ISO.test(v || '') ? Date.parse(v.slice(0, 10)) : NaN);
  const iso = (t, day) => new Date(t).toISOString().slice(0, day ? 10 : 16);
  const day = (v) => (ISO.test(v || '') ? v.slice(0, 10) : '');
  const addDays = (d, n) => iso(Date.parse(d) + n * 864e5, true);
  function dayText(v) {
    const m = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d:\d\d))?/.exec(v || '');
    return m ? `${m[4] ? m[4] + ' ' : ''}${m[3]}/${m[2]}/${m[1]}` : '';
  }
  // So trị số với yêu cầu dạng "≤ 10", "18–45", "7": true đạt, false không đạt, null chưa so được
  function fits(value, need) {
    const v = num(value), s = String(need || '').trim();
    if (v == null || !s) return null;
    let m = /^([+-]?\d+(?:[.,]\d+)?)\s*(?:[–—÷~-]|đến)\s*([+-]?\d+(?:[.,]\d+)?)$/.exec(s);
    if (m) return v >= num(m[1]) && v <= num(m[2]);
    m = /^([+-]?\d+(?:[.,]\d+)?)\s*(?:±|\+\/-)\s*(\d+(?:[.,]\d+)?)$/.exec(s);
    if (m) return Math.abs(v - num(m[1])) <= num(m[2]) + 1e-9;
    m = /^(≤|<=|<|≥|>=|>)\s*([+-]?\d+(?:[.,]\d+)?)$/.exec(s);
    if (!m) return null;
    const n = num(m[2]);
    return m[1] === '<' ? v < n : m[1] === '>' ? v > n : m[1] === '≥' || m[1] === '>=' ? v >= n : v <= n;
  }

  // ---------- chữ nhập gọn trong một ô ----------
  // "0-5 Cát san lấp; 5-12,5: Sét dẻo" -> [[từ, đến, mô tả]]
  const layers = (s) => String(s || '').split(/[;\n]/).map((x) => x.trim()).filter(Boolean).map((x) => { const m = /^(\d+(?:[.,]\d+)?)\s*(?:m)?\s*[-–÷]\s*(\d+(?:[.,]\d+)?)\s*(?:m)?\s*[:.]?\s*(.*)$/.exec(x); return m ? [m[1], m[2], m[3]] : ['', '', x]; });
  // "08:10/0123/19/7; 08:40/0124/19/7" -> [[giờ đến, số phiếu, độ sụt, m³]]. Ít hơn 4 phần: phần cuối là thể tích
  const trucks = (s) => String(s || '').split(/[;\n]/).map((x) => x.trim()).filter(Boolean).map((x) => { const a = x.split('/').map((y) => y.trim()), v = a.pop(); return [a[0] || '', a[1] || '', a[2] || '', v]; });
  const poured = (s) => trucks(s).reduce((t, x) => t + (num(x[3].replace(/m[3³]$/i, '')) || 0), 0);

  // ---------- ô tự điền: nhớ giá trị ở r._a; người dùng gõ khác thì giữ, xóa trống thì tự điền lại ----------
  function auto(r, k, v) {
    const a = r._a || (r._a = {});
    if (r[k] && r[k] !== a[k]) { delete a[k]; return; }
    if (v) r[k] = a[k] = v; else { delete r[k]; delete a[k]; }
  }
  const FROM_COMMON = ['duong_kinh_tk', 'cao_do_mat_bang', 'cao_do_cat_dau_coc', 'cao_do_mui_coc_tk', 'may_khoan'];
  const minus = (a, b) => (num(a) != null && num(b) != null ? num(a) - num(b) : null);
  const pos = (x) => (x > 0 ? fmt(x) : '');
  function fillOne(r, Y) {
    FROM_COMMON.forEach((k) => auto(r, k, Y[k]));
    auto(r, 'loai_coc', 'Đại trà');
    auto(r, 'chieu_sau_tk', pos(minus(r.cao_do_mat_bang, r.cao_do_mui_coc_tk)) || Y.chieu_sau_tk);
    auto(r, 'chieu_dai_coc', pos(minus(r.cao_do_cat_dau_coc, r.cao_do_mui_coc_tk)) || Y.chieu_dai_coc);
    auto(r, 'cao_do_mui_coc_tt', fmt(minus(r.cao_do_mat_bang, r.chieu_sau_tt)));
    // Khối lượng lý thuyết: từ mũi cọc thực tế lên cao độ đỉnh bê tông (chưa có thì lấy cao độ cắt đầu cọc)
    const D = num(r.duong_kinh_tk), tip = r.cao_do_mui_coc_tt || r.cao_do_mui_coc_tk, long = minus(r.bt_cao_do || r.cao_do_cat_dau_coc, tip) || num(r.chieu_dai_coc);
    auto(r, 'bt_ly_thuyet', D > 0 && long > 0 ? fmt(Math.PI * (D / 1000) ** 2 / 4 * long) : '');
    auto(r, 'bt_thuc_te', pos(poured(r.bt_xe)));
    const lt = num(r.bt_ly_thuyet), tt = num(r.bt_thuc_te);
    auto(r, 'bt_he_so', lt > 0 && tt > 0 ? fmt(tt / lt) : '');
    auto(r, 'bt_so_to', r.bt_bd ? Y.bt_so_to_yc : '');
    // Giờ nghiệm thu gợi ý: chia đều từ lúc khoan xong tới lúc đổ bê tông, đúng thứ tự các bước
    const a = ms(r.khoan_kt), b = ms(r.bt_bd), whole = !FULL.test(r.khoan_kt || '') || !FULL.test(r.bt_bd || ''), step = whole ? 864e5 : 3e5;
    for (let i = 0; i < 5; i++) auto(r, `nt_0${i + 1}`, !i ? r.khoan_kt : b >= a ? iso(a + Math.floor((b - a) * i / 5 / step) * step, whole) : '');
    auto(r, 'nt_06', r.bt_kt || '');
    const end = day(r.bt_kt) || day(r.bt_bd);
    auto(r, 'nen_ngay', end && num(r.bt_so_to) > 0 ? addDays(end, 28) : '');
    const last = end ? [end, day(r.nen_ngay), day(r.sa_ngay), day(r.sct_ngay)].sort().pop() : '';
    auto(r, 'nt_07', last ? `${last === end ? addDays(end, 1) : last}T08:00` : '');
  }
  function fill(rows, Y) {
    rows.forEach((r) => {
      if (!r) return;
      if (String(r.so_hieu_coc || '').trim()) fillOne(r, Y);
      else Object.entries(r._a || {}).forEach(([k, v]) => { if (r[k] === v) delete r[k]; delete r._a[k]; });
      if (r._a && !Object.keys(r._a).length) delete r._a;
    });
  }
  const piles = (rows) => rows.filter((r) => r && String(r.so_hieu_coc || '').trim());

  // ---------- so với yêu cầu ----------
  const YC = { lech_tim: 'mm', do_nghieng: '%', dd_ty_trong: 'g/cm³', dd_do_nhot: 'giây', dd_cat: '%', dd_ph: '', can_lang: 'cm', dd2_ty_trong: 'g/cm³', dd2_do_nhot: 'giây', dd2_cat: '%', bt_do_sut: 'cm', bt_do_ngap: 'm', bt_he_so: '' };
  const ORDER = [['khoan_bd', 'bắt đầu khoan'], ['khoan_kt', 'khoan xong'], ['bt_bd', 'bắt đầu đổ bê tông'], ['bt_kt', 'đổ bê tông xong']];
  const before = (a, b) => { const d = FULL.test(a || '') && FULL.test(b || ''), x = d ? ms(a) : ms(day(a)), y = d ? ms(b) : ms(day(b)); return x < y; };
  // Lý do một ô không đạt, '' là không có vấn đề
  function fault(r, k, Y) {
    if (!r || !r[k]) return '';
    if (k in YC) return fits(r[k], Y[k + '_yc']) === false ? `Yêu cầu ${Y[k + '_yc']} ${YC[k]}`.trim() : '';
    if (k === 'duong_kinh_tt') { const d = minus(r.duong_kinh_tt, r.duong_kinh_tk); return d != null && d < -50 ? 'Nhỏ hơn thiết kế quá 50 mm' : ''; }
    if (k === 'chieu_sau_tt' || k === 'chieu_sau_vs') { const d = minus(r[k], r.chieu_sau_tk); return d != null && d < -0.1 - 1e-9 ? 'Nông hơn thiết kế quá 10 cm' : ''; }
    if (k === 'bt_cao_do') { const d = minus(r.bt_cao_do, r.cao_do_cat_dau_coc); return d != null && d < 0 ? 'Thấp hơn cao độ cắt đầu cọc' : ''; }
    if (k === 'bt_so_to') { const d = minus(r.bt_so_to, Y.bt_so_to_yc); return d != null && d < 0 ? `Cần ${Y.bt_so_to_yc} tổ mẫu mỗi cọc` : ''; }
    const i = ORDER.findIndex((x) => x[0] === k);
    if (i > 0) { const p = ORDER.slice(0, i).reverse().find((x) => r[x[0]]); return p && before(r[k], r[p[0]]) ? `Trước lúc ${p[1]}` : ''; }
    const n = /^nt_0(\d)$/.exec(k);
    if (n) {
      const s = +n[1], first = s <= 5 ? r.khoan_kt : r.bt_kt || r.bt_bd;
      if (first && before(r[k], first)) return s <= 5 ? 'Trước lúc khoan xong' : 'Trước lúc đổ bê tông xong';
      if (s <= 5 && r.bt_bd && before(r.bt_bd, r[k])) return 'Sau lúc bắt đầu đổ bê tông';
      for (let j = s - 1; j > 0; j--) if (r[`nt_0${j}`]) return before(r[k], r[`nt_0${j}`]) ? `Trước bước ${j}` : '';
    }
    return '';
  }
  const verdict = (r) => { const s = String(r.ket_luan_coc || '').normalize('NFC').toLowerCase(); return /không (đạt|chấp|phù)|^không/.test(s) ? 'khong_chap_nhan' : /điều kiện/.test(s) ? 'chap_nhan_co_dieu_kien' : /đạt|chấp nhận/.test(s) ? 'chap_nhan' : ''; };
  const faults = (r, Y) => COLS.map(([k, label]) => [k, label, fault(r, k, Y)]).filter((x) => x[2]);

  function audit(rows, Y) {
    const list = piles(rows), out = [], sheet = 'coc', ids = new Map();
    const add = (text, found, col) => { if (found.length) out.push({ text: `${found.length} ${text}`, sheet, row: found[0], col }); };
    const id = (r) => r.so_hieu_coc.trim().toUpperCase();
    list.forEach((r) => ids.set(id(r), (ids.get(id(r)) || 0) + 1));
    add('cọc trùng số hiệu.', list.filter((r) => ids.get(id(r)) > 1), 'so_hieu_coc');
    add('dòng có số liệu nhưng chưa có số hiệu cọc (không được xuất).', rows.filter((r) => r && !String(r.so_hieu_coc || '').trim() && COLS.some(([k]) => r[k])), 'so_hieu_coc');
    add('cọc chưa có trục, vị trí.', list.filter((r) => !r.truc_vi_tri), 'truc_vi_tri');
    add('cọc chưa có đường kính.', list.filter((r) => !r.duong_kinh_tk), 'duong_kinh_tk');
    const bad = list.map((r) => [r, faults(r, Y)]).filter((x) => x[1].length);
    if (bad.length) { const [r, [[k, label, why]]] = bad[0]; out.push({ text: `${bad.length} cọc có số liệu không đạt hoặc sai thứ tự (ô đỏ). Cọc ${r.so_hieu_coc}: ${label.toLowerCase()}, ${why.toLowerCase()}.`, sheet, row: r, col: k }); }
    add('cọc ghi kết luận Đạt nhưng còn ô không đạt: biên bản liên quan sẽ không tự tick "Chấp nhận".', bad.map((x) => x[0]).filter((r) => verdict(r) === 'chap_nhan'), 'ket_luan_coc');
    add('cọc đã đổ bê tông nhưng chưa có khối lượng thực tế.', list.filter((r) => r.bt_bd && !r.bt_thuc_te), 'bt_thuc_te');
    add('cọc đã đổ bê tông chưa ghi kết luận: ô kết luận để trống cho người ký.', list.filter((r) => r.bt_bd && !verdict(r)), 'ket_luan_coc');
    return out;
  }

  // ---------- bảng kiểm tra của 7 biên bản: mỗi dòng [yêu cầu, kết quả thực tế, đạt?] ----------
  const has = (v, unit) => (v ? `${v}${unit ? ' ' + unit : ''}` : '');
  const join = (...x) => x.filter(Boolean).join('; ');
  const span = (a, b) => (a || b ? `Từ ${dayText(a) || '…'} đến ${dayText(b) || '…'}` : '');
  const all = (list) => (list.includes(false) ? false : list.length && list.every((x) => x === true) ? true : null);
  const DESIGN = 'Theo hồ sơ thiết kế được duyệt', METHOD = 'Theo biện pháp thi công được duyệt';
  function checks(n, r, Y) {
    const ok = (k) => (r[k] ? (fault(r, k, Y) ? false : k in YC ? fits(r[k], Y[k + '_yc']) : true) : null);
    const line = (k, unit) => [has(Y[k + '_yc'], unit) || DESIGN, has(r[k], unit), ok(k)];
    const mud = (p) => [join(...[['ty_trong', 'Tỷ trọng', 'g/cm³'], ['do_nhot', 'Độ nhớt', 'giây'], ['cat', 'Cát', '%']].map(([k, l, u]) => Y[`${p}_${k}_yc`] && `${l} ${Y[`${p}_${k}_yc`]} ${u}`)),
      join(...[['ty_trong', 'Tỷ trọng', 'g/cm³'], ['do_nhot', 'Độ nhớt', 'giây'], ['cat', 'Cát', '%']].map(([k, l, u]) => r[`${p}_${k}`] && `${l} ${r[`${p}_${k}`]} ${u}`)), all(['ty_trong', 'do_nhot', 'cat'].map((k) => ok(`${p}_${k}`)))];
    const cage = join(has(r.lt_thep_chu), r.lt_so_doan && `${r.lt_so_doan} đoạn`, r.lt_dai && `dài ${r.lt_dai} m`);
    const depth = (k) => [r.chieu_sau_tk ? `Sâu ${r.chieu_sau_tk} m${r.cao_do_mui_coc_tk ? `, cao độ đáy ${r.cao_do_mui_coc_tk}` : ''}` : DESIGN, r[k] ? `Sâu ${r[k]} m${k === 'chieu_sau_tt' && r.cao_do_mui_coc_tt ? `, cao độ đáy ${r.cao_do_mui_coc_tt}` : ''}` : '', ok(k)];
    const hole = [r.duong_kinh_tk ? `D${r.duong_kinh_tk} mm` : DESIGN, has(r.duong_kinh_tt, 'mm'), ok('duong_kinh_tt')], volume = [join(r.bt_ly_thuyet && `Lý thuyết ${r.bt_ly_thuyet} m³`, Y.bt_he_so_yc && `hệ số ${Y.bt_he_so_yc}`), r.bt_thuc_te ? `${r.bt_thuc_te} m³${r.bt_he_so ? ` (hệ số ${r.bt_he_so})` : ''}` : '', ok('bt_he_so')];
    const steps = [1, 2, 3, 4, 5, 6].filter((i) => r[`nt_0${i}`]);
    return {
      1: [line('lech_tim', 'mm'), hole, depth('chieu_sau_tt'), ['Theo hồ sơ khảo sát địa chất', layers(r.dia_tang).map(([a, b, t]) => (a ? `${a}–${b} m: ${t}` : t)).join('\n'), null], line('do_nghieng', '%'), [METHOD, /^ống vách/i.test((r.ong_vach || '').normalize('NFC')) ? r.ong_vach : has(r.ong_vach) && `Ống vách: ${r.ong_vach}`, null], [METHOD, join(span(r.khoan_bd, r.khoan_kt), r.su_co), null]],
      2: [[Y.dd_loai || METHOD, '', null], line('dd_ty_trong', 'g/cm³'), line('dd_do_nhot', 'giây'), line('dd_cat', '%'), line('dd_ph'), [METHOD, r.nt_02 ? `Lúc ${dayText(r.nt_02)}` : '', null],
        ['Đạt các chỉ tiêu trên', '', all(['dd_ty_trong', 'dd_do_nhot', 'dd_cat', 'dd_ph'].map(ok))]],
      3: [depth('chieu_sau_vs'), line('can_lang', 'cm'), mud('dd2'), [METHOD, r.nt_03 ? `Lúc ${dayText(r.nt_03)}` : '', null], ['Đủ điều kiện để hạ lồng thép, đổ bê tông', '', null]],
      4: [[DESIGN, '', null], [Y.long_thep_chu || DESIGN, has(r.lt_thep_chu), null], [Y.long_thep_dai_tang_cuong || DESIGN, '', null], [join(Y.long_thep_so_doan && `${Y.long_thep_so_doan} đoạn`, Y.long_thep_dai && `dài ${Y.long_thep_dai} m`, Y.long_thep_duong_kinh && `đường kính ${Y.long_thep_duong_kinh} mm`) || DESIGN, join(r.lt_so_doan && `${r.lt_so_doan} đoạn`, r.lt_dai && `dài ${r.lt_dai} m`), null],
        [Y.con_ke || DESIGN, '', null], [Y.ong_sieu_am || DESIGN, has(r.lt_ong_sa), null], [METHOD, '', null]],
      5: [[join(hole[0], r.chieu_sau_tk && `sâu ${r.chieu_sau_tk} m`), join(hole[1], r.chieu_sau_vs || r.chieu_sau_tt ? `sâu ${r.chieu_sau_vs || r.chieu_sau_tt} m` : ''), all([hole[2], ok(r.chieu_sau_vs ? 'chieu_sau_vs' : 'chieu_sau_tt')])], [`Cặn lắng ${Y.can_lang_yc} cm`, r.can_lang ? `Cặn lắng ${r.can_lang} cm` : '', ok('can_lang')], mud('dd2'),
        [DESIGN, cage, null], [Y.ong_sieu_am || DESIGN, has(r.lt_ong_sa), null], [Y.ong_do || METHOD, '', null], ['Đủ để đổ liên tục', '', null]],
      6: [[Y.bt_mac || DESIGN, trucks(r.bt_xe).length ? `${trucks(r.bt_xe).length} phiếu giao` : '', null], [join(`Độ sụt ${Y.bt_do_sut_yc} cm`, `${Y.bt_so_to_yc} tổ mẫu`), join(r.bt_do_sut && `Độ sụt ${r.bt_do_sut} cm`, r.bt_so_to && `${r.bt_so_to} tổ mẫu`), all([ok('bt_do_sut'), ok('bt_so_to')])], ['Đổ liên tục', span(r.bt_bd, r.bt_kt), ok('bt_kt') === false ? false : null],
        [`Ống đổ ngập ${Y.bt_do_ngap_yc} m`, r.bt_do_ngap ? `Ngập nhỏ nhất ${r.bt_do_ngap} m` : '', ok('bt_do_ngap')], volume, [METHOD, r.su_co || '', null], [r.cao_do_cat_dau_coc ? `Cao hơn cao độ cắt đầu cọc (${r.cao_do_cat_dau_coc})` : DESIGN, r.bt_cao_do ? `Cao độ ${r.bt_cao_do}` : '', ok('bt_cao_do')]],
      7: [['Đủ biên bản các bước 1–6', steps.length === 6 ? 'Đủ 6 biên bản' : steps.length ? `Có bước ${steps.join(', ')}` : '', steps.length === 6 ? true : null], [join(hole[0], depth('chieu_sau_tt')[0]), join(hole[1], depth('chieu_sau_tt')[1]), all([hole[2], ok('chieu_sau_tt')])], [join(Y.long_thep_chu, Y.ong_sieu_am, Y.bt_mac) || DESIGN, join(cage, r.lt_ong_sa), null], volume,
        [DESIGN, join(r.nen_kq && `Nén mẫu ${r.nen_kq} MPa`, r.sa_kq && `Siêu âm: ${r.sa_kq}`, r.sct_kq && `Thử tải: ${r.sct_kq}`), null], ['Đã xử lý xong', r.su_co || '', null], [DESIGN, r.ket_luan_coc || '', null]],
    }[n];
  }

  // ---------- dựng văn bản ----------
  const pad = (rows, n, width) => [...rows, ...Array.from({ length: Math.max(0, n - rows.length) }, () => [NB, ...Array(width - 1).fill('')])];   // dòng trống để ghi tay
  const cells = (rows) => rows.map((x) => x.map((v) => String(v == null ? '' : v)));
  function pileDoc(tpl, r, Y, proj, R) {
    const data = R.defaultData(tpl, proj), f = data.f, code = tpl.code, no = r.so_hieu_coc.trim(), step = +(/^NT-CKN-0(\d)$/.exec(code) || [])[1] || 0;
    const put = (k, v) => { if (k in f) f[k] = v || DOT; };
    data.m = { ...Y, ...Object.fromEntries(COLS.map(([k]) => [k, r[k] || ''])) };
    data.cols = {};
    if (step) {
      const at = r[`nt_0${step}`] || '';
      put('doi_tuong_coc_so', no); put('doi_tuong_truc_vi_tri', r.truc_vi_tri);
      f.tg_nghiem_thu = at || '… giờ …, ngày … tháng … năm ……';
      if (FULL.test(at)) f.tg_bat_dau = at;   // cho mẫu Word tải lên dùng mã tách giờ, ngày
      f.ngay_lap = day(at);
      ['can_cu_ban_ve_so', 'can_cu_chi_dan_kt', 'can_cu_tieu_chuan', 'can_cu_ho_so_vat_lieu'].forEach((k) => put(k, Y[k]));
      put('ton_tai_khac_phuc', ''); put('tai_lieu_kem_theo', step === 7 ? `Nhật ký ${no}/NK; biên bản ${no}-01 đến ${no}-06; kết quả thí nghiệm` : `Nhật ký thi công cọc ${no}/NK`);
      const said = verdict(r), rows = checks(step, r, Y);
      const failed = rows.some((x) => x[2] === false);
      data.check = rows.map(([yc, kq, ok]) => ({ yc, kq, dg: ok === false ? 'Không đạt' : ok || (said === 'chap_nhan' && kq) ? 'Đạt' : '' }));
      data.concl = said === 'chap_nhan' && failed ? '' : said;   // số liệu không đạt thì không tự tick "Chấp nhận"
      data.t.kiem_tra = tpl.check_table.rows.map((x, i) => [String(i + 1), x, data.check[i].yc, data.check[i].kq, data.check[i].dg]); data.cols.kiem_tra = tpl.check_table.columns;
      ['chap_nhan', 'chap_nhan_co_dieu_kien', 'khong_chap_nhan'].forEach((k, i) => { data.m[`kl_${i + 1}`] = data.concl === k ? '☒' : '☐'; });
      return { template_code: code, number: `${no}-0${step}/BBNT`, data };
    }
    // nhật ký từng cọc
    Object.keys(f).forEach((k) => put(k, data.m[k]));
    f.ngay_thi_cong = day(r.khoan_bd) || day(r.khoan_kt) || day(r.bt_bd); f.ngay_lap = day(r.bt_kt) || f.ngay_thi_cong;
    put('long_thep_so_doan', r.lt_so_doan || Y.long_thep_so_doan); put('long_thep_dai', r.lt_dai || Y.long_thep_dai); put('ong_sieu_am', r.lt_ong_sa || Y.ong_sieu_am);
    put('bt_do_sut_yc', has(Y.bt_do_sut_yc, 'cm')); put('bt_gio_bd', dayText(r.bt_bd)); put('bt_gio_kt', dayText(r.bt_kt)); put('tong_kl_theo_phieu_m3', r.bt_thuc_te); put('kl_doi_chieu_m3', r.bt_ly_thuyet); put('nhan_xet_cuoi_ca', r.ghi_chu);
    const T = dayText, mud = (p) => [r[`${p}_ty_trong`], r[`${p}_do_nhot`], r[`${p}_cat`], p === 'dd' ? r.dd_ph : ''], good = (keys) => { const x = all(keys.map((k) => (r[k] ? !fault(r, k, Y) && fits(r[k], Y[k + '_yc']) : null))); return x == null ? '' : x ? 'Đạt' : 'Không đạt'; };
    const depthOk = !r.chieu_sau_vs || !r.chieu_sau_tk ? '' : fault(r, 'chieu_sau_vs', Y) ? 'Không đạt' : 'Đạt';
    data.t.cong_doan = cells([['Định vị tim cọc', '', '', has(r.lech_tim, 'mm') && `Lệch tim ${r.lech_tim} mm`, ''], ['Hạ ống vách', '', '', r.ong_vach, ''], ['Khoan tạo lỗ', T(r.khoan_bd), T(r.khoan_kt), r.chieu_sau_tt && `Sâu ${r.chieu_sau_tt} m`, ''], ['Kiểm tra dung dịch khoan', T(r.nt_02), '', '', ''],
      ['Vệ sinh đáy hố khoan', T(r.nt_03), '', r.can_lang && `Cặn lắng ${r.can_lang} cm`, ''], ['Hạ lồng thép, ống siêu âm', T(r.nt_04), '', join(r.lt_so_doan && `${r.lt_so_doan} đoạn`, r.lt_dai && `dài ${r.lt_dai} m`), ''], ['Lắp ống đổ bê tông', '', '', Y.ong_do, ''], ['Kiểm tra trước khi đổ bê tông', T(r.nt_05), '', '', ''],
      ['Đổ bê tông', T(r.bt_bd), T(r.bt_kt), r.bt_thuc_te && `${r.bt_thuc_te} m³`, ''], ['Rút ống vách, bảo vệ đầu cọc', '', '', r.bt_cao_do && `Cao độ đỉnh bê tông ${r.bt_cao_do}`, '']]);
    data.t.dia_tang = pad(cells(layers(r.dia_tang).map((x) => [...x, ''])), 5, 4);
    data.t.dung_dich = cells([[`Khi khoan ${T(r.nt_02)}`.trim(), '', ...mud('dd'), good(['dd_ty_trong', 'dd_do_nhot', 'dd_cat', 'dd_ph'])], [`Trước khi đổ bê tông ${T(r.nt_05)}`.trim(), '', ...mud('dd2'), good(['dd2_ty_trong', 'dd2_do_nhot', 'dd2_cat'])]]);
    data.t.vs_day = cells([['Chiều sâu hố khoan sau vệ sinh', has(r.chieu_sau_vs, 'm'), has(r.chieu_sau_tk, 'm'), depthOk], ['Chiều dày cặn lắng đáy', has(r.can_lang, 'cm'), has(Y.can_lang_yc, 'cm'), good(['can_lang'])]]);
    data.t.xe_be_tong = pad(cells(trucks(r.bt_xe).map(([gio, phieu, sut, v], i) => [String(i + 1), gio, phieu, num(sut) == null ? sut : num(sut) < 40 ? fmt(num(sut) * 10) : sut, v.replace(/\s*m[3³]$/i, ''), '', ''])), 6, 7);   // cột độ sụt của biểu tính bằng mm
    data.t.su_co = pad(r.su_co ? [['', r.su_co, '', '']] : [], 2, 4);
    return { template_code: code, number: `${no}/NK`, data };
  }

  function sampleDoc(tpl, r, Y, proj, R) {   // biên bản lấy mẫu bê tông của cọc
    const data = R.defaultData(tpl, proj), f = data.f, name = `Bê tông cọc khoan nhồi${Y.bt_mac ? ' ' + Y.bt_mac : ''}`, no = r.so_hieu_coc.trim(), at = `Cọc ${no}${r.truc_vi_tri ? ', ' + r.truc_vi_tri : ''}`;
    const put = (k, v) => { if (k in f && v) f[k] = v; };
    put('ngay_lap', day(r.bt_bd)); put('loai_mau', name); put('so_to_mau', r.bt_so_to); put('vi_tri', at); put('doi_tuong_lay_mau', `${name} – ${at}`); put('ngay_co_ket_qua_nen', r.nen_ngay);
    if (FULL.test(r.bt_bd || '')) f.tg_bat_dau = r.bt_bd;
    if (FULL.test(r.bt_kt || '')) f.tg_ket_thuc = r.bt_kt;
    data.m = { ...Y, ...r, ten_vat_lieu: name, doi_tuong_lay_mau: `${name} – ${at}`, ly_trinh: at, so_mau: r.bt_so_to, dv: 'm³', kl: r.bt_thuc_te, cong_tac: 'Đổ bê tông cọc khoan nhồi', ngay_lap: day(r.bt_bd), ngay_lay_mau: day(r.bt_bd), gio_lay_mau: (r.bt_bd || '').slice(11), ngay_nghiem_thu: r.nen_ngay };
    delete data.m._a; delete data.m._f;
    return { template_code: tpl.code, number: `${no}/LM`, data };
  }

  function totalDoc(tpl, list, Y, proj, R) {   // một văn bản cho cả công trình
    const data = R.defaultData(tpl, proj), f = data.f, code = tpl.code, d = dayText, sum = (a) => fmt(a.reduce((t, r) => t + (num(r.chieu_dai_coc) || 0), 0));
    const uniq = (k) => [...new Set(list.map((r) => r[k]).filter(Boolean))].join('; '), test = list.filter((r) => /thí nghiệm|thử/i.test(String(r.loai_coc || '').normalize('NFC'))), mass = list.filter((r) => !test.includes(r));
    const set = (id, rows) => { data.t[id] = cells(rows.map((x, i) => [i + 1, ...x])); };
    const said = (r) => ({ chap_nhan: 'Đạt', chap_nhan_co_dieu_kien: 'Có điều kiện', khong_chap_nhan: 'Không đạt' }[verdict(r)] || '');
    data.m = { ...Y }; data.cols = {};
    if ('dot_thi_cong' in f) f.dot_thi_cong = Y.dot_thi_cong;
    if (code === 'TH-CKN-01') set('coc', list.map((r) => [r.so_hieu_coc, r.truc_vi_tri, r.duong_kinh_tk, r.chieu_sau_tk, r.chieu_sau_tt, r.cao_do_mui_coc_tt, d(day(r.khoan_bd || r.khoan_kt)), d(day(r.bt_bd)), r.lt_dai, r.bt_thuc_te, join(said(r), r.ghi_chu)]));
    if (code === 'PL-CKN-QUYMO') {
      Object.assign(f, { tong_so_coc: `${list.length} cọc`, duong_kinh_coc: has(uniq('duong_kinh_tk'), 'mm'), chieu_dai_coc: has(uniq('chieu_dai_coc'), 'm'), so_coc_thi_nghiem: `${test.length} cọc`, so_coc_dai_tra: `${mass.length} cọc`, tong_chieu_dai_danh_nghia: has(sum(list), 'm'), tong_chieu_dai_coc_tn: has(sum(test), 'm'), tong_chieu_dai_coc_dt: has(sum(mass), 'm') });
      set('ds_coc', list.map((r) => [r.so_hieu_coc, r.loai_coc, r.duong_kinh_tk, r.chieu_dai_coc, d(day(r.khoan_bd || r.khoan_kt)), said(r), r.ghi_chu]));
    }
    if (code === 'TN-CKN-01') set('nen_mau', list.filter((r) => num(r.bt_so_to) > 0).map((r) => [r.so_hieu_coc, d(day(r.bt_bd)), Y.bt_mac, r.bt_so_to, d(r.nen_ngay), r.nen_kq, '']));
    if (code === 'TN-CKN-02') set('sieu_am', list.filter((r) => r.sa_ngay || r.sa_kq).map((r) => [r.so_hieu_coc, r.duong_kinh_tk, r.chieu_dai_coc, r.lt_ong_sa || Y.ong_sieu_am, d(r.sa_ngay), r.sa_kq, '']));
    if (code === 'TN-CKN-03') set('thu_tai', list.filter((r) => r.sct_ngay || r.sct_kq || r.sct_tai).map((r) => [r.so_hieu_coc, r.loai_coc, r.duong_kinh_tk, d(r.sct_ngay), r.sct_tai, r.sct_lun, r.sct_kq, '']));
    if (code === 'HS-CKN-01') {   // chỉ tick những tài liệu mà mọi cọc đã có số liệu; tài liệu ngoài web app để người dùng tick
      const need = [['Nhật ký thi công riêng', (r) => r.khoan_bd && r.bt_kt, '/NK'], ...[1, 2, 3, 4, 5].map((i) => [['khoan tạo lỗ', 'dung dịch khoan', 'vệ sinh đáy', 'lồng thép', 'trước khi đổ'][i - 1], (r) => r[`nt_0${i}`], `-0${i}/BBNT`]), ['xác nhận đổ bê tông', (r) => r.nt_06, '-06/BBNT'], ['nghiệm thu hoàn thành', (r) => r.nt_07 && r.ket_luan_coc, '-07/BBNT']];
      tpl.rows.forEach((x, i) => {
        const t = need.find(([word]) => x.startsWith(word) || (/^Biên bản/.test(x) && x.includes(word))); if (!t) return;
        const n = list.filter(t[1]).length;
        if (n) data.hs[i] = { co: n === list.length, kad: false, ghi: `${n}/${list.length} cọc; số …${t[2]}` };
      });
      data.t.ho_so = tpl.rows.map((x, i) => [String(i + 1), x, data.hs[i].co ? '☒' : '☐', '☐', data.hs[i].ghi || '']); data.cols.ho_so = tpl.columns;
    }
    return { template_code: code, number: '', data, empty: ['nen_mau', 'sieu_am', 'thu_tai'].some((id) => data.t[id] && !data.t[id].length) };
  }

  // Mốc cho biết cọc đã tới bước đó hay chưa
  const doneAt = (code, r) => (code === 'NK-CKN-01' ? r.khoan_bd || r.khoan_kt : code === 'BBLM-BT' ? r.bt_bd : r['nt_0' + code.slice(-1)]);
  // codes: các biểu mẫu cần xuất. opt.blank: cả bước chưa có ngày (để trống ghi tay). opt.byPile: mỗi cọc một file
  function docs(codes, rows, picked, proj, templates, R, opt = {}) {
    const sel = new Set(picked), list = piles(rows).filter((r) => !sel.size || sel.has(r)), Y = common(proj.data), out = [], tplOf = (c) => templates.find((t) => t.code === c);
    const safe = (s) => s.trim().replace(/[^\p{L}\p{N}.-]+/gu, '-');
    const steps = STEPS.map((x) => x[0]).filter((c) => codes.includes(c) && tplOf(c));
    const one = (r, c) => {
      if (!opt.blank && !doneAt(c, r)) return;
      if (c === 'BBLM-BT' && num(r.bt_so_to) === 0) return;
      const tpl = tplOf(c), x = { tpl, doc: (c === 'BBLM-BT' ? sampleDoc : pileDoc)(tpl, r, Y, proj, R) };
      if (opt.byPile) x.file = `coc-${safe(r.so_hieu_coc)}`; else if (c === 'BBLM-BT') x.file = 'coc-06b-lay-mau-be-tong';
      out.push(x);
    };
    if (opt.byPile) list.forEach((r) => steps.forEach((c) => one(r, c))); else steps.forEach((c) => list.forEach((r) => one(r, c)));
    if (list.length) TOTALS.forEach(([c]) => {
      if (!codes.includes(c) || !tplOf(c)) return;
      const doc = totalDoc(tplOf(c), list, Y, proj, R);
      if (doc.empty && !opt.blank) return;
      out.push({ tpl: tplOf(c), doc, ...(opt.byPile ? { file: 'coc-tong-hop' } : {}) });
    });
    return out;
  }

  // Trường trộn để chèn vào mẫu Word riêng
  const FIELDS = [['Biên bản', [['so', 'Số biên bản'], ['tg_nghiem_thu', 'Thời gian nghiệm thu'], ['ngay_lap', 'Ngày lập'], ['kl_1', 'Ô tick: chấp nhận'], ['kl_2', 'Ô tick: có điều kiện'], ['kl_3', 'Ô tick: không chấp nhận']]],
    ...GROUPS.map(([title, , list], i) => [title || (i ? 'Kết luận cọc' : 'Cọc'), list.map(([k, label]) => [k, label])]),
    ...COMMON.map(([title, list]) => [title, list.filter(([k]) => !FROM_COMMON.includes(k) && !['chieu_sau_tk', 'chieu_dai_coc'].includes(k)).map(([k, label]) => [k, title.startsWith('Trị số') && k !== 'dd_loai' ? 'Yêu cầu: ' + label.toLowerCase() : label])])];

  // "C1", số lượng 52 -> C1…C52 (giữ số chữ số 0 đứng trước), bỏ số hiệu đã có
  function series(first, count, rows) {
    const m = /^(.*?)(\d+)(\D*)$/.exec(String(first || '').trim()); if (!m) return [];
    const old = new Set(piles(rows).map((r) => r.so_hieu_coc.trim().toUpperCase())), out = [];
    for (let i = 0; i < Math.min(Math.max(0, Math.floor(count) || 0), 2000); i++) { const name = m[1] + String(+m[2] + i).padStart(m[2].length, '0') + m[3]; if (!old.has(name.toUpperCase())) out.push(name); }
    return out;
  }

  window.QLPile = { COLS, GROUPS, COMMON, FORMS, STEPS, TOTALS, FIELDS, common, fill, piles, fits, fault, faults, audit, docs, series, verdict, dayText };
})();
