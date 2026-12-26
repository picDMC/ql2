/* Bảng tính kiểu Excel: Thông tin, Danh mục công tác, Tiến độ, các sheet vật liệu; nhập Excel dự toán; xuất Word theo biểu mẫu. */
(function () {
  const R = window.Render, P = window.QLPile;   // P: cọc khoan nhồi (coc-nhoi.js)

  // [khóa, tiêu đề, rộng, màu tiêu đề (r đỏ, b xanh, p tím), kiểu (d ngày, t giờ, n số)]
  const TD = [['stt', 'STT', 48], ['thu_tu', 'Thứ tự', 48], ['ma', 'Mã công tác', 92], ['ten', 'Tên công tác', 300], ['ly_trinh', 'Lý trình cao độ', 90], ['lan', 'Lần thi công', 54], ['dv', 'Đơn vị', 54],
    ['kl', 'Khối lượng thanh toán', 88, 'r', 'n'], ['nhan_cong', 'Tổng nhân công', 58, 'b', 'n'], ['ngay_bd', 'Ngày bắt đầu thi công', 88, 'r', 'd'], ['ngay_kt', 'Ngày kết thúc thi công', 88, 'r', 'd'], ['so_ngay', 'Tổng ngày thực hiện', 70, 'b', 'n'],
    ['ngay_phieu', 'Ngày gửi phiếu yêu cầu', 88, 'p', 'd'], ['ngay_nt', 'Ngày nghiệm thu xây dựng', 88, 'p', 'd'], ['gio_nt', 'Giờ nghiệm thu xây dựng', 88, 'p', 't'], ['nhom', 'Nhóm mẫu biên bản xây dựng', 140, 'r'],
    ['ngay_truoc', 'Ngày biên bản trước khi thi công', 92, '', 'd'], ['gio_truoc', 'Giờ biên bản trước khi thi công', 92, '', 't'], ['ngay_trong', 'Ngày biên bản trong quá trình thi công', 92, '', 'd'], ['gio_trong', 'Giờ biên bản trong quá trình thi công', 92, '', 't'],
    ['ngay_ht', 'Ngày biên bản hoàn thiện sau thi công', 92, '', 'd'], ['gio_ht', 'Giờ biên bản hoàn thiện sau thi công', 92, '', 't'], ['ngay_kich_thuoc', 'Ngày cao độ kích thước hình học', 92, '', 'd'],
    ['ngay_lm', 'Ngày lấy mẫu thí nghiệm hiện trường', 92, '', 'd'], ['gio_lm', 'Giờ lấy mẫu thí nghiệm hiện trường', 92, '', 't'], ['ngay_vk', 'Ngày tháo dỡ ván khuôn', 88, 'b', 'd'], ['gio_vk', 'Giờ tháo dỡ ván khuôn', 88, 'b', 't'],
    ['may', 'Máy thi công', 110, 'p'], ['ngay_nghi', 'Số ngày nghỉ không thi công', 72, 'b', 'n'], ['ten_tt', 'Tên công tác thực tế theo công tác thi công', 140], ['ngay_ntx', 'Số ngày nghiệm thu', 72, 'b', 'n']];
  // Mọi cột của dòng công tác / vật liệu; mỗi sheet chỉ hiện các cột cần cho việc của sheet đó (cột không hiện vẫn được giữ dữ liệu)
  const VL = [['stt', 'STT', 48], ['ma', 'Mã hiệu', 92], ['ten', 'Tên công tác / vật liệu, nhân công, máy', 360], ['ly_trinh', 'Vị trí, trục, cao độ', 130], ['dv', 'Đơn vị', 60], ['dm', 'Định mức (cho 1 đơn vị)', 78, '', 'n'],
    ['kl', 'Khối lượng', 96, '', 'n'], ['tan_suat', 'Khối lượng cho 1 tổ mẫu', 84, '', 'n'], ['so_mau', 'Số tổ mẫu', 60, '', 'n'],
    ['ngay_lm', 'Ngày bắt đầu / lấy mẫu', 90, '', 'd'], ['noi_dung', 'Nội dung lấy mẫu', 260], ['gio_lm', 'Giờ bắt đầu lấy mẫu', 76, '', 't'], ['gio_lm_kt', 'Giờ kết thúc lấy mẫu', 76, '', 't'],
    ['chi_tiet', 'Chi tiết lấy mẫu vật liệu', 110], ['gio_cv', 'Giờ bắt đầu nghiệm thu', 76, '', 't'], ['gio_cv_kt', 'Giờ kết thúc nghiệm thu', 76, '', 't'],
    ['so_ngay_nt', 'Số ngày chờ kết quả', 70, '', 'n'], ['ngay_cv', 'Ngày nghiệm thu / kết quả', 90, '', 'd'],
    ['nguon', 'Nguồn gốc, nhà sản xuất', 170], ['chung_chi', 'Chứng chỉ, số lô', 130], ['tieu_chuan', 'Tiêu chuẩn', 130], ['ngay_phieu', 'Ngày gửi phiếu yêu cầu', 90, '', 'd'], ['gio_phieu', 'Giờ gửi phiếu yêu cầu', 80, '', 't'],
    ['cong', 'Tổng nhân công (công)', 90, '', 'n'], ['nguoi', 'Số người/ngày', 70, '', 'n'], ['so_ngay_tc', 'Số ngày thi công', 70, '', 'n'], ['ngay_kt', 'Ngày thi công xong', 90, '', 'd'], ['nhom', 'Hồ sơ nghiệm thu', 140],
    ['so_dot', 'Số đợt nghiệm thu', 60, '', 'n'], ['ban_ve', 'Bản vẽ số', 120], ['ket_qua', 'Kết quả kiểm tra', 200], ['ket_luan', 'Kết luận (Đạt / Không đạt)', 90], ['chot', 'Đã chốt số, ngày', 84, '', 'd']];
  const colOf = (k, patch) => { const c = [...VL.find((x) => x[0] === k)]; Object.entries(patch || {}).forEach(([i, v]) => { c[i] = v; }); return c; };
  // Cột nằm dưới một tiêu đề chung (2 dòng tiêu đề)
  const under = (title, cls, list) => list.map(([k, label, w]) => colOf(k, { 1: `${title}: ${label.toLowerCase()}`, 5: title, 6: label, 7: cls, ...(w ? { 2: w } : {}) }));
  // Danh mục công tác: việc gì, bao nhiêu, làm ngày nào, nghiệm thu ngày nào. Lấy mẫu, nguồn gốc nằm ở các sheet vật liệu
  const HS = [colOf('stt'), colOf('ma'), colOf('ten'), colOf('ly_trinh'), colOf('dv'), colOf('kl'), colOf('dm'),
    ...under('Tiến độ thi công', 'b', [['cong', 'Tổng công', 76], ['nguoi', 'Người mỗi ngày', 64], ['so_ngay_tc', 'Số ngày', 56], ['ngay_lm', 'Bắt đầu'], ['ngay_kt', 'Kết thúc']]),
    ...under('Nghiệm thu', 'p', [['so_dot', 'Số đợt'], ['ngay_phieu', 'Gửi phiếu yêu cầu'], ['gio_phieu', 'Giờ gửi', 62], ['ngay_cv', 'Ngày nghiệm thu'], ['gio_cv', 'Từ giờ', 62], ['gio_cv_kt', 'Đến giờ', 62]]),
    ...under('Nội dung biên bản', 'r', [['ban_ve', 'Bản vẽ số'], ['tieu_chuan', 'Tiêu chuẩn áp dụng', 120], ['ket_qua', 'Kết quả kiểm tra'], ['ket_luan', 'Kết luận (Đạt / Không đạt)']]), colOf('nhom'), colOf('chot')];
  // Vật liệu hiện trường: chính các dòng "Hiện trường" của Danh mục công tác (sửa ở đâu cũng là một dòng)
  const VLHT = [colOf('stt', { 1: 'Số biên bản', 2: 64 }), colOf('ten', { 1: 'Loại mẫu', 2: 260 }), ['thuoc', 'Thuộc công tác', 300], colOf('ly_trinh', { 1: 'Vị trí lấy mẫu' }), colOf('dv'), colOf('kl'), colOf('tan_suat'), colOf('so_mau'),
    ...under('Lấy mẫu', 'b', [['ngay_lm', 'Ngày'], ['gio_lm', 'Từ giờ', 62], ['gio_lm_kt', 'Đến giờ', 62]]), ...under('Kết quả', 'p', [['so_ngay_nt', 'Tuổi mẫu (ngày)', 66], ['ngay_cv', 'Ngày có kết quả']]), colOf('noi_dung', { 1: 'Ghi chú' }), colOf('nhom'), colOf('chot')];
  // Vật liệu đầu vào / không nghiệm thu: cộng dồn cả dự toán, mỗi loại vật liệu một dòng
  const VLDV = [colOf('stt', { 1: 'Số biên bản', 2: 60 }), colOf('ma'), colOf('ten', { 1: 'Tên vật liệu', 2: 300 }), colOf('dv'), colOf('kl', { 1: 'Tổng khối lượng' }), ['thuoc', 'Dùng cho công tác (STT)', 150],
    ...under('Hồ sơ vật liệu', 'r', [['nguon', 'Nguồn gốc, nhà sản xuất'], ['chung_chi', 'Chứng chỉ, số lô'], ['tieu_chuan', 'Tiêu chuẩn']]),
    ...under('Lấy mẫu thí nghiệm', 'b', [['tan_suat', 'Khối lượng cho 1 tổ mẫu', 88], ['so_mau', 'Số tổ mẫu', 60], ['ngay_lm', 'Ngày lấy mẫu'], ['gio_lm', 'Từ giờ', 62], ['gio_lm_kt', 'Đến giờ', 62], ['so_ngay_nt', 'Số ngày chờ', 62]]),
    ...under('Nghiệm thu đưa vào sử dụng', 'p', [['ngay_cv', 'Ngày'], ['gio_cv', 'Từ giờ', 62], ['gio_cv_kt', 'Đến giờ', 62]]), colOf('nhom'), colOf('chot')];
  const VLKN = [colOf('ma'), colOf('ten', { 1: 'Tên vật liệu' }), colOf('dv'), colOf('kl', { 1: 'Tổng khối lượng' }), ['thuoc', 'Dùng cho công tác (STT)', 300], colOf('nhom')];
  const COLS = { td: TD, vl: HS, vlht: VLHT, vldv: VLDV, vlkn: VLKN, coc: P.COLS };
  const ROWKEY = { td: 'tiendo', vl: 'vatlieu', vlht: 'vatlieu', vldv: 'vldv', vlkn: 'vldv', coc: 'coc' };
  // Thứ tự = trình tự lập hồ sơ: thông tin chung → công tác → tiến độ → vật liệu → biên bản Word
  const SHEETS = [['thietlap', 'Thiết lập'], ['thongtin', 'Thông tin', 'Tên dự án, các bên, người ký, mốc tiến độ'], ['vl', 'Danh mục công tác', 'Công tác, khối lượng, ngày thi công, ngày nghiệm thu'], ['td', 'Tiến độ', 'Kéo thanh để sửa ngày thi công'],
    ['vldv', 'VL đầu vào', 'Nguồn gốc, tiêu chuẩn, lấy mẫu và nghiệm thu vật liệu trước khi dùng'], ['vlht', 'VL hiện trường', 'Mẫu bê tông, vữa, độ chặt lấy tại công trường'], ['vlkn', 'VL không nghiệm thu', 'Vật liệu phụ, luân chuyển: không lập biên bản'], ['coc', 'Cọc khoan nhồi', 'Thông số, số liệu thi công và nghiệm thu từng cọc'],
    ['m_vl', 'BB VL đầu vào', 'Mẫu Word: lấy mẫu và nghiệm thu vật liệu đầu vào'], ['m_tn', 'BB VL hiện trường', 'Mẫu Word: lấy mẫu tại hiện trường'], ['m_cv', 'BB nghiệm thu', 'Mẫu Word: phiếu yêu cầu và biên bản nghiệm thu công việc'], ['m_coc', 'BB cọc khoan nhồi', 'Mẫu Word: nhật ký, biên bản từng bước và bảng tổng hợp cọc khoan nhồi'], ['m_ht', 'BB hiện trường'], ['m_xl', 'BB xử lý hiện trường'], ['m_nk', 'Nhật ký TC', 'Mẫu Word: nhật ký thi công']];
  const HIDDEN = ['thietlap', 'm_ht', 'm_xl'];   // sheet đang ẩn (muốn hiện lại thì bỏ khỏi danh sách này)
  const PILE_SHEETS = ['coc', 'm_coc'];   // chỉ hiện khi bật nút Cọc nhồi (proj.data.coc_nhoi)
  // Sheet biên bản -> mã mẫu Word. MAU-*: chưa có biểu mẫu sẵn, chỉ dùng file Word tải lên.
  const DOC_SHEETS = { m_tn: 'BBLM-BT', m_vl: 'BBLM-VL', m_cv: 'BBNT-CV', m_ht: 'MAU-BBHT', m_xl: 'MAU-BBXLHT', m_nk: 'MAU-NKTC', m_coc: 'NK-CKN-01' };
  // Sheet có nhiều mẫu: nút chuyển ngay trên thanh công cụ của sheet
  const SUB_DOCS = { m_cv: [['PYC', 'Phiếu yêu cầu'], ['BBNT-CV', 'Biên bản nghiệm thu']], m_vl: [['BBNT-VL-A', 'BB nghiệm thu'], ['BBLM-VL', 'BB lấy mẫu']], m_coc: P.FORMS.filter(([c]) => c !== 'BBLM-BT') };   // mẫu lấy mẫu bê tông dùng chung với sheet BB VL hiện trường
  const INFO = [['du_an', 'Tên dự án (in trên biên bản)'], ['dia_diem', 'Địa điểm xây dựng'], ['goi_thau', 'Gói thầu'], ['hang_muc', 'Hạng mục chính'], ['tinh_thanh', 'Tỉnh/thành (ghi ở ngày lập)'],
    ['chu_dau_tu', 'Chủ đầu tư'], ['tvqlda', 'Tư vấn quản lý dự án'], ['tvgs', 'Tư vấn giám sát'], ['tvtk', 'Tư vấn thiết kế'], ['nttc', 'Nhà thầu thi công'], ['nttc_lien_danh', 'Thành viên liên danh'],
    ['hop_dong_so', 'Số hợp đồng thi công'], ['hop_dong_ngay', 'Ngày ký hợp đồng', 'd'], ['don_vi_thi_nghiem', 'Đơn vị thí nghiệm']];
  const DEFAULT_LINKS = { PYC: { td: 'ngay_phieu' }, 'BBNT-CV': { td: 'ngay_nt' }, 'BBNT-VL-A': { vl: 'ngay_cv' }, 'BBLM-VL': { vl: 'ngay_lm' } };

  const PROVINCES = ['An Giang', 'Bắc Ninh', 'Cà Mau', 'Cần Thơ', 'Cao Bằng', 'Đà Nẵng', 'Đắk Lắk', 'Điện Biên', 'Đồng Nai', 'Đồng Tháp', 'Gia Lai', 'Hà Nội', 'Hà Tĩnh', 'Hải Phòng', 'TP. Hồ Chí Minh', 'Huế', 'Hưng Yên',
    'Khánh Hòa', 'Lai Châu', 'Lâm Đồng', 'Lạng Sơn', 'Lào Cai', 'Nghệ An', 'Ninh Bình', 'Phú Thọ', 'Quảng Ngãi', 'Quảng Ninh', 'Quảng Trị', 'Sơn La', 'Tây Ninh', 'Thái Nguyên', 'Thanh Hóa', 'Tuyên Quang', 'Vĩnh Long'];
  const FONTS = ['Times New Roman', 'Arial', 'Calibri', 'Tahoma', 'Verdana', 'Cambria', 'Courier New', 'Segoe UI', 'Be Vietnam Pro'];
  const SIZES = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28];
  const PALETTE = ['#000000', '#7f7f7f', '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0', '#ffffff', '#d9d9d9', '#fce4d6', '#fff2cc', '#e2efda', '#ddebf7', '#d9e1f2', '#ededed', '#f8cbad', '#ffe699', '#c6e0b4', '#bdd7ee'];
  const SVG = (body, w = 20) => `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${w}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">${body}</svg>`;
  const IC = {
    logo: '<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="40 40 432 432" aria-hidden="true"><rect x="73" y="132" width="52" height="248" rx="26" fill="currentColor"/><g stroke="#F5A524" stroke-width="10" stroke-linecap="round"><line x1="139" y1="168" x2="169" y2="168"/><line x1="139" y1="212" x2="157" y2="212"/><line x1="139" y1="256" x2="169" y2="256"/><line x1="139" y1="300" x2="157" y2="300"/><line x1="139" y1="344" x2="169" y2="344"/></g><circle cx="317" cy="256" r="98" fill="none" stroke="currentColor" stroke-width="48"/><rect x="292" y="231" width="50" height="50" rx="13" fill="#F5A524"/></svg>',
    open: SVG('<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.55 6a2 2 0 0 1-1.94 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>'),
    add: SVG('<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/>'),
    save: SVG('<path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7"/><path d="M7 3v4a1 1 0 0 0 1 1h7"/>'),
    undo: SVG('<path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11"/>'),
    redo: SVG('<path d="m15 14 5-5-5-5"/><path d="M20 9H9.5A5.5 5.5 0 0 0 4 14.5A5.5 5.5 0 0 0 9.5 20H13"/>'),
    info: SVG('<path d="M10 10V5a1 1 0 0 1 1-1h2a1 1 0 0 1 1 1v5"/><path d="M14 6a6 6 0 0 1 6 6v3"/><path d="M4 15v-3a6 6 0 0 1 6-6"/><rect x="2" y="15" width="20" height="4" rx="1"/>', 24),
    xls: '<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" aria-hidden="true"><rect x="8" y="2.5" width="14.5" height="19" rx="2.2" fill="#fff"/><g stroke="#21a366" stroke-width="1.5"><path d="M12.5 8.2H22.5M12.5 12H22.5M12.5 15.8H22.5M17.4 2.5V21.5"/></g><rect x="1.5" y="6" width="12" height="12" rx="2.2" fill="#0b5a30"/><path d="M4.6 9.4 10.4 14.6M10.4 9.4 4.6 14.6" stroke="#fff" stroke-width="2" stroke-linecap="round" fill="none"/></svg>',
    doc: '<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" aria-hidden="true"><rect x="8" y="2.5" width="14.5" height="19" rx="2.2" fill="#fff"/><g stroke="#2b579a" stroke-width="1.5"><path d="M12.5 8.2H22.5M12.5 12H22.5M12.5 15.8H22.5"/></g><rect x="1.5" y="6" width="12" height="12" rx="2.2" fill="#2b579a"/><path d="M3.9 9.6 5.6 14.4 7.5 10.8 9.4 14.4 11.1 9.6" stroke="#fff" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" fill="none"/></svg>',
    pile: SVG('<path d="M3 6h18"/><path d="M8 6v12l4 4 4-4V6"/><path d="M8 10l8 3M8 14l8 3"/><path d="M12 6V2"/>'),
    full: SVG('<path d="M15 3h6v6M9 21H3v-6M21 3l-7 7M3 21l7-7"/>'),
    cloud: SVG('<path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z"/>', 24),
    al: SVG('<path d="M3 5h18M3 10h12M3 15h18M3 20h14"/>', 18), ac: SVG('<path d="M3 5h18M6 10h12M3 15h18M5 20h14"/>', 18), ar: SVG('<path d="M3 5h18M9 10h12M3 15h18M7 20h14"/>', 18),
    vt: SVG('<rect x="3" y="3" width="18" height="18" stroke-width="1"/><path d="M6.5 6.5h11M8.5 9.5h7M6.5 12.5h11"/>', 18), vm: SVG('<rect x="3" y="3" width="18" height="18" stroke-width="1"/><path d="M6.5 9h11M8.5 12h7M6.5 15h11"/>', 18), vb: SVG('<rect x="3" y="3" width="18" height="18" stroke-width="1"/><path d="M6.5 11.5h11M8.5 14.5h7M6.5 17.5h11"/>', 18),
    fill: SVG('<path d="m5 11 6-6 7 7-6 6z"/><path d="M19 15c1.2 1.6 2 2.6 2 3.6a2 2 0 0 1-4 0c0-1 .8-2 2-3.6Z"/>', 18),
    border: SVG('<rect x="4" y="4" width="16" height="16"/><path d="M12 4v16M4 12h16" stroke-dasharray="2 2"/>', 18),
    arrow: SVG('<path d="m6 9 6 6 6-6"/>', 10),
  };
  const ico = (svg) => { const t = document.createElement('template'); t.innerHTML = svg; return t.content.firstChild; };

  // Thư viện nặng, ít dùng: chỉ tải khi chọn file (mở web nhanh hơn)
  const libs = {};
  const lazy = (file) => libs[file] || (libs[file] = new Promise((ok, bad) => {
    const s = document.createElement('script');
    s.src = `/js/${file}.js`; s.onload = ok;
    s.onerror = () => { delete libs[file]; s.remove(); bad(new Error('Không tải được thư viện đọc file, hãy thử lại.')); };
    document.head.append(s);
  }));

  // Đọc .doc cũ cần thêm bộ đọc file OLE nằm trong excel-import.js
  const readWord = async (file) => { await Promise.all([lazy('excel-import'), lazy('doc2docx')]); return window.QLDoc.read(file); };

  let H = null, menuEl = null;   // H: hàm dựng phần tử của app.js
  const closeMenu = () => { if (menuEl) menuEl.remove(); menuEl = null; };
  function popup(x, y, ...kids) {
    closeMenu();
    menuEl = H('div', { class: 'xl-menu', on: { mousedown: (e) => e.stopPropagation() } }, kids);
    document.body.append(menuEl);
    menuEl.style.left = Math.max(4, Math.min(x, innerWidth - menuEl.offsetWidth - 4)) + 'px';
    menuEl.style.top = Math.max(4, Math.min(y, innerHeight - menuEl.offsetHeight - 4)) + 'px';
    return menuEl;
  }

  // Danh sách chọn tỉnh/thành; giá trị cũ không có trong danh sách vẫn được giữ để không mất dữ liệu
  const provinceOptions = (cur, empty) => [H('option', { value: '', selected: !cur }, empty || '— Chọn —'),
    ...[...new Set([...(cur ? [cur] : []), ...PROVINCES])].map((p) => H('option', { value: p, selected: p === cur }, p))];

  // ---------- định dạng ô (lưu ở row._f[cột]) ----------
  const HEX = /^#[0-9a-f]{6}$/i;
  function cellStyle(f) {
    if (!f) return '';
    let s = '';
    if (FONTS.includes(f.ff)) s += `font-family:"${f.ff}",serif;`;
    if (SIZES.includes(f.fs)) s += `font-size:${f.fs}pt;`;
    if (f.b) s += 'font-weight:700;';
    if (f.i) s += 'font-style:italic;';
    if (f.u) s += 'text-decoration:underline;';
    if (['left', 'center', 'right'].includes(f.al)) s += `text-align:${f.al};`;
    if (['top', 'middle', 'bottom'].includes(f.va)) s += `vertical-align:${f.va};`;
    if (HEX.test(f.bg || '')) s += `background-color:${f.bg};`;
    if (HEX.test(f.fg || '') && (f.bg || f.fg !== '#000000')) s += `color:${f.fg};`;
    else if (HEX.test(f.bg || '')) s += 'color:#111;';
    for (const [k, side] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']]) if (f.bd && f.bd[k]) s += `border-${side}:1px solid ${f.bd[k] === 's' ? '#000' : 'transparent'};`;
    return s;
  }
  function toNum(s) {
    const t = String(s).trim().replace(/\s/g, '');
    if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) return parseFloat(t.replace(/\./g, '').replace(',', '.'));
    return /^-?\d+([.,]\d+)?$/.test(t) ? Number(t.replace(',', '.')) : null;
  }
  const decimalsOf = (v) => { const m = /[.,](\d+)$/.exec(String(v == null ? '' : v).trim()); return m && toNum(v) != null && !/^-?\d{1,3}(\.\d{3})+$/.test(String(v).trim()) ? m[1].length : 0; };
  function display(type, v, f) {
    const t = show(type, v);
    if (f && f.dec != null && !['d', 't', 'dt'].includes(type)) { const n = toNum(t); if (n != null) return n.toLocaleString('vi-VN', { minimumFractionDigits: f.dec, maximumFractionDigits: f.dec }); }
    return t;
  }

  // ---------- định dạng giá trị ----------
  const p2 = (n) => String(n).padStart(2, '0');
  const isoOf = (y, m, d) => { const t = new Date(Date.UTC(y, m - 1, d)); return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? `${y}-${p2(m)}-${p2(d)}` : ''; };
  function parseValue(type, raw) {
    const s = String(raw == null ? '' : raw).replace(/\r/g, '').trim();
    if (!s) return '';
    if (type === 'd') {
      let m = /^(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2}|\d{4}))?$/.exec(s);
      if (m) { const y = m[3] ? (m[3].length === 2 ? 2000 + +m[3] : +m[3]) : new Date().getFullYear(); return isoOf(y, +m[2], +m[1]) || s; }
      m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
      if (m) return isoOf(+m[1], +m[2], +m[3]) || s;
      if (/^\d{5}$/.test(s)) return new Date(Date.UTC(1899, 11, 30) + +s * 864e5).toISOString().slice(0, 10);
    }
    if (type === 't') {
      const m = /^(\d{1,2})\s*(?:[:hg]\s*(\d{1,2})?)?$/i.exec(s);
      if (m && +m[1] < 24 && +(m[2] || 0) < 60) return `${p2(+m[1])}:${p2(+(m[2] || 0))}`;
    }
    if (type === 'dt') {   // ngày giờ: "26/12/2026 08:30", "8h30 26/12", số ngày của Excel, hoặc chỉ có ngày
      const x = /^(\d{5})[.,](\d+)$/.exec(s); if (x) return new Date(Math.round((Date.UTC(1899, 11, 30) + +`${x[1]}.${x[2]}` * 864e5) / 6e4) * 6e4).toISOString().slice(0, 16);
      const T = '(\\d{1,2}\\s*[:hg]\\s*\\d{0,2})(?::\\d{2}(?:\\.\\d+)?)?', x1 = new RegExp(`^([\\d/.-]+)[\\sT]+${T}$`, 'i').exec(s), x2 = new RegExp(`^${T}[\\s,]+([\\d/.-]+)$`, 'i').exec(s);
      if (!x1 && !x2) return parseValue('d', s);
      const a = parseValue('d', x1 ? x1[1] : x2[2]), b = parseValue('t', x1 ? x1[2] : x2[1]);
      return ISO.test(a) && /^\d\d:\d\d$/.test(b) ? `${a}T${b}` : s;
    }
    return s;
  }
  function show(type, v) {
    if (v == null || v === '') return '';
    if (type === 'dt') return P.dayText(v).split(' ').reverse().join(' ') || String(v);   // 26/12/2026 08:30
    if (type === 'd') { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v); if (m) return `${m[3]}/${m[2]}/${m[1]}`; }
    return String(v);
  }
  const isHeading = (r) => String(r.ma || '').trim().toUpperCase() === 'HM';
  // ---------- Danh mục công tác: phân loại dòng công tác (ct) / vật liệu (vl) / nhân công (nc) / máy (m) ----------
  const NORM_CODE = /^([a-z]{2}[.\s]?\d{4,5}[a-z]?|tt)$/i;   // mã định mức (AB.11312) hoặc TT (tạm tính)
  const WORK_NAME = /^(công tác|đào|đắp|đổ|xây|trát|lát|ốp|láng|sơn|bả|quét|lắp|tháo|phá|gia công|sản xuất|ván khuôn|vận chuyển|bốc|xúc|san|đầm|đóng|ép|khoan|làm|thi công|rải|trải|cán)(?=[\s,.:]|$)/;
  function kindOf(r) {
    if (isHeading(r)) return 'hm';
    if (r.loai) return r.loai;   // đã xác định khi nhập Excel hoặc người dùng đổi tay
    const ma = String(r.ma || '').trim(), dv = String(r.dv || '').trim().toLowerCase(), ten = String(r.ten || '').normalize('NFC').trim().toLowerCase();
    if (NORM_CODE.test(ma)) return 'ct';
    if (dv === 'công' || /^nhân công(?=[\s,.:]|$)/.test(ten) || /^n\d/i.test(ma)) return 'nc';
    if (dv === 'ca' || /^máy khác/.test(ten) || /^m\d{2,}/i.test(ma)) return 'm';
    if (/^100\s*m/.test(dv) || (WORK_NAME.test(ten) && !['kg', 'lít', 'lit'].includes(dv))) return 'ct';
    return 'vl';
  }
  // STT: công tác 1, 2, 3…; vật liệu thuộc công tác 1.1, 1.2…; đợt nghiệm thu 1-1, 1-2…; nhân công, máy không đánh số.
  // _so: số đã chốt (biên bản đã in, đã ký): giữ nguyên, dòng khác lấy số còn trống
  function renumber(rows) {
    const used = new Set(rows.filter((r) => r && r._so).map((r) => r._so));
    let n = 0, sub = 0, parent = '';
    const top = () => { do n++; while (used.has(String(n))); return String(n); };
    const under1 = () => { let s; do s = `${parent}.${++sub}`; while (used.has(s)); return s; };
    rows.forEach((r) => {
      if (!r) return;
      const k = kindOf(r);
      let stt = '';
      if (k === 'hm') parent = '';
      else if (r.ten && k === 'ct') { parent = stt = r._so || top(); sub = 0; }
      else if (k === 'dot') stt = parent ? `${parent}-${r._i}` : '';
      else if (r.ten && k === 'vl') stt = r._so || (parent ? under1() : top());
      if (stt) r.stt = stt; else delete r.stt;
    });
  }

  // ---------- phân loại vật liệu: hiện trường (ht) / đầu vào (dv) / không nghiệm thu (kn) ----------
  const LABEL = { ht: 'Hiện trường', dv: 'Đầu vào', kn: 'Không nghiệm thu' }, NO_DOC = 'Không lập biên bản';
  const low = (s) => String(s || '').normalize('NFC').replace(/\s+/g, ' ').trim().toLowerCase();
  // trộn, đắp tại công trường: lấy mẫu / kiểm tra ngay khi thi công
  const SITE_MIX = /^(bê tông|vữa|độ chặt)/;
  // vật liệu phụ, luân chuyển, tiêu hao: không lập biên bản nghiệm thu
  const MINOR = /^(nước|que hàn|ô ?xy|khí gas|gas|axetylen|đá (mài|cắt)|đinh|dây thép|giấy ráp|mũi khoan|cần khoan|răng khoan|bộ choòng|đầu nối cần|cáp |gỗ |cây chống|cột chống|giáo |dầu |cồn|thước|ty xuyên|côn cao su|đất sét|v[aâậ]t liệu (phụ|khác)|móc |xăng|bao tải|phụ gia cmc)/;
  const TEMP_WORK = /ván khuôn|gi[aà]n giáo|dàn giáo|nén tĩnh|khoan kiểm tra/;
  // công tác không có biên bản nghiệm thu công việc riêng (vẫn ghi nhật ký)
  const NO_DOC_WORK = /^(vận chuyển|bốc |khấu hao|thuê |nén tĩnh|thí nghiệm|lắp đặt và tháo dỡ máy|bơm hạ mực nước)/;
  const noDoc = (w) => /^không/.test(low(w.nhom));
  const classOf = (r) => { const s = low(r.nhom); return /hiện/.test(s) ? 'ht' : /đầu/.test(s) ? 'dv' : /không/.test(s) ? 'kn' : ''; };
  function guessClass(r, work) {
    const t = low(r.ten);
    if (work && work !== r && (TEMP_WORK.test(low(work.ten)) || NO_DOC_WORK.test(low(work.ten)))) return 'kn';
    if (SITE_MIX.test(t)) return /đối trọng/.test(t) ? 'kn' : 'ht';
    return MINOR.test(t) ? 'kn' : 'dv';
  }
  const fmtNum = (x, dec = 3) => (x == null || !Number.isFinite(x) ? '' : String(Math.round(x * 10 ** dec) / 10 ** dec).replace('.', ','));
  const fixed = (r, k, flag) => !!r[k] && r[k] !== r[flag];   // người dùng đã gõ, không phải giá trị tự điền
  // Số mẫu = khối lượng / tần suất, làm tròn lên
  const autoSamples = (r) => { const kl = toNum(r.kl || ''), ts = toNum(r.tan_suat || ''); setAuto(r, 'so_mau', '_s', kl > 0 && ts > 0 ? String(Math.ceil(kl / ts - 1e-9)) : ''); };

  // ---------- Danh mục công tác: tự điền giờ, ngày lấy mẫu (trải đều theo tiến độ) và ngày kết quả ----------
  const TIMES = { gio_lm: '08:00', gio_lm_kt: '08:20', gio_cv: '08:00', gio_cv_kt: '08:20' };
  const LATE = { gio_cv: '16:00', gio_cv_kt: '16:20' };
  const ISO = /^20\d\d-\d\d-\d\d$/;
  const addDays = (iso, n) => new Date(Date.parse(iso) + n * 864e5).toISOString().slice(0, 10);
  const daysOf = (ten) => { const t = String(ten).normalize('NFC').trim().toLowerCase(); return /^bê tông/.test(t) ? '28' : /^sơn/.test(t) ? '7' : '1'; };
  // Ô tự điền nhớ giá trị ở row[flag]; người dùng gõ giá trị khác thì giữ nguyên, xóa trống thì tự điền lại
  function setAuto(r, key, flag, v) {
    if (r[key] && r[key] !== r[flag]) { delete r[flag]; return; }
    if (v) r[key] = r[flag] = v; else { delete r[key]; delete r[flag]; }
  }
  // ---------- giới hạn tiến độ: 2 mốc bắt đầu / kết thúc ở sheet Thông tin ----------
  // Giới hạn của một hạng mục = phần chặt nhất giữa tiến độ công trình và tiến độ riêng của hạng mục
  function limitOf(plan, name) {
    const both = [plan[''] || {}, (name && plan[name]) || {}];
    return { bd: both.map((x) => x.bd).filter((d) => ISO.test(d || '')).sort().pop() || '', kt: both.map((x) => x.kt).filter((d) => ISO.test(d || '')).sort()[0] || '' };
  }
  function limitsByRow(rows, plan) {
    const out = new Map(), all = +((plan[''] || {}).nguoi) > 0 ? limitOf(plan, '').kt : '';   // tiến độ theo nhân công: ngày kết quả được sang sau mốc của hạng mục, miễn trong tiến độ công trình
    let hm = '';
    rows.forEach((r) => {
      if (!r) return;
      if (isHeading(r)) hm = String(r.ten || '').trim();
      else out.set(r, all ? { ...limitOf(plan, hm), nt: all } : limitOf(plan, hm));
    });
    return out;
  }
  function outside(d, lim, key) {
    if (!lim || !ISO.test(d || '')) return '';
    const kt = (key === 'ngay_cv' && lim.nt) || lim.kt;
    return lim.bd && d < lim.bd ? `Trước ngày bắt đầu ${show('d', lim.bd)}` : kt && d > kt ? `Sau ngày kết thúc ${show('d', kt)}` : '';
  }
  // Các ô ngày ở Danh mục công tác nằm ngoài giới hạn
  function violations(rows, plan, cols = VL, lims = limitsByRow(rows, plan)) {
    const out = [];
    rows.forEach((r, i) => cols.forEach(([k, label, , , type], c) => {
      const msg = type === 'd' && r ? outside(r[k], lims.get(r), k) : '';
      if (msg) out.push({ r: i, c, row: r, label, value: r[k], msg });
    }));
    return out;
  }
  // ---------- đợt nghiệm thu: một công tác tách thành nhiều đợt (tầng, phân đoạn), mỗi đợt một phiếu yêu cầu + một biên bản ----------
  // Dòng đợt (loai 'dot', _i: đợt thứ mấy) nằm ngay dưới công tác; ô tự điền nhớ ở _a, người dùng gõ khác thì giữ
  function soft(r, k, v) {
    const a = r._a || (r._a = {});
    if (r[k] && r[k] !== a[k]) { delete a[k]; return; }
    if (v) r[k] = a[k] = v; else { delete r[k]; delete a[k]; }
  }
  const dotCount = (w) => { const n = Math.round(toNum(w.so_dot || '')) || 0; return n > 1 ? Math.min(n, 200) : 0; };
  function settleDots(w, dots) {
    const n = dotCount(w);
    let list = [...dots].sort((a, b) => a._i - b._i);
    if (n && w._dn === n && list.length && list.length < n) {   // người dùng vừa xóa bớt dòng đợt: số đợt giảm theo, các đợt còn lại giữ nguyên số
      w.so_dot = String(list.length); w._dn = list.length;
      return list.length > 1 || list[0].chot ? list : [];
    }
    for (let i = list.length - 1; i >= 0 && list.length > n; i--) if (!list[i].chot) list.splice(i, 1);
    const have = new Set();
    const free = () => { let i = 1; while (have.has(i)) i++; return i; };
    list.forEach((d) => { if (!d._i || have.has(d._i)) d._i = free(); have.add(d._i); });
    while (list.length < n) { const i = free(); have.add(i); list.push({ loai: 'dot', _i: i }); }
    if (n) w._dn = n; else delete w._dn;
    return list.sort((a, b) => a._i - b._i);
  }
  function syncDots(rows) {   // thêm, bớt dòng đợt theo cột "Số đợt", đặt ngay dưới công tác
    const out = [];
    let w = null, dots = [], rest = [];
    const flush = () => { if (w) out.push(w, ...settleDots(w, dots)); out.push(...rest); w = null; dots = []; rest = []; };
    rows.forEach((r) => {
      const k = r ? kindOf(r) : '';
      if (k === 'hm' || k === 'ct') { flush(); if (k === 'ct') w = r; else rest.push(r); }
      else if (k === 'dot') { if (w) dots.push(r); }
      else rest.push(r);
    });
    flush();
    if (out.length !== rows.length || out.some((r, i) => r !== rows[i])) rows.splice(0, rows.length, ...out);
  }
  function dotsByWork(rows) {
    const out = new Map(); let w = null;
    rows.forEach((r) => { if (!r) return; const k = kindOf(r); if (k === 'hm') w = null; else if (k === 'ct') w = r; else if (k === 'dot' && w) { if (!out.has(w)) out.set(w, []); out.get(w).push(r); } });
    return out;
  }
  // Giờ gửi phiếu: chiều hôm trước, để từ lúc gửi phiếu tới lúc nghiệm thu không quá 24 giờ
  const sendTime = (day, cv, gio) => (!ISO.test(day || '') || !ISO.test(cv || '') ? '' : day === cv ? ((gio || '') > '10:00' ? '08:00' : '07:00') : (gio || '') > '16:00' && day === addDays(cv, -1) ? gio : '16:00');
  // Tiêu chuẩn gợi ý cho biên bản nghiệm thu công việc (sửa được)
  const WORK_STD = [[/khoan nhồi|barret/, 'TCVN 9395:2012'], [/^(ép|đóng|nối).*cọc/, 'TCVN 9394:2012'], [/cốt thép|ván khuôn|^(đổ )?bê tông(?! nhựa)|^đổ bê tông/, 'TCVN 4453:1995'], [/^(đào|đắp|lấp|san )/, 'TCVN 4447:2012'], [/^xây/, 'TCVN 4085:2025'],
    [/^trát/, 'TCVN 9377-2:2012'], [/(^|\s)ốp /, 'TCVN 9377-3:2012'], [/^(láng|lát)|(^|\s)lát /, 'TCVN 9377-1:2012']];
  const stdOf = (w) => { const t = low(w.ten).replace(/^công tác /, ''), hit = WORK_STD.find(([re]) => re.test(t)); return hit ? hit[1] : ''; };
  // Khoảng ngày của từng đợt: theo lịch xếp tầng / phân đoạn; ngày công tác đã sửa tay thì chia đều
  function dotDays(w, x, dots) {
    const n = dots.length;
    const a = w.ngay_lm, b = [endOf(w) || a, a].sort().pop();
    if (!ISO.test(a || '') || !ISO.test(b || '')) return [];
    if (x && x.batches && x.batches.length >= dots[n - 1]._i && (x.batches.length === n || w._dn === n && dots[n - 1]._i > n) && x.bd && a === addDays(x.bd, x.start) && b === addDays(x.bd, x.start + x.days - 1)) return dots.map((d) => x.batches[d._i - 1]).map(([s, e]) => [addDays(x.bd, s), addDays(x.bd, e - 1)]);
    const L = daySpan(a, b);
    return Array.from({ length: n }, (_, i) => { const s = Math.floor((i * L) / n); return [addDays(a, s), addDays(a, Math.max(s, Math.floor(((i + 1) * L) / n) - 1))]; });
  }
  // Đơn vị đếm (cái, bộ…): chia số nguyên cho các đợt, không ra 12,955 cái
  const COUNTED = /^(cái|con|chiếc|bộ|cây|cọc|cấu kiện|viên|mối( nối)?|điểm|lỗ|gối|tấm|hố|quả|cánh|bậc|ống|đầu cọc|hệ thống|máy|lần|tủ|bảng)$/;
  const countOf = (w) => { const kl = toNum(w.kl || ''); return kl >= 1 && COUNTED.test(low(w.dv).trim()) ? kl : 0; };
  function fillDots(w, dots, x, mats, stop, floors) {
    const n = dots.length, days = dotDays(w, x, dots), kl = toNum(w.kl || ''), each = kl > 0 ? Math.round((kl / n) * 1000) / 1000 : 0, site = mats.filter((m) => classOf(m) === 'ht'), whole = countOf(w) >= n ? countOf(w) : 0;
    dots.forEach((d, i) => {
      soft(d, 'ten', `${floors && dots[n - 1]._i <= floors && x && x.floor ? 'Tầng' : 'Đợt'} ${d._i}`); soft(d, 'dv', w.dv);
      soft(d, 'kl', whole ? fmtNum((i === n - 1 ? whole : Math.floor(((i + 1) * whole) / n)) - Math.floor((i * whole) / n)) : each ? fmtNum(i === n - 1 ? kl - each * (n - 1) : each) : '');
      const [a, b] = days[i] || [];
      soft(d, 'ngay_lm', a); soft(d, 'ngay_kt', b);
      const end = ISO.test(d.ngay_kt || '') ? d.ngay_kt : ISO.test(d.ngay_lm || '') ? d.ngay_lm : '';
      soft(d, 'ngay_cv', end && [stop && end >= stop ? end : addDays(end, 1), ...site.map((m) => addDays(end, toNum(m.so_ngay_nt || '') || 0))].sort().pop());
      const T = d.ngay_cv && d.ngay_cv === end ? LATE : TIMES;
      soft(d, 'gio_cv', d.ngay_cv && T.gio_cv); soft(d, 'gio_cv_kt', d.ngay_cv && T.gio_cv_kt);
      soft(d, 'ngay_phieu', end && ISO.test(d.ngay_cv || '') ? [end, addDays(d.ngay_cv, -1)].sort().pop() : '');
      soft(d, 'gio_phieu', sendTime(d.ngay_phieu, d.ngay_cv, d.gio_cv));
      if (!Object.keys(d._a).length) delete d._a;
    });
    const last = dots.map((d) => d.ngay_cv).filter((d) => ISO.test(d || '')).sort().pop();
    if (last) { setAuto(w, 'ngay_cv', '_k', last); setAuto(w, 'ngay_phieu', '_y', dots.map((d) => d.ngay_phieu).filter(Boolean).sort().pop()); setAuto(w, 'gio_phieu', '_yg', sendTime(w.ngay_phieu, w.ngay_cv, w.gio_cv)); }
    const active = days.reduce((t, [a, b]) => t + daySpan(a, b), 0), cong = toNum(w.cong || '');
    if (w._p && active && cong) setAuto(w, 'nguoi', '_p', String(Math.ceil(cong / active - 1e-9)));
    site.forEach((m) => {   // mẫu hiện trường: mỗi đợt lấy mẫu một lần; dòng vật liệu hiện ngày của đợt đầu
      const q = toNum(m.kl || ''), ts = toNum(m.tan_suat || ''), end0 = dots[0].ngay_kt || dots[0].ngay_lm;
      if (q > 0 && ts > 0) setAuto(m, 'so_mau', '_s', String(n * Math.ceil(q / n / ts - 1e-9)));
      if (ISO.test(end0 || '')) { setAuto(m, 'ngay_lm', '_d', end0); const t = toNum(m.so_ngay_nt || ''); if (t != null && t >= 0 && ISO.test(m.ngay_lm || '')) setAuto(m, 'ngay_cv', '_k', addDays(m.ngay_lm, t)); }
    });
  }
  // Mẫu hiện trường của từng đợt, dựng từ dòng vật liệu + dòng đợt
  function sampleRows(m, dots) {
    if (!dots || !dots.length) return [m];
    const n = dots.length, part = (k, dec) => { const v = toNum(m[k] || ''); return v == null ? m[k] : fmtNum(v / n, dec); }, noon = m.gio_lm === TIMES.gio_lm || !m.gio_lm;
    return dots.map((d) => {
      const day = d.ngay_kt || d.ngay_lm || '', t = toNum(m.so_ngay_nt || ''), mau = toNum(m.so_mau || '');
      return { ...m, _dot: d, stt: `${m.stt || ''}-${d._i}`, ly_trinh: [d.ten, d.ly_trinh || m.ly_trinh].filter(Boolean).join(', '), kl: part('kl', 3), so_mau: mau > 0 ? String(Math.max(1, Math.ceil(mau / n - 1e-9))) : m.so_mau,
        ngay_lm: day, gio_lm: noon ? '14:00' : m.gio_lm, gio_lm_kt: noon ? '14:20' : m.gio_lm_kt, ngay_cv: ISO.test(day) && t != null ? addDays(day, t) : m.ngay_cv };
    });
  }

  // ---------- tiến độ theo nhân công: số ngày = tổng công / số người mỗi tổ (đặt ở sheet Thông tin) ----------
  // Bê tông chỉ bắt đầu sau khi xong cốt thép, ván khuôn của cùng cấu kiện (dự toán thường xếp bê tông trước cốt thép)
  const PART_NAMES = [['cọc', /cọc/], ['lót', /lót/], ['nền', /nền|hầm/], ['móng', /móng/], ['thang', /cầu thang/], ['đan', /tấm đan|nắp đan|lanh tô|ô văng/], ['sàn', /dầm|giằng|sàn|mái/], ['cột', /cột/], ['vách', /vách|tường/]];
  function castOf(w) {
    const t = low(w.ten).replace(/cột chống/g, '');
    const type = /^phá/.test(t) ? '' : /ván khuôn/.test(t) ? 'vk' : /^(đổ )?bê tông|^đổ /.test(t) && /bê tông/.test(t) ? 'bt' : /cốt thép/.test(t) ? 'ct' : '';
    const part = type && PART_NAMES.find(([, re]) => re.test(t));
    return type ? { type, part: part ? part[0] : '' } : null;
  }
  // ---------- trình tự thi công: đọc tên công tác -> thứ bậc (số nhỏ làm trước) ----------
  // Bê tông cốt thép: bậc của cấu kiện + thứ tự trong cấu kiện (cột, móng: thép → ván khuôn → đổ; dầm sàn, thang: ván khuôn → thép → đổ)
  const CAST_STEP = [[44, /lót/], [53, /cổ (cột|móng)/], [50, /móng|đài|bệ máy|đà kiềng/], [22, /cọc|barret/], [57, /(^|\s)bể|hố ga|hố (thu|bơm)|mương|rãnh|cống|hào /], [55, /hầm/], [124, /đường|(^|\s)sân |vỉa hè/], [64, /nền/],
    [82, /lanh tô|tấm đan|ô văng|nắp đan|tấm chớp|máng nước/], [79, /cầu thang/], [76, /dầm|giằng|sàn|mái/], [70, /cột|trụ/], [73, /vách|tường|lõi/]];
  // Công tác khác: xét lần lượt từ trên xuống, gặp mẫu nào khớp thì lấy
  const STEPS = [[120, /chống sét|tiếp địa|kim thu/], [117, /tháo .*(dàn|giàn) giáo/], [105, /(dàn|giàn) giáo.*trong/], [99, /(dàn|giàn) giáo/], [25, /^(đắp|lấp).*đầu cọc/], [40, /đầu cọc/], [27.9, /đối trọng/], [28, /nén tĩnh|siêu âm|thí nghiệm.*cọc|biến dạng|khoan kiểm tra/],
    [82.8, /^lắp.*(cấu kiện|tấm đan|đúc sẵn)/], [76.3, /uboot|hộp nhựa|dự ứng lực/], [126, /bồn hoa|địa kỹ thuật|geotextile/], [109.5, /bệ đ[ỡở] bàn đá/], [29.5, /^gia công hệ khung/],
    [61, /^nhổ/], [60.5, /^tháo dỡ.*(hệ khung|sàn đạo|văng chống|chống đỡ)/], [41, /cọc tre|cừ tràm|cọc tràm|cọc gỗ/], [18, /cừ (larsen|larssen|lasen|thép)|^(ép|đóng) cừ/], [21, /khoan tạo lỗ|bentonit|ống vách|khoan .*cọc/], [26, /^(ép|đóng|hạ|nối).*cọc/],
    [5, /định vị|lán trại|rào tạm/], [10, /^(phá|tháo dỡ|phát quang|phát rừng|chặt|đào gốc|cạo|đục tẩy|bóc|dọn dẹp|san dọn)/], [30, /^đào|hạ mực nước|bơm nước hố|khoan giếng|giếng|hố đào|văng chống|kingpost|hệ khung dàn, sàn đạo/],
    [107, /phào|gờ chỉ|kẻ (chỉ|ron|roăng)|đắp (gờ|chỉ|trụ)/], [123, /cấp phối đá dăm|base/], [124.5, /tưới (nhựa|nhũ|dính)/], [125, /bê tông nhựa|thảm |láng nhựa/], [128, /vạch (kẻ )?đường|sơn kẻ|biển báo|cọc tiêu/], [43, /lót (đá|cát|móng)|(rải|đệm) (đá|cát|ni)|ni ?lông/], [61.5, /chống mối/],
    [60, /^(đắp|lấp|san (lấp|đầm)|tôn nền|đầm )/], [106, /^trát|căng lưới/], [114, /^bả|matit|ma tít/], [118.5, /^sơn.*(sắt|thép|cửa|gỗ)/], [116, /^sơn|quét vôi|quét nước xi măng|sơn .*(tường|trần)/],
    [91, /chống thấm.*(mái|sê nô|sênô)/], [57.6, /chống thấm.*(móng|bể|hầm)/], [104.5, /chống thấm|màng khò/], [55.5, /^xây.*móng/], [57.5, /^xây.*(bể|hố ga|mương|rãnh)/], [100, /^xây|khối xây/], [102, /khuôn (cửa|bao)/],
    [118, /(^|\s)cửa|lan can|tay vịn|hoa sắt|vách kính|mặt dựng|hàng rào|cầu thang (gỗ|sắt|inox)/],
    [122, /đèn|quạt|công tắc|ổ cắm|(áp|ap) ?tô ?mát|cầu (dao|chì)|tủ điện|bảng điện|đồng hồ|điều hòa|điều hoà|máy bơm|camera|chuông|báo cháy|chữa cháy/], [122.5, /chậu|vòi|(^|\s)xí|bệt|lavabo|gương|giá treo|hộp (đựng|xà|giấy)|phễu thu|bồn|bể nước inox|nóng lạnh|sen tắm|thiết bị vệ sinh/],
    [120, /dây (dẫn|điện|đơn|đôi|cáp|đồng)|(^|\s)cáp (điện|đồng|ngầm|mạng)|kéo rải/], [103, /(^|\s)ống|côn, cút|(^|\s)(cút|tê|măng sông|măng xông) |hộp (nối|âm|chia|điện)|đục rãnh/],
    [88, /xà gồ|cầu phong|li ?tô/], [89, /^lợp|lợp mái|ngói|tôn mái|úp nóc|máng (xối|tôn)/], [118, /thanh v[ịi]|lam nhôm|hệ lam/], [84, /^(gia công|sản xuất).*(thép|vì kèo|cột|giằng|dầm|kết cấu)/], [85, /lắp (dựng|đặt).*(cột thép|vì kèo|giằng thép|dầm thép|kết cấu thép|khung thép)|bu ?lông|sàn deck/],
    [108, /^láng|cán nền|tự san phẳng/], [110, /(^|\s)(lát|ốp) |granit|đá hoa cương|len chân|mài phẳng/], [112, /(^|\s)trần|khung xương|thạch cao|vách ngăn/], [126, /bó vỉa|vỉa hè|(^|\s)sân |trồng|(^|\s)cỏ|cây xanh|terrazzo/], [130, /dọn vệ sinh|vệ sinh (công|mặt)|thử áp|chạy thử|kiểm định|bàn giao/]];
  const CODE_STEP = [[10, /^AA/], [60, /^AB\.?6/], [30, /^AB/], [26, /^AC/], [124, /^AD/], [100, /^AE/], [82, /^AG/], [84, /^AI\.?1/], [85, /^AI/], [89, /^AK\.?1/], [106, /^AK\.?2/], [110, /^AK\.?[345]/], [112, /^AK\.?6/], [114, /^AK/], [122, /^BA/], [103, /^BB/]];   // tên lạ: đoán theo chương định mức
  const FOLLOW = /^(vận chuyển|bốc |khấu hao|thuê |trung chuyển|cẩu |đào xúc)/, WHOLE = /^(khấu hao|thuê |bơm (nước|hạ))|hạ mực nước/;   // đi kèm công tác trước; làm suốt giai đoạn
  function stepOf(w, prev, hm) {
    const t = low(w.ten).replace(/^[-–+•*\s]+/, '').replace(/^công tác /, '').replace(/đường (kính|ống)|cột chống|bằng cột/g, ' '), c = castOf({ ten: t }), pile = /cọc/.test(low(hm)), temp = /biện pháp|hố đào|chống đỡ/.test(low(hm));
    if (FOLLOW.test(t) && prev != null) return prev;
    if (pile && /^phá/.test(t)) return 40;   // phá bê tông trong hạng mục cọc = đập đầu cọc
    if (c) { const base = pile && !/móng|đài|lót/.test(t) ? 22 : (CAST_STEP.find(([, re]) => re.test(t)) || [78])[0]; return base + (c.type === 'bt' ? 0.6 : (c.type === 'vk') === [76, 79, 82].includes(base) ? 0 : 0.3); }
    const hit = STEPS.find(([, re]) => re.test(t));
    if (pile && (!hit || hit[0] > 41)) return prev != null && prev < 41 ? prev : 22;   // ống siêu âm, măng sông, con kê… trong hạng mục cọc
    if (temp && (!hit || hit[0] > 62)) return prev != null && prev < 60 ? prev : 30;   // ống giếng, máy bơm hạ nước ngầm
    if (hit) return hit[0];
    const code = CODE_STEP.find(([, re]) => re.test(String(w.ma || '').toUpperCase()));
    return code ? code[0] : prev != null ? prev : 78;
  }
  // Các việc phải làm cuốn chiếu (từng cọc, từng tầng) nhưng dự toán gộp một dòng: chạy song song suốt giai đoạn, bắt đầu và kết thúc lệch nhau theo trình tự
  const ROLL = [[21, 23, /khoan nhồi|cọc nhồi|barret/], [70, 80, /chiều cao\s*(<=|≤|<)\s*(28|50|100|200)\s*m/]];
  // Tên hạng mục là giai đoạn thi công (phần cọc, phần thân, hoàn thiện…), không phải từng nhà riêng
  const phased = (names) => names.length > 1 && names.filter((x) => /^(phần|công tác) |biện pháp|cọc|thí nghiệm|vận chuyển|móng|thân|hoàn thiện|kết cấu|kiến trúc|xây lắp|điện|nước|phòng cháy|pccc|chống mối/.test(low(x))).length >= names.length / 2;
  // Xếp công tác kín khoảng ngày [0, n): hết giai đoạn này tới giai đoạn kia, không có ngày trống.
  // Giai đoạn nhiều công thì dài hơn nên số người mỗi ngày đều nhau. tail: số ngày từ cuối khoảng tới ngày hoàn thành công trình
  // cut: { tang } = tách đợt nghiệm thu, giai đoạn cuốn chiếu xếp theo từng tầng / phân đoạn: cốt thép, ván khuôn của tầng nào xong mới đổ bê tông tầng đó
  function arrange(works, n, tail, crew, cut) {
    let prev = null, hm = null;
    works.forEach((x, i) => {
      const men = fixed(x.w, 'nguoi', '_p') ? toNum(x.w.nguoi) : 0, t = low(x.w.ten);
      if (x.hm !== hm) { hm = x.hm; prev = null; }
      x.i = i; x.step = prev = stepOf(x.w, prev, hm); x.whole = WHOLE.test(t);
      x.asked = fixed(x.w, 'so_ngay_tc', '_n') ? Math.min(n, Math.max(1, Math.round(toNum(x.w.so_ngay_tc)) || 1)) : men > 0 && x.cong > 0 ? Math.min(n, Math.ceil(x.cong / men - 1e-9)) : 0;
      x.base = x.asked || Math.max(1, Math.min(n, Math.ceil((x.cong > 0 ? x.cong / crew : x.ca || 3) - 1e-9)));   // không có nhân công, máy: tạm tính 1 tổ làm 3 ngày
      x.weight = x.cong > 0 ? Math.max(1, x.cong) : Math.max(1, Math.min((x.ca || crew) * 3, crew * 10));
    });
    if (cut) {   // cốt thép, ván khuôn đi cùng khối bê tông gần nhất của cùng cấu kiện, dù tên gọi khác nhau ("sàn nền" và "nền tầng hầm")
      const cast = works.map((x) => castOf(x.w));
      works.forEach((x, i) => {
        if (!cast[i] || cast[i].type === 'bt' || !cast[i].part) return;
        const pours = works.map((y, j) => ({ y, d: Math.abs(j - i), c: cast[j] })).filter((z) => z.c && z.c.type === 'bt' && z.c.part === cast[i].part && z.y.hm === x.hm && z.d <= 15).sort((p, q) => p.d - q.d);
        if (pours.length && !pours.some((z) => Math.floor(z.y.step) === Math.floor(x.step))) x.step = Math.floor(pours[0].y.step) + (x.step % 1);
      });
    }
    const rolls = ROLL.filter(([a, b, re]) => works.some((x) => x.step >= a && x.step < b && re.test(low(x.w.ten)))), group = (x) => { const r = rolls.find(([a, b]) => x.step >= a && x.step < b); x.roll = !!r; return r ? r[0] : x.step; };
    const byStep = new Map(); [...works].sort((a, b) => a.step - b.step || a.i - b.i).forEach((x) => { const k = group(x); if (!byStep.has(k)) byStep.set(k, []); byStep.get(k).push(x); });
    const stages = [...byStep.values()].map((all) => { const run = all.some((x) => !x.whole) ? all.filter((x) => !x.whole) : all; return { all, run, weight: run.reduce((a, x) => a + x.weight, 0), fix: run.every((x) => x.asked) ? run.reduce((a, x) => a + x.asked, 0) : 0, need: Math.max(...all.map((x) => x.need)) }; });
    // chia n ngày cho các giai đoạn: giai đoạn người dùng đã đặt số ngày thì giữ, còn lại theo tỷ lệ nhân công, ít nhất 1 ngày
    const free = stages.filter((s) => !s.fix), kept = Math.min(stages.reduce((a, s) => a + s.fix, 0), Math.max(0, n - free.length)), rest = n - kept, sum = free.reduce((a, s) => a + s.weight, 0), askedSum = stages.reduce((a, s) => a + s.fix, 0) || 1;
    const each = Math.min(1, n / stages.length);
    let cum = 0;
    stages.forEach((s) => { s.len = each < 1 ? each : s.fix ? (s.fix * kept) / askedSum : free.length ? 1 + ((rest - free.length) * s.weight) / sum : 0; cum += s.len; s.b = Math.min(n, Math.round(cum + 1e-6)); });
    stages[stages.length - 1].b = n;
    // giai đoạn có mẫu bê tông, vữa phải xong sớm để kịp có kết quả trước ngày hoàn thành; giai đoạn sau kéo dài ra bù
    for (let i = stages.length - 2; i >= 0; i--) stages[i].b = Math.max(Math.min(i + 1, n), Math.min(stages[i].b, stages[i + 1].b - (stages[i + 1].b - 1 >= i + 1 ? 1 : 0), stages[i].need > 1 ? n + tail - stages[i].need : n));
    let from = 0;
    stages.forEach((s) => {
      const a = Math.min(from, n - 1), b = Math.max(a + 1, s.b), L = b - a, base = s.run.reduce((t, x) => t + Math.min(x.base, L), 0), w = s.run.reduce((t, x) => t + (x.asked ? 0 : x.weight), 0);
      let at = 0;
      if (s.all[0].roll && cut && rollFloors(s.all, a, L, cut.tang)) { /* đã xếp theo tầng */ }
      else if (s.all[0].roll) {
        const order = [...new Set(s.all.map((x) => x.step))], m = order.length, slip = Math.min(1, (L - 1) / (2 * m));
        s.all.forEach((x) => { const j = order.indexOf(x.step), s0 = Math.floor(j * slip), e0 = L - Math.floor((m - 1 - j) * slip); x.start = a + s0; x.days = x.asked ? Math.min(x.asked, L - s0) : Math.max(1, Math.min(e0 - s0, Math.max(x.base, Math.ceil(x.weight)))); if (x.days < e0 - s0 && !x.asked && !/gia công|cốt thép|ván khuôn|^lắp/.test(low(x.w.ten))) x.start = a + e0 - x.days; });
      } else s.run.forEach((x) => {
        const d = Math.min(x.base, L);
        if (base <= L) {   // còn dư ngày: làm nối tiếp, giãn số ngày (bớt người)
          const len = d + (x.asked ? 0 : ((L - base) * x.weight) / (w || 1)), s0 = Math.round(at); at += len;
          x.start = a + Math.min(s0, L - 1); x.days = x.asked ? d : Math.max(1, Math.round(at) - s0);
        } else { x.start = a + Math.min(Math.floor((at * L) / base), L - d); x.days = d; at += d; }   // thiếu ngày: nhiều tổ làm song song
      });
      s.all.forEach((x) => { if (!x.roll && !s.run.includes(x)) { x.start = a; x.days = x.asked || L; } });
      from = b;
    });
  }
  // Chia khoảng [a, a + L) cho các tầng (hoặc phân đoạn 7–14 ngày); trong mỗi tầng các việc làm nối tiếp theo thứ bậc, không đủ ngày thì gộp bớt nhưng đổ bê tông luôn sau cùng
  function rollFloors(all, a, L, tang) {
    const pile = all.some((x) => x.step < 30), frac = (x) => Math.round((x.step - Math.floor(x.step)) * 10), work = all.filter((x) => !x.whole);
    const keys = [(x) => x.step, (x) => (Math.floor(x.step) < 76 ? 0 : 10) + frac(x), frac, (x) => (frac(x) > 5 ? 1 : 0)].map((fn) => ({ fn, order: [...new Set(work.map(fn))].sort((p, q) => p - q) }));
    let n = !pile && tang > 1 ? tang : Math.min(12, Math.ceil(L / (pile ? 7 : 14))), key = null;
    for (; n > 1 && !(key = keys.find((k) => k.order.length <= Math.floor(L / n))); n--);
    if (n < 2 || !key) return false;
    // việc nhiều công thì được nhiều ngày hơn, mỗi việc ít nhất 1 ngày
    const m = key.order.length, heavy = key.order.map((o) => work.reduce((t, x) => t + (key.fn(x) === o ? x.weight : 0), 0)), sum = heavy.reduce((p, q) => p + q, 0) || 1;
    const edge = (len, j) => Math.round(j + ((len - m) * heavy.slice(0, j).reduce((p, q) => p + q, 0)) / sum);
    all.forEach((x) => {
      if (x.whole) { x.start = a; x.days = L; return; }
      const j = key.order.indexOf(key.fn(x));
      const list = Array.from({ length: n }, (_, i) => { const p = a + Math.floor((i * L) / n), len = a + Math.floor(((i + 1) * L) / n) - p; return [p + edge(len, j), p + edge(len, j + 1)]; });
      x.start = list[0][0]; x.days = list[n - 1][1] - x.start;
      if (x.asked) x.days = Math.min(x.asked, a + L - x.start); else { x.batches = list; x.floor = !pile && n === tang; }
    });
    return true;
  }
  // Số đợt gợi ý: phần thân và hoàn thiện theo số tầng, việc dài hơn 14 ngày thì khoảng 2 tuần một đợt
  function suggestDots(w, x, tang) {
    if (x && x.batches) return x.batches.length;
    const days = daySpan(w.ngay_lm, endOf(w) || w.ngay_lm);
    if (x && tang > 1 && x.step >= 100 && x.step < 124 && days >= tang) { x.floor = true; return tang; }
    return days > 14 ? Math.min(12, Math.ceil(days / 14)) : 0;
  }
  // Ngày người dùng đã sửa tay có thể để hở: kéo dài công tác liền trước (hoặc cho công tác liền sau làm sớm hơn)
  function closeGaps(works, n, bd) {
    const idx = (d) => daySpan(bd, d) - 1, list = works.filter((x) => !x.whole).map((x) => {
      const moved = (x.w.chot || fixed(x.w, 'ngay_lm', '_d')) && ISO.test(x.w.ngay_lm || ''), s = moved ? idx(x.w.ngay_lm) : x.start, end = (x.w.chot || fixed(x.w, 'ngay_kt', '_e')) && ISO.test(x.w.ngay_kt || '') ? idx(x.w.ngay_kt) : s + x.days - 1;
      return { x, s, e: Math.max(s, end), free: !x.asked && !x.w.chot && !x.batches && !fixed(x.w, 'ngay_kt', '_e'), move: !moved };
    });
    for (let d = 0; d < n; d++) {
      if (list.some((y) => y.s <= d && d <= y.e)) continue;
      const next = list.filter((y) => y.s > d).sort((p, q) => p.s - q.s)[0], to = Math.min(n, next ? next.s : n) - 1;
      const before = list.filter((y) => y.free && y.e < d).sort((p, q) => q.e - p.e || q.x.weight - p.x.weight)[0], after = next && list.find((y) => y.s === next.s && y.free && y.move);
      if (before) { before.e = to; before.x.days = to - before.s + 1; } else if (after) { after.x.days += after.s - d; after.s = after.x.start = d; }
      d = to;
    }
  }
  // Những ngày trong tiến độ không có công tác nào đang làm
  function idleDays(rows, plan) {
    const { bd, kt } = limitOf(plan, ''), out = [];
    if (!bd || !kt || kt < bd) return out;
    const list = rows.filter((r) => r && kindOf(r) === 'ct' && ISO.test(r.ngay_lm || '') && ISO.test(endOf(r) || '') && !/^(khấu hao|thuê )/.test(low(r.ten))).map((r) => [r.ngay_lm, endOf(r)]).sort((a, b) => (a[0] < b[0] ? -1 : 1));
    if (!list.length) return out;
    let at = bd;
    for (const [a, b] of [...list, [addDays(kt, 1), kt]]) { for (; at < a && at <= kt && out.length < 1500; at = addDays(at, 1)) out.push(at); if (b >= at) at = addDays(b, 1); }
    return out;
  }

  // works: [{ w, cong, ca, need }] theo thứ tự dự toán -> đặt start (ngày thứ mấy) và days cho từng công tác
  function schedule(works, span, crew) {
    works.forEach((x) => {
      const men = fixed(x.w, 'nguoi', '_p') ? toNum(x.w.nguoi) : 0, asked = fixed(x.w, 'so_ngay_tc', '_n') ? Math.round(toNum(x.w.so_ngay_tc)) : 0;
      x.days = Math.max(1, Math.min(span + 1, asked > 0 ? asked : x.cong > 0 ? Math.ceil(x.cong / (men > 0 ? men : crew) - 1e-9) : Math.ceil(x.ca - 1e-9) || 1));
      x.last = Math.max(0, span - (x.days - 1) - x.need);   // muộn nhất được phép bắt đầu
    });
    // mỗi cốt thép / ván khuôn gắn với bê tông cùng cấu kiện gần nhất
    const kinds = works.map((x) => castOf(x.w)), before = new Map();
    kinds.forEach((c, i) => {
      if (!c || c.type === 'bt') return;
      let best = -1;
      kinds.forEach((b, j) => { if (b && b.type === 'bt' && b.part === c.part && Math.abs(j - i) <= 15 && (best < 0 || Math.abs(j - i) < Math.abs(best - i))) best = j; });
      // các công tác bê tông liền nhau của cùng cấu kiện (vd. móng rộng, móng hẹp) đều phải chờ
      if (best >= 0) kinds.forEach((b, j) => { if (b && b.type === 'bt' && b.part === c.part && Math.abs(j - best) <= 1) { if (!before.has(j)) before.set(j, []); before.get(j).push(i); } });
    });
    const order = [];
    works.forEach((x, i) => { if (!before.has(i)) order.push(i); });
    [...before].forEach(([bt, list]) => { const at = Math.max(...list.map((i) => order.indexOf(i))); order.splice(at + 1, 0, bt); });
    // vị trí theo tỷ lệ nhân công: công tác nhiều công chiếm nhiều thời gian hơn
    const weight = (x) => Math.max(1, x.cong || 0), sum = order.slice(0, -1).reduce((a, i) => a + weight(works[i]), 0);
    let run = 0;
    order.forEach((i) => { const x = works[i]; x.start = Math.min(x.last, sum ? Math.round((run / sum) * span) : 0); run += weight(x); });
    before.forEach((list, bt) => {
      const b = works[bt];
      b.start = Math.min(b.last, Math.max(b.start, ...list.map((i) => works[i].start + works[i].days)));
      list.forEach((i) => { works[i].start = Math.max(0, Math.min(works[i].start, b.start - works[i].days)); });
    });
  }

  const badText = (v) => `Dòng ${v.r + 1}, ${v.label.toLowerCase()} ${show('d', v.value)}: ${v.msg.toLowerCase()}`;

  function fillSample(r, day) {
    if (!r._g) {   // giờ, số ngày: điền 1 lần, sau đó sửa/xóa tùy ý
      Object.entries(TIMES).forEach(([c, v]) => { if (!r[c]) r[c] = v; });
      r._g = daysOf(r.ten);
      if (!r.so_ngay_nt) r.so_ngay_nt = r._g;
    }
    setAuto(r, 'ngay_lm', '_d', day);
    const n = toNum(r.so_ngay_nt || '');
    setAuto(r, 'ngay_cv', '_k', ISO.test(r.ngay_lm || '') && n != null && n >= 0 && n < 3650 ? addDays(r.ngay_lm, n) : '');
  }
  function clearSample(r) {   // bỏ giờ, ngày đã tự điền
    if (r._g) { Object.entries(TIMES).forEach(([c, v]) => { if (r[c] === v) delete r[c]; }); if (r.so_ngay_nt === r._g) delete r.so_ngay_nt; delete r._g; }
    if (r._d) setAuto(r, 'ngay_lm', '_d', '');
    if (r._k) setAuto(r, 'ngay_cv', '_k', '');
  }
  const daySpan = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 864e5) + 1;
  // Công tác có tiến độ theo nhân công. Kéo thanh ở Tiến độ (ngày xong gõ tay) thì tính ngược lại số người.
  function fillWork(w, mats, x, day, stop) {   // stop: ngày hoàn thành công trình (chỉ có khi xếp theo trình tự)
    if (!w._w) { for (const c of ['gio_cv', 'gio_cv_kt']) if (!w[c]) w[c] = TIMES[c]; w._w = '1'; }
    setAuto(w, 'ngay_lm', '_d', day);
    const start = ISO.test(w.ngay_lm || '') ? w.ngay_lm : day;
    setAuto(w, 'ngay_kt', '_e', addDays(start, x.days - 1));
    const end = ISO.test(w.ngay_kt || '') && w.ngay_kt >= start ? w.ngay_kt : start, days = daySpan(start, end);
    setAuto(w, 'cong', '_g2', x.cong ? fmtNum(x.cong, 2) : '');
    setAuto(w, 'so_ngay_tc', '_n', String(days));
    setAuto(w, 'nguoi', '_p', x.cong ? String(Math.ceil(x.cong / days - 1e-9)) : '');
    mats.forEach((r) => { if (classOf(r) === 'ht') fillSample(r, start); else clearSample(r); });   // vật liệu đầu vào lấy mẫu, nghiệm thu ở sheet VL đầu vào
    // nghiệm thu sau khi thi công xong và đã có kết quả mẫu hiện trường
    const results = mats.filter((m) => classOf(m) === 'ht' && ISO.test(m.ngay_cv || '')).map((m) => (fixed(m, 'ngay_cv', '_k') || fixed(m, 'ngay_lm', '_d') ? m.ngay_cv : addDays(end, toNum(m.so_ngay_nt || '') || 0)));   // mẫu của ngày thi công cuối
    setAuto(w, 'ngay_cv', '_k', [stop && end >= stop ? end : addDays(end, 1), ...results].sort().pop());   // xong đúng ngày cuối thì nghiệm thu cuối ngày đó
    const same = w.ngay_cv === end, [g0, g1] = same ? [LATE, TIMES] : [TIMES, LATE];
    if (stop && w.gio_cv === g1.gio_cv && w.gio_cv_kt === g1.gio_cv_kt) { w.gio_cv = g0.gio_cv; w.gio_cv_kt = g0.gio_cv_kt; }
    setAuto(w, 'ngay_phieu', '_y', ISO.test(w.ngay_cv || '') ? [end, addDays(w.ngay_cv, -1)].sort().pop() : '');
    setAuto(w, 'gio_phieu', '_yg', sendTime(w.ngay_phieu, w.ngay_cv, w.gio_cv));
  }

  // ---------- VL đầu vào / không nghiệm thu: cộng dồn từ Danh mục công tác, giữ những gì người dùng đã gõ ----------
  // Gợi ý (sửa được): tiêu chuẩn và khối lượng cho 1 tổ mẫu của vài vật liệu chính; vật liệu khác theo chỉ dẫn kỹ thuật của dự án
  const TESTS = [[/^xi măng(?!.*trắng)/, 'TCVN 6260:2020', { kg: 50000, tấn: 50 }], [/^(thép (tròn|vằn|thanh|cốt|xây dựng|gân)|cốt thép)/, 'TCVN 1651:2018', { kg: 50000, tấn: 50 }], [/^cát(?! (san|đắp|lấp))/, 'TCVN 7570:2006', { m3: 200 }], [/^(đá|sỏi) ?(dăm|\d)/, 'TCVN 7570:2006', { m3: 200 }]];
  function suggestTest(r) {
    const hit = classOf(r) === 'dv' && TESTS.find(([re]) => re.test(low(r.ten))), rate = hit && hit[2][low(r.dv)];
    setAuto(r, 'tieu_chuan', '_tc', hit ? hit[1] : ''); setAuto(r, 'tan_suat', '_ts', rate ? String(rate) : '');
  }
  const BULLET = /^\s*[-–+•*]+\s*(?=\p{L})/u;   // "- Xi măng PCB30" -> "Xi măng PCB30"
  const matKey = (r) => low(r.ten) + '|' + low(r.dv);
  function syncMaterials(rows, list, plan) {
    const all = new Map();
    let work = null;
    rows.forEach((r) => {
      if (!r) return;
      const k = kindOf(r);
      if (k === 'hm') work = null; else if (k === 'ct') work = r;
      if (k !== 'vl' || !r.ten) return;
      const c = classOf(r); if (c !== 'dv' && c !== 'kn') return;
      const id = matKey(r) + '|' + c;
      let m = all.get(id);
      if (!m) all.set(id, (m = { r, c, kl: 0, day: '', used: [] }));
      m.kl += toNum(r.kl || '') || 0;
      const d = work ? work.ngay_lm : r.ngay_lm; if (ISO.test(d || '') && (!m.day || d < m.day)) m.day = d;
      if (work && work.stt && m.used[m.used.length - 1] !== work.stt) m.used.push(work.stt);
    });
    const held = list.filter((r) => r && r.chot).map((r) => [r, { ...r }]);
    list.forEach((r) => { if (r && r._id && BULLET.test(r._id)) { r._id = r._id.replace(BULLET, ''); r.ten = String(r.ten || '').replace(BULLET, ''); } });
    const have = new Set();
    const keep = list.filter((r) => { if (!r) return false; if (!r._id) return true; if (r.chot) { have.add(r._id); return true; } if (all.has(r._id) && !have.has(r._id)) { have.add(r._id); return true; } return !!r.nguon && !all.has(r._id) && ((r.kl = r._q = ''), true); });
    all.forEach((m, id) => { if (!have.has(id)) keep.push({ _id: id, loai: 'vl', ...(m.r.ma ? { ma: m.r.ma } : {}), ten: m.r.ten, dv: m.r.dv || '', ...(m.r.nguon ? { nguon: m.r.nguon } : {}) }); });
    keep.forEach((r) => {
      const m = r._id && all.get(r._id);
      if (m) {
        r.nhom = LABEL[m.c]; if (m.r.ma) r.ma = m.r.ma;
        setAuto(r, 'kl', '_q', m.kl ? fmtNum(m.kl) : '');
        setAuto(r, 'thuoc', '_t', m.used.join(', '));
      }
      if (!Object.keys(r).length) return;
      if (!r._g) { Object.entries(TIMES).forEach(([c, v]) => { if (!r[c]) r[c] = v; }); r._g = '1'; if (!r.so_ngay_nt) r.so_ngay_nt = '3'; }
      suggestTest(r); autoSamples(r);
      // nghiệm thu trước khi đưa vào sử dụng: ngày công tác đầu tiên dùng tới; lấy mẫu trước đó đủ số ngày thí nghiệm (có thể trước ngày khởi công)
      if (m) setAuto(r, 'ngay_cv', '_k', m.day);
      const n = toNum(r.so_ngay_nt || '') || 0, d = ISO.test(r.ngay_cv || '') ? addDays(r.ngay_cv, -n) : '';
      setAuto(r, 'ngay_lm', '_d', d);
    });
    held.forEach(([r, old]) => { Object.keys(r).forEach((k) => { if (!(k in old)) delete r[k]; }); Object.assign(r, old); });
    const used = new Set(keep.filter((r) => r._so).map((r) => r._so));
    let no = 0; keep.forEach((r) => { if (r.ten && classOf(r) === 'dv') { if (!r._so) do no++; while (used.has(String(no))); r.stt = r._so || String(no); } else delete r.stt; });   // số biên bản vật liệu đầu vào
    if (keep.length !== list.length || keep.some((r, i) => r !== list[i])) list.splice(0, list.length, ...keep);
  }

  // Chia lần lượt thời gian cho các hạng mục theo tỷ lệ nhân công (mốc gợi ý, sửa ở sheet Thông tin)
  function splitPlan(parts, bd, kt) {
    const named = parts.filter((p) => p.name), total = daySpan(bd, kt);
    if (named.length < 2 || total < named.length * 14) return {};
    const cong = named.map((p) => p.works.reduce((a, w) => a + w.res.reduce((s, r) => s + (r.kind === 'nc' ? r.qty || 0 : 0), 0), 0)), all = cong.reduce((a, x) => a + x, 0) || 1;
    const free = total - named.length * 7, out = {};
    let at = 0;
    named.forEach((p, i) => { const n = i === named.length - 1 ? total - at : 7 + Math.round((cong[i] / all) * free); out[p.name] = { bd: addDays(bd, at), kt: addDays(bd, Math.min(total, at + n) - 1) }; at += n; });
    return out;
  }

  // Công tác chưa có hao phí trong file (hồ sơ mời thầu, tiên lượng rời): tra định mức TT38 theo mã, đúng đơn vị mới dùng
  function fillNorms(est, db) {
    const KIND = { vat_lieu: 'vl', nhan_cong: 'nc', may_thi_cong: 'm' }, miss = [];
    let done = 0;
    est.parts.forEach((p) => p.works.forEach((w) => {
      if (w.res.length || NO_DOC_WORK.test(low(w.name)) || w.qty === 0) return;
      const u = usageOf({ ma: w.code, dv: w.unit, kl: w.qty == null ? '1' : fmtNum(w.qty, 6) }, db);
      if (!u.list) { miss.push({ work: w, why: u.why }); return; }
      const q = w.qty == null ? 1 : w.qty;
      w.res = u.list.map((x) => ({ kind: KIND[x.kind], code: x.code, name: x.name, unit: x.unit, per: x.total / q, qty: w.qty == null ? null : x.total })); done++;
    }));
    return { done, miss };
  }

  // ---------- dòng nhập từ file dự toán ----------
  const mixName = (t) => { const mac = /(?:mác|m)\s*(\d{2,3})\b/i.exec(t), da = /đá\s*(\d+\s*x\s*\d+)/i.exec(t), pc = /PCB?\s*\d+/i.exec(t); return { mac: mac ? ' M' + mac[1] : '', da: da ? ', đá ' + da[1].replace(/\s/g, '') : '', pc: pc ? ', XM ' + pc[0].replace(/\s/g, '').toUpperCase() : '' }; };
  // TCVN 4453:1995 mục 7.1.7: khung, cột, dầm, bản 20 m3/tổ; móng 100 m3/tổ. Cọc và loại khác: người dùng tự đặt
  const sampleRate = (t) => (/cọc/.test(t) ? '' : /móng/.test(t) ? '100' : /cột|dầm|sàn|vách|tường|giằng|cầu thang|tấm đan|nền/.test(t) ? '20' : '');
  function estimateRows(est) {
    const out = [];
    est.parts.forEach((p) => {
      if (p.name) out.push({ ma: 'HM', ten: p.name });
      p.works.forEach((x) => {
        const t = low(x.name), w = { ma: x.code, ten: x.name, dv: x.unit, kl: fmtNum(x.qty, 4), loai: 'ct' };
        if (NO_DOC_WORK.test(t)) w.nhom = NO_DOC;
        const need = (q, per) => { const kl = toNum(w.kl), dm = per != null ? per : q != null && kl ? q / kl : null, d = dm > 0 ? fmtNum(dm, 8) : '', v = d && kl != null ? fmtNum(toNum(d) * kl, 4) : fmtNum(q, 4); return d && kl != null ? { dm: d, kl: v, _q: v } : { dm: d, kl: v }; };   // định mức + khối lượng tự tính theo công tác
        const res = x.res.map((r) => ({ ma: r.code, ten: String(r.name || '').replace(BULLET, ''), dv: r.unit, ...need(r.qty, r.per), loai: r.kind }));
        const [n, unit] = unitOf(x.unit), vol = unit === 'm3' && x.qty != null ? need(null, n) : {};
        const cast = /^(đổ )?bê tông|^đổ bê tông/.test(t), site = [];
        // phần mềm dự toán ghi bê tông là "Vữa XMPCB40, cát vàng, đá 1x2 M350": đổi về tên bê tông
        res.forEach((r) => { if (r.loai === 'vl' && /^vữa.*đá/i.test(r.ten)) { const m = mixName(r.ten); r.ten = `Bê tông${m.mac}${m.da}${m.pc}`; } });
        const has = res.some((r) => r.loai === 'vl' && /^(bê tông|vữa)/.test(low(r.ten))), m = mixName(x.name);
        // trộn tại công trường: dự toán chỉ có xi măng, cát, đá nên thêm dòng lấy mẫu bê tông / vữa
        if (!has && cast) site.push({ ten: `Bê tông${m.mac}${m.da}${m.pc}${/máy bơm|cần cẩu|thương phẩm/.test(t) ? '' : ' (trộn tại công trường)'}`, dv: 'm3', ...vol });
        else if (!has && /^(xây|trát|láng|bơm vữa)/.test(t) && /vữa/.test(t)) site.push({ ten: `Vữa xi măng${m.mac}${m.pc}`, dv: 'm3', ...(/^bơm/.test(t) ? vol : {}), so_ngay_nt: '28' });
        else if (/^đắp (đất|cát|đá|nền)/.test(t)) { const k = /k\s*=\s*([\d.,]+)/i.exec(x.name); site.push({ ten: `Độ chặt ${x.name.replace(/,.*$/, '').replace(/^Đắp/i, 'đắp')}${k ? ' K=' + k[1].replace(/[.,]$/, '') : ''}`, dv: 'm3', ...vol }); }
        [...site, ...res].forEach((r) => { if (cast && /^bê tông/i.test(r.ten) && sampleRate(t)) r.tan_suat = sampleRate(t); });
        out.push(w, ...site.map((r) => ({ ma: '', ...r, loai: 'vl' })), ...res);
      });
    });
    out.forEach((r) => Object.keys(r).forEach((k) => { if (r[k] === '') delete r[k]; }));
    return out;
  }

  // plan: { '': {bd, kt, nguoi} công trình (nguoi: số người mỗi tổ), '<tên hạng mục>': {bd, kt} }
  function autoFill(rows, plan) {
    const parts = new Map();   // hạng mục -> Map(công tác -> các dòng vật liệu, có thể rỗng)
    const group = (key) => { if (!parts.has(hm)) parts.set(hm, new Map()); const g = parts.get(hm); if (!g.has(key)) g.set(key, []); return g.get(key); };
    let hm = '', work = null;
    const seq = !!(plan[''] || {}).xep;   // xep: tiến độ xếp theo trình tự thi công, không để ngày trống; dự án cũ bật bằng nút ở sheet Tiến độ
    const held = rows.filter((r) => r && r.chot).map((r) => [r, { ...r }]);   // dòng đã chốt: tính xong trả lại nguyên như cũ
    const keepHeld = () => held.forEach(([r, old]) => { Object.keys(r).forEach((k) => { if (!(k in old)) delete r[k]; }); Object.assign(r, old); });
    const cut = (plan[''] || {}).dot ? { tang: Math.round(toNum(String((plan[''] || {}).tang || '')) || 0) } : null;   // dot: tự tách đợt nghiệm thu; tang: số tầng
    const crew = toNum(String((plan[''] || {}).nguoi || '')) || 0, use = new Map();   // use: công tác -> tổng công, ca máy lớn nhất
    rows.forEach((r) => {
      if (!r) return;
      const k = kindOf(r);
      if (k === 'hm') { hm = String(r.ten || '').trim(); work = null; return; }
      if (k === 'dot') return;   // dòng đợt nghiệm thu: điền sau khi đã xếp ngày
      if (k !== 'ct' && BULLET.test(r.ten || '')) r.ten = r.ten.replace(BULLET, '');
      if (k === 'ct') { work = r; use.set(r, { cong: 0, ca: 0 }); }
      // khối lượng hao phí = định mức × khối lượng công tác: sửa khối lượng công tác thì vật liệu, nhân công, máy tính lại theo
      if (work && r.dm && k !== 'ct') { const q = toNum(r.dm), kl = toNum(work.kl || ''); if (q != null && kl != null) setAuto(r, 'kl', '_q', fmtNum(q * kl, 4)); }
      if (work && k === 'nc') use.get(work).cong += toNum(r.kl || '') || 0;
      if (work && k === 'm') use.get(work).ca = Math.max(use.get(work).ca, toNum(r.kl || '') || 0);
      if (k === 'vl' && r.ten) {
        setAuto(r, 'nhom', '_c', LABEL[guessClass(r, work)]); autoSamples(r);
        if (work && classOf(r) === 'ht') r.thuoc = work.ten; else delete r.thuoc;
      }
      if (k === 'vl' && r.ten) group(work || r).push(r);
      else if (k === 'ct' && r.ten) group(r);
      else {   // không (còn) là dòng vật liệu: bỏ những gì đã tự điền
        clearSample(r);
      }
    });
    const windowOf = (name) => {
      const own = plan[name] || {}, lim = limitOf(plan, name), p = lim.bd && lim.kt && lim.kt >= lim.bd ? lim : own.bd && own.kt ? own : plan[''] || {};
      return { p, ok: ISO.test(p.bd || '') && ISO.test(p.kt || '') && p.kt >= p.bd };
    };
    const slot = new Map(), stop = (p) => (ISO.test((plan[''] || {}).kt || '') && plan[''].kt >= p.kt ? plan[''].kt : p.kt);
    if (crew > 0) {
      const items = (groups, hm) => [...groups].map(([w, mats]) => ({ w, hm, ...(use.get(w) || { cong: 0, ca: 0 }), need: Math.max(1, ...mats.filter((m) => classOf(m) === 'ht').map((m) => toNum(m.so_ngay_nt || daysOf(m.ten)) || 0)) }));
      const same = new Map();   // theo trình tự: các hạng mục dùng chung khoảng ngày thì xếp chung một lượt
      parts.forEach((groups, name) => {
        const { p, ok } = windowOf(name); if (!ok) return;
        const key = seq ? p.bd + p.kt : name;
        if (!same.has(key)) same.set(key, { p, list: [] });
        same.get(key).list.push(...items(groups, name));
      });
      same.forEach(({ p, list }) => {
        const n = daySpan(p.bd, p.kt);
        if (seq) { arrange(list, n, Math.max(0, daySpan(p.kt, stop(p)) - 1), crew, cut); closeGaps(list, n, p.bd); } else schedule(list, n - 1, crew);
        list.forEach((x) => { x.bd = p.bd; x.stop = seq ? stop(p) : ''; slot.set(x.w, x); });
      });
    }
    parts.forEach((groups, name) => {
      const { p, ok } = windowOf(name), span = ok ? daySpan(p.bd, p.kt) - 1 : 0, byCrew = crew > 0 && ok;
      [...groups].forEach(([key, list], i) => {
        // lùi ngày lấy mẫu để ngày kết quả (lấy mẫu + số ngày nghiệm thu) không vượt ngày kết thúc
        const need = Math.max(0, ...(list.length ? list.map((m) => toNum(m.so_ngay_nt || daysOf(m.ten)) || 0) : [+daysOf(key.ten)]));
        const day = ok ? addDays(p.bd, Math.max(0, Math.min(groups.size > 1 ? Math.round((i * span) / (groups.size - 1)) : 0, span - need))) : '';
        if (byCrew && kindOf(key) === 'ct') return fillWork(key, list, slot.get(key), addDays(p.bd, slot.get(key).start), seq ? stop(p) : '');
        ['cong', '_g2', 'nguoi', '_p', 'so_ngay_tc', '_n', 'ngay_kt', '_e', 'ngay_phieu', '_y', 'gio_phieu', '_yg'].forEach((c, j, a) => { if (j % 2 && key[c]) setAuto(key, a[j - 1], c, ''); });
        list.forEach((r) => fillSample(r, day));
        if (kindOf(key) !== 'ct') return;
        // dòng tên công tác: luôn có ngày lấy mẫu + ngày, giờ nghiệm thu để lập PYC và BBNT công việc
        if (!key._w) { for (const c of ['gio_cv', 'gio_cv_kt']) if (!key[c]) key[c] = TIMES[c]; key._w = '1'; }
        const first = list.map((m) => m.ngay_lm).filter((d) => ISO.test(d || '')).sort()[0];
        const lastCv = list.map((m) => m.ngay_cv).filter((d) => ISO.test(d || '')).sort().pop();
        setAuto(key, 'ngay_lm', '_d', first || day);
        setAuto(key, 'ngay_cv', '_k', lastCv || (ISO.test(key.ngay_lm || '') ? addDays(key.ngay_lm, +daysOf(key.ten)) : ''));
      });
    });
    keepHeld();
    // tách đợt nghiệm thu: cột "Số đợt" (tự gợi ý khi bật, hoặc gõ tay ở từng công tác)
    const works = new Map(); parts.forEach((groups) => groups.forEach((list, key) => { if (kindOf(key) === 'ct') works.set(key, list); }));
    works.forEach((list, w) => {
      setAuto(w, 'tieu_chuan', '_tc', noDoc(w) ? '' : stdOf(w));
      const n = cut && !noDoc(w) && ISO.test(w.ngay_lm || '') ? Math.min(suggestDots(w, slot.get(w), cut.tang), Math.floor(countOf(w)) || Infinity) : 0;
      setAuto(w, 'so_dot', '_sd', n > 1 ? String(n) : '');
    });
    keepHeld();
    syncDots(rows);
    dotsByWork(rows).forEach((dots, w) => fillDots(w, dots, slot.get(w), works.get(w) || [], (slot.get(w) || {}).stop, cut ? cut.tang : 0));
    keepHeld();
    renumber(rows);
  }

  function derive(r) {
    const a = Date.parse(r.ngay_bd), b = Date.parse(r.ngay_kt);
    if (/^\d{4}-/.test(r.ngay_bd || '') && /^\d{4}-/.test(r.ngay_kt || '') && b >= a) r.so_ngay = String(Math.round((b - a) / 864e5) + 1 - (parseInt(r.ngay_nghi, 10) || 0));
  }

  // ---------- gộp khi 2 người cùng sửa: base = bản lưu gần nhất, mine = của tôi, theirs = của người kia ----------
  // Trả null nếu cả hai sửa cùng một chỗ (phải hỏi người dùng)
  const same = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  const sameKeys = (x, y) => Object.keys({ ...x, ...y }).every((k) => same(x[k], y[k]));
  function mergeKeys(base, mine, theirs, force) {   // force: trùng chỗ thì lấy của tôi
    const out = {};
    let got = false;
    for (const k of new Set([...Object.keys(mine), ...Object.keys(theirs)])) {
      let v = mine[k];
      if (!same(mine[k], theirs[k]) && !same(theirs[k], base[k])) { if (same(mine[k], base[k])) { v = theirs[k]; got = true; } else if (!force) return null; }
      if (v !== undefined) out[k] = v;
    }
    return { out, got };
  }
  const AUTO = [['ngay_lm', '_d'], ['ngay_cv', '_k'], ['nhom', '_c'], ['so_mau', '_s'], ['cong', '_g2'], ['nguoi', '_p'], ['so_ngay_tc', '_n'], ['ngay_kt', '_e'], ['kl', '_q'], ['thuoc', '_t'], ['ngay_phieu', '_y'], ['tieu_chuan', '_tc'], ['tan_suat', '_ts'], ['so_dot', '_sd'], ['gio_phieu', '_yg']];   // [cột, ô nhớ giá trị tự điền]
  // Nội dung thật của dòng: bỏ STT và các ngày tự điền (sẽ tính lại sau khi gộp)
  function coreOf(r, auto) {
    if (!r) return '';
    const skip = new Set(auto ? ['stt', ...(r._id ? [] : ['thuoc'])] : []);
    if (auto) { AUTO.forEach(([k, flag]) => { skip.add(flag); if (r[k] === r[flag]) skip.add(k); }); skip.add('_a'); skip.add('_dn'); Object.entries(r._a || {}).forEach(([k, v]) => { if (r[k] === v) skip.add(k); }); }
    const keys = Object.keys(r).filter((k) => !skip.has(k)).sort();
    return keys.length ? JSON.stringify(keys.map((k) => [k, r[k]])) : '';
  }
  // Trước khi gộp: bỏ dòng đợt hoàn toàn tự điền (gộp xong tính lại), để số đợt khác nhau không làm lệch dòng
  const leanRows = (rows) => { const odd = new Set([...dotsByWork(rows).values()].filter((d) => d.some((x, i) => x._i !== i + 1)).flat()); return rows.filter((r) => !(r && r.loai === 'dot' && !odd.has(r) && !r.chot && coreOf(r, true) === coreOf({ loai: 'dot', _i: r._i }, true))); };
  // So theo vị trí dòng. Chèn/xóa giữa bảng làm mọi dòng bên dưới "đổi", nên nếu người kia có sửa ở phần đó thì trả null, không gộp nhầm dòng.
  function mergeRows(base, mine, theirs, auto) {
    const n = base.length, core = (list) => list.map((r) => coreOf(r, auto)), b = core(base), m = core(mine), t = core(theirs);
    const appendOnly = (x) => x.length >= n && b.every((v, i) => v === x[i]);
    if (appendOnly(t)) return { out: [...mine, ...theirs.slice(n)], got: theirs.length > n };   // người kia chỉ thêm dòng ở cuối
    if (appendOnly(m)) return { out: [...theirs, ...mine.slice(n)], got: true };
    if (m.length !== n && t.length !== n) return null;   // cả hai cùng chèn/xóa dòng
    const out = [];
    let got = false;
    for (let i = 0; i < Math.max(m.length, t.length); i++) {
      if (m[i] === t[i] || t[i] === b[i]) { if (i < mine.length) out.push(mine[i]); }
      else if (m[i] === b[i]) { got = true; if (i < theirs.length) out.push(theirs[i]); }
      else return null;
    }
    return { out, got };
  }

  // ---------- dựng biên bản từ một dòng ----------
  function docFromRow(tpl, row, sheet, dateKey, proj, number) {
    const data = R.defaultData(tpl, proj), f = data.f;
    const name = row.ten_tt || row.ten || '';
    const work = name + (row.ly_trinh ? ' – ' + row.ly_trinh : '');
    const sample = tpl.code.startsWith('BBLM');
    const vl = sheet === 'vl';
    const day = (sample ? row.ngay_lm : vl ? row.ngay_cv : row.ngay_nt) || '', time = (sample ? row.gio_lm : vl ? row.gio_cv : row.gio_nt) || '';
    const put = (k, v) => { if (k in f && v) f[k] = v; };
    put('ngay_lap', row[dateKey]);
    put('so_to_mau', row.so_mau); put('loai_mau', name); put('ngay_co_ket_qua_nen', sample && row.ngay_cv); put('nhan_xet_khoi_luong', vl && row.kl ? `${row.kl} ${row.dv || ''}`.trim() : '');
    ['cong_viec_nghiem_thu', 'ten_cong_viec', 'doi_tuong_nghiem_thu'].forEach((k) => put(k, work));
    put('ten_vat_lieu', name); put('doi_tuong_lay_mau', work); put('vi_tri', row.ly_trinh || (sample && !row._id && row.thuoc));
    put('ngay_bat_dau', day); put('gio_bat_dau', time);
    if (/^\d{4}-/.test(day) && /^\d\d:/.test(time)) put('tg_bat_dau', `${day}T${time}`);
    if (sheet === 'vl') {
      if (data.t.danh_muc_vl) data.t.danh_muc_vl = [tpl.code === 'BBNT-VL-A' ? ['1', name, [row.nguon, row.chung_chi].filter(Boolean).join('; ')] : ['1', [name, row.nguon].filter(Boolean).join(', '), '']];
      if (data.t.mau) data.t.mau = [['1', name, row.so_mau ? `${row.so_mau} tổ mẫu` : '', row.tieu_chuan || '']];
    }
    data.m = { ten_vat_lieu: name, doi_tuong_lay_mau: work, ten_cong_viec: work, ma: row.ma, stt: row.stt, ly_trinh: row.ly_trinh, dv: row.dv, kl: row.kl, so_mau: row.so_mau, nguon: row.nguon, chung_chi: row.chung_chi, tieu_chuan: row.tieu_chuan, noi_dung: row.noi_dung, cong_tac: row.thuoc,
      ngay_lap: row[dateKey], ngay_lay_mau: row.ngay_lm, gio_lay_mau: row.gio_lm, ngay_nghiem_thu: day, gio_nghiem_thu: time };
    return { template_code: tpl.code, number, data };
  }

  // ---------- trường trộn {mã} chèn vào file Word (dữ liệu lấy khi xuất hàng loạt) ----------
  const PROJECT_FIELDS = ['Dự án', [['du_an', 'Tên dự án'], ['dia_diem', 'Địa điểm'], ['goi_thau', 'Gói thầu'], ['hang_muc', 'Hạng mục'], ['tinh_thanh', 'Tỉnh/thành'],
    ['chu_dau_tu', 'Chủ đầu tư'], ['tvqlda', 'Tư vấn QLDA'], ['tvgs', 'Tư vấn giám sát'], ['tvtk', 'Tư vấn thiết kế'], ['nttc', 'Nhà thầu thi công'], ['nttc_lien_danh', 'Nhà thầu liên danh'],
    ['don_vi_thi_nghiem', 'Đơn vị thí nghiệm'], ['hop_dong_so', 'Số hợp đồng'], ['hop_dong_ngay', 'Ngày ký hợp đồng']]];
  const NUMBER_FIELDS = [['so', 'Số biên bản'], ['ngay_lap', 'Ngày lập']];
  const TIME_FIELDS = [['tg_bat_dau', 'Thời gian bắt đầu'], ['tg_ket_thuc', 'Thời gian kết thúc']];
  const ITEM_FIELDS = [['ma', 'Mã hiệu'], ['stt', 'STT'], ['ly_trinh', 'Lý trình/cao độ'], ['dv', 'Đơn vị'], ['kl', 'Khối lượng']];
  const SIGNER_FIELDS = ['Người ký', [['ky_cdt', 'Chủ đầu tư'], ['ky_tvgs', 'Tư vấn giám sát'], ['ky_cht', 'Chỉ huy trưởng'], ['ky_kt', 'Kỹ thuật thi công'],
    ['ky_tvtk', 'Tư vấn thiết kế'], ['ky_tvqlda', 'Tư vấn QLDA'], ['ky_tn', 'Đơn vị thí nghiệm']]];
  const PARTY_NAMES = [['cdt', 'Chủ đầu tư'], ['tvqlda', 'Tư vấn QLDA'], ['tvtk', 'Tư vấn thiết kế'], ['tvgs', 'TVGS'], ['nttc', 'Nhà thầu'], ['tn', 'Thí nghiệm']];
  const REPEAT_FIELDS = ['Thành phần (dòng lặp)', PARTY_NAMES.flatMap(([k, n]) => [[`${k}_ten`, `${n}: họ tên`], [`${k}_chuc_vu`, `${n}: chức vụ`]])];
  const DATE_FIELDS = ['Ngày giờ (tách phần)', [['ngay_lap', 'Ngày lập'], ['tg_bat_dau', 'Bắt đầu'], ['tg_ket_thuc', 'Kết thúc']].flatMap(([k, n]) =>
    (k === 'ngay_lap' ? [] : [['gio', 'giờ'], ['phut', 'phút']]).concat([['ngay', 'ngày'], ['thang', 'tháng'], ['nam', 'năm']]).map(([x, m]) => [`${k}_${x}`, `${n}: ${m}`]))];
  function mergeFields(code) {
    let own = null, nt = null;
    if (code === 'MAU-NKTC') own = ['Nhật ký', [...NUMBER_FIELDS, ['cong_viec', 'Công việc trong ngày'], ['vat_lieu', 'Vật liệu'], ['nhan_cong', 'Nhân công'], ['may_thi_cong', 'Máy thi công'], ['nghiem_thu', 'Công việc nghiệm thu trong ngày']]];
    else if (WORK_DOCS.includes(code)) [own, nt] = [['Công tác', [...NUMBER_FIELDS, ['so_pyc', 'Số phiếu yêu cầu'], ['ten_cong_viec', 'Tên công việc'], ...ITEM_FIELDS, ['vat_lieu', 'Vật liệu sử dụng'],
  ['ngay_lay_mau', 'Ngày lấy mẫu'], ['tg_gui_phieu', 'Thời gian gửi phiếu yêu cầu'], ['ngay_nghiem_thu', 'Ngày nghiệm thu'], ['gio_nghiem_thu', 'Giờ nghiệm thu'], ...TIME_FIELDS, ['ngay_bd_tc', 'Ngày bắt đầu thi công'], ['ngay_kt_tc', 'Ngày thi công xong']]],
      ['Nội dung nghiệm thu', [['dot', 'Đợt nghiệm thu'], ['noi_nt', 'Địa điểm nghiệm thu'], ['kl_nt', 'Khối lượng nghiệm thu'], ['ban_ve', 'Bản vẽ số'], ['tieu_chuan', 'Tiêu chuẩn áp dụng'], ['bb_lay_mau', 'Số biên bản lấy mẫu'], ['ket_qua', 'Kết quả kiểm tra'], ['ket_luan_nt', 'Kết luận nghiệm thu'], ['kl_1', 'Ô tick: chấp thuận'], ['kl_2', 'Ô tick: không chấp thuận']]]];
    else if (code.startsWith('BBLM') || code === 'BBNT-VL-A') own = ['Mẫu vật liệu', [...NUMBER_FIELDS, ['ten_vat_lieu', 'Tên vật liệu'], ['doi_tuong_lay_mau', 'Đối tượng lấy mẫu'], ...ITEM_FIELDS, ['so_mau', 'Số lượng mẫu'], ['nguon', 'Nguồn gốc'], ['chung_chi', 'Chứng chỉ, số lô'], ['tieu_chuan', 'Tiêu chuẩn'], ['cong_tac', 'Thuộc công tác'],
      ['noi_dung', 'Nội dung lấy mẫu'], ['ngay_lay_mau', 'Ngày lấy mẫu'], ['gio_lay_mau', 'Giờ lấy mẫu'], ['ngay_nghiem_thu', 'Ngày kết quả'], ...TIME_FIELDS]];
    const rest = [SIGNER_FIELDS, REPEAT_FIELDS, DATE_FIELDS, PROJECT_FIELDS];
    if (/-CKN-/.test(code)) return [...P.FIELDS, ...rest];
    return own ? [own, ...(nt ? [nt] : []), ...rest] : rest;
  }
  const learnCodes = () => [...SHEETS.map((x) => x[0]), 'NK-CKN-01', 'BBNT-CV'].forEach((c) => mergeFields(c).forEach(([, list]) => list.forEach(([k]) => window.QLDocx.KNOWN.add(k))));

  // ---------- in hàng loạt nghiệm thu công việc: mỗi công tác ở Danh mục công tác = 1 bộ, số = STT công tác ----------
  const WORK_DOCS = ['PYC', 'BBNT-CV'];
  function workGroups(rows) {
    const out = [];
    let cur = null;
    rows.forEach((r) => {
      if (!r) return;
      const k = kindOf(r);
      if (k === 'hm') cur = null;
      else if (k === 'ct' && r.ten) out.push((cur = { w: r, mats: [], dots: [] }));
      else if (k === 'dot') { if (cur) cur.dots.push(r); }
      else if (k === 'vl' && r.ten) { if (cur) cur.mats.push(r); else out.push({ w: r, mats: [r], dots: [] }); }
    });
    return out;
  }
  // Phiếu yêu cầu: trước ngày nghiệm thu 1 ngày (tiến độ theo nhân công), không thì theo ngày lấy mẫu
  const requestDay = (w, lm, cv) => (ISO.test(w.ngay_phieu || '') ? w.ngay_phieu : ISO.test(w.ngay_kt || '') && ISO.test(cv || '') ? [w.ngay_kt, addDays(cv, -1)].sort().pop() : lm);
  // Mỗi công tác một biên bản; công tác tách đợt thì mỗi đợt một biên bản. Chỉ tick dòng đợt thì chỉ lấy các đợt đó
  const unitsOf = (g, sel) => (!g.dots.length ? [g.w] : sel && sel.size && !sel.has(g.w) && g.dots.some((d) => sel.has(d)) ? g.dots.filter((d) => sel.has(d)) : g.dots);
  const inPick = (g, sel) => !sel.size || sel.has(g.w) || g.mats.some((m) => sel.has(m)) || g.dots.some((d) => sel.has(d));
  const verdictOf = (s) => { const t = low(s); return /không|chưa/.test(t) ? 'no' : /đạt|chấp|đồng ý/.test(t) ? 'yes' : ''; };
  const BLANK = '……………………………';   // chưa có số liệu: chừa chỗ ghi tay
  const VERDICT = { yes: 'Chấp thuận nghiệm thu công việc, đồng ý cho Nhà thầu tiến hành triển khai công việc thi công xây dựng tiếp theo.', no: 'Không chấp thuận nghiệm thu, Nhà thầu sửa chữa, hoàn thiện rồi yêu cầu nghiệm thu lại.' };
  // picked: các dòng đã tick (vật liệu, công tác hoặc đợt); không tick gì = mọi công tác
  function workDocs(tpl, rows, picked, proj) {
    const sel = new Set(picked);
    return workGroups(rows).filter((g) => !noDoc(g.w) && inPick(g, sel)).flatMap((g) => unitsOf(g, sel).map((u) => {
      const w = g.w, dot = u !== w ? u : null, last = dot ? {} : g.mats.filter((m) => m.ngay_cv).sort((a, b) => String(a.ngay_cv).localeCompare(String(b.ngay_cv))).pop() || g.mats[0] || {};
      const no = u.stt, pyc = `${no}/PYC`, own = (k) => u[k] || w[k] || '';
      const cv = u.ngay_cv || last.ngay_cv, gio = u.gio_cv || last.gio_cv, gioKt = u.gio_cv_kt || last.gio_cv_kt;
      const lm = u.ngay_lm || last.ngay_lm, send = requestDay(u, lm, cv), day = tpl.code === 'PYC' ? send : cv, part = dot && !/^đợt \d+$/i.test(dot.ten || '') ? dot.ten : '', at = dot ? [dot.ten, dot.ly_trinh || w.ly_trinh].filter(Boolean).join(', ') : w.ly_trinh;
      const place = [part, u.ly_trinh || w.ly_trinh].filter(Boolean).join(', ');   // "Đợt 3" không phải địa điểm
      const row = { ten: w.ten, ly_trinh: at, ngay_nt: cv, gio_nt: gio, ngay_lap: day };
      const doc = docFromRow(tpl, row, 'td', 'ngay_lap', proj, tpl.code === 'PYC' ? pyc : `${no}/CV`), f = doc.data.f;
      f.so_pyc = pyc;   // mẫu Word riêng cần số phiếu kể cả khi biểu mẫu gốc không khai báo
      // giờ bắt đầu, kết thúc luôn là của buổi nghiệm thu (kể cả trên phiếu yêu cầu); giờ gửi phiếu ghi riêng
      for (const [k, t] of [['tg_bat_dau', gio], ['tg_ket_thuc', gioKt]]) if (ISO.test(cv || '') && /^\d\d:/.test(t || '')) f[k] = `${cv}T${t}`; else delete f[k];
      const sent = u.gio_phieu || sendTime(send, cv, gio);
      f.tg_gui_phieu = ISO.test(send || '') ? (/^\d\d:/.test(sent) ? `${send}T${sent}` : send) : '';
      const unit = u.dv || w.dv || '', kl = u.kl ? `${u.kl} ${/^\d/.test(unit) ? `(${unit})` : unit}`.trim() : '', said = verdictOf(own('ket_luan')), samples = g.mats.filter((m) => m !== w && classOf(m) === 'ht').flatMap((m) => sampleRows(m, g.dots)).filter((m) => !dot || m._dot === dot).map((m) => m.stt).filter(Boolean).join(', ');
      const from = ISO.test(u.ngay_lm || '') ? u.ngay_lm : '', to = ISO.test(u.ngay_kt || '') ? u.ngay_kt : '';
      if ('tieu_chuan_ap_dung' in f) f.tieu_chuan_ap_dung = own('tieu_chuan');
      if (tpl.code === 'BBNT-CV') doc.data.nt = { vi_tri: place, tu: from, den: to, kl, ban_ve: own('ban_ve'), mau: samples, ket_qua: own('ket_qua'), ket_luan: said };
      Object.assign(doc.data.m, { ma: w.ma, stt: no, dv: w.dv, kl: u.kl, ngay_lay_mau: lm, ngay_nghiem_thu: cv, gio_nghiem_thu: gio, vat_lieu: g.mats.filter((m) => m !== w).map((m) => m.ten).join('; '),
        dot: dot ? dot.ten : '', noi_nt: `Hiện trường công trình${place ? ', ' + place : ''}`, kl_nt: kl || BLANK, ban_ve: own('ban_ve') || BLANK, tieu_chuan: own('tieu_chuan'), bb_lay_mau: samples || BLANK, ket_qua: own('ket_qua') || BLANK, ket_luan_nt: VERDICT[said] || BLANK, kl_1: said === 'yes' ? '☒' : '☐', kl_2: said === 'no' ? '☒' : '☐', ngay_bd_tc: from, ngay_kt_tc: to });
      return { tpl, doc };
    }));
  }

  // ---------- hộp thoại Xuất ở Danh mục công tác ----------
  const EXPORTS = [['list', 'Xuất list hồ sơ nghiệm thu'], ['xd', 'Xuất biên bản nghiệm thu xây dựng'], ['ht', 'Xuất biên bản vật liệu hiện trường'],
    ['dv', 'Xuất biên bản vật liệu đầu vào'], ['nk', 'Xuất nhật ký thi công']];
  const pickGroups = (rows, picked) => { const sel = new Set(picked); return workGroups(rows).filter((g) => inPick(g, sel)); };
  const timed = (doc, day, from, to) => { if (!ISO.test(day || '')) return doc; for (const [k, t] of [['tg_bat_dau', from], ['tg_ket_thuc', to]]) if (/^\d\d:/.test(t || '')) doc.data.f[k] = `${day}T${t}`; return doc; };
  function siteDocs(tpl, rows, picked, proj) {   // vật liệu hiện trường: mỗi dòng một biên bản lấy mẫu
    const sel = new Set(picked);
    return pickGroups(rows, picked).flatMap((g) => { const units = new Set(unitsOf(g, sel)); return g.mats.filter((m) => classOf(m) === 'ht' && (!sel.size || sel.has(m) || sel.has(g.w) || g.dots.some((d) => sel.has(d)))).flatMap((m) => sampleRows(m, g.dots).filter((x) => !x._dot || sel.has(m) || units.has(x._dot))); })
      .map((m) => ({ tpl, doc: timed(docFromRow(tpl, m, 'vl', 'ngay_lm', proj, m.stt || ''), m.ngay_lm, m.gio_lm, m.gio_lm_kt) }));
  }
  // Vật liệu đầu vào: mỗi loại vật liệu một biên bản nghiệm thu + một biên bản lấy mẫu (số mẫu = 0 thì không lấy mẫu)
  const inputMats = (list) => list.filter((r) => r && r.ten && classOf(r) === 'dv');
  const matNo = (list) => new Map(inputMats(list).map((r, i) => [r, r.stt || i + 1]));
  function inputDocs(tpl, list, picked, proj) {
    const no = matNo(list), sel = new Set(picked), take = tpl.code.startsWith('BBLM');
    return inputMats(list).filter((r) => (!sel.size || sel.has(r)) && !(take && toNum(r.so_mau || '') === 0)).map((r) => {
      const doc = docFromRow(tpl, r, 'vl', take ? 'ngay_lm' : 'ngay_cv', proj, `${no.get(r)}/${take ? 'LM' : 'NT'}-VL`);
      return { tpl, doc: take ? timed(doc, r.ngay_lm, r.gio_lm, r.gio_lm_kt) : timed(doc, r.ngay_cv, r.gio_cv, r.gio_cv_kt) };
    });
  }
  const zipPairs = (...lists) => Array.from({ length: Math.max(0, ...lists.map((x) => x.length)) }, (_, i) => lists.map((x) => x[i])).flat().filter(Boolean);
  // Mục lục hồ sơ: hạng mục (I, II…) → công tác (1, 2…) → phiếu yêu cầu + biên bản
  function listHtml(rows, picked, mats, pickedMats, pileItems) {
    const esc = (s) => String(s || '').replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
    const groups = new Map(pickGroups(rows, picked).map((g) => [g.w, g]));
    const roman = (n) => [[10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']].reduce((out, [v, s]) => { while (n >= v) { out += s; n -= v; } return out; }, '');
    const red = (c, i, fixed) => (c && c !== '-' && !(fixed && i === 1) ? `<span style="color:#ff0000">${esc(c)}</span>` : esc(c));   // dữ liệu tự điền màu đỏ
    const tr = (cells, style = '') => `<tr style="${style}">${cells.map((c, i) => `<td style="text-align:${i === 1 || i === 2 ? 'left' : 'center'}${i === 2 || i === 3 ? ';white-space:nowrap' : ''}">${red(c, i, cells[0] === '-')}</td>`).join('')}</tr>`;
    let hm = '', n = 0, body = '';
    const no0 = matNo(mats || []), selM = new Set(pickedMats || []), input = inputMats(mats || []).filter((r) => !selM.size || selM.has(r));
    if (input.length) body += tr([roman(++n), 'NGHIỆM THU VẬT LIỆU ĐẦU VÀO', '', '', ''], 'font-weight:bold');
    input.forEach((r) => {
      const k = no0.get(r);
      body += tr([`VL${k}`, r.ten, '', show('d', r.ngay_cv), ''], 'font-weight:bold') + (toNum(r.so_mau || '') === 0 ? '' : tr(['-', 'Biên bản lấy mẫu vật liệu', `${k}/LM-VL`, show('d', r.ngay_lm), '']))
        + tr(['-', 'Biên bản nghiệm thu vật liệu đầu vào', `${k}/NT-VL`, show('d', r.ngay_cv), '']);
    });
    rows.forEach((r) => {
      if (!r) return;
      if (kindOf(r) === 'hm') { hm = r.ten; return; }
      const g = groups.get(r), site = g ? g.mats.filter((m) => classOf(m) === 'ht') : []; if (!g || (noDoc(r) && !site.length)) return;
      if (hm) { body += tr([roman(++n), hm, '', '', ''], 'font-weight:bold'); hm = ''; }
      body += tr([r.stt, r.ten, '', show('d', r.ngay_cv), ''], 'font-weight:bold');
      const sel = new Set(picked);
      unitsOf(g, sel).forEach((u) => {
        const dot = u !== r, no = u.stt, tail = dot ? ` – ${u.ten}` : '';
        body += site.flatMap((m) => sampleRows(m, g.dots)).filter((m) => !dot || m._dot === u).map((m) => tr(['-', `Biên bản lấy mẫu hiện trường: ${m.ten}${tail}`, m.stt, show('d', m.ngay_lm), ''])).join('');
        if (!noDoc(r)) body += tr(['-', 'Phiếu yêu cầu nghiệm thu' + tail, `${no}/PYC`, show('d', requestDay(u, u.ngay_lm, u.ngay_cv)), '']) + tr(['-', 'Biên bản nghiệm thu xây dựng' + tail, `${no}/CV`, show('d', u.ngay_cv), '']);
      });
    });
    const byPile = new Map();   // cọc khoan nhồi: mỗi cọc một mục, liệt kê các biên bản sẽ xuất
    (pileItems || []).forEach(({ tpl, doc }) => { const m = doc.data.m.so_hieu_coc; if (m) byPile.set(m, [...(byPile.get(m) || []), tr(['-', tpl.name, doc.number, show('d', String(doc.data.f.ngay_lap || '').slice(0, 10)), ''])]); });
    if (byPile.size) body += tr([roman(++n), 'CỌC KHOAN NHỒI', '', '', ''], 'font-weight:bold') + [...byPile].map(([m, list], i) => tr([i + 1, `Cọc ${m}`, '', '', ''], 'font-weight:bold') + list.join('')).join('');
    return body && `<section class="sheet"><h1>DANH MỤC CHI TIẾT BIÊN BẢN NGHIỆM THU</h1><table class="grid"><tr>${['STT', 'Tên biên bản', 'Ký hiệu', 'Ngày, tháng, năm', 'Ghi chú'].map((t) => `<th style="text-align:center">${t}</th>`).join('')}</tr>${body}</table></section>`;
  }
  // Cốt thép, ván khuôn (của từng đợt) có ngày nghiệm thu sau ngày bắt đầu đổ bê tông cùng cấu kiện, cùng hạng mục
  function castLate(rows) {
    const out = [], dots = dotsByWork(rows), list = [];
    let hm = '';
    rows.forEach((r) => { if (!r) return; const k = kindOf(r); if (k === 'hm') hm = r.ten; else if (k === 'ct' && !noDoc(r)) { const c = castOf(r); if (c && c.part) list.push({ r, hm, ...c, units: dots.get(r) || [r] }); } });
    list.filter((x) => x.type !== 'bt').forEach((x) => {
      const pours = list.filter((y) => y.type === 'bt' && y.part === x.part && y.hm === x.hm); if (!pours.length) return;
      const near = pours.sort((p, q) => Math.abs(rows.indexOf(p.r) - rows.indexOf(x.r)) - Math.abs(rows.indexOf(q.r) - rows.indexOf(x.r)))[0];
      const bad = near.units.length === x.units.length ? x.units.find((u, i) => u.ngay_cv && near.units[i].ngay_lm && u.ngay_cv > near.units[i].ngay_lm) : x.units.map((u) => u.ngay_cv).filter(Boolean).sort()[0] > near.units.map((u) => u.ngay_lm).filter(Boolean).sort()[0] ? x.units[0] : null;
      if (bad) out.push(bad);
    });
    return out;
  }
  // ---------- kiểm tra trước khi xuất: thiếu gì, ngày nào vô lý. Trả [{ text, sheet, row }], row: dòng đầu tiên cần xem ----------
  function audit(data, rows, mats, sample = {}) {
    const out = [], add = (text, sheet, list) => { if (!list) out.push({ text, sheet }); else if (list.length) out.push({ text: `${list.length} ${text}`, sheet, row: list[0] }); };
    const empty = (k) => { const v = String(data[k] || '').trim(); return !v || v === sample[k]; }, date = (d) => ISO.test(d || '');
    const idle = idleDays(rows, data.tien_do_tc || {});
    if (idle.length) add(`${idle.length} ngày trong tiến độ không có công tác nào (từ ${show('d', idle[0])}): bấm "Xếp theo trình tự" ở sheet Tiến độ.`, 'td');
    const lack = [['du_an', 'tên dự án'], ['dia_diem', 'địa điểm'], ['goi_thau', 'gói thầu'], ['chu_dau_tu', 'chủ đầu tư'], ['tvgs', 'tư vấn giám sát'], ['nttc', 'nhà thầu thi công'], ['hop_dong_so', 'số hợp đồng'], ['hop_dong_ngay', 'ngày hợp đồng'], ['don_vi_thi_nghiem', 'đơn vị thí nghiệm'], ['tinh_thanh', 'tỉnh/thành']]
      .filter(([k]) => empty(k) && !(['dia_diem', 'tinh_thanh', 'hop_dong_ngay'].includes(k) && data[k]));
    if (lack.length) add(`Thông tin còn trống hoặc còn chữ mẫu: ${lack.map((x) => x[1]).join(', ')}.`, 'thongtin');
    const people = data.nhan_su || [], fake = ((sample.nhan_su || [])[0] || {}).ho_ten;
    const noSign = [['tvgs', 'tư vấn giám sát'], ['nttc', 'nhà thầu thi công'], ['tn', 'đơn vị thí nghiệm']].filter(([p]) => !people.some((x) => x.party === p && x.ho_ten && x.ho_ten !== fake));
    if (noSign.length) add(`Chưa có người ký của ${noSign.map((x) => x[1]).join(', ')}.`, 'thongtin');
    const groups = workGroups(rows), works = groups.map((g) => g.w).filter((w) => kindOf(w) === 'ct'), docs = works.filter((w) => !noDoc(w)), site = groups.flatMap((g) => g.mats).filter((m) => classOf(m) === 'ht'), input = inputMats(mats || []);
    const units = groups.filter((g) => docs.includes(g.w)).flatMap((g) => unitsOf(g).map((u) => ({ u, w: g.w })));
    add('biên bản nghiệm thu công việc chưa ghi kết luận: ô chấp thuận để trống cho người ký.', 'vl', units.filter(({ u, w }) => !verdictOf(u.ket_luan || w.ket_luan)).map((x) => x.u));
    if (out.length && /chưa ghi kết luận/.test(out[out.length - 1].text)) out[out.length - 1].col = 'ket_luan';
    add('cốt thép, ván khuôn nghiệm thu sau khi đã bắt đầu đổ bê tông cùng cấu kiện: tách đợt nghiệm thu (nút Tách đợt).', 'vl', castLate(rows));
    add('phiếu yêu cầu gửi trước giờ nghiệm thu quá 24 giờ.', 'vl', units.filter(({ u }) => date(u.ngay_phieu) && date(u.ngay_cv) && u.gio_phieu && u.gio_cv && Date.parse(`${u.ngay_cv}T${u.gio_cv}Z`) - Date.parse(`${u.ngay_phieu}T${u.gio_phieu}Z`) > 864e5).map((x) => x.u));
    add('công tác chưa có khối lượng.', 'vl', works.filter((w) => !(toNum(w.kl || '') > 0)));
    add('công tác chưa có ngày nghiệm thu.', 'vl', docs.filter((w) => !date(w.ngay_cv)));
    add('công tác nghiệm thu trước khi thi công xong.', 'vl', docs.filter((w) => date(w.ngay_cv) && w.ngay_cv < (date(w.ngay_kt) ? w.ngay_kt : w.ngay_lm || '')));
    add('phiếu yêu cầu ghi ngày sau ngày nghiệm thu.', 'vl', docs.filter((w) => date(w.ngay_phieu) && date(w.ngay_cv) && w.ngay_phieu > w.ngay_cv));
    add('công tác nghiệm thu trước khi có kết quả mẫu hiện trường.', 'vl', groups.filter((g) => docs.includes(g.w) && g.mats.some((m) => classOf(m) === 'ht' && date(m.ngay_cv) && date(g.w.ngay_cv) && m.ngay_cv > g.w.ngay_cv)).map((g) => g.w));
    if (+((data.tien_do_tc || {})[''] || {}).nguoi > 0) add('công tác không có nhân công trong dự toán, số ngày thi công đang tính theo ca máy hoặc tạm tính.', 'vl', works.filter((w) => !toNum(w.cong || '') && !noDoc(w) && !fixed(w, 'so_ngay_tc', '_n')));
    add('mẫu bê tông, vữa chưa có số tổ mẫu.', 'vlht', site.filter((m) => /^(bê tông|vữa)/.test(low(m.ten)) && !m.so_mau));
    add('vật liệu đầu vào chưa ghi nguồn gốc, nhà sản xuất.', 'vldv', input.filter((r) => !r.nguon));
    add('vật liệu đầu vào chưa có tiêu chuẩn.', 'vldv', input.filter((r) => !r.tieu_chuan));
    add('vật liệu đầu vào chưa có số tổ mẫu (không cần thí nghiệm thì ghi 0).', 'vldv', input.filter((r) => !r.so_mau));
    const first = new Map(); let w = null;
    rows.forEach((r) => { if (!r) return; const k = kindOf(r); if (k === 'hm') w = null; else if (k === 'ct') w = r; else if (k === 'vl' && w && date(w.ngay_lm)) { const id = matKey(r); if (!first.has(id) || w.ngay_lm < first.get(id)) first.set(id, w.ngay_lm); } });
    add('vật liệu nghiệm thu sau ngày bắt đầu sử dụng.', 'vldv', input.filter((r) => date(r.ngay_cv) && first.has(matKey(r)) && r.ngay_cv > first.get(matKey(r))));
    add('vật liệu nghiệm thu khi chưa đủ số ngày chờ kết quả thí nghiệm.', 'vldv', input.filter((r) => toNum(r.so_mau || '') > 0 && date(r.ngay_cv) && date(r.ngay_lm) && addDays(r.ngay_lm, toNum(r.so_ngay_nt || '') || 0) > r.ngay_cv));
    return out;
  }

  // ---------- định mức TT 38/2026/TT-BXD: hao phí vật liệu, nhân công, máy cho nhật ký ----------
  let norms = null;   // chỉ tải khi xuất nhật ký (file ~5 MB, máy chủ nén còn ~0,4 MB)
  const loadNorms = () => norms || (norms = fetch('/data/dinh-muc-tt38.json')
    .then((r) => { if (!r.ok) throw new Error(); return r.json(); })
    .then((d) => ({ res: d.res, items: new Map(d.items.map((x) => [x[0].toUpperCase(), x])) }))
    .catch(() => { norms = null; throw new Error('Không tải được định mức TT38, hãy thử lại.'); }));
  const normCode = (ma) => String(ma || '').toUpperCase().replace(/\s/g, '').replace(/^([A-Z]{2})\.?(?=\d)/, '$1.');
  // "100m3" -> [100, "m3"]; "m³" -> [1, "m3"]
  function unitOf(u) {
    const s = String(u || '').normalize('NFC').toLowerCase().replace(/\s/g, '').replace(/³/g, '3').replace(/²/g, '2');
    const m = /^(\d+(?:\.\d{3})*(?:,\d+)?)(.+)$/.exec(s);
    return m ? [toNum(m[1]) || 1, m[2]] : [1, s];
  }
  // Tổng hao phí của một công tác = khối lượng (quy về đơn vị định mức) × định mức; bỏ các dòng tính theo %
  function usageOf(w, db) {
    const it = db && db.items.get(normCode(w.ma)), kl = toNum(w.kl || '');
    if (!it) return { why: 'không có mã trong TT38' };
    if (!(kl > 0)) return { why: 'chưa có khối lượng' };
    const [rf, ru] = unitOf(w.dv), [nf, nu] = unitOf(it[2]);
    const head = (u) => low(u).replace(/^[\d.,]+\s*/, '').replace(/³/g, '3').replace(/²/g, '2').split(/[\s/(]/)[0];   // "1m khoan", "100m3/1km": so phần đơn vị chính
    if (ru && ru !== nu && head(w.dv) !== head(it[2])) return { why: `đơn vị ${w.dv} khác đơn vị định mức ${it[2]}` };
    const qty = ru ? (kl * rf) / nf : kl;   // bỏ trống đơn vị: coi khối lượng đã theo đơn vị định mức
    return { list: ['vat_lieu', 'nhan_cong', 'may_thi_cong'].flatMap((kind, i) => it[3 + i].map(([code, dm]) => {
      const [name, unit] = db.res[code] || [code, ''];
      return { kind, code, name, unit, total: qty * dm };
    })).filter((x) => x.unit !== '%') };
  }
  const amount = (x) => x.toLocaleString('vi-VN', x < 1 ? { maximumSignificantDigits: 2 } : { maximumFractionDigits: 2 });
  // Gộp hao phí trong một ngày theo mã; nhân công làm tròn lên thành người, máy thành số máy
  // "Nhân công bậc 3,0/7 - Nhóm 1" -> "Nhân công"; "Máy đào một gầu, bánh xích - dung tích gầu: 0,80 m3" -> "Máy đào một gầu, bánh xích"
  function shortName(kind, name) {
    const s = String(name || '').replace(BULLET, '').trim();
    if (kind === 'nhan_cong') return /^nhân công/i.test(s) ? 'Nhân công' : s.replace(/\s*:\s*/g, ' ');
    return s.replace(/\s*[-–,(]\s*(dung tích|công suất|sức nâng|sức kéo|trọng lượng|trọng tải|tải trọng|năng suất|lực |chiều|đường kính|khối lượng|áp lực|tốc độ|lưu lượng|mô ?men|cường độ|quả búa).*$/i, '').replace(/\s*:\s*/g, ' ').trim() || s;
  }
  function dayText(list) {
    const sum = new Map();
    list.forEach((x) => { const s = sum.get(x.code); if (s) s.total += x.total; else sum.set(x.code, { ...x }); });
    const text = (kind, fmt) => [...sum.values()].filter((x) => x.kind === kind && x.total > 0).map((x) => `${x.name}: ${fmt(x)}`).join('; ');
    const whole = (n) => Math.ceil(n - 1e-9);
    // nhân công cộng hết rồi mới làm tròn thành người; máy làm tròn từng máy rồi mới gộp tên
    const count = (kind, unit) => { const m = new Map(); [...sum.values()].forEach((x) => { if (x.kind === kind && x.total > 0) { const n = shortName(kind, x.name); m.set(n, (m.get(n) || 0) + (kind === 'nhan_cong' ? x.total : whole(x.total))); } }); return [...m].map(([n, v]) => `${n}: ${whole(v)} ${unit}`).join('; '); };
    return { vat_lieu: text('vat_lieu', (x) => `${amount(x.total)} ${x.unit}`), nhan_cong: count('nhan_cong', 'người'), may_thi_cong: count('may_thi_cong', 'máy') };
  }

  // Hao phí của từng công tác lấy từ chính dự toán (dòng vật liệu, nhân công, máy nằm dưới công tác ở Danh mục công tác)
  function ownUsage(rows) {
    const out = new Map(), KIND = { vl: 'vat_lieu', nc: 'nhan_cong', m: 'may_thi_cong' };
    let w = null;
    rows.forEach((r) => {
      if (!r) return;
      const k = kindOf(r);
      if (k === 'hm') w = null; else if (k === 'ct') w = r;
      const total = KIND[k] && w && r.ten ? toNum(r.kl || '') : 0;
      if (!(total > 0) || (k === 'vl' && classOf(r) === 'kn')) return;
      if (!out.has(w)) out.set(w, []);
      out.get(w).push({ kind: KIND[k], code: (r.ma || '') + '|' + low(r.ten), name: r.ten, unit: r.dv || '', total });
    });
    return out;
  }
  const endOf = (w) => w.ngay_kt || w.ngay_cv;   // ngày thi công xong; dữ liệu cũ chưa có thì tới ngày nghiệm thu
  // có công tác chưa có hao phí trong dự toán thì mới cần tải định mức TT38
  const needNorms = (rows, picked) => { const own = ownUsage(rows); return pickGroups(rows, picked).some((g) => kindOf(g.w) === 'ct' && !own.has(g.w) && !/^tt$/i.test(g.w.ma || 'tt')); };

  // Nhật ký: mỗi ngày một bộ, từ ngày bắt đầu đến ngày kết thúc tiến độ (chưa đặt thì theo ngày của công tác)
  function diaryDocs(rows, picked, proj, db, mats) {
    const groups = pickGroups(rows, picked), works = groups.map((g) => g.w), plan = (proj.data.tien_do_tc || {})[''] || {};
    const own = ownUsage(rows), days = works.flatMap((r) => [r.ngay_lm, r.ngay_kt, r.ngay_cv]).filter((d) => ISO.test(d || '')).sort();
    const from = ISO.test(plan.bd || '') ? plan.bd : days[0], to = ISO.test(plan.kt || '') ? plan.kt : days[days.length - 1];
    const dots = new Map(groups.map((g) => [g.w, g.dots])), within = (u, d) => u.ngay_lm <= d && d <= (endOf(u) || u.ngay_lm), units = (r) => (dots.get(r) || []).filter((u) => ISO.test(u.ngay_lm || ''));
    const site = groups.flatMap((g) => g.mats.filter((m) => m !== g.w && classOf(m) === 'ht').flatMap((m) => sampleRows(m, g.dots))), inputs = inputMats(mats || []);
    const out = [], missing = [], daily = new Map();   // daily: công tác -> hao phí mỗi ngày (chia đều số ngày thi công)
    works.filter((r) => kindOf(r) === 'ct' && !/^(khấu hao|thuê )/.test(low(r.ten))).forEach((w) => {
      const u = own.has(w) ? { list: own.get(w) } : usageOf(w, db), days = units(w).length ? units(w).reduce((t, x) => t + Math.max(1, daySpan(x.ngay_lm, endOf(x) || x.ngay_lm)), 0) : ISO.test(w.ngay_lm || '') && ISO.test(endOf(w) || '') ? daySpan(w.ngay_lm, endOf(w)) : 0;
      if (!u.list) missing.push(`${w.stt || ''}. ${w.ma || '(không mã)'}: ${u.why}`);
      else if (days > 0) daily.set(w, u.list.map((x) => ({ ...x, total: x.total / days })));
      else missing.push(`${w.stt || ''}. ${w.ma}: chưa có ngày thi công`);
    });
    for (let d = from; d && to && d <= to && out.length < 731; d = addDays(d, 1)) {
      const on = works.filter((r) => (units(r).length ? units(r).some((u) => within(u, d)) : r.ngay_lm <= d && d <= endOf(r)) && !/^(khấu hao|thuê )/.test(low(r.ten)));
      const taken = (list, title) => list.filter((r) => r.ngay_lm === d).map((r) => `${title}: ${r.ten}${r._dot ? ` – ${r._dot.ten}` : ''}${r.so_mau ? ` (${r.so_mau} tổ mẫu)` : ''}`);
      const checked = [...taken(site, 'Lấy mẫu hiện trường'), ...taken(inputs, 'Lấy mẫu vật liệu đầu vào'), ...inputs.filter((r) => r.ngay_cv === d).map((r) => 'Nghiệm thu vật liệu: ' + r.ten), ...works.filter((r) => !noDoc(r)).flatMap((r) => (units(r).length ? units(r).filter((u) => u.ngay_cv === d).map((u) => `${r.ten} – ${u.ten}`) : r.ngay_cv === d ? [r.ten] : []))];
      const f = { ngay_lap: d, cong_viec: on.map((r) => { const u = units(r).filter((x) => within(x, d)); return r.ten + (u.length ? ` – ${u.map((x) => x.ten).join(', ')}` : ''); }).join('; '), nghiem_thu: checked.join('; '), ...dayText(on.flatMap((w) => daily.get(w) || [])) };
      out.push({ tpl: { code: 'MAU-NKTC' }, doc: { number: String(out.length + 1), data: { f, t: {}, parties: {} } } });
    }
    return { items: out, missing };
  }

  const LIVE = new Map();   // dự án -> hàm dừng lưu của trang cũ còn đang chờ thử lại (mất mạng rồi chuyển trang)
  const stopSaving = () => { LIVE.forEach((stop) => stop()); LIVE.clear(); };
  // ---------- trang bảng tính ----------
  async function page(ctx, proj) {
    const { h, api, toast, fail, CAT, root, slug, ME, sampleProject, acctMenu } = ctx;
    H = h;
    const canEdit = ctx.canWrite, owner = ctx.canWrite;
    const templates = CAT.templates.filter((t) => t.kind !== 'chi_muc_danh_muc');
    const saved = proj.data.bang || {};
    const bang = { v: saved.v || 0, tiendo: saved.tiendo || [], vatlieu: saved.vatlieu || [], vldv: saved.vldv || [], coc: saved.coc || [], links: saved.links || JSON.parse(JSON.stringify(DEFAULT_LINKS)) };
    // Dữ liệu cũ: 2 cột "nghiệm thu vật liệu" đã bỏ, chuyển sang cột "Nghiệm thu CV"
    bang.vatlieu.forEach((r) => { if (r) for (const k of ['ngay', 'gio']) { if (r[k + '_nt'] && !r[k + '_cv']) r[k + '_cv'] = r[k + '_nt']; delete r[k + '_nt']; } });
    Object.values(bang.links).forEach((l) => { if (l.vl === 'ngay_nt') l.vl = 'ngay_cv'; });
    const draft = !!proj.draft;   // chưa đặt tên: chỉ giữ trên trình duyệt cho tới khi bấm Lưu
    let current = localStorage.getItem('sheet:' + proj.id) || (draft ? 'vl' : 'td');
    const hiddenSheet = (k) => HIDDEN.includes(k) || (PILE_SHEETS.includes(k) && !proj.data.coc_nhoi);
    if (hiddenSheet(current)) current = 'vl';   // đang nhớ sheet đã ẩn thì về Danh mục công tác
    let saveBtn = null;
    // Bản lưu tạm trên máy: ghi trước mỗi lần gửi lên máy chủ, gửi xong thì xóa. Mất mạng, tắt máy, đóng tab thì lần mở sau tự khôi phục
    const PEND = 'qlcl_pending:' + proj.id, uid = (ME && !ME.guest && ME.id) || '', keepable = canEdit && !draft && !!uid;
    let kept = false, closed = false, lastErr = '';
    const readLocal = () => { try { const x = JSON.parse(localStorage.getItem(PEND) || 'null'); return x && x.uid === uid && x.bang ? x : null; } catch (e) { return null; } };
    const dropLocal = () => { kept = false; try { localStorage.removeItem(PEND); } catch (e) { /* bị chặn */ } };
    function keepLocal() {
      if (!keepable || closed || !(dirty || infoDirty)) return;
      const put = () => localStorage.setItem(PEND, JSON.stringify({ uid, at: Date.now(), v: bang.v, iv: proj.data._iv || 0, bang, info: infoOf(proj.data) }));
      try { put(); kept = true; } catch (e) { try { localStorage.removeItem('qlcl_snap'); put(); kept = true; } catch (x) { /* trình duyệt chặn hoặc hết chỗ */ } }
    }
    if (LIVE.has(proj.id)) { LIVE.get(proj.id)(); LIVE.delete(proj.id); }
    let dirty = false, timer = null, chain = Promise.resolve(), blocked = false, infoDirty = false;

    const badgeTxt = h('small', {}, draft ? 'Chưa lưu' : canEdit ? 'Đã lưu' : 'Chỉ đọc');
    const badge = h('span', { class: 'xl-cloud ' + (draft ? 'saving' : 'saved'), role: 'status', title: badgeTxt.textContent }, ico(IC.cloud), badgeTxt);
    const setBadge = (cls, txt) => { badge.className = 'xl-cloud ' + cls; badgeTxt.textContent = txt; badge.title = txt; };
    let draftDirty = false;
    const keepDraft = () => { clearTimeout(timer); if (draftDirty) { draftDirty = false; ctx.saveDraft(proj); } };
    const onHide = () => { if (document.hidden) { if (draft) keepDraft(); else if (canEdit) { if (grid) grid.flush(); keepLocal(); save(); } } };
    const onLeave = () => { if (draft) keepDraft(); else { if (grid) grid.flush(); keepLocal(); } };   // chuyển ứng dụng / khóa màn hình: lưu ngay
    function changed(info) {
      if (info) stale(...Object.keys(DOC_SHEETS));   // thông tin đổi: biên bản dựng từ mẫu phải dựng lại
      if (draft) {   // gom các lần gõ liên tiếp: ghi cả dự án vào trình duyệt sau mỗi phím làm khựng máy yếu
        proj.data.bang = bang; draftDirty = true; clearTimeout(timer); timer = setTimeout(keepDraft, 400);
        if (saveBtn) saveBtn.classList.add('need');
        return;
      }
      if (info) infoDirty = true; else dirty = true;
      setBadge('saving', 'Chờ lưu…'); clearTimeout(timer); timer = setTimeout(save, 1200);
    }
    // ----- 2 người cùng sửa: tự gộp nếu sửa khác chỗ, trùng chỗ thì hỏi -----
    const infoOf = (d) => { const { bang: _b, _iv, ...x } = d; return x; };
    let base = '', baseInfo = '', askAgain = null;   // bản lưu gần nhất mà máy này biết
    async function resync(force) {   // force: bảng nào trùng chỗ thì giữ nguyên bảng của tôi, phần còn lại vẫn gộp
      if (grid) grid.flush();
      const now = await api('GET', `/projects/${proj.id}`), t = now.data.bang || {}, theirs = { tiendo: t.tiendo || [], vatlieu: t.vatlieu || [], links: t.links || {}, vldv: t.vldv || [], coc: t.coc || [] };
      let got = false;
      renumber(theirs.vatlieu); autoFill(theirs.vatlieu, now.data.tien_do_tc || {}); syncMaterials(theirs.vatlieu, theirs.vldv, now.data.tien_do_tc || {}); P.fill(theirs.coc, P.common(now.data));
      const b = JSON.parse(base), rowsOf = (k, auto) => { const L = k === 'vatlieu' ? leanRows : (x) => x; return mergeRows(L(b[k] || []), L(bang[k]), L(theirs[k]), auto) || (force ? { out: [...bang[k]], got: false } : null); };
      const td = rowsOf('tiendo'), vl = rowsOf('vatlieu', true), dv = rowsOf('vldv', true), coc = rowsOf('coc', true);
      const links = mergeKeys(b.links, bang.links, theirs.links, force), info = mergeKeys(JSON.parse(baseInfo), infoOf(proj.data), infoOf(now.data), force);
      if (!td || !vl || !dv || !coc || !links || !info) return false;
      bang.tiendo.splice(0, bang.tiendo.length, ...td.out); vl.out.forEach((r) => { if (r) delete r._dn; }); bang.vatlieu.splice(0, bang.vatlieu.length, ...vl.out); bang.vldv.splice(0, bang.vldv.length, ...dv.out); bang.coc.splice(0, bang.coc.length, ...coc.out);
      const put = (to, from) => { Object.keys(to).forEach((k) => { if (!(k in from) && k !== 'bang' && k !== '_iv') delete to[k]; }); Object.assign(to, from); };
      put(bang.links, links.out); put(proj.data, info.out); proj.name = now.name;
      recalc();
      got = td.got || vl.got || dv.got || coc.got || links.got || info.got;
      if (links.got) stale('thietlap');
      if (info.got) { stale(...Object.keys(DOC_SHEETS)); provSel.value = proj.data.tinh_thanh || ''; syncPile(); }
      bang.v = t.v || 0; proj.data._iv = now.data._iv || 0;
      base = JSON.stringify(theirs); baseInfo = JSON.stringify(infoOf(now.data));
      dirty = true; infoDirty = !sameKeys(infoOf(proj.data), infoOf(now.data));
      if (got && pageEl && pageEl.isConnected) {
        if (grid) grid.refresh(); else if (['td', 'thongtin', 'thietlap'].includes(current)) draw();
        toast('Người khác vừa sửa dự án này: đã gộp thay đổi của hai bên.');
      }
      return true;
    }
    function askConflict() {
      setBadge('fail', 'Trùng chỗ sửa với người khác: bấm Lưu để chọn');
      askAgain = askConflict;
      if (!pageEl || !pageEl.isConnected || document.querySelector('dialog.conflict-dlg')) return;
      const go = (fn) => async () => { d.close(); try { await fn(); } catch (e) { fail(e); } };
      const d = h('dialog', { class: 'xl-dialog name-dlg conflict-dlg' }, h('h3', {}, 'Hai người sửa cùng một chỗ'),
        h('p', {}, 'Người khác vừa lưu dự án này và trùng chỗ bạn đang sửa, nên không tự gộp được. Nếu ghi đè, bảng bị trùng sẽ lấy theo bản của bạn.'),
        h('div', { class: 'bar' }, h('button', { type: 'button', class: 'btn', on: { click: go(async () => { await resync(true); blocked = false; askAgain = null; await save(); }) } }, 'Giữ bản của tôi và ghi đè'),
          h('button', { type: 'button', class: 'btn alt', on: { click: go(async () => { dirty = infoDirty = false; dropLocal(); location.reload(); }) } }, 'Tải bản mới nhất (bỏ thay đổi của tôi)'),
          h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Để sau')));
      d.addEventListener('close', () => d.remove());
      document.body.append(d); d.showModal();
    }
    function save() {
      clearTimeout(timer);
      if (draft) return chain;
      const push = async (tries) => {
        if (closed) return;
        keepLocal();
        if (blocked || (!dirty && !infoDirty)) return;
        const doBang = dirty, doInfo = infoDirty;
        dirty = infoDirty = false; setBadge('saving', 'Đang lưu…');
        try {
          if (doBang) { const sent = JSON.stringify(bang); bang.v = (await api('PUT', `/projects/${proj.id}/sheets`, { version: bang.v, bang })).version; base = sent; }
          if (doInfo) { const sent = JSON.stringify(infoOf(proj.data)); const { bang: _b, ...info } = proj.data; const r = await api('PUT', `/projects/${proj.id}`, { name: proj.name, data: info, version: proj.data._iv || 0, lite: true }); if (r && r.data) proj.data._iv = r.data._iv; baseInfo = sent; }   // bảng tính lưu riêng, không gửi kèm
          lastErr = '';
          if (!dirty && !infoDirty) { if (kept) dropLocal(); }
          if (!dirty && !infoDirty) setBadge('saved', 'Đã lưu ' + new Date().toLocaleTimeString('vi-VN'));
        } catch (e) {
          dirty = dirty || doBang; infoDirty = infoDirty || doInfo;
          let err = e;
          if (e.status === 409) {
            try { if (tries < 3 && await resync()) return push(tries + 1); blocked = true; return askConflict(); }
            catch (x) { err = x; }   // không tải được bản mới: thử lại sau như lỗi mạng
          }
          if (err.body && err.body.code === 'device') return setBadge('fail', 'Máy này đang tạm ngắt, chưa lưu');   // đợi người dùng bấm "Dùng tiếp" hoặc sửa tiếp
          if (closed) return;
          setBadge('fail', kept ? 'Chưa lưu được lên máy chủ, đang giữ tạm trên máy này' : 'Chưa lưu được'); clearTimeout(timer); timer = setTimeout(save, 5000);
          if (lastErr !== err.message) { lastErr = err.message; toast(`${err.message}${kept ? ' Phần vừa sửa được giữ tạm trên máy này và tự gửi lại khi có mạng.' : ''}`, true); }   // báo một lần, không lặp lại mỗi 5 giây
        }
      };
      chain = chain.then(() => push(0));
      return chain;
    }
    function askName(title, value) {
      return new Promise((done) => {
        let out = '';
        const input = h('input', { type: 'text', value, maxlength: 200, placeholder: 'Ví dụ: Trung tâm hành chính TP. Đà Nẵng', 'aria-label': 'Tên dự án' });
        const d = h('dialog', { class: 'xl-dialog name-dlg' }, h('form', { on: { submit: (e) => { e.preventDefault(); out = input.value.trim(); if (!out) return input.focus(); d.close(); } } },
          h('h3', {}, title), h('div', { class: 'fld' }, h('label', {}, 'Tên dự án'), input),
          h('div', { class: 'bar' }, h('span', { class: 'grow' }), h('button', { type: 'button', class: 'btn alt', on: { click: () => { out = ''; d.close(); } } }, 'Hủy'), h('button', { type: 'submit', class: 'btn' }, 'Lưu'))));
        d.addEventListener('close', () => { d.remove(); done(out); });
        document.body.append(d); d.showModal(); input.focus(); input.select();
      });
    }
    // Lưu lần đầu: đặt tên rồi tạo dự án kèm toàn bộ dữ liệu trong 1 lệnh
    let creating = false;
    async function saveNew() {
      if (creating) return;
      creating = true;
      const name = await askName('Lưu dự án', proj.data.du_an || '');
      if (!name) { creating = false; return; }
      try {
        const data = { ...proj.data, du_an: proj.data.du_an || name, bang: { ...bang, v: 0 } };
        const p = await api('POST', '/projects', { name, data });
        clearTimeout(timer); draftDirty = false; ctx.clearDraft();
        try { localStorage.setItem('sheet:' + p.id, current); } catch (e) { /* bỏ qua */ }
        location.hash = `#/p/${p.id}/sheet`; toast('Đã lưu dự án.');
      } catch (e) { fail(e); }
      creating = false;
    }
    const onUnload = (e) => { if (dirty || infoDirty) { e.preventDefault(); e.returnValue = ''; } };
    window.addEventListener('beforeunload', onUnload);
    window.addEventListener('ql-resume', save); window.addEventListener('pagehide', onLeave); document.addEventListener('visibilitychange', onHide);

    const stage = h('div', { class: 'xl-stage' });
    const tabs = h('nav', { class: 'xl-tabs', role: 'tablist' });
    const planOf = () => proj.data.tien_do_tc || {};
    // Tính lại toàn bộ dữ liệu tự điền: STT, ngày, phân loại, rồi cộng dồn vật liệu đầu vào
    const recalc = () => { renumber(bang.vatlieu); autoFill(bang.vatlieu, planOf()); syncMaterials(bang.vatlieu, bang.vldv, planOf()); P.fill(bang.coc, P.common(proj.data)); };
    // Vật liệu đầu vào được chọn để xuất: tick ở sheet VL đầu vào; không có thì theo các dòng đã tick ở Danh mục công tác
    const pickedMats = (picked) => {
      const p = panes.get('vldv'), own = p && p.grid ? p.grid.selected() : [];
      if (own.length || !picked.length) return own;
      const keys = new Set(workGroups(bang.vatlieu).filter((g) => picked.includes(g.w)).flatMap((g) => g.mats).concat(picked).map(matKey));
      return bang.vldv.filter((r) => keys.has(matKey(r)));
    };
    // Chuyển vật liệu sang nhóm khác. Ở sheet cộng dồn thì đổi mọi dòng cùng tên ở Danh mục công tác
    function moveClass(list, c) {
      list.filter((r) => !r.chot).forEach((r) => {
        if (r._id) {
          const from = r._id.split('|').pop(), key = r._id.slice(0, -from.length - 1);
          bang.vatlieu.forEach((x) => { if (x && !x.chot && kindOf(x) === 'vl' && classOf(x) === from && matKey(x) === key) x.nhom = LABEL[c]; });
          if (c !== 'ht' && !bang.vldv.some((x) => x._id === `${key}|${c}`)) r._id = `${key}|${c}`;
        }
        r.nhom = LABEL[c];
      });
      recalc(); changed();
    }
    let grid = null, active = null;
    // Sheet đã mở được giữ nguyên (chỉ ẩn/hiện) để chuyển qua lại không phải dựng và tải lại
    const panes = new Map();   // khóa sheet -> { el, grid, flush, sig, stale }
    const stale = (...keys) => panes.forEach((p, id) => { if (keys.includes(id.split(':')[0])) p.stale = true; });
    const sub = {};   // mẫu đang chọn của sheet có nhiều mẫu
    let tplList = null;   // danh sách file mẫu của dự án: chỉ tải 1 lần, tải lại sau khi có thay đổi
    const listTemplates = () => tplList || (tplList = api('GET', `/projects/${proj.id}/templates`).catch((e) => { tplList = null; throw e; }));
    const tplChanged = (...keys) => { tplList = null; stale(...keys); };

    function build(id) {
      const [key, code] = id.split(':');
      let p = panes.get(id);
      if (p && !p.stale) return p;
      if (p) { if (p.grid) p.grid.destroy(); if (p.destroy) p.destroy(); p.el.remove(); }
      p = { el: h('div', { class: 'xl-pane off' }), stale: key === 'thongtin' || key === 'td' };   // Thông tin nhẹ: luôn dựng mới
      if (key === 'td') p.el.append(ganttSheet());
      else if (COLS[key]) { p.grid = makeGrid(key); p.sig = p.grid.sig(); p.el.append(key === 'coc' ? pileSheet(p) : p.grid.el); }
      else if (DOC_SHEETS[key]) p.el.append(docSheet(key, p, code));
      else p.el.append(key === 'thongtin' ? infoSheet() : linkSheet(p));
      panes.set(id, p); stage.append(p.el);
      return p;
    }

    function draw() {
      if (active) {
        if (active.grid) { active.grid.flush(); active.sig = active.grid.sig(); }
        if (active.flush) active.flush();
        active.el.classList.add('off');
      }
      closeMenu();
      tabs.replaceChildren(...SHEETS.filter(([k]) => !hiddenSheet(k)).map(([k, l, tip]) => h('button', { type: 'button', role: 'tab', title: tip || null, 'aria-selected': String(k === current), class: [DOC_SHEETS[k] ? 'doc' : '', k === current ? 'on' : ''].filter(Boolean).join(' '), on: { click: () => { if (k === current) return; current = k; try { localStorage.setItem('sheet:' + proj.id, k); } catch (e) { /* bỏ qua */ } draw(); } } }, l)));
      active = build(SUB_DOCS[current] ? `${current}:${sub[current] || SUB_DOCS[current][0][0]}` : current);
      grid = active.grid || null;
      active.el.classList.remove('off');
      if (active.onShow) active.onShow();
      if (grid) {
        if (active.sig !== grid.sig()) grid.refresh();   // dữ liệu bị đổi khi đang ẩn (nhập Excel cả 2 sheet)
        setTimeout(grid.focus);
      }
      syncFmt();
    }

    // File .doc đổi sang .docx có thể mất vài thành phần: báo để người dùng kiểm tra
    const warnLost = (doc) => { if (doc.lost.length) alert(`Đã chuyển sang .docx, nhưng không giữ được: ${doc.lost.join(', ')}.\nNếu cần giữ, hãy mở bằng Word, Lưu thành .docx rồi tải lại.`); };

    // ----- Biên bản Word: xem & sửa -----
    let docSaving = Promise.resolve();
    function docSheet(key, pane, subCode) {
      const code = subCode || DOC_SHEETS[key], label = SHEETS.find((x) => x[0] === key)[1], tpl = templates.find((t) => t.code === code);
      const url = `/projects/${proj.id}/templates/${code}`, D = window.QLDocx;
      const bar = h('div', { class: 'dx-bar' }), body = h('div', {}), state = h('span', { class: 'muted small', role: 'status' });
      let ed = null, name = '', timer = null, pending = false, saved = false;
      let preview = false, at = 0, total = 0, seq = 0;   // chế độ xem trước kết quả trộn: bản ghi đang xem / tổng số
      const put = async (blob) => {
        if (blob.size > 2e6) throw new Error('File mẫu tối đa 2 MB.');
        await api('PUT', url, { name, content: D.toB64(await blob.arrayBuffer()) });
        tplChanged('thietlap');
      };
      const flush = () => {
        clearTimeout(timer);
        if (!pending) return docSaving;
        pending = false;
        const editorNow = ed;
        docSaving = docSaving.then(async () => {
          try { await put(await editorNow.save()); if (!saved) { saved = true; drawBar(); } if (!pending) state.textContent = 'Đã lưu'; }
          catch (e) { pending = true; state.textContent = 'Chưa lưu được'; fail(e); }
        });
        return docSaving;
      };
      const button = (text, fn, cls) => h('button', { type: 'button', class: 'btn sm ' + (cls || 'alt'), on: { click: fn } }, text);
      const pick = () => {
        const input = h('input', { type: 'file', accept: '.doc,.docx', on: { change: async () => {
          const file = input.files[0];
          if (!file) return;
          try {
            const doc = await readWord(file), buf = doc.buf;   // .doc được đổi sang .docx ngay tại đây
            await D.editor(buf, false);   // kiểm tra đọc được trước khi lưu
            await flush(); name = doc.name; await put(new Blob([buf])); await show(buf); warnLost(doc);
          } catch (e) { fail(e); }
        } } });
        input.click();
      };
      // ----- xem trước: trộn dữ liệu thật vào mẫu đang mở, đúng như khi xuất hàng loạt; tắt đi thì về bản có công thức {…} -----
      async function previewItems() {
        const picked = build('vl').grid.selected(), rows = bang.vatlieu;
        recalc();
        if (key === 'm_coc') return P.docs([code], bang.coc, build('coc').grid.selected(), proj, templates, R, { blank: true });
        if (code === 'MAU-NKTC') return diaryDocs(rows, picked, proj, needNorms(rows, picked) ? await loadNorms() : null, bang.vldv).items;
        return WORK_DOCS.includes(code) ? workDocs(tpl, rows, picked, proj) : code === 'BBLM-BT' ? siteDocs(tpl, rows, picked, proj) : inputDocs(tpl, bang.vldv, pickedMats(picked), proj);
      }
      async function drawPreview() {
        const run = ++seq;
        state.textContent = 'Đang tạo bản xem trước…';
        try {
          await flush();
          const items = await previewItems();
          total = items.length; at = Math.max(0, Math.min(at, total - 1));
          let node;
          const x = items[at];
          if (!x) node = h('p', { class: 'xl-note' }, key === 'm_coc' ? 'Chưa có cọc nào. Nhập số hiệu cọc ở sheet Cọc khoan nhồi.' : 'Chưa có dữ liệu để xem trước. Nhập công tác, vật liệu ở sheet Danh mục công tác (hoặc bỏ tick các dòng không liên quan).');
          else if (!saved && !D.BUILTIN[code]) node = h('div', { class: 'preview', html: R.renderRed(x.tpl, x.doc, proj, CAT) });   // chưa có file mẫu riêng: xuất theo biểu mẫu có sẵn
          else {
            let buf = await (await ed.save()).arrayBuffer();
            if (saved && code === 'MAU-NKTC') buf = await D.pages(buf, 6, 7);
            const cols = { ...Object.fromEntries((x.tpl.tables || []).map((t) => [t.id, t.columns])), ...x.doc.data.cols };
            const out = await D.fill(buf, R, proj.data, [{ number: x.doc.number, data: { ...x.doc.data, cols } }]);
            node = (await D.editor(await out.blob.arrayBuffer(), false)).el;
          }
          if (run !== seq || !preview) return;   // đã tắt hoặc đã chuyển bản ghi khác trong lúc chờ
          state.textContent = ''; body.replaceChildren(node); drawBar();
        } catch (e) { if (run === seq) { setPreview(false); fail(e); } }
      }
      function setPreview(on) {
        preview = on; seq++; state.textContent = '';
        if (!on && ed) body.replaceChildren(ed.el);
        else if (!on && tpl) body.replaceChildren(h('div', { class: 'preview', html: R.renderDoc(tpl, { data: R.defaultData(tpl, proj) }, proj, CAT) }));
        drawBar();
        if (on) drawPreview();
      }
      pane.onShow = () => { if (preview) drawPreview(); };   // dữ liệu ở Danh mục công tác có thể vừa đổi
      function drawBar() {
        const title = (SUB_DOCS[key] || []).length > 4
          ? [h('select', { class: 'dx-pick', 'aria-label': 'Chọn biểu mẫu', on: { change: (e) => { sub[key] = e.target.value; draw(); } } }, SUB_DOCS[key].map(([c, l]) => h('option', { value: c, selected: c === code }, l)))]
          : SUB_DOCS[key]
          ? SUB_DOCS[key].map(([c, l]) => h('button', { type: 'button', class: 'btn sm ' + (c === code ? '' : 'alt'), 'aria-pressed': String(c === code), on: { click: () => { if (c !== code) { sub[key] = c; draw(); } } } }, l))
          : [h('b', {}, label)];
        bar.replaceChildren(...[...title, h('span', { class: 'muted small' }, saved ? name : tpl || D.BUILTIN[code] ? 'Đang xem mẫu có sẵn' : 'Chưa có file mẫu'), state, h('span', { class: 'grow' }),
          key === 'm_cv' ? button('Xuất hàng loạt', () => batchWork(code), 'ok') : null,
          key === 'm_tn' ? button('Xuất hàng loạt', () => batchFiles(['ht']), 'ok') : null,
          key === 'm_vl' ? button('Xuất hàng loạt', () => batchFiles(['dv']), 'ok') : null,
          key === 'm_nk' ? button('Xuất hàng loạt', batchDiary, 'ok') : null,
          key === 'm_coc' ? button('Xuất hàng loạt', () => batchPiles(), 'ok') : null,
          h('button', { type: 'button', class: 'btn sm ' + (preview ? 'ok' : 'alt'), 'aria-pressed': String(preview), title: 'Bật: xem kết quả trộn. Tắt: sửa mẫu có công thức {…}', on: { click: () => setPreview(!preview) } }, preview ? 'Xem trước ✓' : 'Xem trước'),
          preview && total > 1 ? button('‹', () => { at = (at + total - 1) % total; drawPreview(); }) : null,
          preview && total ? h('span', { class: 'muted small' }, `${at + 1}/${total}`) : null,
          preview && total > 1 ? button('›', () => { at = (at + 1) % total; drawPreview(); }) : null,
          canEdit ? button(saved ? 'Đổi file' : 'Tải file Word lên', pick, 'ok') : null,
          ed ? button('Tải về', async () => { try { D.download(await ed.save(), name); } catch (e) { fail(e); } }) : null,
          saved && canEdit ? button('Xóa file', async () => { if (!confirm('Xóa file mẫu của sheet này?')) return; try { pending = false; await docSaving; await api('DELETE', url); tplChanged('thietlap'); state.textContent = ''; await show(null); } catch (e) { fail(e); } }) : null].filter(Boolean));
      }
      async function show(buf) {
        closeEd();
        saved = !!buf; ed = null; preview = false; seq++;
        let data = buf;
        if (!data && D.BUILTIN[code]) { name = `${code}.docx`; data = await D.builtin(code); }   // mẫu có sẵn; sửa thì lưu thành mẫu riêng
        if (!data && canEdit) {   // chưa tải file lên: dựng .docx từ mẫu có sẵn (hoặc trang trắng); chỉ lưu khi có sửa
          name = `${code}.docx`;
          data = await window.QLWordUI.fromHtml(tpl ? R.renderDoc(tpl, { number: '{so}', data: codedData(tpl) }, { ...proj, data: { ...proj.data, ky_ma: true } }, CAT) : '');
        }
        learnCodes();
        const edited = () => { pending = true; state.textContent = 'Chờ lưu…'; clearTimeout(timer); timer = setTimeout(flush, 1500); };
        edited.quiet = !saved;   // mẫu có sẵn: chỉ lưu thành mẫu riêng khi người dùng thật sự sửa, không lưu vì tự chuẩn hóa lúc mở
        if (data) ed = await D.editor(data, canEdit, edited, canEdit ? mergeFields(code) : null);
        drawBar();
        if (ed) body.replaceChildren(ed.el);
        else if (tpl) body.replaceChildren(h('div', { class: 'preview', html: R.renderDoc(tpl, { data: R.defaultData(tpl, proj) }, proj, CAT) }));
        else body.replaceChildren(h('p', { class: 'xl-note' }, 'Tải file Word (.doc, .docx) lên để xem và chỉnh sửa tại đây.'));
        if (!canEdit && (ed || tpl)) setPreview(true);   // không phải quản trị dự án: mặc định xem kết quả trộn
      }
      // Mẫu Word dựng từ biểu mẫu có sẵn: đặt mã {…} thay cho dữ liệu để sửa mẫu xong vẫn trộn được
      function codedData(x) {
        const d = R.defaultData(x, proj);
        (x.fields || []).forEach((k) => { if (!['so', 'dia_diem', 'goi_thau', 'cong_trinh', 'dia_diem_lap', 'ket_luan', 'y_kien', 'kien_nghi'].includes(k)) d.f[k] = `{${k}}`; });
        if (x.code !== 'MAU-NKTC' && !/-CKN-/.test(x.code)) ['tg_bat_dau', 'tg_ket_thuc'].forEach((k) => { d.f[k] = `{${k}}`; });
        if (x.code === 'PYC') d.f.tg_gui_phieu = '{tg_gui_phieu}';
        if (x.code === 'BBNT-CV') { d.f.tieu_chuan_ap_dung = '{tieu_chuan}'; d.nt = { noi: '{noi_nt}', vi_tri: '', tu: '{ngay_bd_tc}', den: '{ngay_kt_tc}', kl: '{kl_nt}', ban_ve: '{ban_ve}', mau: '{bb_lay_mau}', ket_qua: '{ket_qua}', ket_luan: '' }; }
        (x.parties || []).forEach((p) => { d.parties[p.role] = [{ ho_ten: `{${p.role}_ten}`, chuc_vu: `{${p.role}_chuc_vu}` }]; });
        (x.tables || []).forEach((t) => { d.t[t.id] = [t.columns.map((c, i) => (i ? '\u00a0' : ''))]; });
        return d;
      }
      const closeEd = () => { if (ed && ed.destroy) ed.destroy(); };
      pane.flush = flush; pane.destroy = closeEd;
      if (draft) body.replaceChildren(h('p', { class: 'xl-note' }, 'Bấm nút Lưu để đặt tên dự án trước khi dùng sheet này.'));
      else docSaving.then(listTemplates).then(async (list) => {
        const found = list.find((m) => m.code === code);
        if (!found) return show(null);
        const m = await api('GET', url); name = m.name; return show(D.fromB64(m.content));
      }).catch((e) => { pane.stale = true; tplList = null; fail(e); });   // lỗi tải: lần mở sau thử lại
      return h('div', { class: 'xl-scroll' }, bar, body);
    }

    // ----- Tiến độ: biểu đồ Gantt lấy ngày từ Danh mục công tác, kéo thanh để đổi ngày -----
    function ganttSheet() {
      const W = 22, el = h('div', { class: 'xl-scroll gt' });
      const t = (iso) => Date.parse(iso), diff = (a, b) => Math.round((t(b) - t(a)) / 864e5);
      const has = (r) => ISO.test(r.ngay_lm || '') && ISO.test(endOf(r) || '') && endOf(r) >= r.ngay_lm;
      // dời / co giãn một công tác; vật liệu đi theo khi dời cả thanh
      function apply(g, bd, kt, move) {
        if (g.w.chot || g.dots.some((d) => d.chot)) { toast('Công tác này đã chốt số, ngày biên bản. Muốn đổi ngày: bấm "Mở chốt" ở sheet Danh mục công tác.', true); return draw(); }
        const d = move ? diff(g.w.ngay_lm || bd, bd) : 0;
        if (d) g.mats.filter((m) => m !== g.w).forEach((m) => {
          if (ISO.test(m.ngay_lm || '')) { m.ngay_lm = addDays(m.ngay_lm, d); delete m._d; }
          if (ISO.test(m.ngay_cv || '') && m.ngay_cv !== m._k) m.ngay_cv = addDays(m.ngay_cv, d);
        });
        if (g.w.ngay_kt) {   // tiến độ theo nhân công: thanh là thời gian thi công, ngày nghiệm thu tự tính lại
          g.w.ngay_lm = bd; delete g.w._d;
          if (!move || fixed(g.w, 'ngay_kt', '_e')) { g.w.ngay_kt = kt; delete g.w._e; }
          if (!move && fixed(g.w, 'so_ngay_tc', '_n')) delete g.w.so_ngay_tc;
          if (move && fixed(g.w, 'ngay_cv', '_k')) g.w.ngay_cv = addDays(g.w.ngay_cv, d);
        } else { g.w.ngay_lm = bd; g.w.ngay_cv = kt; delete g.w._d; delete g.w._k; }
        autoFill(bang.vatlieu, proj.data.tien_do_tc || {}); changed(); draw();
        const bad = violations(bang.vatlieu, proj.data.tien_do_tc || {}).filter((v) => v.row === g.w || g.mats.includes(v.row));
        if (bad.length) toast('Vượt giới hạn tiến độ ở sheet Thông tin. ' + badText(bad[0]), true);
      }
      // nhân công, máy, vật liệu của công tác (ghi cạnh thanh)
      function resources(rows, g, days, start) {
        let nc = 0; const may = [];
        for (let i = start + 1; i < rows.length; i++) {
          const r = rows[i]; if (!r) continue;
          const k = kindOf(r); if (k === 'hm' || k === 'ct') break;
          const q = toNum(r.kl || '');
          if (k === 'nc') nc += q || 0;
          if (k === 'm' && r.ten) may.push(r.ten.replace(/^[-\s]+/, '') + (q ? ': ' + Math.ceil(q / days) : ''));
        }
        const vl = g.mats.filter((m) => m !== g.w && classOf(m) !== 'kn').map((m) => m.ten + (m.kl ? `: ${m.kl} ${m.dv || ''}` : ''));
        return [nc ? `[NC: ${Math.ceil(nc / days)}]` : '', may.length ? `[MTC: ${may.join('; ')}]` : '', vl.length ? `[VL: ${vl.join('; ')}]` : ''].filter(Boolean).join(', ');
      }
      // Xếp lại toàn bộ: đọc tên công tác để biết việc trước, việc sau; mỗi ngày đều có việc
      async function arrangeAll() {
        const all = proj.data.tien_do_tc || {}, x = all[''] || {};
        if (!x.bd || !x.kt || x.kt < x.bd) return toast('Hãy đặt ngày bắt đầu, kết thúc toàn công trình ở sheet Thông tin trước.', true);
        const works = bang.vatlieu.filter((r) => r && kindOf(r) === 'ct'), HAND = [['ngay_lm', '_d'], ['ngay_kt', '_e'], ['so_ngay_tc', '_n'], ['nguoi', '_p'], ['ngay_cv', '_k'], ['ngay_phieu', '_y']], hand = works.filter((r) => HAND.some(([k, f]) => fixed(r, k, f))).length;
        const crew = h('input', { type: 'number', min: 1, max: 1000, value: x.nguoi || 10 }), reset = h('input', { type: 'checkbox' });
        const names = [...new Set(bang.vatlieu.filter((r) => r && kindOf(r) === 'hm').map((r) => String(r.ten || '').trim()))], own = names.filter((n) => (all[n] || {}).bd || (all[n] || {}).kt), keep = h('input', { type: 'checkbox', checked: !phased(names) });
        const yes = await new Promise((done) => {
          let ok = false;
          const d = h('dialog', { class: 'xl-dialog name-dlg imp-dlg' }, h('form', { on: { submit: (e) => { e.preventDefault(); ok = true; d.close(); } } }, h('h3', {}, 'Xếp tiến độ theo trình tự thi công'),
            h('p', {}, `Web app đọc tên ${works.length} công tác, xếp việc trước việc sau và chia kín từ ${show('d', x.bd)} đến ${show('d', x.kt)}. Ngày nghiệm thu, lấy mẫu, nhật ký đổi theo. Công tác đã chốt thì giữ nguyên ngày; biên bản đã ký hãy chốt trước khi xếp lại.`),
            h('label', { class: 'xl-imp' }, h('span', {}, 'Số người mỗi tổ'), crew),
            own.length ? h('label', { class: 'xl-check' }, keep, `Giữ mốc ngày riêng của ${own.length} hạng mục (bỏ chọn: xếp chung cả công trình)`) : null,
            hand ? h('label', { class: 'xl-check' }, reset, `Tính lại cả ${hand} công tác đã sửa ngày bằng tay`) : null,
            h('div', { class: 'bar' }, h('span', { class: 'grow' }), h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Hủy'), h('button', { type: 'submit', class: 'btn' }, 'Xếp lại'))));
          d.addEventListener('close', () => { d.remove(); done(ok); });
          document.body.append(d); d.showModal();
        });
        if (!yes) return;
        if (reset.checked) works.filter((r) => !r.chot).forEach((r) => HAND.forEach(([k, f]) => { delete r[k]; delete r[f]; }));
        const kept = { ...all }; if (!keep.checked) own.forEach((n) => { delete kept[n]; });
        proj.data.tien_do_tc = { ...kept, '': { ...x, nguoi: String(Math.max(1, Math.round(+crew.value) || 10)), xep: '1' } };
        recalc(); changed(true); changed(); draw();
        const left = idleDays(bang.vatlieu, planOf()).length;
        toast(left ? `Còn ${left} ngày trống do ngày đã sửa tay hoặc mốc riêng của hạng mục.` : 'Đã xếp tiến độ. Không có ngày trống.', !!left);
      }
      function draw() {
        const x0 = el.scrollLeft, y0 = el.scrollTop, rows = bang.vatlieu;
        renumber(rows); autoFill(rows, proj.data.tien_do_tc || {});
        const groups = new Map(workGroups(rows).map((g) => [g.w, g])), list = [], index = new Map(rows.map((r, i) => [r, i]));
        let hm = null;
        rows.forEach((r) => {
          if (!r) return;
          if (kindOf(r) === 'hm') list.push((hm = { hm: r, kids: [] }));
          else if (groups.has(r)) { list.push(groups.get(r)); if (hm) hm.kids.push(r); }
        });
        const plan = proj.data.tien_do_tc || {}, idle = idleDays(rows, plan);
        if ((plan[''] || {}).xep) {   // xem theo thứ tự thời gian trong từng hạng mục (Danh mục công tác vẫn giữ thứ tự dự toán)
          const cuts = [0, ...list.flatMap((g, i) => (g.hm ? [i, i + 1] : [])), list.length], sorted = [];
          for (let i = 1; i < cuts.length; i++) sorted.push(...list.slice(cuts[i - 1], cuts[i]).sort((a, b) => (a.hm || b.hm ? 0 : (a.w.ngay_lm || '9') < (b.w.ngay_lm || '9') ? -1 : (a.w.ngay_lm || '9') > (b.w.ngay_lm || '9') ? 1 : 0)));
          list.splice(0, list.length, ...sorted);
        }
        if (!groups.size) { el.replaceChildren(h('p', { class: 'xl-note' }, 'Chưa có công tác. Nhập ở sheet Danh mục công tác.')); return; }
        const all = [...groups.keys()].filter(has), today = new Date().toISOString().slice(0, 10);
        const lims = limitsByRow(rows, plan), bad = violations(rows, plan), total = limitOf(plan, '');
        const marks = Object.values(plan).flatMap((x) => [x.bd, x.kt]).filter((d) => ISO.test(d || ''));   // khung biểu đồ luôn thấy được các mốc
        const first = [...all.map((r) => r.ngay_lm), ...marks].sort()[0] || today, last = [...all.map(endOf), ...marks].sort().pop() || first;
        const from = addDays(first, -7), n = Math.min(Math.max(diff(from, last) + 30, 60), 1500), width = n * W + 'px';
        const months = [], days = [];
        for (let i = 0; i < n; i++) {
          const d = addDays(from, i), label = `Tháng ${+d.slice(5, 7)}/${d.slice(0, 4)}`, m = months[months.length - 1];
          if (m && m.label === label) m.n++; else months.push({ label, n: 1 });
          days.push(h('i', { class: new Date(d).getUTCDay() === 0 ? 'sun' : '' }, String(+d.slice(8))));
        }
        const head = h('div', { class: 'gt-row gt-head' }, h('div', { class: 'gt-left' }, h('b', {}, 'Id'), h('span', {}, 'Tên công tác')),
          h('div', {}, h('div', { class: 'gt-months' }, months.map((m) => h('i', { style: `width:${m.n * W}px` }, m.label))), h('div', { class: 'gt-days' }, days)));
        const at = (d) => diff(from, d) * W;
        const line = (cls, id, name) => {
          const time = h('div', { class: 'gt-time', style: 'width:' + width });
          return { time, row: h('div', { class: 'gt-row ' + cls }, h('div', { class: 'gt-left' }, h('b', {}, id), h('span', { title: name }, name)), time) };
        };
        // vạch đỏ: mốc bắt đầu / kết thúc ở sheet Thông tin
        const limitLines = (time, lim) => {
          if (lim.bd) time.append(h('span', { class: 'gt-lim', title: 'Ngày bắt đầu ' + show('d', lim.bd), style: `left:${at(lim.bd)}px` }));
          if (lim.kt) time.append(h('span', { class: 'gt-lim', title: 'Ngày kết thúc ' + show('d', lim.kt), style: `left:${at(lim.kt) + W - 2}px` }));
        };
        let no = 0;
        const body = list.map((g) => {
          if (g.hm) {
            const { time, row } = line('gt-hm', 'HM_' + ++no, g.hm.ten || ''), kids = g.kids.filter(has);
            if (kids.length) {
              const bd = kids.map((r) => r.ngay_lm).sort()[0], kt = kids.map(endOf).sort().pop();
              time.append(h('span', { class: 'gt-sum', style: `left:${at(bd)}px;width:${(diff(bd, kt) + 1) * W}px` }),
                h('span', { class: 'gt-tx', style: `right:${n * W - at(bd) + 6}px` }, show('d', bd)));
            }
            limitLines(time, limitOf(plan, String(g.hm.ten || '').trim()));
            return row;
          }
          const w = g.w, { time, row } = line('', w.stt || '', w.ten), lim = lims.get(w) || total;
          limitLines(time, lim);
          if (!has(w)) {
            if (canEdit) { time.title = 'Nhấp đúp để đặt ngày'; time.addEventListener('dblclick', (e) => { const d = addDays(from, Math.floor((e.clientX - time.getBoundingClientRect().left) / W)); apply(g, d, d, false); }); }
            return row;
          }
          const wEnd = endOf(w), dur = diff(w.ngay_lm, wEnd) + 1;
          const bar = h('span', { class: 'gt-bar' + (canEdit ? ' drag' : ''), title: `${w.ten}\n${show('d', w.ngay_lm)} – ${show('d', wEnd)} (${dur} ngày)${w.cong ? `\n${w.cong} công ÷ ${w.nguoi} người/ngày` : ''}${w.ngay_kt ? '\nNghiệm thu: ' + show('d', w.ngay_cv) : ''}` }, h('i', { class: 'l' }), h('i', { class: 'r' }));
          const a = h('span', { class: 'gt-tx' }), b = h('span', { class: 'gt-tx' }), res = resources(rows, g, dur, index.get(w));
          const place = (bd, kt) => {
            bar.style.left = at(bd) + 'px'; bar.style.width = (diff(bd, kt) + 1) * W + 'px';
            a.style.right = n * W - at(bd) + 6 + 'px'; a.textContent = show('d', bd);
            b.style.left = at(kt) + W + 6 + 'px'; b.textContent = show('d', kt) + (res ? ' ' + res : '');
            bar.classList.toggle('over', !!(outside(bd, lim) || outside(kt, lim)));
          };
          place(w.ngay_lm, wEnd); time.append(a, bar, b);
          if (canEdit) bar.addEventListener('pointerdown', (e) => {
            if (e.button) return;
            e.preventDefault();
            const mode = e.target.className || 'm', x = e.clientX;
            let bd = w.ngay_lm, kt = wEnd;
            const moveTo = (ev) => {
              const d = Math.round((ev.clientX - x) / W);
              bd = mode === 'r' ? w.ngay_lm : addDays(w.ngay_lm, mode === 'l' ? Math.min(d, dur - 1) : d);
              kt = mode === 'l' ? wEnd : addDays(wEnd, mode === 'r' ? Math.max(d, 1 - dur) : d);
              place(bd, kt);
            };
            const end = (ev) => {
              window.removeEventListener('pointermove', moveTo); window.removeEventListener('pointerup', end); window.removeEventListener('pointercancel', end);
              if (ev.type === 'pointercancel') return place(w.ngay_lm, wEnd);
              if (bd !== w.ngay_lm || kt !== wEnd) apply(g, bd, kt, mode !== 'l' && mode !== 'r');
            };
            window.addEventListener('pointermove', moveTo); window.addEventListener('pointerup', end); window.addEventListener('pointercancel', end);
          });
          return row;
        });
        const note = h('div', { class: 'gt-note' + (bad.length ? ' over' : ''), role: 'status' },
          total.bd || total.kt ? `Tiến độ công trình (sheet Thông tin): ${show('d', total.bd) || '…'} – ${show('d', total.kt) || '…'}` : 'Chưa đặt ngày bắt đầu, kết thúc công trình ở sheet Thông tin.',
          bad.length ? h('b', { title: bad.slice(0, 20).map(badText).join('\n') }, ` ⚠ ${bad.length} ngày vượt giới hạn. ${badText(bad[0])}.`) : null,
          total.bd && total.kt ? h('span', { class: idle.length ? 'gt-idle' : '' }, idle.length ? ` ⚠ ${idle.length} ngày không có công tác (từ ${show('d', idle[0])}).` : ' Không có ngày trống.') : null,
          canEdit ? h('button', { type: 'button', class: 'btn sm' + ((plan[''] || {}).xep && !idle.length ? ' alt' : ''), on: { click: arrangeAll } }, 'Xếp theo trình tự') : null);
        el.style.setProperty('--gt-w', width); el.replaceChildren(note, head, ...body);
        el.scrollLeft = x0; el.scrollTop = y0;
      }
      draw();
      return el;
    }

    // ----- Thông tin -----
    // Xóa dự án: chỉ người tạo hoặc admin (máy chủ kiểm tra lại)
    function confirmDelete() {
      return new Promise((done) => {
        let yes = false;
        const no = h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Không');
        const d = h('dialog', { class: 'xl-dialog name-dlg' }, h('h3', {}, 'Xóa dự án'),
          h('p', {}, 'Bạn có chắc muốn xóa dự án ', h('b', {}, proj.name), '? Toàn bộ biên bản trong dự án cũng không mở được nữa, kể cả với thành viên khác.'),
          h('div', { class: 'bar' }, h('span', { class: 'grow' }), no, h('button', { type: 'button', class: 'btn danger', on: { click: () => { yes = true; d.close(); } } }, 'Có, xóa')));
        d.addEventListener('close', () => { d.remove(); done(yes); });
        document.body.append(d); d.showModal(); no.focus();
      });
    }
    async function removeProject() {
      if (!await confirmDelete()) return;
      try {
        await save();   // lưu nốt phần đang dở trước khi xóa
        await api('DELETE', `/projects/${proj.id}`);
        blocked = true; dirty = infoDirty = false; clearTimeout(timer);   // không tự lưu vào dự án đã xóa
        ctx.onDeleted();
      } catch (e) { fail(e); }
    }
    function infoSheet() {
      const title = (no, text, note, act) => h('header', { class: 'xl-title' + (act ? ' has-act' : '') }, h('div', {}, h('h2', {}, `${no}. ${text}`), h('p', {}, note)), act);
      const delBtn = !draft && proj.can_delete ? h('button', { type: 'button', class: 'btn sm danger', on: { click: removeProject } }, 'Xóa dự án') : null;
      return h('div', { class: 'xl-scroll' }, h('div', { class: 'xl-info' },
        owner ? null : h('p', { class: 'xl-note' }, 'Chỉ quản trị viên được sửa sheet này.'),
        h('section', {}, title('I', 'Thông tin công trình', 'Dùng chung cho tất cả biên bản.', delBtn),
          h('table', { class: 'xl-form info' },
            h('tr', {}, h('th', {}, 'Mục'), h('th', {}, 'Nội dung')),
            INFO.map(([k, label, type]) => h('tr', {}, h('td', {}, label), h('td', {}, k === 'tinh_thanh'
              ? h('select', { disabled: !owner, 'aria-label': label, on: { change: (e) => { proj.data[k] = provSel.value = e.target.value; changed(true); } } }, provinceOptions(proj.data[k], ''))
              : h('input', { type: type === 'd' ? 'date' : 'text', value: proj.data[k] || '', placeholder: k === 'nttc_lien_danh' ? '(nếu có liên danh)' : null, disabled: !owner, 'aria-label': label, on: { input: (e) => { proj.data[k] = e.target.value; changed(true); } } })))))),
        h('section', {}, title('II', 'Tiến độ thi công', 'Hạng mục để trống ngày thì dùng tiến độ công trình. Có số người mỗi tổ: số ngày thi công = tổng nhân công ÷ số người; để trống thì trải đều các công tác trong khoảng ngày.'),
          planTable()),
        h('section', {}, title('III', 'Thành phần ký biên bản', owner ? 'Biên bản tự lấy họ tên và chức vụ. Bấm + để thêm người.' : 'Biên bản tự lấy họ tên và chức vụ.'),
          signTable())));
    }

    function planTable() {
      const names = [...new Set(bang.vatlieu.filter((r) => r && isHeading(r) && String(r.ten || '').trim()).map((r) => r.ten.trim()))];
      const inputs = [], warn = h('div', { class: 'xl-warn', role: 'status' });
      // cảnh báo: mốc ngược, hạng mục ra ngoài tiến độ công trình, ngày ở Danh mục công tác / Tiến độ vượt mốc
      function check() {
        const all = proj.data.tien_do_tc || {}, total = all[''] || {}, msgs = [];
        inputs.forEach(({ el, name, k }) => {
          const x = all[name] || {}, label = name || 'Toàn công trình';
          let msg = k === 'kt' && x.bd && x.kt && x.kt < x.bd ? 'Ngày kết thúc trước ngày bắt đầu' : '';
          if (!msg && x[k] && !ISO.test(x[k])) msg = 'Năm không hợp lệ';
          if (!msg && name) msg = outside(x[k], total);
          el.classList.toggle('over', !!msg); el.title = msg;
          if (msg) msgs.push(`${label}: ${msg.toLowerCase()}.`);
        });
        const bad = violations(bang.vatlieu, all);
        if (bad.length) msgs.push(`${bad.length} ngày ở Danh mục công tác / Tiến độ vượt giới hạn. ${badText(bad[0])}.`);
        warn.replaceChildren(...msgs.map((m) => h('p', {}, '⚠ ' + m)));
      }
      const set = (name, k, v) => {
        const all = { ...proj.data.tien_do_tc }, x = { ...all[name], [k]: v };
        all[name] = x; proj.data.tien_do_tc = all; changed(true);
        const before = JSON.stringify(bang.vatlieu);
        autoFill(bang.vatlieu, all);
        if (JSON.stringify(bang.vatlieu) !== before) changed();
        check();
      };
      const date = (name, k, label) => {
        const now = () => ((proj.data.tien_do_tc || {})[name] || {})[k] || '';
        // đang gõ năm 2026 thì giá trị lần lượt là 0002, 0020, 0202: đợi đủ 4 số; rời ô mà mới gõ 2 số (26) thì hiểu là 2026
        const el = h('input', { type: 'date', value: now(), disabled: !owner, 'aria-label': label, on: {
          change: (e) => { const v = e.target.value; if (!v || v >= '1900') set(name, k, v); },
          blur: (e) => { const v = e.target.value.replace(/^00(?=\d\d-)/, '20'); if (v && v !== now()) set(name, k, (e.target.value = v)); },
        } });
        inputs.push({ el, name, k });
        return el;
      };
      const table = h('table', { class: 'xl-form info plan' },
        h('tr', {}, h('th', {}, 'Công trình / Hạng mục'), h('th', {}, 'Ngày bắt đầu'), h('th', {}, 'Ngày kết thúc')),
        ['', ...names].map((name) => { const label = name || 'Toàn công trình'; return h('tr', {}, h('td', {}, label), h('td', {}, date(name, 'bd', label + ': ngày bắt đầu')), h('td', {}, date(name, 'kt', label + ': ngày kết thúc'))); }));
      const crew = h('label', { class: 'xl-crew' }, 'Số người mỗi tổ (mặc định cho mọi công tác): ', h('input', { type: 'number', min: 1, max: 1000, value: (planOf()[''] || {}).nguoi || '', placeholder: 'trống', disabled: !owner, 'aria-label': 'Số người mỗi tổ', on: { change: (e) => set('', 'nguoi', +e.target.value > 0 ? String(Math.round(+e.target.value)) : '') } }));
      check();
      return [table, crew, warn];
    }

    // ----- Thành phần các bên ký hồ sơ -----
    const SIGNERS = [['cdt', 'Chủ đầu tư'], ['tvgs', 'Tư vấn giám sát'], ['nttc', 'Nhà thầu thi công'], ['tvtk', 'Tư vấn thiết kế'], ['tvqlda', 'Tư vấn quản lý dự án'], ['tn', 'Đơn vị thí nghiệm']];
    const SIGN_ROWS = 2;   // số dòng mặc định mỗi bên; thêm/xóa thì nhớ ở so_dong_ky
    function signTable() {
      const all = proj.data.nhan_su || [];
      const slots = SIGNERS.map(([party]) => {
        const list = all.filter((x) => x.party === party).map((x) => ({ ...x }));
        while (list.length < ((proj.data.so_dong_ky || {})[party] ?? SIGN_ROWS)) list.push({ party, ho_ten: '', chuc_vu: '' });
        return list;
      });
      const rest = all.filter((x) => !SIGNERS.some(([p]) => p === x.party));
      const sync = () => { proj.data.nhan_su = [...slots.flat().filter((y) => y.ho_ten || y.chuc_vu), ...rest]; changed(true); };
      const set = (x, k, v) => { x[k] = v; sync(); };
      const resized = (party, n) => { proj.data.so_dong_ky = { ...proj.data.so_dong_ky, [party]: n }; sync(); };
      const input = (x, k, label) => h('input', { type: 'text', value: x[k] || '', disabled: !owner, 'aria-label': label, on: { input: (e) => set(x, k, e.target.value) } });
      return h('table', { class: 'xl-sign' }, SIGNERS.map(([party, title], i) => {
        const remove = (x, tr) => {
          if ((x.ho_ten || x.chuc_vu) && !confirm(`Xóa "${x.ho_ten || x.chuc_vu}" khỏi ${title}?`)) return;
          slots[i].splice(slots[i].indexOf(x), 1); tr.remove(); resized(party, slots[i].length);
        };
        const line = (x, n) => {
          const tr = h('tr', {}, h('td', { class: 'lb' }, 'Ông (Bà):'), h('td', {}, input(x, 'ho_ten', `${title}: họ tên ${n + 1}`)),
            h('td', { class: 'lb' }, 'Chức vụ:'), h('td', {}, input(x, 'chuc_vu', `${title}: chức vụ ${n + 1}`)),
            h('td', { class: 'ky' }, h('label', { title: 'Điền tên vào ô ký của biên bản' }, h('input', { type: 'checkbox', checked: !!x.ky, disabled: !owner, 'aria-label': `${title}: ký ${n + 1}`, on: { change: (e) => set(x, 'ky', e.target.checked) } }), 'Ký')),
            owner ? h('td', { class: 'rm' }, h('button', { type: 'button', class: 'del', title: 'Xóa dòng', 'aria-label': 'Xóa dòng: ' + title, on: { click: () => remove(x, tr) } }, '−')) : null);
          return tr;
        };
        const add = () => {
          const x = { party, ho_ten: '', chuc_vu: '' };
          const tr = line(x, slots[i].push(x) - 1);
          body.append(tr); resized(party, slots[i].length); tr.querySelector('input').focus();
        };
        const body = h('tbody', {},
          h('tr', { class: 'party' }, h('th', { colspan: owner ? 6 : 5 }, title,
            owner ? h('button', { type: 'button', class: 'add', title: 'Thêm dòng', 'aria-label': 'Thêm dòng: ' + title, on: { click: add } }, '+') : null)),
          slots[i].map(line));
        return body;
      }));
    }

    // ----- Thiết lập: biểu mẫu liên kết -----
    function linkSheet(pane) {
      const cell = (code, sheet) => {
        const dates = COLS[sheet].filter((c) => c[4] === 'd');
        const cur = (bang.links[code] || {})[sheet] || '';
        const sel = h('select', { disabled: !canEdit || !cur, 'aria-label': 'Cột ngày lập', on: { change: (e) => { bang.links[code][sheet] = e.target.value; changed(); } } },
          [h('option', { value: '' }, ''), ...dates.map((c) => h('option', { value: c[0], selected: c[0] === cur }, c[1]))]);
        const chk = h('input', { type: 'checkbox', checked: !!cur, disabled: !canEdit, 'aria-label': 'Liên kết ' + code, on: { change: (e) => {
          const l = bang.links[code] || (bang.links[code] = {});
          if (e.target.checked) l[sheet] = sel.value || (sheet === 'vl' ? 'ngay_cv' : 'ngay_nt'); else delete l[sheet];
          sel.disabled = !e.target.checked; if (e.target.checked) sel.value = l[sheet]; changed();
        } } });
        return [h('td', { class: 'mid' }, chk), h('td', {}, sel)];
      };
      // Mẫu Word riêng của dự án (thay biểu mẫu cùng mã khi xuất Word)
      const cells = {};
      const paint = (t, name) => cells[t.code].replaceChildren(...[
        name ? h('span', { class: 'mau-name', title: name }, name) : h('span', { class: 'muted small' }, 'Mẫu có sẵn'),
        canEdit ? h('button', { type: 'button', class: 'btn alt sm', on: { click: () => upload(t) } }, name ? 'Đổi' : 'Tải lên') : null,
        name ? h('button', { type: 'button', class: 'btn alt sm', title: 'Tải file mẫu về', 'aria-label': 'Tải mẫu ' + t.code, on: { click: async () => {
          try { const m = await api('GET', `/projects/${proj.id}/templates/${t.code}`); window.QLDocx.download(new Blob([window.QLDocx.fromB64(m.content)]), m.name); } catch (e) { fail(e); }
        } } }, '⬇') : null,
        name && canEdit ? h('button', { type: 'button', class: 'btn alt sm', title: 'Bỏ mẫu riêng', 'aria-label': 'Xóa mẫu ' + t.code, on: { click: async () => {
          if (!confirm(`Bỏ mẫu riêng của ${t.code}, dùng lại mẫu có sẵn?`)) return;
          try { await api('DELETE', `/projects/${proj.id}/templates/${t.code}`); tplChanged(...Object.keys(DOC_SHEETS)); paint(t, ''); } catch (e) { fail(e); }
        } } }, '✕') : null].filter(Boolean));
      function upload(t) {
        if (draft) return toast('Bấm nút Lưu để đặt tên dự án trước khi tải mẫu.', true);
        const pick = h('input', { type: 'file', accept: '.doc,.docx', on: { change: async () => {
          const file = pick.files[0];
          if (!file) return;
          try {
            const doc = await readWord(file), buf = doc.buf;
            if (buf.byteLength > 2e6) return toast('File mẫu tối đa 2 MB (hãy nén bớt ảnh trong file).', true);
            const n = await window.QLDocx.inspect(buf, R, t);
            if (!n) return toast('Không nhận diện được vị trí điền nào. Mẫu cần có nhãn như "Dự án:", "Địa điểm xây dựng:", "Ông (Bà):".', true);
            await api('PUT', `/projects/${proj.id}/templates/${t.code}`, { name: doc.name, content: window.QLDocx.toB64(buf) });
            tplChanged(...Object.keys(DOC_SHEETS)); paint(t, doc.name); toast(`Đã lưu mẫu ${t.code}: nhận diện ${n} vị trí điền. Hãy xuất thử 1 biên bản để kiểm tra.`); warnLost(doc);
          } catch (e) { fail(e); }
        } } });
        pick.click();
      }
      templates.forEach((t) => { cells[t.code] = h('div', { class: 'mau' }); paint(t, ''); });
      if (!draft) listTemplates().then((list) => list.forEach((m) => { const t = templates.find((x) => x.code === m.code); if (t) paint(t, m.name); })).catch((e) => { pane.stale = true; fail(e); });
      return h('div', { class: 'xl-scroll' },
        h('p', { class: 'xl-note lead' }, 'Tick biểu mẫu cần xuất cho từng sheet và chọn cột lấy ngày lập. Khi bấm Xuất: số biên bản = số dòng đã chọn × số biểu mẫu được tick.', canEdit ? null : h('b', {}, ' Bạn đang ở chế độ chỉ đọc.')),
        h('table', { class: 'xl-form links' },
        h('tr', {}, ['Mã biểu', 'Tên biểu mẫu', 'Link Tiến độ', 'Ngày lập lấy từ cột', 'Link Danh mục công tác', 'Ngày lập lấy từ cột', 'Mẫu Word riêng'].map((t) => h('th', {}, t))),
        templates.map((t) => h('tr', {}, h('td', {}, t.code), h('td', {}, t.name), cell(t.code, 'td'), cell(t.code, 'vl'), h('td', {}, cells[t.code])))));
    }

    // ----- lưới kiểu Excel (Tiến độ, Vật liệu) -----
    function makeGrid(sheet) {
      const cols = COLS[sheet], rows = bang[ROWKEY[sheet]];
      const MIN = 30, checked = new Set(), filters = {}, undo = [];
      let anchor = { r: 0, c: 0 }, focus = { r: 0, c: 0 }, dragging = false, view = [];
      const blank = (row) => !row || !cols.some(([k]) => row[k]);
      const table = h('table', { class: 'xl' + (sheet === 'coc' ? ' pin' : ''), 'aria-label': 'Bảng dữ liệu' });
      const px = h('input', { type: 'text', class: 'xl-px', autocomplete: 'off', 'aria-label': 'Ô đang chọn' });
      const hint = h('div', { class: 'xl-hint' }, h('b', {}, 'Bắt đầu nhập liệu'), sheet === 'coc' ? 'Bấm "Thêm nhiều cọc" · gõ trực tiếp vào ô · hoặc dán từ Excel bằng Ctrl+V.' : 'Gõ trực tiếp vào ô · Dán từ Excel bằng Ctrl+V · hoặc bấm nút Nhập để lấy từ file dự toán.');
      const scroll = h('div', { class: 'xl-scroll rel' }, table, px, hint);
      let editing = false;
      const redoSt = [];
      const isVL = ROWKEY[sheet] === 'vatlieu', isLot = ROWKEY[sheet] === 'vldv', isPile = sheet === 'coc', group = { vlht: 'ht', vldv: 'dv', vlkn: 'kn' }[sheet];
      const inGroup = (r) => !group || (!!r && (isLot || kindOf(r) === 'vl') && classOf(r) === group);   // sheet con chỉ hiện nhóm vật liệu của mình
      let mode = sheet === 'vl' ? localStorage.getItem('view:' + proj.id) || '' : '';   // sheet Danh mục công tác: '' tất cả | ct | vl | hp (nhân công, máy)
      const hiddenRow = (r) => { if (!mode || !r || !r.ten) return false; const k = kindOf(r); return k !== 'hm' && k !== 'ct' && !(k === 'dot' && mode === 'ct') && !(mode === 'vl' ? k === 'vl' : mode === 'hp' && k !== 'vl'); };
      const tbody = h('tbody'), rowCache = new Map();   // giữ lại các dòng không đổi, chỉ dựng lại dòng vừa sửa
      let painted = [], lims = new Map(), bad = [];
      let headSig = '', allBox = null, headH = 0;
      // Sheet dài hơn WHOLE dòng: chỉ dựng các dòng quanh khung nhìn (dòng nào cũng cao bằng nhau), phần còn lại là 2 khoảng đệm
      const WHOLE = 200, BUFFER = 50;
      let pos = new Map(), rowH = 19, winA = 0, winB = 0;   // pos: số dòng -> vị trí trong view; [winA, winB): đoạn đang dựng
      const pad = () => { const cell = h('td', { colspan: cols.length + 1 }); return { cell, body: h('tbody', { class: 'pad', hidden: true }, h('tr', {}, cell)) }; };
      const padTop = pad(), padEnd = pad();
      const planNow = () => proj.data.tien_do_tc || {};
      const warnBar = h('div', { class: 'xl-over', role: 'status', hidden: true });
      const snapshot = () => { undo.push(JSON.stringify(rows)); redoSt.length = 0; if (undo.length > 50) undo.shift(); };
      const restore = (s) => { rows.splice(0, rows.length, ...JSON.parse(s)); };
      const doUndo = () => { if (!canEdit || !undo.length) return; redoSt.push(JSON.stringify(rows)); restore(undo.pop()); checked.clear(); commit(); };
      const doRedo = () => { if (!canEdit || !redoSt.length) return; undo.push(JSON.stringify(rows)); restore(redoSt.pop()); checked.clear(); commit(); };
      const td = (r, c) => { const x = rowCache.get(r); return x && x.tr.parentNode === tbody ? x.tr.children[c + 1] : null; };   // null: dòng chưa được dựng
      const passes = (row) => Object.entries(filters).every(([k, set]) => !set.has(show((cols.find((c) => c[0] === k) || [])[4], row && row[k])));

      function render() {
        if (isVL) { renumber(rows); autoFill(rows, planNow()); lims = limitsByRow(rows, planNow()); }
        if (isLot) { recalc(); const lim = { bd: '', kt: limitOf(planNow(), '').kt }; lims = new Map(rows.map((r) => [r, lim])); }
        if (isPile) { const Y = P.common(proj.data); P.fill(rows, Y); lims = new Map(rows.map((r) => [r, Y])); pileInfo(); }
        if (isVL || isLot) bad = violations(rows, planNow(), cols, lims).filter((v) => inGroup(v.row));
        const top = scroll.scrollTop, left = scroll.scrollLeft;
        const filtering = Object.keys(filters).length > 0;
        const total = filtering ? rows.length : Math.max(MIN, rows.length + 10);
        view = [];
        for (let i = 0; i < total; i++) if ((!filtering || (rows[i] && passes(rows[i]))) && !hiddenRow(rows[i]) && (i >= rows.length || inGroup(rows[i]))) view.push(i);
        // Tiêu đề chỉ dựng lại khi đổi độ rộng cột hoặc bộ lọc: thay tiêu đề buộc trình duyệt tính lại bố cục cả bảng
        const sig = cols.map((c) => c[2] + (filters[c[0]] ? 'f' : '')).join();
        if (sig !== headSig || tbody.parentNode !== table) {
          headSig = sig;
          const width = 44 + cols.reduce((a, c) => a + c[2], 0);
          const colEls = [h('col', { style: 'width:44px' }), cols.map((c) => h('col', { style: `width:${c[2]}px` }))];
          allBox = h('input', { type: 'checkbox', 'aria-label': 'Chọn tất cả', on: { change: (e) => { view.forEach((i) => { if (!blank(rows[i])) e.target.checked ? checked.add(rows[i]) : checked.delete(rows[i]); }); render(); } } });
          const grouped = cols.some((c) => c[5]), rz = (ci) => h('span', { class: 'rz', on: { mousedown: (e) => resize(e, ci) } }), span = grouped ? 2 : null;
          const head = h('tr', { class: 'head' }, h('th', { rowspan: span }, 'Chọn', h('br'), allBox), cols.map((c, ci) => {
            if (!c[5]) return h('th', { class: c[3] || '', rowspan: span }, c[1], rz(ci));
            if (cols[ci - 1] && cols[ci - 1][5] === c[5]) return null;   // cột tiếp theo của cùng nhóm
            return h('th', { class: 'grp ' + c[7], colspan: cols.filter((x) => x[5] === c[5]).length }, c[5]);
          }));
          const sub = grouped ? h('tr', { class: 'sub' }, cols.map((c, ci) => (c[5] ? h('th', { class: c[7] }, c[6], rz(ci)) : null))) : null;
          const frow = h('tr', { class: 'filt' }, h('th', {}), cols.map((c) => h('th', {}, h('button', { type: 'button', class: filters[c[0]] ? 'on' : '', 'aria-label': 'Lọc ' + c[1], on: { click: (e) => filterMenu(e, c) } }, '▼'))));
          const colgroup = h('colgroup', {}, colEls), thead = h('thead', {}, head, sub, frow);
          table.style.width = width + 'px';
          if (tbody.parentNode !== table) table.replaceChildren(colgroup, thead, padTop.body, tbody, padEnd.body);
          else { table.replaceChild(colgroup, table.children[0]); table.replaceChild(thead, table.children[1]); }
        }
        allBox.checked = view.some((i) => !blank(rows[i])) && view.every((i) => blank(rows[i]) || checked.has(rows[i]));
        pos = new Map(view.map((r, k) => [r, k]));
        headH = 0;
        drawRows(top);
        if (warnBar.parentNode !== scroll) table.after(warnBar);
        warnBar.hidden = !bad.length;
        if (bad.length) warnBar.replaceChildren(h('b', {}, `⚠ ${bad.length} ô vượt giới hạn tiến độ (sheet Thông tin). `), badText(bad[0]) + '. ',
          h('button', { type: 'button', class: 'btn alt sm', on: { click: () => { if (pos.has(bad[0].r)) go(bad[0].r, bad[0].c); px.focus({ preventScroll: true }); } } }, 'Đến ô'));
        scroll.scrollTop = top; scroll.scrollLeft = left;
        hint.hidden = !canEdit || !!group || rows.length > 0;
        paint();
      }
      function drawRows(top) {   // dựng (hoặc dùng lại) các dòng quanh vị trí cuộn `top`
        const all = view.length <= WHOLE, seen = Math.ceil((scroll.clientHeight || innerHeight) / rowH), at = Math.floor(top / rowH);
        winA = all ? 0 : Math.max(0, Math.min(at, view.length - seen) - BUFFER);
        winB = all ? view.length : Math.min(view.length, winA + seen + 2 * BUFFER);
        const trs = view.slice(winA, winB).map(rowOf), keep = new Set(trs);
        [...tbody.children].forEach((x) => { if (!keep.has(x)) x.remove(); });
        trs.forEach((tr, k) => { const old = tbody.children[k]; if (old !== tr) tbody.insertBefore(tr, old || null); });
        const real = tbody.firstChild && tbody.firstChild.getBoundingClientRect().height;
        if (real) rowH = real;
        [[padTop, winA], [padEnd, view.length - winB]].forEach(([p, n]) => { p.body.hidden = !n; p.cell.style.height = n * rowH + 'px'; });
        if (rowCache.size > 1000) rowCache.forEach((x, r) => { if (x.tr.parentNode !== tbody) rowCache.delete(r); });
      }
      function onScroll() {   // sắp cuộn hết phần đã dựng thì dựng tiếp
        if (view.length <= WHOLE) return;
        const a = Math.floor(scroll.scrollTop / rowH), b = a + Math.ceil(scroll.clientHeight / rowH), near = BUFFER / 2;
        if ((winA > 0 && a < winA + near) || (winB < view.length && b > winB - near)) { drawRows(scroll.scrollTop); mark(); }
      }
      scroll.addEventListener('scroll', onScroll, { passive: true });
      const sizer = window.ResizeObserver ? new ResizeObserver(onScroll) : null;   // xoay máy, bật bàn phím, đổi cỡ cửa sổ
      if (sizer) sizer.observe(scroll);
      // Cuộn để thấy dòng r (không bị tiêu đề và dải cảnh báo che), dựng dòng nếu chưa có
      function reveal(r) {
        const i = pos.get(r); if (i == null) return;
        headH = headH || table.tHead.offsetHeight;
        const y = i * rowH, room = scroll.clientHeight - headH - (warnBar.hidden ? 0 : warnBar.offsetHeight) - rowH, top = scroll.scrollTop;
        if (y < top || room <= 0) scroll.scrollTop = y; else if (y > top + room) scroll.scrollTop = y - room;
        if (i < winA || i >= winB) { drawRows(scroll.scrollTop); mark(); }
      }
      const cellAt = (r, c) => { if (!td(r, c)) reveal(r); return td(r, c); };
      function rowOf(i) {
        const row = rows[i], lim = row && lims.get(row), sig = row ? JSON.stringify([row, lim]) : '';
        const hit = rowCache.get(i);
        if (hit && hit.row === row && hit.sig === sig) { hit.tr.firstChild.firstChild.checked = !!row && checked.has(row); return hit.tr; }
        const tr = h('tr', { class: (row && isHeading(row) ? 'hm' : isVL && row && row.ten && kindOf(row) === 'ct' ? 'ct' : row && row.loai === 'dot' ? 'dot' : '') + (row && row.chot ? ' lock' : '') },
          h('td', { class: 'sel' }, h('input', { type: 'checkbox', 'aria-label': 'Chọn dòng ' + (i + 1), checked: !!row && checked.has(row), disabled: blank(row), on: { change: (e) => { e.target.checked ? checked.add(row) : checked.delete(row); px.focus({ preventScroll: true }); go(i, -1); } } })),
          cols.map((c, ci) => {
            const f = row && row._f && row._f[c[0]], msg = row && isPile ? P.fault(row, c[0], lim || {}) : row && c[4] === 'd' ? outside(row[c[0]], lim, c[0]) : '';
            return h('td', { 'data-r': i, 'data-c': ci, class: (c[4] ? 'num' : '') + (msg ? ' over' : ''), title: msg || null, style: cellStyle(f) }, row ? display(c[4], row[c[0]], f) : '');
          }));
        if (hit && hit.tr.parentNode === tbody) hit.tr.replaceWith(tr);
        rowCache.set(i, { row, sig, tr });
        return tr;
      }
      function resize(e, ci) {
        e.preventDefault();
        const x = e.clientX, w = cols[ci][2], colEl = table.querySelectorAll('col')[ci + 1];
        const move = (ev) => { cols[ci][2] = Math.max(36, w + ev.clientX - x); colEl.style.width = cols[ci][2] + 'px'; table.style.width = 44 + cols.reduce((a, c) => a + c[2], 0) + 'px'; };
        const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); };
        document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
      }
      function box() {
        const a = pos.has(anchor.r) ? pos.get(anchor.r) : -1, b = pos.has(focus.r) ? pos.get(focus.r) : -1;
        return { rs: view.slice(Math.min(a, b), Math.max(a, b) + 1), c1: Math.max(0, Math.min(anchor.c, focus.c)), c2: Math.max(anchor.c, focus.c) };
      }
      function mark() {   // tô vùng chọn trên các dòng đang dựng
        painted.forEach((x) => x.classList.remove('in', 'cur')); painted = [];
        const c1 = Math.max(0, Math.min(anchor.c, focus.c)), c2 = Math.max(anchor.c, focus.c), i = pos.get(anchor.r), j = pos.get(focus.r);
        for (let k = Math.max(winA, Math.min(i, j)), end = Math.min(winB - 1, Math.max(i, j)); k <= end; k++) {
          const tr = tbody.children[k - winA];
          for (let c = c1; c <= c2; c++) { const x = tr && tr.children[c + 1]; if (x) { x.classList.add('in'); painted.push(x); } }
        }
        const x = td(focus.r, focus.c); if (x) { x.classList.add('cur'); painted.push(x); if (!editing) place(x); }
        else if (!editing) px.style.top = (j || 0) * rowH + 'px';   // ô đang chọn chưa dựng: ô nhập vẫn nằm trong phạm vi bảng
      }
      function paint() {
        if (!pos.has(anchor.r)) anchor = { r: view[0] || 0, c: anchor.c };
        if (!pos.has(focus.r)) focus = { ...anchor };
        mark();
        syncFmt();
      }
      function place(x) {
        px.style.left = x.offsetLeft + 'px'; px.style.top = x.offsetTop + 'px';
        px.style.width = (editing ? x.offsetWidth : 1) + 'px'; px.style.height = (editing ? x.offsetHeight : 1) + 'px';
      }
      function go(r, c, extend) {
        focus = { r, c }; if (!extend) anchor = { r, c };
        paint();
        reveal(r);
        const x = td(r, c); if (x) x.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
      function step(dr, dc, extend) {
        const i = Math.min(view.length - 1, Math.max(0, (pos.has(focus.r) ? pos.get(focus.r) : -1) + dr));
        go(view[i], Math.min(cols.length - 1, Math.max(-1, focus.c + dc)), extend);
      }
      const preset = () => (group ? { loai: 'vl', nhom: LABEL[group] } : {});   // dòng thêm tay ở sheet con thuộc luôn nhóm đó
      let lockHit = false;
      const LOCKED = 'Dòng đã chốt số, ngày nên không sửa được. Muốn sửa: chọn dòng rồi bấm "Mở chốt".';
      function write(r, c, raw) {
        const [k, , , , type] = cols[c];
        const v = parseValue(type, raw);
        if (!rows[r] && !v) return;
        if (k === 'chot' || (rows[r] && rows[r].chot)) { if (rows[r] && show(type, rows[r][k]) !== show(type, v)) lockHit = true; return; }   // đã chốt: không sửa
        while (rows.length <= r) rows.push(preset());
        if (v) rows[r][k] = v; else delete rows[r][k];
        derive(rows[r]);
      }
      function toggleChecked() {   // phím cách: chọn/bỏ chọn các dòng đang bôi
        const list = box().rs.filter((r) => !blank(rows[r])), on = !list.every((r) => checked.has(rows[r]));
        list.forEach((r) => { on ? checked.add(rows[r]) : checked.delete(rows[r]); const x = td(r, -1); if (x) x.firstChild.checked = on; });
      }
      function commit() { // gọi sau mỗi đợt sửa
        while (rows.length && blank(rows[rows.length - 1]) && !rows[rows.length - 1]._f) rows.pop();
        if (lockHit) { lockHit = false; toast(LOCKED, true); }
        const had = bad.length;
        changed(); render();
        if (bad.length > had) toast('Vượt giới hạn tiến độ ở sheet Thông tin. ' + badText(bad[bad.length - 1]), true);
      }
      // Đóng hộp thoại xong ô nhập vẫn có focus nhưng Chrome bỏ mất con trỏ, gõ không ra chữ: đặt lại con trỏ
      const caret = () => px.setSelectionRange(px.value.length, px.value.length);
      function edit(initial) {
        if (!canEdit || editing || focus.c < 0) return;
        const { r, c } = focus, cell = cellAt(r, c); if (!cell) return;
        const old = show(cols[c][4], rows[r] && rows[r][cols[c][0]]);
        editing = true; px.dataset.old = old; px.dataset.r = r; px.dataset.c = c;
        px.value = initial != null ? initial : old; px.classList.add('on'); place(cell); px.focus();
        if (initial == null) px.select();
      }
      function endEdit(save) {
        if (!editing) return;
        editing = false; px.classList.remove('on');
        const r = +px.dataset.r, c = +px.dataset.c, v = px.value; px.value = '';
        if (save && v !== px.dataset.old) { snapshot(); write(r, c, v); commit(); } else paint();
        px.focus({ preventScroll: true });
      }
      function clearSel() {
        if (!canEdit) return;
        const b = box(); snapshot();
        b.rs.forEach((r) => { if (rows[r]) for (let c = b.c1; c <= b.c2; c++) write(r, c, ''); });
        commit();
      }
      function copyText() { const b = box(); return b.rs.map((r) => { const out = []; for (let c = b.c1; c <= b.c2; c++) out.push(show(cols[c][4], rows[r] && rows[r][cols[c][0]]).replace(/[\t\n]/g, ' ')); return out.join('\t'); }).join('\n'); }
      const line1Tabs = (s) => s.includes('\t');
      function paste(text) {
        if (!canEdit || focus.c < 0) return;
        const lines = text.replace(/\r/g, '').replace(/\n$/, '').split('\n'), b = box(), start = pos.get(b.rs[0]);
        snapshot();
        if (lines.length === 1 && !line1Tabs(lines[0]) && (b.rs.length > 1 || b.c2 > b.c1)) {   // dán một giá trị vào vùng chọn: điền cả vùng
          b.rs.forEach((r, i) => { if (!i || r < rows.length) for (let c = b.c1; c <= b.c2; c++) write(r, c, lines[0]); });
          return commit();
        }
        lines.forEach((line, i) => {
          const r = view[start + i] != null ? view[start + i] : view[view.length - 1] + (start + i - view.length + 1);
          line.split('\t').forEach((v, j) => { if (b.c1 + j < cols.length) write(r, b.c1 + j, v); });
        });
        commit();
      }
      function insertRows() { const b = box(); if (!canEdit || b.rs[0] >= rows.length) return; let at = b.rs[0]; while (rows[at] && rows[at].loai === 'dot') at++; snapshot(); rows.splice(at, 0, ...b.rs.map(preset)); commit(); }   // không chen vào giữa các dòng đợt của một công tác
      function deleteRows() {
        if (!canEdit) return;
        const b = box(), auto = isLot ? b.rs.map((r) => rows[r]).filter((r) => r && r._id) : [];
        if (auto.length) {   // dòng cộng dồn từ dự toán: xóa thì sẽ tự hiện lại, nên chuyển nhóm
          if (group === 'kn') return toast('Dòng này lấy từ dự toán. Muốn bỏ hẳn, xóa ở sheet Danh mục công tác.', true);
          moveClass(auto, 'kn'); render(); return toast(`Đã chuyển ${auto.length} vật liệu sang sheet VL không nghiệm thu.`);
        }
        const gone = new Set(b.rs.map((r) => rows[r]).filter(Boolean));
        if (isVL) {   // xóa công tác: xóa luôn các đợt; vật liệu, nhân công, máy còn lại sẽ dính vào công tác phía trên nên hỏi
          const kids = []; let w = null;
          rows.forEach((r) => { if (!r) return; const k = kindOf(r); if (k === 'hm') w = null; else if (k === 'ct') w = r; else if (w && gone.has(w) && !gone.has(r)) kids.push(r); });
          kids.filter((r) => r.loai === 'dot').forEach((r) => gone.add(r));
          const rest = kids.filter((r) => r.loai !== 'dot' && !blank(r));
          if (rest.length && confirm(`Xóa luôn ${rest.length} dòng vật liệu, nhân công, máy của công tác này?\nChọn Hủy: chỉ xóa dòng công tác, các dòng này sẽ thuộc về công tác phía trên.`)) rest.forEach((r) => gone.add(r));
        }
        if ([...gone].some((r) => r.chot)) return toast(LOCKED, true);
        snapshot(); [...b.rs].reverse().forEach((r) => { if (r < rows.length && !rows[r]) rows.splice(r, 1); });
        for (let i = rows.length - 1; i >= 0; i--) if (gone.has(rows[i])) rows.splice(i, 1);
        commit();
      }

      table.addEventListener('mousedown', (e) => {
        const x = e.target.closest('td[data-c]'); if (!x) return;
        endEdit(true);
        if (e.button === 2 && x.classList.contains('in')) return;
        e.preventDefault(); px.focus({ preventScroll: true }); if (!editing) caret();
        dragging = e.button === 0; go(+x.dataset.r, +x.dataset.c, e.shiftKey);
      });
      table.addEventListener('mouseover', (e) => { const x = dragging && e.target.closest('td[data-c]'); if (x && (+x.dataset.r !== focus.r || +x.dataset.c !== focus.c)) go(+x.dataset.r, +x.dataset.c, true); });
      const stopDrag = () => (dragging = false);
      document.addEventListener('mouseup', stopDrag);
      document.addEventListener('mousedown', closeMenu);
      table.addEventListener('dblclick', (e) => { if (e.target.closest('td[data-c]')) edit(); });
      px.addEventListener('keydown', (e) => {
        if (!e.key) return;   // sự kiện do trình duyệt tự điền form phát ra
        const style = (e.ctrlKey || e.metaKey) && !e.altKey && ['b', 'i', 'u'].includes(e.key.toLowerCase()) ? e.key.toLowerCase() : '';
        if (style) { e.preventDefault(); if (!editing) { const on = !fmtOf()[style]; applyFmt((f) => { if (on) f[style] = true; else delete f[style]; }); } return; }
        if (editing) {
          if (e.isComposing) return;
          const mv = { Enter: [e.shiftKey ? -1 : 1, 0], Tab: [0, e.shiftKey ? -1 : 1], ArrowUp: [-1, 0], ArrowDown: [1, 0] }[e.key];
          if (e.key === 'Escape') { e.preventDefault(); editing && (px.value = px.dataset.old, endEdit(false)); }
          else if (mv) { e.preventDefault(); endEdit(true); step(...mv); }
          return;
        }
        if (e.code === 'Space' && focus.c < 0 && !e.ctrlKey && !e.metaKey) { e.preventDefault(); toggleChecked(); return; }
        const move = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], Enter: [1, 0], Tab: [0, e.shiftKey ? -1 : 1] }[e.key];
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); e.shiftKey ? doRedo() : doUndo(); }
        else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'y') { e.preventDefault(); doRedo(); }
        else if (e.ctrlKey || e.metaKey) return;
        else if (move) { e.preventDefault(); step(move[0], move[1], e.shiftKey && e.key.startsWith('Arrow')); }
        else if (e.key === 'F2') { e.preventDefault(); edit(); }
        else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); clearSel(); }
        else if (e.key === 'Insert') { e.preventDefault(); insertRows(); }
        else if ((e.key.length === 1 || e.key === 'Process' || e.key === 'Dead') && !e.altKey && canEdit && focus.c >= 0) {
          const cell = cellAt(focus.r, focus.c); if (!cell) return;
          editing = true; px.dataset.old = show(cols[focus.c][4], rows[focus.r] && rows[focus.r][cols[focus.c][0]]); px.dataset.r = focus.r; px.dataset.c = focus.c;
          px.value = ''; caret(); px.classList.add('on'); place(cell);       // ký tự đang gõ rơi thẳng vào ô này (không đổi focus, nên gõ Telex không mất chữ)
        }
      });
      px.addEventListener('input', () => {   // chữ vào mà không qua keydown (bàn phím điện thoại, bộ gõ): vẫn mở ô để sửa
        if (focus.c < 0) { if (px.value === ' ') toggleChecked(); px.value = ''; return; }
        if (editing || !canEdit || !px.value) return;
        const cell = cellAt(focus.r, focus.c); if (!cell) { px.value = ''; return; }
        editing = true; px.dataset.old = show(cols[focus.c][4], rows[focus.r] && rows[focus.r][cols[focus.c][0]]); px.dataset.r = focus.r; px.dataset.c = focus.c;
        px.classList.add('on'); place(cell); px.setSelectionRange(px.value.length, px.value.length);
      });
      px.addEventListener('blur', () => { if (editing) endEdit(true); });
      px.addEventListener('copy', (e) => { if (editing) return; e.preventDefault(); e.clipboardData.setData('text/plain', copyText()); });
      px.addEventListener('cut', (e) => { if (editing) return; e.preventDefault(); e.clipboardData.setData('text/plain', copyText()); clearSel(); });
      px.addEventListener('paste', (e) => { if (editing) return; e.preventDefault(); paste(e.clipboardData.getData('text/plain')); });

      function setKind(k) {
        if (!canEdit) return;
        const list = box().rs.filter((r) => rows[r] && !isHeading(rows[r]) && rows[r].loai !== 'dot' && !rows[r].chot);
        if (!list.length) return;
        snapshot(); list.forEach((r) => { rows[r].loai = k; }); commit();
      }
      table.addEventListener('contextmenu', (e) => {
        if ((!canEdit && !isVL) || !e.target.closest('td[data-c]')) return;
        const mats = () => box().rs.map((r) => rows[r]).filter((r) => r && r.ten && (isLot || kindOf(r) === 'vl'));
        const works = () => box().rs.map((r) => rows[r]).filter((r) => r && kindOf(r) === 'ct');
        e.preventDefault();
        const item = (label, fn) => h('button', { type: 'button', on: { click: () => { closeMenu(); fn(); px.focus({ preventScroll: true }); } } }, label);
        popup(e.clientX, e.clientY, canEdit ? [item('Chèn hàng', insertRows), item('Xóa hàng', deleteRows), item('Xóa nội dung', clearSel)] : null,
          (isVL || isLot) && canEdit && mats().length ? ['ht', 'dv', 'kn'].filter((c) => c !== group).map((c) => item('Chuyển sang: VL ' + LABEL[c].toLowerCase(), () => { const list = mats(); if (!isLot) snapshot(); moveClass(list, c); render(); })) : null,
          sheet === 'vl' && canEdit && works().length ? item(works().every(noDoc) ? 'Có lập biên bản nghiệm thu' : 'Không lập biên bản nghiệm thu', () => { const list = works(), off = list.every(noDoc); snapshot(); list.forEach((w) => { if (off) delete w.nhom; else w.nhom = NO_DOC; }); commit(); }) : null,
          isPile && canEdit && box().rs.some((r) => rows[r]) ? [['ket_luan_coc', 'Đạt'], ['ket_luan_coc', 'Có điều kiện'], ['ket_luan_coc', 'Không đạt'], ['loai_coc', 'Thí nghiệm'], ['loai_coc', 'Đại trà']]
            .map(([k, v]) => item(`${k === 'loai_coc' ? 'Loại cọc' : 'Kết luận'}: ${v}`, () => { const list = box().rs.filter((r) => rows[r]); snapshot(); list.forEach((r) => { rows[r][k] = v; }); commit(); })) : null,
          sheet === 'vl' && canEdit && box().rs.some((r) => rows[r] && ['ct', 'dot'].includes(kindOf(rows[r]))) ? ['Đạt', 'Không đạt', ''].map((v) => item(v ? `Kết luận: ${v}` : 'Bỏ kết luận', () => { const c = cols.findIndex((x) => x[0] === 'ket_luan'), list = box().rs.filter((r) => rows[r] && ['ct', 'dot'].includes(kindOf(rows[r]))); snapshot(); list.forEach((r) => write(r, c, v)); commit(); })) : null,
          (isVL || isLot) && canEdit ? [item('Chốt số, ngày biên bản', () => lockRows(true)), item('Mở chốt', () => lockRows(false))] : null,
          sheet === 'vl' && canEdit ? [item('Đặt là công tác', () => setKind('ct')), item('Đặt là vật liệu', () => setKind('vl'))] : null);
      });
      function filterMenu(e, col) {
        const [k, , , , type] = col;
        const values = [...new Set(rows.filter((r) => !blank(r)).map((r) => show(type, r[k])))].sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
        const hidden = new Set(filters[k] || []);
        const boxes = values.map((v) => { const i = h('input', { type: 'checkbox', checked: !hidden.has(v) }); return { v, i, el: h('label', {}, i, ' ', v || '(Trống)') }; });
        const q = h('input', { type: 'text', placeholder: 'Tìm…', on: { input: () => boxes.forEach((b) => { b.el.hidden = !b.v.toLowerCase().includes(q.value.toLowerCase()); }) } });
        const all = h('input', { type: 'checkbox', checked: !hidden.size, on: { change: () => boxes.forEach((b) => { if (!b.el.hidden) b.i.checked = all.checked; }) } });
        const rect = e.target.getBoundingClientRect();
        popup(rect.left, rect.bottom, q, h('label', {}, all, ' (Chọn tất cả)'), h('div', { class: 'vals' }, boxes.map((b) => b.el)),
          h('div', { class: 'acts' }, h('button', { type: 'button', class: 'btn sm', on: { click: () => {
            const off = boxes.filter((b) => !b.i.checked || b.el.hidden && q.value).map((b) => b.v);
            if (off.length) filters[k] = new Set(off); else delete filters[k];
            checked.clear(); closeMenu(); render();
          } } }, 'Lọc'), h('button', { type: 'button', class: 'btn alt sm', on: { click: () => { delete filters[k]; closeMenu(); render(); } } }, 'Bỏ lọc')));
      }

      function applyFmt(fn) {
        if (!canEdit) return;
        const b = box(); snapshot();
        b.rs.forEach((r) => {
          while (rows.length <= r) rows.push({});
          const row = rows[r], F = row._f || (row._f = {});
          for (let c = b.c1; c <= b.c2; c++) { const k = cols[c][0], f = F[k] || {}; fn(f, row, k); if (Object.keys(f).length) F[k] = f; else delete F[k]; }
          if (!Object.keys(F).length) delete row._f;
        });
        commit();
      }
      const fmtOf = () => { const r = rows[focus.r]; return (r && r._f && focus.c >= 0 && r._f[cols[focus.c][0]]) || {}; };
      function border(mode) {
        if (!canEdit) return;
        const b = box(); snapshot();
        const last = b.rs[b.rs.length - 1], first = b.rs[0];
        const put = (r, c, side, v) => {
          if (r < 0 || c < 0 || c >= cols.length) return;
          while (rows.length <= r) rows.push({});
          const row = rows[r], F = row._f || (row._f = {}), k = cols[c][0], f = F[k] || (F[k] = {}), bd = f.bd || (f.bd = {});
          bd[side] = v;
          if (!Object.keys(f).length) delete F[k]; if (!Object.keys(F).length) delete row._f;
        };
        const both = (r, c, side, v) => { put(r, c, side, v); const m = { t: [-1, 0, 'b'], b: [1, 0, 't'], l: [0, -1, 'r'], r: [0, 1, 'l'] }[side]; put(r + m[0], c + m[1], m[2], v); };
        b.rs.forEach((r) => {
          for (let c = b.c1; c <= b.c2; c++) {
            const T = r === first, B = r === last, L = c === b.c1, Rt = c === b.c2;
            if (mode === 'default') { const row = rows[r], F = row && row._f; if (F && F[cols[c][0]]) { delete F[cols[c][0]].bd; if (!Object.keys(F[cols[c][0]]).length) delete F[cols[c][0]]; if (!Object.keys(F).length) delete row._f; } continue; }
            const v = mode === 'none' ? 'n' : 's', every = mode === 'all' || mode === 'none';
            if (every || (['outer', 'top'].includes(mode) && T)) both(r, c, 't', v);
            if (every || (['outer', 'bottom'].includes(mode) && B)) both(r, c, 'b', v);
            if (every || (['outer', 'left'].includes(mode) && L)) both(r, c, 'l', v);
            if (every || (['outer', 'right'].includes(mode) && Rt)) both(r, c, 'r', v);
          }
        });
        commit();
      }

      render();
      return {
        el: scroll,
        picked: () => { const t = rows.filter((r) => checked.has(r) && inGroup(r) && !isHeading(r)); return t.length ? t : box().rs.map((r) => rows[r]).filter((r) => r && !isHeading(r) && inGroup(r)); },   // dòng đã tick, không có thì các dòng đang bôi
        redraw: (fn) => { snapshot(); fn(); commit(); },
        selected: () => rows.filter((r) => checked.has(r) && inGroup(r) && !isHeading(r) && !hiddenRow(r)),
        mode: () => (sheet === 'vl' ? mode : null), setMode: (m) => { mode = m; checked.clear(); render(); },
        toCol: (k) => { const c = cols.findIndex((x) => x[0] === k), a = table.querySelectorAll('tr.filt th')[c + 1]; if (a) scroll.scrollLeft = a.offsetLeft - 136; go(pos.has(focus.r) ? focus.r : view[0] || 0, c); },
        reveal: (row, col) => { const i = rows.indexOf(row); if (i < 0) return; Object.keys(filters).forEach((k) => delete filters[k]); if (hiddenRow(row)) mode = ''; render(); go(i, Math.max(0, cols.findIndex((c) => c[0] === (col || 'ten')))); },
        flush: () => endEdit(true),
        sig: () => (isLot ? Math.random() : JSON.stringify([rows, isVL ? planNow() : isPile ? proj.data.coc_yc : null])),   // sheet cộng dồn luôn tính lại khi mở;   // đổi mốc ở Thông tin cũng phải vẽ lại
        refresh: () => { undo.length = redoSt.length = 0; render(); },
        fmtOf, border, undo: doUndo, redo: doRedo, canUndo: () => canEdit && undo.length > 0, canRedo: () => canEdit && redoSt.length > 0,
        focus: () => px.focus({ preventScroll: true }),
        set: (patch) => applyFmt((f) => { for (const k in patch) { if (patch[k] == null || patch[k] === false) delete f[k]; else f[k] = patch[k]; } }),
        toggle: (k) => { const on = !fmtOf()[k]; applyFmt((f) => { if (on) f[k] = true; else delete f[k]; }); },
        decimals: (d) => applyFmt((f, row, k) => { if (d === null) delete f.dec; else f.dec = Math.max(0, Math.min(8, (f.dec != null ? f.dec : decimalsOf(row[k])) + d)); }),
        add(list, replace) {
          snapshot();
          if (replace) rows.splice(0, rows.length);
          rows.push(...list); checked.clear(); commit();
        },
        destroy() { if (sizer) sizer.disconnect(); endEdit(true); closeMenu(); document.removeEventListener('mouseup', stopDrag); document.removeEventListener('mousedown', closeMenu); },
      };
    }

    // ----- Nhập Excel dự toán -----
    const fileIn = h('input', { type: 'file', accept: '.xlsx,.xlsm,.xls,.csv', hidden: true, on: { change: async () => {
      const file = fileIn.files[0]; fileIn.value = ''; if (!file) return;
      try { await lazy('excel-import'); await lazy('excel-detect'); const wb = await window.DtioExcel.open(file); wb.fileName = file.name; await importFile(wb); } catch (e) { fail(e); }
    } } });
    // Sheet Excel nào ứng với sheet còn lại (xếp theo độ ưu tiên); bỏ các bảng giá, phân tích, chênh lệch
    const PARTNER = { td: [/công trình/, /tiến độ/, /tiên lượng/, /dự toán/, /khối lượng/], vl: [/tổng hợp (vật liệu|vật tư)/, /vật liệu/, /vật tư/] };
    const SKIP = { td: /giá|phân tích|chênh lệch|tổng hợp|vật liệu|vật tư/, vl: /giá|phân tích|chênh lệch/ };
    async function findPartner(wb, kind, usedName) {
      const names = wb.names.map((n) => n.normalize('NFC').toLowerCase());
      for (const re of PARTNER[kind]) {
        for (let i = 0; i < names.length; i++) {
          if (wb.names[i] === usedName || !re.test(names[i]) || SKIP[kind].test(names[i])) continue;
          const sh = await wb.load(i), g = window.DtioExcel.guess(sh, false);
          if (g.start > 1 && g.cols.name >= 0 && (g.cols.code >= 0 || g.cols.unit >= 0)) return { sheet: sh, cols: g.cols, start: g.start };
        }
      }
      return null;
    }
    // File dự toán có bảng hao phí: nhập tự động cả công tác, vật liệu, nhân công, máy; không nhận ra thì khai báo cột bằng tay
    async function importFile(wb) {
      if (current !== 'vl') { current = 'vl'; draw(); }
      toast('Đang đọc file dự toán…');
      const read = async (opts) => {
        const x = await window.DtioExcel.readEstimate(wb, opts);
        if (x && !x.parts.some((p) => p.works.some((w) => w.res.length))) { try { x.norms = fillNorms(x, await loadNorms()); } catch (e) { /* chưa tải được định mức: vẫn nhập công tác */ } }
        return x;
      };
      let est = null; try { est = await read(); } catch (e) { /* file lạ: chuyển sang khai báo cột */ }
      if (!est) { toast('Không tìm thấy bảng công tác trong file. Hãy chỉ sheet và cột cần lấy.', true); return importDialog(wb); }
      const plan = planOf()[''] || {}, had = bang.vatlieu.some((r) => r && r.ten), num = (x) => Math.round(x).toLocaleString('vi-VN');
      const field = (type, value, attrs) => h('input', { type, value: value || '', ...attrs });
      const bd = field('date', plan.bd), kt = field('date', plan.kt), crew = field('number', plan.nguoi || 10, { min: 1, max: 1000 }), replace = h('input', { type: 'checkbox', checked: had }), split = h('input', { type: 'checkbox', checked: !phased(est.parts.map((p) => p.name)) }), tt38 = h('input', { type: 'checkbox', checked: true });
      const tang = field('number', plan.tang || (/(\d{1,3})\s*tầng/i.exec([est.info.du_an, est.info.hang_muc, ...est.parts.map((p) => p.name)].filter(Boolean).join(' ').normalize('NFC')) || [])[1] || (/(\d{1,3})[\s_.-]*tang/i.exec(wb.fileName || '') || [])[1], { min: 0, max: 200, placeholder: 'không có' }), dot = h('input', { type: 'checkbox', checked: true });
      const info = h('p', { class: 'muted small' }), head = h('p', {}), checks = h('ul', { class: 'est-checks' }), splitLine = h('label', { class: 'xl-check' }, split, 'Mỗi hạng mục là một nhà, làm lần lượt từng hạng mục (bỏ chọn: xếp chung cả công trình theo trình tự thi công)'), normLine = h('label', { class: 'xl-check' }, tt38, h('span', {}));
      const pick = (list, value, none) => h('select', {}, list.map((x) => h('option', { value: x.i, selected: x.i === value }, `${x.name} (${x.works} công tác${x.res ? `, ${x.res} dòng hao phí` : ''})`)), none ? h('option', { value: -1, selected: value < 0 }, none) : null);
      const selD = pick(est.details, est.detail, 'Không có: tra định mức TT38/2026'), selQ = pick(est.lists, est.qty, est.details.length ? 'Theo bảng hao phí' : null);
      let works = [], cong = 0;
      const lacking = () => works.filter((w) => !w.res.length && !NO_DOC_WORK.test(low(w.name)) && NORM_CODE.test(w.code) && !/^tt$/i.test(w.code));
      const tell = () => { const span = bd.value && kt.value && kt.value >= bd.value ? daySpan(bd.value, kt.value) : 0; info.textContent = span && cong ? `${span} ngày: cần bình quân ${Math.ceil(cong / span)} người/ngày trên công trường.` : 'Để trống ngày thì chỉ nhập dữ liệu, chưa lập tiến độ.'; };
      function describe() {
        works = est.parts.flatMap((p) => p.works);
        const res = works.flatMap((w) => w.res), n = (k) => res.filter((r) => r.kind === k).length, noQty = works.filter((w) => w.qty == null).length, none = works.filter((w) => !w.res.length).length;
        cong = res.filter((r) => r.kind === 'nc').reduce((a, r) => a + (r.qty || 0), 0);
        head.textContent = `${est.parts.length} hạng mục, ${works.length} công tác, ${n('vl')} dòng vật liệu, ${n('nc')} dòng nhân công (${num(cong)} công), ${n('m')} dòng máy thi công.`;
        const li = (ok, text) => h('li', { class: ok ? 'ok' : 'warn' }, text), s = est.sum;
        checks.replaceChildren(...[
          est.mult.all ? li(est.mult.ok >= est.mult.all * 0.98, `Khối lượng × định mức = hao phí: đúng ${est.mult.ok}/${est.mult.all} dòng đã thử.`) : null,
          s ? li(s.ok === s.all, `So với bảng "${s.sheet}" trong file: khớp ${s.ok}/${s.all} loại.${s.bad.length ? ' Lệch: ' + s.bad.slice(0, 3).map((x) => x.name).join(', ') + (s.bad.length > 3 ? '…' : '') + '.' : ''}`) : null,
          est.norms ? li(!est.norms.miss.length, `File không có bảng hao phí: đã tra định mức TT38/2026 cho ${est.norms.done} công tác${est.norms.miss.length ? `, ${est.norms.miss.length} công tác không tra được (${est.norms.miss[0].why}${est.norms.miss.length > 1 ? '…' : ''})` : ''}.`) : none ? li(false, `${none} công tác chưa có hao phí trong file.`) : null,
          noQty ? li(false, `${noQty} công tác chưa có khối lượng.`) : null,
          est.noValue > 20 ? li(false, 'File có công thức chưa được tính. Nếu số liệu thiếu, hãy mở bằng Excel, bấm Lưu rồi nhập lại.') : null].filter(Boolean));
        splitLine.hidden = est.parts.length < 2;
        const k = lacking().length; normLine.hidden = !k || !!est.norms; normLine.lastChild.textContent = `Tra định mức TT38/2026 cho ${k} công tác chưa có hao phí`;
        tell();
      }
      const change = async () => {
        try { const x = await read({ detail: +selD.value, qty: +selQ.value }); if (!x) throw new Error('Cần chọn ít nhất một sheet có công tác.'); est = x; describe(); }
        catch (e) { fail(e); selD.value = String(est.detail); selQ.value = String(est.qty); }
      };
      [selD, selQ].forEach((x) => x.addEventListener('change', change)); [bd, kt].forEach((x) => x.addEventListener('input', tell)); describe();
      const how = await new Promise((done) => {
        let out = '';
        const line = (label, el) => h('label', { class: 'xl-imp' }, h('span', {}, label), el);
        const d = h('dialog', { class: 'xl-dialog name-dlg imp-dlg' }, h('form', { on: { submit: (e) => { e.preventDefault(); if (bd.value && kt.value && kt.value < bd.value) { info.textContent = 'Ngày hoàn thành phải sau ngày khởi công.'; return; } out = 'auto'; d.close(); } } },
          h('h3', {}, 'Đã nhận ra file dự toán'), head,
          line('Vật liệu, nhân công, máy lấy từ', selD), line('Khối lượng công tác lấy từ', selQ), checks,
          line('Ngày khởi công', bd), line('Ngày hoàn thành', kt), line('Số người mỗi tổ', crew), line('Số tầng', tang), h('label', { class: 'xl-check' }, dot, 'Tách đợt nghiệm thu theo tầng, theo thời gian (mỗi đợt một bộ biên bản)'), info, splitLine, normLine,
          had ? h('label', { class: 'xl-check' }, replace, 'Thay dữ liệu đang có ở Danh mục công tác') : null,
          h('div', { class: 'bar' }, h('button', { type: 'button', class: 'btn alt', on: { click: () => { out = 'manual'; d.close(); } } }, 'Tự chọn cột'), h('span', { class: 'grow' }),
            h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Hủy'), h('button', { type: 'submit', class: 'btn' }, 'Nhập'))));
        d.addEventListener('close', () => { d.remove(); done(out); });
        document.body.append(d); d.showModal();
      });
      if (how === 'manual') return importDialog(wb);
      if (how !== 'auto') return;
      if (!normLine.hidden && tt38.checked) { try { fillNorms(est, await loadNorms()); } catch (e) { fail(e); } }
      const mine = { ...planOf() }; est.parts.forEach((p) => { delete mine[p.name]; });   // mốc hạng mục của lần nhập trước
      const all = { ...mine, ...(split.checked && bd.value && kt.value ? splitPlan(est.parts, bd.value, kt.value) : {}) };
      all[''] = { ...all[''], bd: bd.value, kt: kt.value, nguoi: +crew.value > 0 ? String(Math.round(+crew.value)) : '', xep: '1', dot: dot.checked ? '1' : '', tang: +tang.value > 0 ? String(Math.round(+tang.value)) : '' };
      proj.data.tien_do_tc = all;
      const blank0 = sampleProject();   // thông tin chung ghi ở đầu bảng Excel: chỉ điền vào ô đang trống hoặc còn chữ mẫu
      Object.entries(est.info).forEach(([k, v]) => { const now = String(proj.data[k] || '').trim(); if (!now || now === blank0[k]) proj.data[k] = v; });
      changed(true);
      // nhập thay: danh sách vật liệu dựng lại từ đầu, chỉ giữ dòng người dùng đã ghi hồ sơ hoặc tự thêm
      if (had && replace.checked) bang.vldv.splice(0, bang.vldv.length, ...bang.vldv.filter((r) => r && (!r._id || r.nguon || r.chung_chi)));
      grid.add(estimateRows(est), had && replace.checked);
      recalc(); changed();
      const count = (c) => bang.vldv.filter((r) => classOf(r) === c).length;
      toast(`Đã nhập ${works.length} công tác. Vật liệu: ${bang.vatlieu.filter((r) => kindOf(r) === 'vl' && classOf(r) === 'ht').length} mẫu hiện trường, ${count('dv')} loại đầu vào, ${count('kn')} loại không nghiệm thu.${!proj.data.coc_nhoi && works.some((r) => /cọc khoan nhồi|khoan tạo lỗ.*cọc|cọc nhồi/i.test(String(r.name || '').normalize('NFC'))) ? ' Dự toán có cọc khoan nhồi: bấm nút "Cọc nhồi" để mở sheet cọc.' : ''}`);
      const none = works.filter((w) => !w.res.some((r) => r.kind !== 'vl') && !NO_DOC_WORK.test(low(w.name))).length;
      if (none) alert(`${none} công tác không có nhân công và máy (ví dụ cửa, trần, vách tính trọn gói) nên đang tạm tính số ngày.\nHãy sửa cột "Số ngày thi công" ở Danh mục công tác hoặc kéo dài thanh ở sheet Tiến độ.`);
    }
    async function importDialog(wb) {
      const target = current;
      const want = target === 'vl' ? /vật liệu|vật tư/i : /công trình|dự toán|tiên lượng|khối lượng|tiến độ/i;
      const FIELDS = [['ma', 'code'], ['ten', 'name'], ['dv', 'unit'], ['kl', 'qty']];
      const read = ({ sheet: sh, opts: o }) => {
        const text = (c) => { if (!c || c.v == null) return ''; if (typeof c.v === 'number') return String(Math.round(c.v * 1e6) / 1e6).replace('.', ','); const s = String(c.v).trim(); return o.tcvn ? window.DtioExcel.tcvn3(s) : s; };
        const out = []; let noQty = 0, group = '';
        for (let r = Math.max(0, o.start - 1), end = Math.min(sh.nrows, o.end || sh.nrows); r < end; r++) {
          const row = sh.rows[r]; if (!row) continue;
          const x = {};
          FIELDS.forEach(([k, f]) => { if (o.cols[f] >= 0) { const v = text(row[o.cols[f]]); if (v) x[k] = v; } });
          if (!x.ten) continue;
          const g = /^(?:[a-d]|[ivx]+|\d)?[\s.)\-]*(vật liệu|nhân công|máy(?: thi công)?)\s*:?$/.exec(x.ten.normalize('NFC').toLowerCase());
          if (g && !x.dv) { group = g[1] === 'vật liệu' ? 'vl' : g[1] === 'nhân công' ? 'nc' : 'm'; continue; }
          if (/^\(?\d+\)?$/.test(x.ten)) continue;          // dòng đánh số cột
          if (/^(hạng mục|hm)([\s:.\-]|$)/i.test(x.ten.normalize('NFC'))) { out.push({ ma: 'HM', ten: x.ten }); group = ''; continue; }
          if (!x.ma && !x.dv) continue;                        // diễn giải, tiêu đề, tổng cộng
          if (!x.kl) noQty++;
          if (NORM_CODE.test(x.ma || '')) group = ''; else if (group) x.loai = group;
          out.push(x);
        }
        let n = 0; out.forEach((x) => { if (!isHeading(x)) x.stt = String(++n); });
        return { out, n, noQty };
      };
      const res = await window.DtioExcel.mapDialog(wb, wb.fileName, {
        title: 'Nhập Excel vào sheet ' + SHEETS.find((s) => s[0] === target)[1],
        sheet: Math.max(0, wb.names.findIndex((n) => want.test(n.normalize('NFC')))),
        noMeasure: true,
        info: (st) => { const { n, noQty } = read(st); return `${n} dòng sẽ được nhập.` + (noQty ? ` ${noQty} dòng trống khối lượng.` : ''); }
      });
      if (!res) return;
      const { out } = read(res);
      if (!out.length) return toast('Không có dòng nào để nhập. Kiểm tra lại cột đã chọn.', true);
      grid.add(out, res.replace);
      let msg = `Đã nhập ${out.length} dòng.`;
      // File có luôn dữ liệu cho sheet còn lại: nhập cùng lúc (chỉ khi sheet đó đang trống, không ghi đè)
      const other = target === 'vl' ? 'td' : 'vl';
      if (!bang[ROWKEY[other]].length) {
        try {
          const p = await findPartner(wb, other, res.sheet.name);
          const more = p ? read({ sheet: p.sheet, opts: { start: p.start, end: 0, cols: p.cols, tcvn: res.opts.tcvn } }).out : [];
          if (more.some((x) => !isHeading(x))) {
            bang[ROWKEY[other]].push(...more); changed();
            msg += ` Đã nhập luôn ${more.length} dòng vào sheet ${SHEETS.find((s) => s[0] === other)[1]} (từ sheet "${p.sheet.name}").`;
          }
        } catch (e) { msg += ' Chưa nhập được sheet còn lại, hãy nhập thêm ở sheet đó.'; }
      }
      toast(msg);
    }

    // ----- Hộp thoại bản quyền (nút IO) -----
    function aboutDialog() {
      const svg = (d) => `<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${d}"/></svg>`;
      const pin = 'M12 21s-7-6-7-11a7 7 0 0 1 14 0c0 5-7 11-7 11zM12 12.5a2.5 2.5 0 1 0 0-5 2.5 2.5 0 0 0 0 5z';
      const item = (d, label, value, href, action) => h(href ? 'a' : 'div', { class: 'about-item', ...(href ? { href, target: href.startsWith('tel:') ? '_self' : '_blank', rel: 'noopener' } : {}) },
        h('span', { class: 'about-ico' }, ico(svg(d))), h('span', { class: 'about-text' }, h('small', {}, label), h('b', {}, value)), action ? h('em', {}, action + ' →') : null);
      const dlg = h('dialog', { class: 'about-dlg', 'aria-label': 'Bản quyền tác giả' },
        h('div', { class: 'about-head' }, h('span', { class: 'about-mark' }, ico(svg('M5 21V4h10v17M15 9h4v12M3 21h18M8 8h4M8 12h4M8 16h4'))),
          h('div', {}, h('small', {}, 'Bản quyền tác giả thuộc về:'), h('h3', {}, 'TT bồi dưỡng nghiệp vụ kỹ sư xây dựng Đà Nẵng')),
          h('button', { type: 'button', class: 'about-x', 'aria-label': 'Đóng', on: { click: () => dlg.close() } }, '×')),
        h('div', { class: 'about-body' },
          item('M6 3h8l4 4v14H6zM14 3v4h4M9 12h6M9 16h6', 'Mã số thuế', '049086015941'),
          item(pin, 'Địa chỉ cơ sở 1', '45 Lê Quý Đôn – Đà Nẵng'),
          item(pin, 'Địa chỉ cơ sở 2', 'Kiệt 382/số 33 Núi Thành – Đà Nẵng'),
          item('M5 4h4l2 5-2.5 1.5a12 12 0 0 0 5 5L15 13l5 2v4a2 2 0 0 1-2 2A15 15 0 0 1 3 6a2 2 0 0 1 2-2z', 'Số điện thoại liên hệ', '0987 368 907', 'tel:0987368907', 'Gọi ngay'),
          item('M21 11.5a8.5 8 0 0 1-12.5 7L3 20l1.5-4.5A8.500 8 0 1 1 21 11.5zM8 10h8M8 13h5', 'Zalo liên hệ', 'TT bồi dưỡng nghiệp vụ KSXD ĐN', 'https://zalo.me/1683540312005804068', 'Mở Zalo')));
      dlg.addEventListener('click', (e) => { if (e.target === dlg) dlg.close(); });
      dlg.addEventListener('close', () => dlg.remove());
      document.body.append(dlg); dlg.showModal();
    }

    // ----- Xuất Word -----
    // Tới sheet, dòng cần sửa
    function jumpTo(x) {
      if (current !== x.sheet) { current = x.sheet; draw(); }
      if (x.row && grid) setTimeout(() => grid && grid.reveal(x.row, x.col), 30);
    }
    function chooseExports() {
      return new Promise((done) => {
        recalc();
        const found = [...audit(proj.data, bang.vatlieu, bang.vldv, sampleProject()), ...(hasPiles() ? P.audit(bang.coc, P.common(proj.data)) : [])];
        let out = [];
        const lockIn = h('input', { type: 'checkbox' });
        const boxes = [...EXPORTS, ...(hasPiles() ? [['coc', 'Xuất hồ sơ cọc khoan nhồi']] : [])].map(([k, label]) => [k, h('input', { type: 'checkbox', checked: true }), label]);
        const d = h('dialog', { class: 'xl-dialog' }, h('form', { on: { submit: (e) => { e.preventDefault(); out = boxes.filter(([, b]) => b.checked).map(([k]) => k); if (out.length && lockIn.checked) out.push('chot'); d.close(); } } },
          h('h3', {}, 'Xuất file Word'),
          boxes.map(([, b, label]) => h('label', { class: 'xl-check' }, b, label)),
          canEdit ? h('label', { class: 'xl-check' }, lockIn, 'Xuất xong thì chốt số, ngày các biên bản này (để sửa dự toán, tiến độ không làm đổi)') : null,
          found.length ? h('div', { class: 'audit' }, h('b', {}, `Nên xem lại trước khi xuất (${found.length})`), h('ul', {}, found.map((x) => h('li', {}, h('button', { type: 'button', title: 'Đến chỗ cần sửa', on: { click: () => { d.close(); jumpTo(x); } } }, x.text))))) : h('p', { class: 'muted small' }, 'Đã kiểm tra: không thấy thiếu thông tin hoặc ngày vô lý.'),
          h('div', { class: 'bar' }, h('span', { class: 'grow' }), h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Hủy'), h('button', { type: 'submit', class: 'btn' }, 'Xuất'))));
        d.addEventListener('close', () => { d.remove(); done(out); });
        document.body.append(d); d.showModal();
      });
    }
    // Nhật ký kèm hao phí TT38; trả null nếu người dùng dừng để sửa các công tác chưa tính được
    async function diaryItems(rows, picked) {
      const { items, missing } = diaryDocs(rows, picked, proj, needNorms(rows, picked) ? await loadNorms() : null, bang.vldv);
      if (missing.length && !confirm(`${missing.length} công tác chưa có hao phí (dự toán không ghi, TT38 không tính được):\n${missing.slice(0, 10).join('\n')}${missing.length > 10 ? '\n…' : ''}\n\nVẫn xuất nhật ký?`)) return null;
      return items;
    }
    async function batchDiary() {
      if (ME.guest) return ctx.needLogin();
      try {
        if (active.flush) await active.flush();   // lưu mẫu đang sửa dở trước khi trộn
        const picked = build('vl').grid.selected();
        recalc();
        const items = await diaryItems(bang.vatlieu, picked);
        if (!items) return;
        if (!items.length) return toast('Chưa có ngày thi công để lập nhật ký.', true);
        if (!confirm(`Sẽ xuất ${items.length} ngày nhật ký (${picked.length ? 'theo các dòng đã tick' : 'tất cả công tác'}). Tiếp tục?`)) return;
        if (await ctx.exportDocs(proj, items, `${slug(proj.name)}-nhat-ky-${new Date().toISOString().slice(0, 10)}`) && ME.pro) toast(`Đã xuất ${items.length} ngày nhật ký.`);
      } catch (e) { fail(e); }
    }
    async function exportCatalog(only) {   // only: xuất ngay các loại này, không hỏi
      const what = new Set(only || await chooseExports());
      if (!what.size) return;
      if (active.flush) await active.flush();   // lưu mẫu đang sửa dở trước khi trộn
      if (grid) grid.flush();
      recalc();
      const rows = bang.vatlieu, picked = build('vl').grid.selected(), mats = pickedMats(picked), tpl = (c) => templates.find((t) => t.code === c);
      try {
        const items = [];
        if (what.has('xd')) items.push(...zipPairs(workDocs(tpl('PYC'), rows, picked, proj), workDocs(tpl('BBNT-CV'), rows, picked, proj)));
        if (what.has('ht')) items.push(...siteDocs(tpl('BBLM-BT'), rows, picked, proj));
        if (what.has('dv')) {
          const take = new Map(inputDocs(tpl('BBLM-VL'), bang.vldv, mats, proj).map((x) => [x.doc.number.split('/')[0], x]));
          inputDocs(tpl('BBNT-VL-A'), bang.vldv, mats, proj).forEach((x) => { const s = take.get(x.doc.number.split('/')[0]); if (s) items.push(s); items.push(x); });
        }
        if (what.has('nk')) {
          const diary = await diaryItems(rows, picked);
          if (!diary) return;
          items.push(...diary);
        }
        const piles = hasPiles() && (what.has('coc') || what.has('list')) ? P.docs(P.FORMS.map((x) => x[0]), bang.coc, build('coc').grid.selected(), proj, templates, R, { blank: !anyPileDate() }) : [];
        if (what.has('coc')) items.push(...piles);
        const toc = what.has('list') ? listHtml(rows, picked, bang.vldv, mats, piles) : '';
        if (!items.length && !toc) return toast('Không có dữ liệu để xuất.', true);
        if (items.length > 30 && !confirm(`Sẽ xuất ${items.length} biên bản / ngày nhật ký${picked.length || mats.length ? ' (theo các dòng đã tick)' : ''}. Tiếp tục?`)) return;
        if (await ctx.exportDocs(proj, items, `${slug(proj.name)}-ho-so-${new Date().toISOString().slice(0, 10)}`, toc)) {
          const lock = [...(what.has('xd') || what.has('ht') ? pickGroups(rows, picked).flatMap((g) => { const u = unitsOf(g, new Set(picked)); return u.length === g.dots.length || !g.dots.length ? [g.w] : u; }) : []), ...(what.has('dv') ? inputMats(bang.vldv).filter((r) => !mats.length || mats.includes(r)) : [])];
          if (what.has('chot') && lock.length) { const n = lockGroups(lock, true); recalc(); changed(); if (grid) grid.refresh(); toast(`Đã xuất hồ sơ và chốt ${n} dòng.`); } else if (ME.pro) toast('Đã xuất hồ sơ.');
        }
      } catch (e) { fail(e); }
    }
    const batchFiles = (what) => (ME.guest ? ctx.needLogin() : exportCatalog(what));
    // Xuất hàng loạt từ sheet NT công việc: trộn dữ liệu Danh mục công tác vào mẫu đang chọn
    async function batchWork(code) {
      if (ME.guest) return ctx.needLogin();
      const picked = build('vl').grid.selected();
      recalc();
      const items = workDocs(templates.find((t) => t.code === code), bang.vatlieu, picked, proj);
      if (!items.length) return toast('Danh mục công tác chưa có công tác nào (hoặc chưa tick dòng phù hợp).', true);
      if (!confirm(`Sẽ xuất ${items.length} ${code === 'PYC' ? 'phiếu yêu cầu' : 'biên bản'} (${picked.length ? 'theo các dòng đã tick' : 'tất cả công tác'}). Tiếp tục?`)) return;
      if (active.flush) await active.flush();   // lưu mẫu đang sửa dở trước khi trộn
      if (await ctx.exportDocs(proj, items, `${slug(proj.name)}-${code}-${new Date().toISOString().slice(0, 10)}`) && ME.pro) toast(`Đã xuất ${items.length} văn bản.`);
    }

    // ----- Chốt số, ngày biên bản: đã in, đã ký thì sửa dự toán, tiến độ cũng không đổi nữa -----
    function lockGroups(list, on) {   // list: dòng công tác / đợt / vật liệu
      const today = (() => { const d = new Date(); return `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`; })();
      const want = new Set(list), hit = new Set(), put = (r) => { if (on) { if (!r.chot) { r.chot = today; hit.add(r); } if (r.stt && r.loai !== 'dot') r._so = r.stt; } else if (r.chot) { delete r.chot; hit.add(r); } };
      const pin = (r) => { if (r.stt) r._so = r.stt; };
      workGroups(bang.vatlieu).forEach((g) => {
        const all = [g.w, ...g.dots, ...g.mats.filter((m) => m !== g.w && classOf(m) === 'ht')], mine = want.has(g.w) ? all : all.filter((r) => want.has(r));
        if (!mine.length) return;
        mine.forEach(put);
        if (on && g.dots.length && g.dots.every((d) => d.chot)) put(g.w);
        if (all.some((r) => r.chot)) all.filter((r) => r.loai !== 'dot').forEach(pin); else all.forEach((r) => { delete r._so; });   // còn đợt đã chốt thì số của công tác, số mẫu cũng giữ
      });
      bang.vldv.forEach((r) => { if (!want.has(r)) return; put(r); if (!on) delete r._so; });
      return hit.size;
    }
    function lockRows(on) {
      if (!grid) return;
      grid.flush();
      const list = grid.picked(), n = list.length;
      if (!n) return toast('Tick hoặc bôi các dòng cần chốt trước.', true);
      if (!on && !confirm('Mở chốt: số và ngày của các biên bản này sẽ tính lại theo dữ liệu hiện tại, có thể khác bản đã ký. Tiếp tục?')) return;
      let hit = 0;
      grid.redraw(() => { hit = lockGroups(list, on); });
      toast(hit ? (on ? `Đã chốt ${hit} dòng: số, ngày, giờ, khối lượng giữ nguyên khi sửa dự toán hoặc tiến độ.` : `Đã mở chốt ${hit} dòng.`) : on ? 'Các dòng này đã chốt rồi.' : 'Các dòng này chưa chốt.');
    }
    // ----- Tách đợt nghiệm thu theo tầng, theo thời gian -----
    async function splitDots() {
      const x = planOf()[''] || {}, on = h('input', { type: 'checkbox', checked: true }), tang = h('input', { type: 'number', min: 0, max: 200, value: x.tang || '', placeholder: 'không có' });
      const works = bang.vatlieu.filter((r) => r && kindOf(r) === 'ct' && !noDoc(r)), late = castLate(bang.vatlieu).length, locked = works.filter((r) => r.chot).length;
      if (!await ask('Tách đợt nghiệm thu', '', () => [h('label', { class: 'xl-check' }, on, 'Tự gợi ý số đợt cho từng công tác'), h('label', { class: 'xl-imp' }, h('span', {}, 'Số tầng (phần thân, hoàn thiện)'), tang),
        h('p', { class: 'muted small' }, 'Phần thân và hoàn thiện: mỗi tầng một đợt. Việc khác dài hơn 14 ngày: khoảng 2 tuần một đợt. Mỗi đợt có phiếu yêu cầu, biên bản lấy mẫu và biên bản nghiệm thu riêng; cốt thép, ván khuôn của tầng nào nghiệm thu xong mới đổ bê tông tầng đó. Sửa số đợt ở cột "Số đợt" (gõ 1 nếu không tách), sửa tên đợt ngay tại dòng.'),
        x.xep && +x.nguoi > 0 ? null : h('p', { class: 'warn small' }, 'Tiến độ dự án này chưa xếp theo trình tự, nên các đợt chỉ chia đều ngày. Muốn đúng thứ tự cốt thép → bê tông từng tầng: vào sheet Tiến độ, bấm "Xếp theo trình tự".'),
        h('p', { class: 'warn small' }, `Ngày và số biên bản của công tác chưa chốt sẽ đổi${locked ? ` (${locked} công tác đã chốt giữ nguyên)` : ''}. Biên bản nào đã ký thì chốt trước.${late ? ` Hiện có ${late} công tác cốt thép, ván khuôn nghiệm thu sau khi đổ bê tông.` : ''}`)], 'Áp dụng')) return;
      const n = Math.round(+tang.value) || 0;
      grid.redraw(() => { proj.data.tien_do_tc = { ...planOf(), '': { ...x, dot: on.checked ? '1' : '', tang: n > 0 ? String(n) : '' } }; });
      changed(true);
      toast(on.checked ? `Đã tách: ${bang.vatlieu.filter((r) => r && r.loai === 'dot').length} đợt của ${dotsByWork(bang.vatlieu).size} công tác.` : 'Đã tắt tự gợi ý số đợt.');
    }

    // ----- Cọc khoan nhồi: nút bật/tắt, thanh công cụ của sheet, xuất hàng loạt -----
    const hasPiles = () => !!proj.data.coc_nhoi && P.piles(bang.coc).length > 0;
    const anyPileDate = () => bang.coc.some((r) => r && (r.khoan_bd || r.khoan_kt || r.bt_bd));
    let pileInfo = () => {};
    const syncPile = () => { pileBtn.setAttribute('aria-pressed', String(!!proj.data.coc_nhoi)); pileBtn.classList.toggle('on', !!proj.data.coc_nhoi); };
    function togglePile() {
      const on = !proj.data.coc_nhoi;
      if (on) proj.data.coc_nhoi = '1'; else delete proj.data.coc_nhoi;
      if (on) current = 'coc'; else if (PILE_SHEETS.includes(current)) current = 'vl';
      syncPile(); changed(true); drawAll();
      toast(on ? 'Đã bật cọc khoan nhồi: sheet "Cọc khoan nhồi" để nhập số liệu, sheet "BB cọc khoan nhồi" để xuất biểu mẫu.' : 'Đã tắt cọc khoan nhồi. Số liệu cọc vẫn được giữ.');
    }
    const ask = (title, cls, body, okText) => new Promise((done) => {   // hộp thoại có nút Hủy / đồng ý
      let ok = false;
      const d = h('dialog', { class: 'xl-dialog name-dlg ' + cls }, h('form', { on: { submit: (e) => { e.preventDefault(); ok = true; d.close(); } } }, h('h3', {}, title), body(() => d.close()),
        h('div', { class: 'bar' }, h('span', { class: 'grow' }), h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Hủy'), h('button', { type: 'submit', class: 'btn' }, okText))));
      d.addEventListener('close', () => { d.remove(); done(ok); });
      document.body.append(d); d.showModal();
    });
    async function addPiles() {
      const first = h('input', { type: 'text', value: 'C1', required: true, maxlength: 30 }), count = h('input', { type: 'number', min: 1, max: 2000, value: 10, required: true });
      const kind = h('select', {}, ['Đại trà', 'Thí nghiệm'].map((x) => h('option', { value: x }, x)));
      if (!await ask('Thêm nhiều cọc', '', () => [h('label', { class: 'xl-imp' }, h('span', {}, 'Số hiệu cọc đầu tiên'), first), h('label', { class: 'xl-imp' }, h('span', {}, 'Số lượng cọc'), count), h('label', { class: 'xl-imp' }, h('span', {}, 'Loại cọc'), kind),
        h('p', { class: 'muted small' }, 'Số hiệu tăng dần (C1, C2…). Số hiệu đã có thì bỏ qua. Đường kính, cao độ, máy khoan lấy từ Thông số chung.')], 'Thêm')) return;
      const names = P.series(first.value, count.value, bang.coc);
      if (!names.length) return toast('Không thêm được cọc nào: số hiệu cần có số ở cuối (ví dụ C1) và chưa có trong bảng.', true);
      grid.add(names.map((x) => ({ so_hieu_coc: x, ...(kind.value === 'Đại trà' ? {} : { loai_coc: kind.value }) }))); toast(`Đã thêm ${names.length} cọc.`);
    }
    async function pileCommon() {
      const Y = P.common(proj.data), inputs = [];
      const ok = await ask('Thông số chung của cọc', 'pile-dlg', () => [h('p', { class: 'muted small' }, 'Dùng cho mọi cọc; ô nào trong bảng đã gõ riêng thì giữ nguyên. Trị số yêu cầu điền sẵn theo TCVN 9395:2012, hãy sửa theo hồ sơ thiết kế của dự án.'),
        P.COMMON.map(([title, list]) => h('fieldset', {}, h('legend', {}, title), list.map(([k, label]) => { const i = h('input', { type: 'text', value: Y[k] || '', maxlength: 500 }); inputs.push([k, i]); return h('label', {}, h('span', {}, label), i); })))], 'Áp dụng');
      if (!ok) return;
      proj.data.coc_yc = Object.fromEntries(inputs.map(([k, i]) => [k, i.value.trim()]));
      recalc(); changed(true); changed(); if (grid) grid.refresh();
    }
    function pileSheet(p) {
      const note = h('span', { class: 'muted small', role: 'status' }), bad = h('button', { type: 'button', class: 'btn sm danger', hidden: true });
      const b = (text, fn, cls) => h('button', { type: 'button', class: 'btn sm ' + (cls || 'alt'), on: { ...tip, click: fn } }, text);
      const jump = h('select', { 'aria-label': 'Đến nhóm cột', on: { change: () => { p.grid.toCol(jump.value); jump.value = ''; p.grid.focus(); } } }, h('option', { value: '' }, 'Đến nhóm cột…'), P.GROUPS.map(([title, , list], i) => h('option', { value: list[0][0] }, title || (i ? 'Kết luận' : 'Số hiệu cọc'))));
      pileInfo = () => {
        const list = P.piles(bang.coc), Y = P.common(proj.data), wrong = list.filter((r) => P.faults(r, Y).length);
        note.textContent = `${list.length} cọc · ${list.filter((r) => r.khoan_kt).length} đã khoan · ${list.filter((r) => r.bt_kt).length} đã đổ bê tông`;
        bad.hidden = !wrong.length; bad.textContent = `⚠ ${wrong.length} cọc cần xem lại`;
        bad.onclick = () => { const [k, label, why] = P.faults(wrong[0], Y)[0]; p.grid.reveal(wrong[0], k); toast(`Cọc ${wrong[0].so_hieu_coc}: ${label.toLowerCase()}. ${why}.`, true); };
      };
      pileInfo();
      return h('div', { class: 'xl-pile' }, h('div', { class: 'dx-bar' }, canEdit ? b('Thêm nhiều cọc', addPiles, 'ok') : null, canEdit ? b('Thông số chung', pileCommon) : null, jump, note, bad, h('span', { class: 'grow' }), b('Xuất hàng loạt', () => batchPiles(), 'ok')), p.grid.el);
    }
    async function batchPiles() {
      if (ME.guest) return ctx.needLogin();
      if (grid) grid.flush();
      recalc();
      const rows = bang.coc, picked = build('coc').grid.selected(), n = picked.length || P.piles(rows).length, found = P.audit(rows, P.common(proj.data));
      if (!n) return toast('Chưa có cọc nào. Nhập số hiệu cọc ở sheet Cọc khoan nhồi.', true);
      const boxes = P.FORMS.map(([c, label]) => [c, h('input', { type: 'checkbox', checked: true }), label]), all = h('input', { type: 'checkbox', checked: true, on: { change: () => boxes.forEach(([, i]) => { i.checked = all.checked; }) } });
      const how = h('select', {}, [['', 'Mỗi biểu mẫu một file'], ['1', 'Mỗi cọc một file']].map(([v, l]) => h('option', { value: v }, l))), blank = h('input', { type: 'checkbox', checked: !anyPileDate() });
      const line = ([, i, label]) => h('label', { class: 'xl-check' }, i, label);
      const ok = await ask('Xuất hồ sơ cọc khoan nhồi', 'imp-dlg', (close) => [h('p', {}, `${n} cọc (${picked.length ? 'theo các dòng đã tick' : 'tất cả các cọc'}).`), h('label', { class: 'xl-check' }, all, 'Chọn tất cả biểu mẫu'),
        h('div', { class: 'pile-forms' }, h('div', {}, h('b', {}, 'Từng cọc'), boxes.slice(0, P.STEPS.length).map(line)), h('div', {}, h('b', {}, 'Cả công trình'), boxes.slice(P.STEPS.length).map(line))),
        h('label', { class: 'xl-imp' }, h('span', {}, 'Xếp file'), how), h('label', { class: 'xl-check' }, blank, 'Xuất cả bước chưa có ngày (để trống ghi tay)'),
        found.length ? h('div', { class: 'audit' }, h('b', {}, `Nên xem lại trước khi xuất (${found.length})`), h('ul', {}, found.map((x) => h('li', {}, h('button', { type: 'button', title: 'Đến chỗ cần sửa', on: { click: () => { close(); jumpTo(x); } } }, x.text))))) : null], 'Xuất');
      if (!ok) return;
      try {
        if (active.flush) await active.flush();   // lưu mẫu đang sửa dở trước khi trộn
        const items = P.docs(boxes.filter(([, i]) => i.checked).map(([c]) => c), rows, picked, proj, templates, R, { blank: blank.checked, byPile: !!how.value });
        if (!items.length) return toast('Không có biên bản nào: các bước đã chọn chưa có ngày. Điền ngày ở sheet Cọc khoan nhồi hoặc tick "Xuất cả bước chưa có ngày".', true);
        if (await ctx.exportDocs(proj, items, `${slug(proj.name)}-coc-khoan-nhoi-${new Date().toISOString().slice(0, 10)}`) && ME.pro) toast(`Đã xuất ${items.length} văn bản cọc khoan nhồi.`);
      } catch (e) { fail(e); }
    }

    // ----- hàng menu 1 -----
    const tip = { mousedown: (e) => e.preventDefault() };   // bấm nút không làm mất ô đang chọn
    const btn = (icon, label, fn, text, cls) => h('button', { type: 'button', class: 'xl-btn' + (text ? ' lbl' : '') + (cls ? ' ' + cls : ''), title: label, 'aria-label': label, on: { ...tip, click: fn } }, ico(icon), text ? h('span', {}, text) : null);
    const sep = () => h('span', { class: 'xl-sep', 'aria-hidden': 'true' });
    const refocus = () => { if (grid) grid.focus(); };
    const openList = () => window.QLOpenProjects();
    const newProject = async () => {
      const name = await askName('Dự án mới', ''); if (!name) return;
      try { const p = await api('POST', '/projects', { name, data: sampleProject() }); location.hash = `#/p/${p.id}/sheet`; } catch (x) { fail(x); }
    };
    const undoBtn = btn(IC.undo, 'Hoàn tác (Ctrl+Z)', () => { grid && grid.undo(); });
    const redoBtn = btn(IC.redo, 'Làm lại (Ctrl+Y)', () => { grid && grid.redo(); });
    const importBtn = btn(IC.xls, 'Nhập file Excel dự toán', () => (ME.guest ? ctx.needLogin() : fileIn.click()), 'Nhập');
    const wordBtn = btn(IC.doc, 'Xuất hàng loạt 5 loại hồ sơ Word (theo dòng đã tick, không tick thì xuất tất cả)', () => (ME.guest ? ctx.needLogin() : exportCatalog()), 'Xuất');
    const pileBtn = btn(IC.pile, 'Bật/tắt hồ sơ cọc khoan nhồi (sheet thông số cọc và sheet biên bản cọc)', togglePile, 'Cọc nhồi', 'pile');
    if (!canEdit) pileBtn.hidden = true;
    syncPile();
    const provSel = h('select', { 'aria-label': 'Tỉnh/thành phố', title: owner ? 'Tỉnh/thành (ghi ở nơi lập biên bản)' : 'Chỉ quản trị viên được đổi tỉnh/thành', disabled: !owner, on: { change: (e) => { proj.data.tinh_thanh = e.target.value; changed(true); if (current === 'thongtin') draw(); } } },
      provinceOptions(proj.data.tinh_thanh, 'Tỉnh/thành'));
    const fsBtn = btn(IC.full, 'Toàn màn hình', () => { if (document.fullscreenElement) document.exitFullscreen(); else document.documentElement.requestFullscreen && document.documentElement.requestFullscreen(); });
    const saveNow = async () => { if (grid) grid.flush(); if (draft) return saveNew(); if (blocked && askAgain) return askAgain(); await save(); if (!blocked && !dirty && !infoDirty) toast('Đã lưu.'); refocus(); };
    saveBtn = !canEdit ? null : btn(IC.save, ME && ME.guest ? 'Lưu ngay (đang dùng thử: lưu trên trình duyệt này)' : 'Lưu lên đám mây', saveNow, 'Lưu', draft && (bang.tiendo.length || bang.vatlieu.length) ? 'need' : '');
    let pageEl = null;
    const onKey = (e) => {
      // Trang đã bị thay (2 lượt tải chồng nhau nên chưa kịp gỡ sự kiện): bỏ qua, tránh bật hộp "Lưu dự án" trên dự án đã lưu
      if (!e.key || !pageEl.isConnected || !(e.ctrlKey || e.metaKey) || e.key.toLowerCase() !== 's') return;
      e.preventDefault();
      if (canEdit && !document.querySelector('dialog[open], .xi-overlay')) saveNow();
    };
    document.addEventListener('keydown', onKey);
    const row1 = h('header', { class: 'xl-row1' },
      h('button', { type: 'button', class: 'xl-btn logo', title: 'Bản quyền tác giả', 'aria-label': 'Bản quyền tác giả', on: { click: aboutDialog } }, ico(IC.logo)),
      btn(IC.open, 'Mở dự án cũ', openList), canEdit ? btn(IC.add, 'Dự án mới', newProject) : null,
      saveBtn,
      sep(), undoBtn, redoBtn, sep(),
      btn(IC.info, 'Nhập thông tin dự án (sheet Thông tin)', () => { current = 'thongtin'; draw(); }, 'Thông tin'),
      importBtn, pileBtn, wordBtn, h('label', { class: 'xl-prov' }, provSel),
      h('span', { class: 'xl-grow' }),
      h('nav', { class: 'xl-links', hidden: true }, [['docs', 'Biên bản'], ['print', 'In hàng loạt'], ['settings', 'Thông tin dự án']].map(([k, l]) => h('a', { href: `#/p/${proj.id}/${k}`, on: { pointerenter: () => { ctx.prefetch('/projects/' + proj.id); if (k === 'docs' || k === 'members') ctx.prefetch(`/projects/${proj.id}/${k}`); } } }, l))),
      ME ? h('a', { class: 'xl-btn lbl', hidden: true, href: `#/p/${proj.id}/comments`, title: 'Bình luận', on: { click: (e) => { if (ME.guest) { e.preventDefault(); ctx.needLogin(); } } } }, h('span', {}, 'Bình luận')) : null,
      fsBtn, h('div', { class: 'hd-tools xl-tools' }, ctx.themeBtn(), badge, ctx.userBox()), fileIn);


    // ----- hàng menu 2: định dạng ô -----
    let lastFill = '#ffff00', lastFont = '#ff0000';
    const fb = (icon, label, fn, node) => h('button', { type: 'button', class: 'fmt-btn', title: label, 'aria-label': label, 'aria-pressed': 'false', on: { ...tip, click: fn } }, node || ico(icon));
    const bar = (id, clr) => { const b = h('span', { class: 'fmt-bar' }); b.style.background = clr; return b; };
    const fontSel = h('select', { class: 'fmt-sel fmt-font', 'aria-label': 'Phông chữ', title: 'Phông chữ', on: { change: (e) => { grid.set({ ff: e.target.value === 'Times New Roman' ? null : e.target.value }); refocus(); } } }, FONTS.map((x) => h('option', { value: x }, x)));
    const sizeSel = h('select', { class: 'fmt-sel fmt-size', 'aria-label': 'Cỡ chữ', title: 'Cỡ chữ', on: { change: (e) => { grid.set({ fs: +e.target.value === 11 ? null : +e.target.value }); refocus(); } } }, SIZES.map((x) => h('option', { value: x }, x)));
    const bB = fb(null, 'Đậm (Ctrl+B)', () => grid.toggle('b'), h('b', { class: 'fmt-tx' }, 'B'));
    const bI = fb(null, 'Nghiêng', () => grid.toggle('i'), h('i', { class: 'fmt-tx' }, 'I'));
    const bU = fb(null, 'Gạch chân', () => grid.toggle('u'), h('u', { class: 'fmt-tx' }, 'U'));
    const alignBtn = (k, icon, label) => fb(icon, label, () => grid.set({ al: grid.fmtOf().al === k ? null : k }));
    const vBtn = (k, icon, label) => fb(icon, label, () => grid.set({ va: grid.fmtOf().va === k ? null : k }));
    const bAL = alignBtn('left', IC.al, 'Căn trái'), bAC = alignBtn('center', IC.ac, 'Căn giữa'), bAR = alignBtn('right', IC.ar, 'Căn phải');
    const bVT = vBtn('top', IC.vt, 'Căn trên'), bVM = vBtn('middle', IC.vm, 'Căn giữa theo chiều dọc'), bVB = vBtn('bottom', IC.vb, 'Căn dưới');
    const fillBar = bar('fill', lastFill), fontBar = bar('font', lastFont);
    const palette = (key, label, onPick) => (e) => {
      const r = e.currentTarget.parentNode.getBoundingClientRect(), cur = grid.fmtOf()[key];
      popup(r.left, r.bottom + 2, h('div', { class: 'fmt-sw' }, PALETTE.map((c) => h('button', { type: 'button', class: 'fmt-swb' + (c === cur ? ' on' : ''), style: `background:${c}`, title: c, 'aria-label': c, on: { click: () => { closeMenu(); onPick(c); refocus(); } } }))),
        h('button', { type: 'button', on: { click: () => { closeMenu(); grid.set({ [key]: null }); refocus(); } } }, label));
    };
    const pickFill = (c) => { lastFill = c; fillBar.style.background = c; grid.set({ bg: c }); };
    const pickFont = (c) => { lastFont = c; fontBar.style.background = c; grid.set({ fg: c }); };
    const split = (main, arrow) => h('span', { class: 'fmt-split' }, main, arrow);
    const bFill = fb(null, 'Màu nền ô', () => pickFill(lastFill), h('span', { class: 'fmt-ic' }, ico(IC.fill), fillBar));
    const bFillArr = fb(IC.arrow, 'Chọn màu nền', palette('bg', 'Không tô màu', pickFill));
    const bFont = fb(null, 'Màu chữ', () => pickFont(lastFont), h('span', { class: 'fmt-ic' }, h('b', { class: 'fmt-tx fmt-a' }, 'A'), fontBar));
    const bFontArr = fb(IC.arrow, 'Chọn màu chữ', palette('fg', 'Màu chữ mặc định', pickFont));
    bFill.classList.add('fmt-main'); bFont.classList.add('fmt-main'); bFillArr.classList.add('fmt-arr'); bFontArr.classList.add('fmt-arr');
    const bBd = fb(IC.border, 'Đường viền: tất cả', () => grid.border('all')); bBd.classList.add('fmt-main');
    const bBdArr = fb(IC.arrow, 'Chọn kiểu viền', (e) => {
      const r = e.currentTarget.parentNode.getBoundingClientRect();
      popup(r.left, r.bottom + 2, [['all', 'Tất cả đường viền'], ['outer', 'Viền ngoài'], ['top', 'Viền trên'], ['bottom', 'Viền dưới'], ['left', 'Viền trái'], ['right', 'Viền phải'], ['none', 'Không viền'], ['default', 'Về viền mặc định']]
        .map(([m, l]) => h('button', { type: 'button', on: { click: () => { closeMenu(); grid.border(m); refocus(); } } }, l)));
    }); bBdArr.classList.add('fmt-arr');
    const dec = (top, bottom) => h('span', { class: 'fmt-dec' }, h('span', {}, ...top), h('span', {}, ...bottom));
    const bDU = fb(null, 'Tăng số chữ số thập phân', () => grid.decimals(1), dec([h('i', {}, '←'), '.0'], ['.00']));
    const bDD = fb(null, 'Giảm số chữ số thập phân', () => grid.decimals(-1), dec(['.00'], [h('i', {}, '→'), '.0']));
    const bDX = fb(null, 'Bỏ định dạng thập phân (về mặc định)', () => grid.decimals(null), dec(['.00'], [h('i', { class: 'x' }, '✕')]));
    const fmtSep = () => h('span', { class: 'fmt-sep', 'aria-hidden': 'true' });
    const viewSel = h('select', { 'aria-label': 'Chọn loại dòng hiện ở Danh mục công tác', on: { change: () => { if (grid && grid.setMode) { grid.setMode(viewSel.value); try { localStorage.setItem('view:' + proj.id, viewSel.value); } catch (e) { /* bỏ qua */ } } refocus(); } } },
      [['', 'Tất cả các dòng'], ['ct', 'Chỉ công tác'], ['vl', 'Công tác + vật liệu'], ['hp', 'Công tác + nhân công, máy']].map(([v, l]) => h('option', { value: v }, l)));
    const viewBox = h('label', { class: 'fmt-view' }, 'Xem: ', viewSel);
    const fb2 = (text, title, fn) => h('button', { type: 'button', class: 'btn sm alt fmt-act', title, on: { ...tip, click: fn } }, text);
    const dotBtn = fb2('Tách đợt', 'Tách đợt nghiệm thu theo tầng, theo thời gian', splitDots), lockBtn = fb2('Chốt', 'Chốt số, ngày biên bản của các dòng đã tick (hoặc đang bôi): sửa dự toán, tiến độ không làm đổi nữa', () => lockRows(true)), openBtn = fb2('Mở chốt', 'Cho phép sửa lại các dòng đã chốt', () => lockRows(false));
    const fmtbar = h('div', { class: 'fmtbar', role: 'toolbar', 'aria-label': 'Định dạng ô' }, fontSel, sizeSel, fmtSep(), bB, bI, bU, fmtSep(), bAL, bAC, bAR, fmtSep(), bVT, bVM, bVB, fmtSep(),
      split(bFill, bFillArr), split(bFont, bFontArr), split(bBd, bBdArr), fmtSep(), bDU, bDD, bDX, viewBox, dotBtn, lockBtn, openBtn);
    function syncFmt() {
      const on = !!grid, edit = on && canEdit;
      fmtbar.hidden = !!DOC_SHEETS[current];   // sheet Word đã có thanh công cụ riêng
      fmtbar.classList.toggle('fmt-off', !edit);
      fmtbar.querySelectorAll('button,select').forEach((x) => { x.disabled = !edit; });
      const mode = on ? grid.mode() : null; viewBox.hidden = mode == null; if (mode != null) { viewSel.disabled = false; viewSel.value = mode; }
      dotBtn.hidden = !(edit && current === 'vl'); lockBtn.hidden = openBtn.hidden = !(edit && ['vl', 'vlht', 'vldv'].includes(current));
      undoBtn.disabled = !(on && grid.canUndo()); redoBtn.disabled = !(on && grid.canRedo());
      importBtn.hidden = !canEdit || !!DOC_SHEETS[current] || current === 'coc';   // nút Xuất hiện ở mọi sheet; mọi tài khoản đều thấy (giới hạn Free kiểm ở lúc xuất); khách bấm vào phải đăng nhập
      if (!on) return;
      const f = grid.fmtOf();
      fontSel.value = FONTS.includes(f.ff) ? f.ff : 'Times New Roman'; sizeSel.value = String(SIZES.includes(f.fs) ? f.fs : 11);
      [[bB, f.b], [bI, f.i], [bU, f.u], [bAL, f.al === 'left'], [bAC, f.al === 'center'], [bAR, f.al === 'right'], [bVT, f.va === 'top'], [bVM, f.va === 'middle'], [bVB, f.va === 'bottom']]
        .forEach(([b, v]) => b.setAttribute('aria-pressed', String(!!v)));
    }
    document.addEventListener('mousedown', closeMenu);
    const drawAll = () => { draw(); syncFmt(); };
    const needSave = (e) => { if (draft && e.target.closest('a[href^="#/p/new/"]')) { e.preventDefault(); toast('Bấm nút Lưu để đặt tên dự án trước.', true); } };
    pageEl = h('div', { class: 'xl-page', on: { click: needSave } }, h('div', { class: 'xl-top' }, row1, fmtbar), stage, tabs);
    root.replaceChildren(pageEl);
    drawAll();
    if (canEdit && !draft) { recalc(); base = JSON.stringify(bang); baseInfo = JSON.stringify(infoOf(proj.data)); }
    if (keepable) recover();
    // Còn thay đổi chưa gửi được từ lần trước: máy chủ chưa ai sửa thêm thì khôi phục luôn, có người sửa thì hỏi
    function recover() {
      const x = readLocal(); if (!x) return;
      const flat = (b) => { const { v, ...rest } = b; return JSON.stringify(rest); }, when = new Date(x.at).toLocaleString('vi-VN');
      if (flat(x.bang) === flat(JSON.parse(base)) && sameKeys(x.info, infoOf(proj.data))) return dropLocal();
      const apply = () => {
        ['tiendo', 'vatlieu', 'vldv', 'coc'].forEach((k) => bang[k].splice(0, bang[k].length, ...(x.bang[k] || [])));
        const put = (to, from) => { Object.keys(to).forEach((k) => { if (!(k in from) && k !== 'bang' && k !== '_iv') delete to[k]; }); Object.assign(to, from); };
        put(bang.links, x.bang.links || {}); put(proj.data, x.info);
        recalc(); stale(...[...panes.keys()].map((k) => k.split(':')[0])); syncPile(); provSel.value = proj.data.tinh_thanh || '';
        dirty = infoDirty = true; keepLocal(); drawAll(); save();
        toast(`Đã khôi phục phần sửa lúc ${when} chưa kịp lưu lên máy chủ.`);
      };
      if (x.v === bang.v && x.iv === (proj.data._iv || 0)) return apply();
      const d = h('dialog', { class: 'xl-dialog name-dlg recover-dlg' }, h('h3', {}, 'Còn phần sửa chưa lưu trên máy này'),
        h('p', {}, `Lúc ${when} máy này có thay đổi chưa gửi được lên máy chủ. Sau đó dự án đã được sửa từ nơi khác.`),
        h('div', { class: 'bar' }, h('button', { type: 'button', class: 'btn', on: { click: () => { d.close(); apply(); } } }, 'Dùng bản trên máy này (ghi đè)'),
          h('button', { type: 'button', class: 'btn alt', on: { click: () => { d.close(); dropLocal(); } } }, 'Bỏ, dùng bản trên máy chủ')));
      d.addEventListener('close', () => d.remove());
      document.body.append(d); d.showModal();
    }
    // Dựng sẵn sheet Danh mục công tác khi máy rảnh để lần bấm đầu tiên cũng nhanh (Tiến độ luôn dựng mới lúc mở nên không dựng trước)
    const warm = setTimeout(() => { if (!panes.has('vl')) build('vl'); }, 600);

    return async () => { if (grid) grid.flush(); clearTimeout(warm); panes.forEach((p) => { if (p.grid) p.grid.destroy(); if (p.destroy) p.destroy(); }); keepDraft(); window.removeEventListener('ql-resume', save); window.removeEventListener('pagehide', onLeave); document.removeEventListener('visibilitychange', onHide); closeMenu(); document.removeEventListener('mousedown', closeMenu); window.removeEventListener('beforeunload', onUnload); document.removeEventListener('keydown', onKey); await Promise.all([...panes.values()].map((p) => p.flush && p.flush())); await save(); if (draft || (!dirty && !infoDirty)) return false; LIVE.set(proj.id, () => { closed = true; clearTimeout(timer); }); return true; };   // true: còn phần chưa lưu được lên máy chủ
  }

  window.QLSheets = { page, stopSaving, castLate, sampleRows, parseValue, docFromRow, estimateRows, stepOf, idleDays, fillNorms, audit, splitPlan, renumber, autoFill, syncMaterials, classOf, diaryDocs, workDocs, siteDocs, inputDocs, listHtml, mergeRows, mergeKeys, PROVINCES };
})();
