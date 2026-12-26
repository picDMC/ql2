/* Dùng chung cho trình duyệt và Node: nhãn trường, dữ liệu mặc định, dựng biên bản để xem/in. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Render = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  const FIELDS = {
    ngay_lap: ['Ngày lập', 'date'], dia_diem_lap: ['Nơi lập', 'text'], cong_viec_nghiem_thu: ['Công việc nghiệm thu', 'area'],
    gio_bat_dau: ['Giờ bắt đầu nghiệm thu', 'time'], ngay_bat_dau: ['Ngày bắt đầu nghiệm thu', 'date'], dia_diem_nghiem_thu: ['Địa điểm nghiệm thu', 'text'],
    tg_bat_dau: ['Bắt đầu', 'dt'], tg_ket_thuc: ['Kết thúc', 'dt'], tg_nghiem_thu: ['Thời gian nghiệm thu', 'dt'], dia_diem: ['Địa điểm', 'text'],
    so_pyc: ['Số phiếu yêu cầu nghiệm thu', 'text'], tieu_chuan_ap_dung: ['Quy chuẩn, tiêu chuẩn áp dụng', 'area'],
    ten_cong_viec: ['Tên công việc nghiệm thu', 'area'], chat_luong_chay_thu: ['Chất lượng chạy thử', 'area'], y_kien: ['Ý kiến của các thành phần nghiệm thu', 'area'],
    kien_nghi: ['Kiến nghị', 'area'], ket_luan: ['Kết luận', 'area'], doi_tuong_nghiem_thu: ['Đối tượng nghiệm thu', 'area'],
    so_bb_noi_bo: ['Số biên bản nghiệm thu nội bộ', 'text'], thay_doi_thiet_ke: ['Các thay đổi so với thiết kế', 'area'], y_kien_khac: ['Các ý kiến khác', 'area'],
    ngay_khoi_cong: ['Ngày khởi công', 'date'], ngay_hoan_thanh: ['Ngày hoàn thành', 'date'], quy_mo_thiet_ke: ['Quy mô công trình theo thiết kế được phê duyệt', 'area'],
    khoi_luong_hoan_thanh: ['Khối lượng hoàn thành', 'area'], chat_luong: ['Về chất lượng công trình', 'area'], ngay_ban_giao: ['Ngày bàn giao', 'date'],
    ten_vat_lieu: ['Tên vật liệu nghiệm thu', 'text'], nhan_xet_chung_loai: ['Nhận xét về chủng loại vật liệu', 'area'], nhan_xet_khoi_luong: ['Nhận xét về khối lượng', 'area'],
    vi_tri: ['Vị trí', 'text'], loai_mau: ['Loại mẫu', 'text'], so_to_mau: ['Số tổ mẫu', 'text'], kich_thuoc_mau: ['Kích thước mẫu', 'text'],
    ngay_co_ket_qua_nen: ['Ngày có kết quả nén mẫu', 'date'], goi_thau: ['Gói thầu', 'text'], doi_tuong_lay_mau: ['Đối tượng lấy mẫu', 'area'],
    yeu_cau_thi_nghiem: ['Yêu cầu thí nghiệm', 'area'], so_hieu_coc: ['Số hiệu cọc', 'text'], truc_vi_tri: ['Trục/vị trí', 'text'],
    duong_kinh_tk: ['Đường kính thiết kế (mm)', 'text'], ngay_thi_cong: ['Ngày thi công', 'date'], may_khoan: ['Máy khoan/thiết bị', 'text'],
    cao_do_mat_bang: ['Cao độ mặt bằng thi công', 'text'], cao_do_cat_dau_coc: ['Cao độ cắt đầu cọc', 'text'], cao_do_mui_coc_tk: ['Cao độ mũi cọc thiết kế', 'text'],
    chieu_sau_tk: ['Chiều sâu thiết kế (m)', 'text'], long_thep_so_doan: ['Lồng thép: số đoạn', 'text'], long_thep_dai: ['Lồng thép: chiều dài (m)', 'text'],
    long_thep_duong_kinh: ['Lồng thép: đường kính', 'text'], con_ke: ['Con kê', 'text'], ong_sieu_am: ['Ống siêu âm', 'text'], bt_mac: ['Bê tông: mác/cấp độ bền thiết kế', 'text'],
    bt_do_sut_yc: ['Bê tông: độ sụt yêu cầu', 'text'], bt_gio_bd: ['Đổ bê tông: bắt đầu', 'text'], bt_gio_kt: ['Đổ bê tông: kết thúc', 'text'],
    tong_kl_theo_phieu_m3: ['Tổng khối lượng bê tông theo phiếu giao (m³)', 'num'], kl_doi_chieu_m3: ['Khối lượng tính toán/đối chiếu (m³)', 'num'],
    nhan_xet_cuoi_ca: ['Nhận xét cuối ca / xác nhận số liệu', 'area'], cong_trinh: ['Công trình', 'text'], dot_thi_cong: ['Đợt thi công', 'text'],
    doi_tuong_coc_so: ['Cọc số', 'text'], doi_tuong_truc_vi_tri: ['Tại trục/vị trí', 'text'], can_cu_ban_ve_so: ['Hồ sơ thiết kế/bản vẽ được duyệt số', 'text'],
    can_cu_chi_dan_kt: ['Chỉ dẫn kỹ thuật/biện pháp thi công được duyệt', 'text'], can_cu_tieu_chuan: ['Tiêu chuẩn, quy chuẩn, quy trình kiểm tra áp dụng', 'area'],
    can_cu_ho_so_vat_lieu: ['Hồ sơ vật liệu, kết quả kiểm tra và tài liệu liên quan', 'area'], ton_tai_khac_phuc: ['Tồn tại / yêu cầu khắc phục / thời hạn hoàn thành', 'area'],
    tai_lieu_kem_theo: ['Tài liệu kèm theo', 'area'],
    tong_so_coc: ['Tổng số lượng cọc khoan nhồi', 'text'], duong_kinh_coc: ['Đường kính cọc', 'text'], chieu_dai_coc: ['Chiều dài cọc', 'text'],
    so_coc_thi_nghiem: ['Số lượng cọc thí nghiệm', 'text'], so_coc_dai_tra: ['Số lượng cọc đại trà', 'text'], tong_chieu_dai_danh_nghia: ['Tổng chiều dài danh nghĩa', 'text'],
    tong_chieu_dai_coc_tn: ['Tổng chiều dài cọc thí nghiệm', 'text'], tong_chieu_dai_coc_dt: ['Tổng chiều dài cọc đại trà', 'text'],
  };
  const PARTY = { cdt: 'Chủ đầu tư', tvqlda: 'Tư vấn QLDA', tvtk: 'Tư vấn thiết kế', tvgs: 'Tư vấn giám sát', nttc: 'Nhà thầu thi công', tn: 'Đơn vị thí nghiệm', moi: 'Thành phần liên quan', quan_tri: 'Quản trị dự án', xem: 'Chỉ xem' };
  const SIGN = { cdt: 'ĐẠI DIỆN CHỦ ĐẦU TƯ', tvqlda: 'ĐẠI DIỆN TƯ VẤN QLDA', tvtk: 'ĐẠI DIỆN ĐƠN VỊ THIẾT KẾ', tvgs: 'TƯ VẤN GIÁM SÁT', nttc: 'ĐẠI DIỆN NHÀ THẦU THI CÔNG',
    tn: 'ĐẠI DIỆN ĐƠN VỊ THÍ NGHIỆM', nttc_chi_huy_truong: 'NHÀ THẦU THI CÔNG\nCHỈ HUY TRƯỞNG', ky_thuat_thi_cong_truc_tiep: 'KỸ THUẬT THI CÔNG TRỰC TIẾP', ky_thuat: 'CÁN BỘ KỸ THUẬT' };
  const CONC = { chap_nhan: 'Chấp nhận nghiệm thu', chap_nhan_co_dieu_kien: 'Chấp nhận có điều kiện (ghi rõ)', khong_chap_nhan: 'Không chấp nhận' };
  const ORG_KEY = { cdt: 'chu_dau_tu', tvqlda: 'tvqlda', tvtk: 'tvtk', tvgs: 'tvgs', nttc: 'nttc', tn: 'don_vi_thi_nghiem' };

  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const nl = (s) => esc(s).replace(/\n/g, '<br>');
  const p2 = (n) => String(n).padStart(2, '0');
  const CODE = /^\{\w+\}$/;   // mã trộn của mẫu Word: giữ nguyên
  function fmtDateRaw(v) { if (CODE.test(v)) return v; const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(v || ''); return m ? `ngày ${m[3]} tháng ${m[2]} năm ${m[1]}` : ''; }
  function fmtDTRaw(v) { if (CODE.test(v) || String(v)[0] === '…') return v; const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(v || ''); return m ? `${m[4]} giờ ${m[5]}, ngày ${m[3]} tháng ${m[2]} năm ${m[1]}` : fmtDateRaw(v); }
  // giữ dấu màu khi định dạng ngày
  const keepMark = (fn) => (v) => (typeof v === 'string' && v[0] === '\uE000' ? `\uE000${fn(v.slice(1, -1))}\uE001` : fn(v));
  const fmtDate = keepMark(fmtDateRaw), fmtDT = keepMark(fmtDTRaw);
  const fieldLabel = (k) => (FIELDS[k] ? FIELDS[k][0] : k);
  const fieldType = (k) => (FIELDS[k] ? FIELDS[k][1] : 'text');

  const stt = (c) => /^(STT|Số TT)$/i.test(c);

  // ---------- file Word: chữ tự điền màu đỏ (đánh dấu dữ liệu, dựng xong đổi dấu thành thẻ màu) ----------
  const RED_KEYS = ['du_an', 'dia_diem', 'goi_thau', 'hang_muc', 'tinh_thanh', 'chu_dau_tu', 'tvqlda', 'tvgs', 'tvtk', 'nttc', 'don_vi_thi_nghiem', 'nttc_lien_danh', 'hop_dong_so', 'hop_dong_ngay'];
  const mark = (v) => (typeof v === 'string' && v && v[0] !== '…' ? `\uE000${v}\uE001` : v);
  const markKeys = (o, keys) => { const out = { ...o }; (keys || Object.keys(out)).forEach((k) => (out[k] = mark(out[k]))); return out; };
  function renderRed(tpl, doc, project, catalog) {
    const d = doc.data || {};
    const data = { ...d, f: markKeys(d.f || {}),
      parties: Object.fromEntries(Object.entries(d.parties || {}).map(([k, list]) => [k, list.map((x) => markKeys(x, ['ho_ten', 'chuc_vu']))])),
      t: Object.fromEntries(Object.entries(d.t || {}).map(([k, rows]) => [k, rows.map((r) => r.map(mark))])) };
    if (d.nt) data.nt = markKeys(d.nt, ['vi_tri', 'tu', 'den', 'kl', 'ban_ve', 'mau', 'ket_qua']);
    if (d.check) data.check = d.check.map((x) => markKeys(x));
    return renderDoc(tpl, { ...doc, number: mark(doc.number), data }, { ...markKeys(project.data || project, RED_KEYS), nhan_su: ((project.data || project).nhan_su || []).map((x) => markKeys(x, ['ho_ten'])) }, catalog)
      .replace(/\uE000/g, '<span style="color:#ff0000">').replace(/\uE001/g, '</span>');
  }
  const projOrg = (project, role) => {
    const d = project.data || project;
    if (role === 'nttc') return d.nttc || '';
    return d[ORG_KEY[role]] || '';
  };

  const fieldsOf = (tpl) => tpl.fields || tpl.summary_fields || [];
  function defaultData(tpl, project) {
    const pd = project.data || project;
    const f = {};
    for (const k of fieldsOf(tpl)) {
      if (k === 'so') continue;
      f[k] = '';
      if (k === 'dia_diem') f[k] = pd.dia_diem || '';
      if (k === 'dia_diem_lap') f[k] = pd.tinh_thanh || '';
      if (k === 'dia_diem_nghiem_thu') f[k] = 'Hiện trường công trình';
      if (k === 'goi_thau') f[k] = pd.goi_thau || '';
      if (k === 'cong_trinh') f[k] = pd.du_an || '';
      if (k === 'duong_kinh_tk') f[k] = pd.coc_duong_kinh || '';
      if (k === 'chieu_sau_tk') f[k] = pd.coc_chieu_dai || '';
    }
    const parties = {};
    for (const pa of tpl.parties || []) {
      const people = (pd.nhan_su || []).filter((x) => x.party === pa.role).map((x) => ({ ho_ten: x.ho_ten || '', chuc_vu: x.chuc_vu || '' }));
      parties[pa.role] = people.length ? people : [{ ho_ten: '', chuc_vu: '' }, { ho_ten: '', chuc_vu: '' }];
    }
    const t = {};
    for (const tb of tpl.tables || []) {
      let n = Math.min(tb.min_rows || 1, 12);
      if (tb.id === 'ds_coc') n = Number(pd.coc_tong_so) || 0;
      if (tb.auto_from) n = 0;
      t[tb.id] = Array.from({ length: n }, (_, i) => tb.columns.map((c) => (stt(c) ? String(i + 1) : '')));
      if (tb.id === 'ds_coc') {
        const tn = Number(pd.coc_thi_nghiem) || 0;
        t[tb.id].forEach((r, i) => { r[2] = i < tn ? 'Thí nghiệm' : 'Đại trà'; r[3] = pd.coc_duong_kinh || ''; r[4] = pd.coc_chieu_dai || ''; });
      }
    }
    const out = { f, parties, t, std: [...(tpl.standards_default || [])], concl: '', concl_note: '' };
    if (tpl.check_table) out.check = tpl.check_table.rows.map(() => ({ yc: '', kq: '', dg: '' }));
    if (tpl.kind === 'checklist') out.hs = tpl.rows.map(() => ({ co: false, kad: false, ghi: '' }));
    return out;
  }

  const contractLine = (pd) =>
    `Hợp đồng thi công xây dựng công trình số ${pd.hop_dong_so || '…'}, ký ${fmtDate(pd.hop_dong_ngay) || 'ngày …'} giữa ${pd.chu_dau_tu || '…'} và ${pd.nttc || '…'}${pd.nttc_lien_danh ? ' (' + pd.nttc_lien_danh + ')' : ''}`;

  function table(cols, rows) {
    const head = '<tr>' + cols.map((c) => `<th>${esc(c)}</th>`).join('') + '</tr>';
    const body = rows.map((r) => '<tr>' + cols.map((_, i) => `<td>${nl(r[i])}</td>`).join('') + '</tr>').join('');
    return `<table class="grid${stt(cols[0]) ? ' stt' : ''}">${head}${body}</table>`;
  }

  // Người ký của một bên ở sheet Thông tin: người được tick "Ký", chưa tick ai thì lấy người đầu tiên; nhà thầu ưu tiên chỉ huy trưởng
  function signerName(pd, party) {
    const tech = /^ky_thuat/.test(party); if (tech || party === 'nttc_chi_huy_truong') party = 'nttc';   // ô ký ghi theo chức danh của nhà thầu
    if (pd.ky_ma) return `{ky_${tech ? 'kt' : party === 'nttc' ? 'cht' : party}}`;   // dựng file mẫu Word: đặt mã, tên điền lúc xuất
    const named = (pd.nhan_su || []).filter((x) => x.party === party && x.ho_ten), list = named.some((x) => x.ky) ? named.filter((x) => x.ky) : named;
    const cht = (x) => /chỉ huy|CHT/i.test(String(x.chuc_vu || '').normalize('NFC'));
    if (tech) return (named.find((x) => x.ky && !cht(x)) || named.find((x) => /kỹ thuật/i.test(String(x.chuc_vu || '').normalize('NFC')) && !cht(x)) || named.find((x) => !cht(x)) || {}).ho_ten || '';
    return ((party === 'nttc' && list.find(cht)) || list[0] || {}).ho_ten || '';
  }

  // Dựng một biên bản thành HTML (một "tờ" A4 hoặc nhiều trang liên tiếp)
  function renderDoc(tpl, doc, project, catalog) {
    const pd = project.data || project;
    const d = doc.data || {};
    const f = d.f || {};
    const kind = tpl.kind || '';
    const aggregate = ['tong_hop', 'checklist', 'phu_luc'].includes(kind);
    const h = [];
    h.push('<div class="qh"><b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b><br><b>Độc lập – Tự do – Hạnh phúc</b></div>');
    if (tpl.fields && tpl.fields.includes('ngay_lap')) h.push(`<p class="right"><i>${esc(f.dia_diem_lap || pd.tinh_thanh || '')}, ${esc(fmtDate(f.ngay_lap) || 'ngày … tháng … năm …')}</i></p>`);
    h.push(`<h1>${esc(tpl.name.toUpperCase())}</h1>`);
    if (doc.number) h.push(`<p class="center">Số: ${esc(doc.number)}</p>`);
    if (tpl.code === 'PYC') h.push(`<p><b>Kính gửi:</b> ${esc(projOrg(pd, 'tvgs'))}</p>`);
    h.push(`<p><b>Dự án:</b> ${esc(pd.du_an)}</p>`);
    if (pd.goi_thau && ['BBLM-VL', 'NK-CKN-01', 'TH-CKN-01'].includes(tpl.code)) h.push(`<p><b>Gói thầu:</b> ${esc(f.goi_thau || pd.goi_thau)}</p>`);
    if (kind === 'nhat_ky' || kind === 'bb_kiem_tra' || kind === 'tong_hop' || kind === 'checklist' || kind === 'phu_luc') h.push(`<p><b>Hạng mục:</b> ${esc(pd.hang_muc || '')}</p>`);
    h.push(`<p><b>Địa điểm xây dựng:</b> ${esc(pd.dia_diem)}</p>`);

    if (!aggregate && kind !== 'nhat_ky') {
      const legal = [...(catalog.legal_basis_default || [])].map((x) => 'Căn cứ ' + x.replace(/^./, (c) => c));
      h.push('<p><b>Căn cứ:</b></p><ul>' + legal.map((x) => `<li>${esc(x)}</li>`).join('') + `<li>Căn cứ ${esc(contractLine(pd).replace(/^./, (c) => c.toLowerCase()))}</li></ul>`);
    }
    const SKIP = new Set(['so', 'ngay_lap', 'dia_diem_lap', 'goi_thau', 'cong_trinh']);
    const prepFields = fieldsOf(tpl).filter((k) => !SKIP.has(k));
    const timeKeys = ['tg_bat_dau', 'tg_ket_thuc'];

    // thành phần tham gia
    if (tpl.parties && tpl.parties.length) {
      h.push('<p><b>Thành phần tham gia nghiệm thu:</b></p>');
      for (const pa of tpl.parties) {
        const org = projOrg(pd, pa.role);
        h.push(`<p class="party">– ${esc(pa.label)}${org ? ': <b>' + esc(org) + '</b>' : ''}</p>`);
        for (const x of (d.parties || {})[pa.role] || []) if (x.ho_ten || x.chuc_vu) h.push(`<p class="person">+ Ông (Bà): ${esc(x.ho_ten) || '……………………'} &nbsp;&nbsp; Chức vụ: ${esc(x.chuc_vu) || '……………'}</p>`);
      }
    }
    for (const k of prepFields) {
      if (timeKeys.includes(k) || k === 'tg_nghiem_thu') continue;
      if (k === 'ket_luan' || k === 'y_kien' || k === 'kien_nghi') continue;
      const v = f[k]; if (v === '' || v == null) continue;
      if (k === 'dia_diem' && String(v).replace(/[\uE000\uE001]/g, '') === String(pd.dia_diem || '').replace(/[\uE000\uE001]/g, '')) continue;   // đã ghi ở dòng "Địa điểm xây dựng"
      const val = fieldType(k) === 'date' ? fmtDate(v) : fieldType(k) === 'dt' ? fmtDT(v) : v;
      h.push(`<p><b>${esc(fieldLabel(k))}:</b> ${nl(val)}</p>`);
    }
    if (f.tg_gui_phieu && tpl.code === 'PYC') h.push(`<p><b>Thời gian gửi phiếu:</b> ${esc(fmtDT(f.tg_gui_phieu))}</p>`);
    // biên bản công việc: hai mốc cùng ngày ghi chung một dòng để vừa một trang
    const [d1, t1] = String(f.tg_bat_dau || '').replace(/[\uE000\uE001]/g, '').split('T'), [d2, t2] = String(f.tg_ket_thuc || '').replace(/[\uE000\uE001]/g, '').split('T'), oneLine = d.nt && t1 && t2 && d1 === d2, red = (s) => (/\uE000/.test(f.tg_bat_dau) ? `\uE000${s}\uE001` : s);
    if (oneLine) h.push(`<p><b>Thời gian nghiệm thu:</b> từ ${esc(red(t1.replace(':', ' giờ ')))} đến ${esc(red(t2.replace(':', ' giờ ')))}, ${esc(red(fmtDate(d1)))}</p>`);
    else for (const k of [...timeKeys, 'tg_nghiem_thu']) if (f[k] && tpl.code !== 'PYC' && !(k === 'tg_bat_dau' && f.tg_nghiem_thu)) h.push(`<p><b>${esc(fieldLabel(k))}:</b> ${esc(fmtDT(f[k]))}</p>`);
    if (tpl.fixed_text) for (const t of tpl.fixed_text) h.push(`<p>${esc(t)}</p>`);
    if ((d.std || []).length) h.push('<p><b>Quy chuẩn, tiêu chuẩn viện dẫn:</b></p><ul>' + d.std.map((c) => { const s = (catalog.standards_in_samples || []).find((x) => x.code === c); return `<li>${esc(c)}${s ? ' – ' + esc(s.title) : ''}</li>`; }).join('') + '</ul>');

    (tpl.tables || []).forEach((tb) => {
      const rows = ((d.t || {})[tb.id] || []).filter((r) => r.some((c, i) => c && !(stt(tb.columns[i]))) || tb.id === 'ds_coc');
      if (rows.length || tb.min_rows) h.push(`<p class="cap"><b>${esc(tbTitle(tpl, tb))}</b></p>` + table(tb.columns, ((d.t || {})[tb.id] || []).length ? (d.t || {})[tb.id].filter((r) => r.some((c, i) => c && !stt(tb.columns[i])) || tb.id === 'ds_coc') : []));
    });
    if (tpl.check_table) {
      const ct = tpl.check_table;
      h.push('<p><b>Nội dung kiểm tra:</b></p>' + table(ct.columns, ct.rows.map((r, i) => { const c = (d.check || [])[i] || {}; return [String(i + 1), r, c.yc, c.kq, c.dg]; })));
    }
    if (kind === 'checklist') {
      h.push(table(tpl.columns, tpl.rows.map((r, i) => { const c = (d.hs || [])[i] || {}; return [String(i + 1), r, c.co ? '☒' : '☐', c.kad ? '☒' : '☐', c.ghi]; })));
    }
    for (const k of ['y_kien', 'kien_nghi']) if (f[k] && prepFields.includes(k)) h.push(`<p><b>${esc(fieldLabel(k))}:</b> ${nl(f[k])}</p>`);
    if (d.nt) {   // biên bản nghiệm thu công việc: căn cứ, khối lượng, kết quả kiểm tra; ô trống để ghi tay
      const n = d.nt, or = (v) => nl(v || '……………………………………………………'), span = n.tu || n.den ? `từ ${esc(fmtDate(n.tu) || '…')} đến ${esc(fmtDate(n.den) || '…')}` : '……………………………';
      h.push(`<p><b>Địa điểm nghiệm thu:</b> ${n.noi ? esc(n.noi) : `Hiện trường công trình${n.vi_tri ? ', ' + esc(n.vi_tri) : ''}`}</p>`, `<p><b>Thời gian thi công:</b> ${span}</p>`);
      h.push(`<p><b>Bản vẽ thi công được duyệt số:</b> ${or(n.ban_ve)}</p>`, `<p><b>Biên bản lấy mẫu, kết quả thí nghiệm số:</b> ${or(n.mau)}</p>`, `<p><b>Khối lượng nghiệm thu:</b> ${or(n.kl)}</p>`, `<p><b>Kết quả kiểm tra:</b> ${or(n.ket_qua)}</p>`);
      h.push(...[['yes', 'Chấp thuận nghiệm thu công việc, đồng ý cho Nhà thầu tiến hành triển khai công việc thi công xây dựng tiếp theo.'], ['no', 'Không chấp thuận nghiệm thu. Lý do: ………………………………………………']]
        .map(([k, t], i) => `<p>${i ? '' : '<b>Kết luận nghiệm thu:</b> '}${pd.ky_ma ? `{kl_${i + 1}}` : n.ket_luan === k ? '☒' : '☐'} ${esc(t)}</p>`));
    } else if (tpl.conclusion_options) {
      h.push('<p><b>Kết luận:</b> ' + Object.entries(CONC).map(([k, v]) => `${pd.ky_ma ? `{kl_${Object.keys(CONC).indexOf(k) + 1}}` : d.concl === k ? '☒' : '☐'} ${esc(v)}`).join(' &nbsp; ') + '</p>');
      if (d.concl_note) h.push(`<p>${nl(d.concl_note)}</p>`);
    } else if (tpl.conclusion_fixed) {
      h.push(`<p><b>Kết luận:</b> ${f.ket_luan ? nl(f.ket_luan) : esc(tpl.conclusion_fixed)}</p>`);
    } else if (f.ket_luan) h.push(`<p><b>Kết luận:</b> ${nl(f.ket_luan)}</p>`);
    if (tpl.signers && tpl.signers.length) {
      h.push('<table class="sign"><tr>' + tpl.signers.map((s) => `<td><b>${nl(SIGN[s] || s.toUpperCase())}</b>${pd.ky_ma ? '<br><br><br><br>' : '<div class="space"></div>'}<b>${esc(signerName(pd, s))}</b></td>`).join('') + '</tr></table>');
    }
    return `<section class="sheet doc-${esc(tpl.code)}">${h.join('\n')}</section>`;
  }
  function tbTitle(tpl, tb) {
    const m = { danh_muc_vl: 'Danh mục vật liệu nghiệm thu nhập tại công trình', cap_phoi: 'Cấp phối vữa, bê tông các loại', mau: 'Loại vật liệu, số lượng mẫu',
      cong_doan: 'Các công đoạn thi công', dia_tang: 'Địa tầng thực tế theo chiều sâu', dung_dich: 'Theo dõi dung dịch khoan', vs_day: 'Kiểm tra hố khoan và vệ sinh đáy',
      xe_be_tong: 'Đổ bê tông', su_co: 'Sự cố, gián đoạn và biện pháp xử lý', coc: 'Tổng hợp theo cọc', ds_coc: 'Danh sách cọc', nen_mau: 'Kết quả nén mẫu bê tông theo cọc', sieu_am: 'Kết quả siêu âm theo cọc', thu_tai: 'Kết quả thử tải theo cọc' };
    return m[tb.id] || tb.id;
  }
  return { FIELDS, PARTY, SIGN, CONC, esc, fmtDate, fmtDT, fieldLabel, fieldType, defaultData, renderDoc, renderRed, tbTitle, projOrg, stt };
});
