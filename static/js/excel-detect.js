/* Tự nhận diện file dự toán Excel từ nhiều nguồn (GXD, Eta, G8, F1, Acitt, Delta, bảng tự lập…).
   Không dựa vào tên phần mềm hay vị trí cột: chấm điểm từng sheet theo tiêu đề + nội dung, rồi tự kiểm tra bằng phép nhân và bảng tổng hợp vật tư.
   Chỉ tải khi bấm Nhập (cần excel-import.js nạp trước). */
(function () {
  const X = window.DtioExcel, { txt, numCell, tcvn3 } = X.cells;

  // ---------- chữ: bỏ dấu để so khớp; đổi mã VNI-Windows, TCVN3 ----------
  const plain = (s) => String(s || '').normalize('NFC').toLowerCase().replace(/đ/g, 'd').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();
  const VNI = {};
  ('aù:á aø:à aû:ả aõ:ã aï:ạ aê:ă aé:ắ aè:ằ aú:ẳ aü:ẵ aë:ặ aâ:â aá:ấ aà:ầ aå:ẩ aã:ẫ aä:ậ ñ:đ eù:é eø:è eû:ẻ eõ:ẽ eï:ẹ eâ:ê eá:ế eà:ề eå:ể eã:ễ eä:ệ æ:ỉ ó:ĩ ò:ị '
    + 'où:ó oø:ò oû:ỏ oõ:õ oï:ọ oâ:ô oá:ố oà:ồ oå:ổ oã:ỗ oä:ộ ôù:ớ ôø:ờ ôû:ở ôõ:ỡ ôï:ợ ô:ơ uù:ú uø:ù uû:ủ uõ:ũ uï:ụ öù:ứ öø:ừ öû:ử öõ:ữ öï:ự ö:ư yù:ý yø:ỳ yû:ỷ yõ:ỹ î:ỵ')
    .split(' ').forEach((p) => { const [a, b] = p.split(':'), B = b.toUpperCase(); VNI[a] = b; VNI[a.toUpperCase()] = B; if (a.length > 1) VNI[a[0].toUpperCase() + a[1]] = B; });
  const VNI_RE = new RegExp(Object.keys(VNI).sort((a, b) => b.length - a.length).join('|'), 'g');
  const vni = (s) => String(s || '').normalize('NFC').replace(VNI_RE, (m) => VNI[m]);
  const KNOWN = /don vi|khoi luong|cong tac|cong viec|nhan cong|vat lieu|vat tu|dinh muc|hang muc|cong trinh|thi cong|ma hieu|bang /g;
  function decoderOf(sh) {   // chọn bảng mã đọc ra nhiều từ chuyên ngành nhất
    const list = [];
    for (let r = 0; r < Math.min(sh.nrows, 60); r++) for (const c of sh.rows[r] || []) if (c && typeof c.v === 'string' && c.v.length > 2) list.push(c.v);
    const s = list.join(' | '), hits = (f) => (plain(f(s)).match(KNOWN) || []).length;
    const same = (x) => String(x || '').normalize('NFC');
    return [[same, hits(same) + 0.5], [(x) => tcvn3(x).normalize('NFC'), hits(tcvn3)], [vni, hits(vni)]].sort((a, b) => b[1] - a[1])[0][0];
  }

  // ---------- mẫu nhận biết ----------
  const WORK_CODE = /^[A-Z]{2}[.\s]?\d{4,6}[A-Z]?\d*\*?$/i, TT_CODE = /^(TT|TTA?)[.\-_]?\d*$/i;
  const RES_CODE = /^(?:[AVNM]\d{1,3}\.\d{2,5}[A-Z]?|(?:VL?|NC?|MT?C?|CM|VT)[.\-_]?\d{1,7}[A-Z]?|N\d)$/i;
  const UNIT = /^\d*[.,]?\d*\s*(?:m|m2|m²|m3|m³|md|mdai|met|km|ha|kg|tan|t|ta|gam|g|lit|l|cai|bo|chiec|vien|v|cay|ong|cuon|cot|coc|can|cap|chai|hop|tam|thanh|doan|bao|binh|qua|to|tui|thung|moi|moi noi|diem|lo|be|tru|cua|den|tu|may|he|he thong|bong|bau|ro|rong|cong|ca|gio|h|kw|kwh|kva|%|lan|dau|mat|bang|cong trinh|tb|cau kien|ck|tram|1000v|goc|canh|day|hang|ngay|thang|mau|chi tieu|phong|toa nha|tron goi)(?:\s*[/].*)?$/;
  const GROUP = /^(?:(?:[a-z]|\d{1,2}|[ivx]+)\s*[.):/\-]\s*|[*+\-•]\s*)?(?:chi phi )?(vat lieu(?: chinh)?|vat tu|nhan cong|may(?: thi cong| t\.?\s?c\.?| moc)?|ca may|may,? thiet bi(?: thi cong)?|thiet bi thi cong|vl|nc|mtc|m)\s*(?:\([a-z0-9., ]{1,12}\))?\s*[:.]?$/;
  const HEAD_HM = /^(?:t\*|\*t|\*)?\s*(?:h[ạa]ng m[ụu]c|HM)\s*(?:s[ốo]\s*)?(?:\d+\s*)?[:.\-]\s*(.+)$/i, F1_GROUP = /^(?:t\*|\*t)\s*(?:t[ổo]ng nh[óo]m\s*:)?\s*(.+)$/i;
  const BLOCK = /^(?:t[êe]n )?c[ôo]ng (?:t[áa]c|vi[ệe]c)(?: x[âa]y d[ựu]ng)?\s*:\s*(.+)$/i;
  const JUNK = /^(cong(?! tac| viec)|tong cong|tong|cong chi phi|tong hop|thanh tien|chi phi|thu nhap chiu thue|thue|gia (tri|du thau)|don gia tong hop|gia tri du toan|lam tron|cong hang muc|nguoi lap|nguoi kiem|don vi tinh)\b/;
  const SUM = /^(cong (chi phi|hang muc|truc tiep|gian tiep|cong|vat lieu|nhan cong|may)|tong cong|chi phi|thu nhap chiu|thue gia tri)/;   // luôn là dòng cộng tiền, kể cả khi cột đơn vị ghi ký hiệu T, C, G
  const groupKind = (t) => (/^vat|^vl/.test(t) ? 'vl' : /^nhan|^nc/.test(t) ? 'nc' : 'm');
  const CLEAN = (s) => s.replace(/\s+/g, ' ').trim();

  // ---------- tiêu đề cột ----------
  // Trả [loại, trọng số]; tiền, giá bỏ qua
  function labelOf(t) {
    if (!t || t.length > 90) return null;
    if (/^(stt|tt|s\.?\s?t\.?\s?t\.?|so tt|so thu tu|no\.?)$/.test(t)) return ['stt', 1];
    if (/ban ve|\bvua\b|ma chuan|ma kho|hs code/.test(t) && /^(ma|ky hieu|so hieu)/.test(t)) return null;
    if (/^(ma\b|ms(dg|vt|cv)?\b|mh(dg|dm|ct|cv)?\b|so hieu|shdg|shdm|ky hieu (dinh muc|don gia|cong tac))/.test(t) || /^(dinh muc|don gia) (so|ap dung)$/.test(t)) {
      if (/vat tu|vat lieu|\bvt\b|vl|hao phi|msvt|thanh phan/.test(t) && !/cong tac/.test(t)) return ['rcode', 1];
      return ['code', /cong tac|cong viec|\bcv\b/.test(t) ? 4 : /^(ma hieu|ma so|ma)$/.test(t) ? 3 : 2];
    }
    if (/^(don vi( tinh)?|dvt|d\.\s?v\.\s?t\.?|dv|dv tinh|don vi do|unit)( \(.*\))?$/.test(t)) return ['unit', 1];
    if (/(khoi luong|k\.?l\.?|so luong|tong( so)?|tong khoi luong) ?(hao phi|vat tu|vt\b|nhu cau|vat lieu, nhan cong)|hao phi (vat tu|vat lieu|toan bo|tong|cho khoi luong)|tong hao phi|nhu cau vat tu|luong hao phi/.test(t)) return ['total', 2];
    if (/don gia|thanh tien|\(d\)|\bgia\b|chi phi|dong\)|\btien\b|luong (cb|co ban)|he so luong|nguyen gia/.test(t)) return ['money', 1];
    if (/dinh muc|muc hao phi|^d\.?m\.?$|^dm\b|^hao phi( don vi| cho 1.*| \/.*)?$|^muc$/.test(t)) return ['norm', /he so/.test(t) ? 0 : 2];
    if (/^(he so|h\.? ?so|hs|h\.s)\b/.test(t)) return ['factor', /^(he so|hs|h\.s)$/.test(t) ? 2 : /dieu chinh|dinh muc|hao phi/.test(t) ? 1 : 0.2];
    if (/khoi luong|^k\.?l\.?\b|^so luong|^s\.?l\.?$|quantity|^luong$/.test(t)) return ['qty', /mot bo phan|1 bo phan|c\.?\s?kien|cau kien|rieng|truoc|con lai|phu/.test(t) ? 0.5 : /toan bo|tong|hop dong|moi thau|thiet ke/.test(t) ? 3 : 2];
    if (/ten (cong|vat|hang|goi|loai|may|nhan)|thanh phan|noi dung|danh muc|dien giai|cong tac|cong viec|mo ta|hang muc|chung loai|vat tu|vat lieu, |^ten$|quy cach|description/.test(t)) return ['name', /cong tac|cong viec|thanh phan|ten vat tu|danh muc/.test(t) ? 2 : 1];
    return null;
  }
  const kindLabel = (t) => (/^(vat lieu|v\.?l\.?|vat tu)( chinh)?$/.test(t) ? 'vl' : /^(nhan cong|n\.?c\.?)$/.test(t) ? 'nc' : /^(may|may thi cong|m\.?t\.?c\.?|ca may|may t\.c|may tc|m)$/.test(t) ? 'm' : '');

  function headerAt(S, sh, r) {
    const top = [], ncol = Math.min(sh.ncols, 60);
    let hit = 0;
    for (let c = 0; c < ncol; c++) { top[c] = plain(S(r, c)); if (labelOf(top[c])) hit++; }
    if (hit < 2) return null;
    // tối đa 2 dòng tiêu đề con: chỉ có chữ, không có mã công tác, cột STT không phải số thứ tự
    const subs = [];
    for (let k = 1; k <= 3 && r + k < sh.nrows; k++) {
      const t = []; let text = 0, num = 0, label = 0;
      for (let c = 0; c < ncol; c++) { const v = (sh.rows[r + k] || [])[c]; t[c] = plain(S(r + k, c)); if (!t[c]) continue; if (typeof v.v === 'number' || /^[\d.,()=x*+\-\s]+$/.test(t[c])) num++; else { text++; if (labelOf(t[c]) || kindLabel(t[c]) || /^(dai|rong|cao|hao phi|bac|tong|d\.?tich|chinh|phu)/.test(t[c])) label++; } }
      if (text < 2 || t.some((x) => /^(hang muc|[ivx]{1,4}[.)]?|[a-c][.)]?)$|^hang muc/.test(x)) || num > text || label < Math.max(1, text * 0.5) || t.some((x) => WORK_CODE.test(x))) break;
      subs.push(t);
    }
    const cols = {}, weight = {}, kinds = { norm: {}, total: {} }, money = new Set();
    let group = '';
    for (let c = 0; c < ncol; c++) {
      if (top[c]) group = top[c];
      const below = subs.map((t) => t[c]).filter(Boolean), kind = below.map(kindLabel).find(Boolean), g = labelOf(group);
      if (kind && g && !['name', 'stt', 'unit', 'code', 'rcode'].includes(g[0])) {   // "Mức hao phí" / "Khối lượng hao phí" chia 3 cột Vật liệu, Nhân công, Máy
        const slot = g[0] === 'norm' ? 'norm' : g[0] === 'total' || g[0] === 'qty' ? 'total' : '';
        if (slot && kinds[slot][kind] == null) kinds[slot][kind] = c; else money.add(c);
        continue;
      }
      const tries = [top[c], [top[c] || group, ...below].filter(Boolean).join(' '), ...below];
      let lab = null; for (const t of tries) { lab = t && labelOf(t); if (lab && (top[c] || below.length)) break; lab = null; }
      if (!lab) continue;
      if (lab[0] === 'money') { money.add(c); continue; }
      if (weight[lab[0]] == null || lab[1] > weight[lab[0]]) { cols[lab[0]] = c; weight[lab[0]] = lab[1]; }
    }
    for (const s of ['norm', 'total']) if (Object.keys(kinds[s]).length < 2) kinds[s] = null;
    const score = ['stt', 'code', 'name', 'unit', 'qty', 'norm', 'total'].filter((k) => cols[k] != null).length + (kinds.norm ? 1 : 0) + (kinds.total ? 1 : 0);
    return { row: r, end: r + subs.length, cols, kinds, money, score };
  }
  // Đặc điểm nội dung từng cột: dùng khi file không có tiêu đề, hoặc tiêu đề đặt sai cột
  function profile(S, N, sh, from) {
    const out = [];
    for (let c = 0; c < Math.min(sh.ncols, 60); c++) {
      let n = 0, code = 0, wcode = 0, unit = 0, len = 0, long = 0, int = 0, num = 0;
      for (let r = from; r < Math.min(sh.nrows, from + 600); r++) {
        const s = S(r, c); if (!s) continue;
        n++; if (WORK_CODE.test(s)) wcode++; if (WORK_CODE.test(s) || RES_CODE.test(s) || TT_CODE.test(s)) code++;
        if (s.length <= 16 && /[a-z%]/i.test(s) && UNIT.test(plain(s))) unit++;
        if (/^\d{1,4}[.)]?$/.test(s)) int++; if (N(r, c) != null) num++; else { len += s.length; if (s.length > 14) long++; }
      }
      out.push({ c, n, wcode, code: code / (n || 1), unit: unit / (n || 1), len: len / (n || 1), long, int, num });
    }
    return out;
  }
  function columnsOf(S, N, sh) {
    let best = null;
    for (let r = 0; r < Math.min(sh.nrows, 80); r++) { const h = headerAt(S, sh, r); if (h && h.score > (best ? best.score : 2)) best = h; }
    const H = best || { row: -1, end: -1, cols: {}, kinds: { norm: null, total: null }, money: new Set(), score: 0 }, C = H.cols, P = profile(S, N, sh, H.end + 1);
    const pick = (f, min, skip = []) => { const x = P.filter((p) => p.n >= 3 && !skip.includes(p.c)).sort((a, b) => f(b) - f(a))[0]; return x && f(x) >= min ? x.c : null; };
    if (C.unit == null || (P[C.unit] && P[C.unit].unit < 0.5)) { const u = pick((p) => (p.unit >= 0.7 ? p.n : 0), 3); if (u != null) C.unit = u; }
    if (C.name == null || (P[C.name] && P[C.name].long < 3)) { const n = pick((p) => p.long, 3, [C.unit]); if (n != null) C.name = n; }
    if (C.code == null || (P[C.code] && P[C.code].code < 0.2)) { const k = pick((p) => (p.code >= 0.4 ? p.code * p.n : 0), 3, [C.unit, C.name, C.rcode]); if (k != null) { C.code = k; const w = P.filter((p) => p.wcode >= 2 && ![C.unit, C.name].includes(p.c)).sort((a, b) => b.wcode - a.wcode)[0]; if (w && w.c !== k) { C.code = w.c; if (C.rcode == null) C.rcode = k; } } }
    if (C.stt == null) { const s = P.find((p) => p.c < (C.name == null ? 3 : C.name) && p.c !== C.code && p.int >= 3 && p.int > p.n * 0.5); if (s) C.stt = s.c; }
    if (C.qty == null && !H.kinds.total && C.unit != null) {    // cột số đầu tiên bên phải đơn vị có ở các dòng công tác
      const rows = []; for (let r = H.end + 1; r < sh.nrows && rows.length < 300; r++) if (S(r, C.unit) && (WORK_CODE.test(S(r, C.code)) || (C.stt != null && /^\d{1,4}[.)]?$/.test(S(r, C.stt))))) rows.push(r);
      const q = rows.length >= 2 && P.find((p) => p.c > C.unit && !H.money.has(p.c) && ![C.norm, C.total, C.factor].includes(p.c) && rows.filter((r) => N(r, p.c) != null).length >= rows.length * 0.6); if (q) C.qty = q.c;
    }
    return C.name == null || C.unit == null ? null : H;
  }

  // ---------- đọc một sheet ----------
  function parseSheet(sh) {
    if (!sh || sh.nrows < 4) return null;
    const conv = decoderOf(sh), memo = new Map();
    const S = (r, c) => { const x = c != null && sh.rows[r] && sh.rows[r][c]; if (!x || x.v == null) return ''; if (typeof x.v !== 'string') return txt(x); let s = memo.get(x.v); if (s == null) memo.set(x.v, (s = CLEAN(conv(x.v)))); return s; };
    const N = (r, c) => (c == null ? null : numCell((sh.rows[r] || [])[c]).v);
    const H = columnsOf(S, N, sh); if (!H) return null;
    const C = H.cols, unitAt = (r) => { const u = S(r, C.unit); return u && u.length <= 24 && /[a-zđ%]/i.test(u) ? u : ''; };
    // thống kê: công tác có đánh số thứ tự không, dòng hao phí có đánh số không
    let nWork = 0, wInt = 0, nRes = 0, rInt = 0, nInt = 0, nCode = 0, nGroup = 0, noValue = 0;
    const isInt = (s) => /^\d{1,4}[.)]?$/.test(s) && s !== '0', codesOf = (r) => [S(r, C.code), S(r, C.rcode)].filter(Boolean);
    for (let r = H.end + 1; r < sh.nrows; r++) {
      for (const c of sh.rows[r] || []) if (c && c.v == null && c.f) noValue++;
      const u = plain(unitAt(r)), cs = codesOf(r), int = isInt(S(r, C.stt)); if (!u) { if (GROUP.test(plain(S(r, C.name)))) nGroup++; continue; }
      if (int) nInt++; if (cs.some((x) => RES_CODE.test(x))) nCode++;
      if (cs.some((x) => WORK_CODE.test(x))) { nWork++; if (int) wInt++; } else if (/^(cong|ca|gio cong)$/.test(u) || cs.some((x) => RES_CODE.test(x))) { nRes++; if (int) rInt++; }
    }
    const blocks = sh.rows.some((row, r) => r < 400 && (row || []).some((x) => x && typeof x.v === 'string' && BLOCK.test(CLEAN(conv(x.v))))), listOnly = !nWork && !blocks && nRes >= 3 && rInt >= nRes * 0.5 && (nCode >= nInt * 0.3 || nGroup >= 2), numbered = !listOnly && (rInt < nRes * 0.3 || rInt < nInt * 0.1) && (nWork ? wInt >= nWork * 0.6 : nInt > 0);   // listOnly: bảng tổng hợp vật tư
    const info = {}, parts = [], heads = [], loose = [];
    let part = null, work = null, kind = '', hmRows = 0, colon = null, closed = false;
    const open = (name, real) => { name = CLEAN(name).replace(/^h[ạa]ng m[ụu]c\s*[:.\-]?\s*/i, ''); if (real) hmRows++; part = parts.find((p) => plain(p.name) === plain(name)); if (!part) parts.push((part = { name, real: !!real, works: [] })); work = null; kind = ''; };
    const addWork = (code, name, unit, r) => { if (!part) open('', false); part.works.push((work = { code: code || 'TT', name, unit, qty: r == null ? null : N(r, C.qty), res: [], sub: 0, r })); kind = ''; closed = false; };
    for (let r = 0; r < sh.nrows; r++) {
      const row = sh.rows[r]; if (!row || (r > H.row && r <= H.end)) continue;
      const name = S(r, C.name), stt = S(r, C.stt), cs = codesOf(r), code = cs[0] || '', unit = unitAt(r), pn = plain(name);
      let first = '', fc = -1; for (let c = 0; c < row.length; c++) { const x = row[c]; if (x && typeof x.v === 'string' && x.v.trim()) { first = S(r, c); fc = c; break; } }
      const hm = !unit && (HEAD_HM.exec(first) || (cs.some((x) => /^HM$/i.test(x)) && name && [name, name.replace(HEAD_HM, '$1')]) || F1_GROUP.exec([code, name].filter(Boolean).join(' ')));
      if (hm && hm[1] && hm[1].length < 200) { if (r > H.row || r < 12) open(hm[1], true); continue; }
      if (r < Math.max(H.row, 14) || !unit) {   // thông tin chung ở đầu bảng
        const m = /^(?:t[êe]n )?(c[ôo]ng tr[ìi]nh|d[ựu] [áa]n|g[óo]i th[ầa]u|[đd][ịi]a [đd]i[ểe]m(?: x[âa]y d[ựu]ng| xd)?|ch[ủu] [đd][ầa]u t[ưu]|[đd][ơo]n v[ịi] thi c[ôo]ng|nh[àa] th[ầa]u(?: thi c[ôo]ng)?)\s*:\s*(.*)$/i.exec(first);
        if (m) { const k = plain(m[1]), key = /^cong trinh|^du an/.test(k) ? 'du_an' : /^goi/.test(k) ? 'goi_thau' : /^dia/.test(k) ? 'dia_diem' : /^chu/.test(k) ? 'chu_dau_tu' : 'nttc', v = m[2] || S(r, fc + 1) || S(r, fc + 2); if (v && !info[key] && !/^[\s.…_\-]*$/.test(v) && !/^(ten )?(cong trinh|du an|goi thau|chu dau tu|dia diem|dia diem xay dung)$/.test(plain(v))) info[key] = CLEAN(v); continue; }
      }
      // phân tích đơn giá kiểu từng khối: "Công tác: AF.11110 - Đổ bê tông… / Đơn vị tính: m3"
      const block = !unit && BLOCK.exec(first);
      if (block) {
        const ma = /\b([A-Z]{2}\.?\d{4,6}[A-Z]?)\b/.exec(block[1]), dv = /[(\-–,;]?\s*[đd](?:[ơo]n v[ịi](?: t[íi]nh)?|vt)\s*:\s*([^\s);,]+)\)?/i.exec(block[1]);
        addWork(ma && ma[1], CLEAN(block[1].replace(dv ? dv[0] : '\u0000', '').replace(ma ? ma[0] : '\u0000', '').replace(/^\s*TT\s*[-–:]\s*/, '').replace(/^[\s\-–:.]+|[\s\-–:.]+$/g, '')), dv ? dv[1] : '', null); colon = r; continue;
      }
      if (work && colon != null && r - colon <= 4 && !work.unit) { const dv = /[đd](?:[ơo]n v[ịi](?: t[íi]nh)?|vt)\s*:\s*(\S+)/i.exec(first); if (dv) { work.unit = dv[1]; continue; } }
      if (r <= H.end) continue;
      const g = !unit && (GROUP.exec(pn) || (!name && GROUP.exec(plain(first)))); if (g) { kind = groupKind(g[1]); closed = false; continue; }
      if (!cs.length && !isInt(stt) && JUNK.test(pn) && (!unit || SUM.test(pn) || /^(d|dong|vnd|%)$/.test(plain(unit)) || !UNIT.test(plain(unit)))) { closed = true; continue; }   // hết phần hao phí, tới các dòng chi phí chung, thuế
      if (!name || name === '0' || /^(stt|tt)$/i.test(stt) || (!unit && labelOf(pn))) continue;
      const wc = cs.some((x) => WORK_CODE.test(x)), rc = cs.some((x) => RES_CODE.test(x)), pu = plain(unit), int = isInt(stt), labor = /^(cong|ca|gio cong)$/.test(pu);
      if (!unit) {
        if (/^([IVX]+|[A-H])[.)]?$/.test(stt) && name.length < 160 && N(r, C.qty) == null) heads.push([parts.length, part ? part.works.length : 0, name, r]);
        else if (work && !work.res.length) { const q = N(r, C.qty); if (q != null) work.sub += q; }   // dòng diễn giải khối lượng
        continue;
      }
      const nums = (slot) => { const k = H.kinds[slot]; if (!k) return [N(r, C[slot]), '']; for (const x of ['vl', 'nc', 'm']) if (k[x] != null && N(r, k[x])) return [N(r, k[x]), x]; return [null, '']; };
      if (listOnly || (!work && rc && !wc)) { const [t] = nums('total'); loose.push({ kind: kindBy(pu, code, pn, kind), code, name, unit, qty: t != null ? t : N(r, C.qty) }); continue; }
      const [norm, k1] = nums('norm'), [total, k2] = nums('total'), hp = C.norm != null || C.total != null || H.kinds.norm || H.kinds.total;
      const isRes = hp && work && !wc && (norm != null || total != null) && !(numbered && int);
      const isWork = wc || (!isRes && ((hp && !rc && !kind && norm == null && total == null && N(r, C.qty) != null) || (int && numbered && !rc) || (int && !work) || (TT_CODE.test(code) && int && !kind) || (!work && !labor && (N(r, C.qty) != null || int)) || (!nRes && !labor && !rc && (int || N(r, C.qty) != null) && !kind)));
      if (isWork) { addWork(cs.find((x) => WORK_CODE.test(x)) || code, name, unit, r); continue; }
      if (!work || closed || pu === '%' || (!cs.length && !UNIT.test(pu))) continue;   // vật liệu khác, máy khác tính theo %
      work.res.push({ kind: kindBy(pu, code, pn, k1 || k2 || kind), code, name, unit, norm, total, factor: N(r, C.factor), q: N(r, C.qty), r });
    }
    // không có dòng "HẠNG MỤC:" thì lấy các tiêu đề I, II, A, B làm hạng mục
    if (!hmRows && heads.length && parts.length === 1 && heads.some(([, at], i) => (heads[i + 1] ? heads[i + 1][1] : parts[0].works.length) > at)) {
      const all = parts[0].works, cut = heads.filter(([, at], i) => (heads[i + 1] ? heads[i + 1][1] : all.length) > at);
      const out = cut[0][1] > 0 ? [{ name: '', works: all.slice(0, cut[0][1]) }] : [];
      cut.forEach(([, at, name], i) => out.push({ name, works: all.slice(at, cut[i + 1] ? cut[i + 1][1] : all.length) }));
      parts.splice(0, parts.length, ...out);
    }
    const works = parts.flatMap((p) => p.works), res = works.flatMap((w) => w.res.map((x) => [w, x]));
    works.forEach((w) => { if (w.qty == null && w.sub) w.qty = Math.round(w.sub * 1e6) / 1e6; });
    // ---------- cột định mức / tổng hao phí: xác nhận bằng phép nhân, thiếu tiêu đề thì tự dò ----------
    const check = (a, b, useFactor) => { let ok = 0, all = 0; for (const [w, x] of res) { const q = w.qty, u = a(x), t = b(x); if (!(q > 0) || Math.abs(q - 1) < 1e-9 || u == null || t == null || !(u > 0)) continue; all++; const k = useFactor && x.factor != null ? x.factor : 1; if (Math.abs(u * k * q - t) <= Math.max(Math.abs(t) * 0.01, 0.0051)) ok++; if (all >= 400) break; } return [ok, all]; };
    let mult = check((x) => x.norm, (x) => x.total, true);
    if (mult[1] < 3 || mult[0] < mult[1] * 0.5) {
      const cand = []; for (let c = C.unit + 1; c < Math.min(sh.ncols, 40); c++) if (res.length && res.filter(([, x]) => N(x.r, c) != null).length >= res.length * 0.5) cand.push(c);
      let best = null;
      for (const a of cand) for (const b of cand) { if (a === b) continue; const m = check((x) => N(x.r, a), (x) => N(x.r, b), false); if (m[1] >= 3 && m[0] >= m[1] * 0.8 && (!best || m[0] > best.m[0])) best = { a, b, m }; }
      if (best) { res.forEach(([, x]) => { x.norm = N(x.r, best.a); x.total = N(x.r, best.b); x.factor = null; }); mult = best.m; }
      else if (res.length && res.every(([, x]) => x.norm == null && x.total == null)) {   // chỉ có một cột số: khối lượng công tác toàn bằng 1 -> là định mức
        const ones = works.filter((w) => w.qty == null || Math.abs(w.qty - 1) < 1e-9).length >= works.length * 0.9;
        res.forEach(([, x]) => { if (ones) x.norm = x.q; else x.total = x.q; });
      }
    }
    const unitQty = res.length && works.every((w) => w.qty == null || Math.abs(w.qty - 1) < 1e-9);   // bảng tính cho 1 đơn vị công tác
    if (unitQty) works.forEach((w) => { w.qty = null; w.res.forEach((x) => { if (x.norm == null && x.total != null) { x.norm = x.total; x.factor = null; } x.total = null; }); });
    works.forEach((w) => { w.res.forEach((x) => { x.per = x.norm != null ? x.norm * (x.factor == null ? 1 : x.factor) : x.total != null && w.qty ? x.total / w.qty : null; }); });
    return { name: sh.name, info, parts: parts.filter((p) => p.works.length), works, res: res.length, coded: nWork, filled: works.filter((w) => w.qty != null).length, loose, mult, noValue, sig: JSON.stringify([C.code, C.name, C.unit, C.qty, C.norm, C.total]) };
  }
  function kindBy(unit, code, name, hint) {
    if (/^(cong|gio cong)$/.test(unit) || /^(nhan cong|tho bac|tho \d)/.test(name)) return 'nc';
    if (unit === 'ca' || /^(m\d|cm\d|mtc)/i.test(code) || (/^(ngay|gio|h|thang)$/.test(unit) && /^(thue )?(may|o to|can cau|xe|cau )/.test(name))) return 'm';
    return hint || (/^n\d/i.test(code) ? 'nc' : 'vl');
  }

  // ---------- chọn sheet ----------
  const SKIP = /^(bia|cau hinh|luat|he so|hsxl|dinh muc tu van|dau vao|nhan cong|may|gia (thang|vat|goc|ca)|cuoc|nhien ?lieu|du phong|boi thuong|hm chung|th chi phi|thkp|th kinh phi|tham dinh|thong tin|ts|muc luc|danh sach|readme)\b/, SETTLE = /\bqt\b|quyet toan|\bqt$/;
  const NAME_DETAIL = /hao ?phi|phan tich|ptvt|pt vt|chi tiet don gia|don gia/, NAME_QTY = /^cong trinh$|tien luong|du toan|khoi luong|^dtct|bang kl/;
  const keyOf = (w) => plain(w.code) + '|' + plain(w.name).replace(/[^a-z0-9]/g, '');
  const detailScore = (s, n) => { const useful = s.works.filter((w) => w.res.length).length; return useful < 1 || s.res < 3 ? 0 : (s.res + useful) * (s.works.some((w) => w.res.some((x) => x.total != null)) ? 1.12 : 1) * (NAME_DETAIL.test(n) ? 1.05 : 1) * (SETTLE.test(n) || /thau|chiet tinh/.test(n) ? 0.85 : 1); };
  const listScore = (s, n, keys) => { const hit = keys.size ? s.works.filter((w) => keys.has(keyOf(w))).length : 0; return s.filled < 1 ? 0 : (keys.size ? (hit < Math.min(keys.size, s.works.length) * 0.4 ? 0 : hit) : s.coded || s.works.length * 0.5) * (NAME_QTY.test(n) ? 1.06 : 1) * (SETTLE.test(n) ? 0.8 : /thau/.test(n) ? 0.97 : 1); };

  async function scan(wb) {
    if (wb.estimate) return wb.estimate;
    const all = new Array(wb.names.length).fill(undefined);
    const run = async (want) => { for (let i = 0; i < wb.names.length; i++) if (all[i] === undefined && want(plain(wb.names[i]))) { try { all[i] = parseSheet(await wb.load(i)); } catch (e) { all[i] = null; } } };
    await run((n) => !SKIP.test(n));
    if (!all.some((s) => s && s.res)) await run(() => true);   // tên sheet lạ: đọc hết
    return (wb.estimate = all);
  }
  // Nhiều sheet cùng khuôn, mỗi sheet một hạng mục: gộp lại
  function gather(all, names, best, score) {
    const base = all[best], seen = new Set(base.works.map(keyOf)), use = [best];
    all.forEach((s, i) => { if (!s || i === best || !score[i] || s.sig !== base.sig || SETTLE.test(plain(names[i]))) return; const dup = s.works.filter((w) => seen.has(keyOf(w))).length; if (dup > s.works.length * 0.5) return; use.push(i); s.works.forEach((w) => seen.add(keyOf(w))); });
    use.sort((a, b) => a - b);
    if (use.length === 1) return { use, parts: base.parts };
    return { use, parts: use.flatMap((i) => all[i].parts.map((p) => ({ name: p.name || names[i], works: p.works }))) };
  }
  // opts: { detail, qty }: người dùng tự chọn sheet (chỉ số), -1 = không dùng
  async function readEstimate(wb, opts = {}) {
    const all = await scan(wb), names = wb.names, pn = names.map(plain), top = (score) => score.reduce((b, x, i) => (x > (b < 0 ? 0 : score[b]) ? i : b), -1);
    const dScore = all.map((s, i) => (s ? detailScore(s, pn[i]) : 0)), dBest = opts.detail != null ? opts.detail : top(dScore);
    const detail = dBest >= 0 && all[dBest] ? gather(all, names, dBest, dScore) : null, dWorks = detail ? detail.parts.flatMap((p) => p.works) : [];
    const keys = new Set(dWorks.map(keyOf)), qScore = all.map((s, i) => (s && !(detail && detail.use.includes(i)) && !s.res ? listScore(s, pn[i], keys) : 0)), qBest = opts.qty != null ? opts.qty : top(qScore);
    const list = qBest >= 0 && all[qBest] ? gather(all, names, qBest, qScore) : null;
    if (!detail && !list) return null;
    const src = (list || detail).parts, copy = (w) => ({ code: w.code, name: w.name, unit: w.unit, qty: w.qty, res: [], d: null });
    const parts = src.map((p) => ({ name: p.name, works: p.works.map(copy) })), works = parts.flatMap((p) => p.works);
    if (detail) {
      if (!list) src.flatMap((p) => p.works).forEach((w, i) => { works[i].d = w; });
      else {   // ghép hao phí vào tiên lượng: hạng mục + mã + tên → mã + tên → mã → tên; bảng chỉ ghi mỗi mã một lần thì dùng lại định mức
        const pools = [new Map(), new Map(), new Map(), new Map()], used = new Set(), bare = (w) => plain(w.name).replace(/[^a-z0-9]/g, '');
        const id = (w, p) => [plain(p) + '|' + keyOf(w), keyOf(w), WORK_CODE.test(w.code) ? plain(w.code).replace(/[.\s]/g, '') : '', bare(w)];
        detail.parts.forEach((p) => p.works.forEach((w) => id(w, p.name).forEach((k, i) => { if (!k) return; if (!pools[i].has(k)) pools[i].set(k, []); pools[i].get(k).push(w); })));
        const near = (a, b) => a.qty != null && b.qty != null && Math.abs(a.qty - b.qty) <= Math.abs(b.qty) * 0.001;
        for (const again of [false, true]) for (let i = 0; i < 4; i++) parts.forEach((p) => p.works.forEach((w) => {
          if (w.d) return; const k = id(w, p.name)[i], found = (k && pools[i].get(k)) || [], free = found.filter((x) => x.res.length && (again ? x.res.every((y) => y.per != null) : !used.has(x)));
          const d = free.find((x) => near(x, w)) || free[0]; if (d) { w.d = d; used.add(d); }
        }));
        // công tác chỉ có ở bảng hao phí: thêm vào cuối hạng mục để không sót
        const rest = new Map(); detail.parts.forEach((p) => p.works.forEach((w) => { if (!used.has(w) && w.res.length && w.qty != null && !works.some((x) => x.d && x.d !== w && keyOf(x) === keyOf(w))) { if (!rest.has(p.name)) rest.set(p.name, []); rest.get(p.name).push(w); } }));
        rest.forEach((ws, name) => { const add = ws.map((w) => ({ ...copy(w), d: w })), p = parts.find((x) => plain(x.name) === plain(name)); if (p) p.works.push(...add); else parts.push({ name, works: add }); works.push(...add); });
      }
    }
    works.forEach((w) => {
      const d = w.d; delete w.d; if (!d) return;
      if (w.qty == null) w.qty = d.qty;
      const same = d.qty != null && w.qty != null && Math.abs(d.qty - w.qty) <= Math.abs(w.qty) * 1e-4;
      w.res = d.res.map((x) => ({ kind: x.kind, code: x.code, name: x.name, unit: x.unit, per: x.per, qty: x.total != null && (same || x.per == null) ? x.total : x.per != null && w.qty != null ? x.per * w.qty : x.total }));
    });
    const info = {}; all.forEach((s) => { if (s) Object.entries(s.info).forEach(([k, v]) => { if (!info[k]) info[k] = v; }); });
    const option = (score) => score.map((x, i) => ({ i, name: names[i], score: x, works: all[i] ? all[i].works.length : 0, res: all[i] ? all[i].res : 0 })).filter((x) => x.score > 0).sort((a, b) => b.score - a.score).slice(0, 12);
    const base = detail && all[dBest], label = (g) => (g ? g.use.map((i) => names[i]).join(', ') : '');
    return { project: info.du_an || '', info, parts: parts.filter((p) => p.works.length), sheet: label(detail), qtySheet: label(list), detail: dBest, qty: qBest,
      details: option(dScore), lists: option(qScore), mult: base ? { ok: base.mult[0], all: base.mult[1] } : { ok: 0, all: 0 }, sum: compare(all, works, names),
      noValue: Math.max(0, ...[dBest, qBest].map((i) => (all[i] ? all[i].noValue : 0))) };
  }
  // Đối chiếu với sheet tổng hợp vật tư có sẵn trong file (nếu có)
  function compare(all, works, names) {
    const sums = (list) => { const m = new Map(); list.forEach((x) => { if (!(x.qty > 0) || plain(x.unit) === '%') return; const k = plain(x.name).replace(/[^a-z0-9]/g, '') + '|' + plain(x.unit); m.set(k, { name: x.name, unit: x.unit, qty: ((m.get(k) || {}).qty || 0) + x.qty }); }); return m; };
    const mine = sums(works.flatMap((w) => w.res)); if (!mine.size) return null;
    let best = null;
    all.forEach((s, i) => {
      if (!s || s.loose.length < 3 || SETTLE.test(plain(names[i]))) return;
      const his = sums(s.loose); let ok = 0, n = 0; const bad = [];
      his.forEach((x, k) => { const y = mine.get(k); if (!y) return; n++; if (Math.abs(x.qty - y.qty) <= Math.max(Math.abs(x.qty) * 0.005, 0.01)) ok++; else bad.push({ name: x.name, unit: x.unit, file: x.qty, web: y.qty }); });
      if (n >= 3 && (!best || n + ok > best.all + best.ok)) best = { sheet: names[i], ok, all: n, bad, extra: his.size - n };
    });
    return best;
  }
  Object.assign(X, { readEstimate, parseSheet, vni });
})();
