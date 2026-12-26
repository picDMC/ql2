# Hồ sơ chất lượng công trình

Web app lập hồ sơ quản lý chất lượng công trình xây dựng: biên bản nghiệm thu các loại, nhật ký thi công cọc khoan nhồi, danh mục hồ sơ, in hàng loạt.

- Dùng thử không cần tài khoản; có tài khoản thì mỗi người một vai trò trong từng dự án (chủ đầu tư, TV QLDA, TV thiết kế, TV giám sát, nhà thầu, đơn vị thí nghiệm); vai trò Chỉ xem không sửa được.
- Tự động lưu lên đám mây (Supabase PostgreSQL) sau mỗi lần sửa; hai người cùng sửa khác chỗ thì tự gộp, trùng chỗ thì hỏi giữ bản nào.
- 23 biểu mẫu lấy từ hai file mẫu (`app/data/bieu-mau-nghiem-thu.json`).
- Không có luồng gửi đi duyệt: người lập tự điền, tự sửa bất cứ lúc nào, rồi in.
- Tải Word lên (mẫu riêng, sheet biên bản): nhận `.doc` và `.docx`; `.doc` được đổi sang `.docx` ngay trên trình duyệt (`static/js/doc2docx.js`), không giữ ảnh, đầu/chân trang, đánh số tự động.
- Xuất Word: tab In hàng loạt gom biên bản theo biểu mẫu và ngày, bấm **Tải file Word** được một file `.doc` (mỗi biên bản một trang A4) để mở bằng Word, chỉnh và in. Từng biên bản cũng có nút Tải file Word riêng. Muốn `.docx`: mở file trong Word rồi Lưu thành `.docx`. Vẫn có In / Lưu PDF.

## Bảng tính kiểu Excel

Mở dự án là vào bảng tính. Sheet ở thanh dưới xếp theo trình tự lập hồ sơ:

| # | Sheet | Việc cần làm |
|---|---|---|
| 1 | Thông tin | Tên dự án, các bên, người ký, mốc tiến độ, số người mỗi tổ |
| 2 | Danh mục công tác | Khối lượng, định mức, ngày thi công, ngày gửi phiếu, ngày nghiệm thu. Ô **Xem** chọn chỉ hiện công tác |
| 3 | Tiến độ | Kéo thanh để sửa ngày |
| 4 | VL đầu vào | Nguồn gốc, chứng chỉ, tiêu chuẩn, số tổ mẫu, ngày lấy mẫu, ngày nghiệm thu |
| 5 | VL hiện trường | Mẫu bê tông, vữa, độ chặt |
| 6 | VL không nghiệm thu | Vật liệu phụ, luân chuyển |
| 7–10 | BB VL đầu vào · BB VL hiện trường · BB nghiệm thu · Nhật ký TC | Mẫu Word, xem trước, xuất |

- **Nhập excel**: đọc file dự toán bất kỳ (.xlsx, .xls, .csv), tự đoán cột, cho chỉnh trước khi nhập (`static/js/excel-import.js`, chép từ Dự toán IO).
- **Tự nhận diện file dự toán** (`static/js/excel-detect.js`): đọc mọi sheet (cả sheet ẩn), chấm điểm theo tiêu đề và nội dung, không dựa vào tên phần mềm. Hiểu bảng có 1–2 cột mã, định mức chia 3 cột VL/NC/máy, từng khối phân tích đơn giá, mỗi hạng mục một sheet, không có tiêu đề, chữ TCVN3/VNI. Tự kiểm tra bằng phép nhân khối lượng × định mức và đối chiếu bảng tổng hợp vật tư. Chọn lại được sheet nguồn. File chỉ có khối lượng thì tra định mức TT38/2026 theo mã. Sau đó hỏi ngày khởi công, hoàn thành, số người mỗi tổ rồi điền Danh mục công tác (công tác, vật liệu, nhân công, máy).
  - *Vật liệu* tự chia 3 sheet: hiện trường (bê tông, vữa, độ chặt: lấy mẫu tại chỗ), đầu vào (cộng dồn cả công trình, mỗi loại một biên bản), không nghiệm thu (vật liệu phụ). Chuột phải vào dòng để chuyển nhóm.
  - *Trình tự thi công*: đọc tên công tác để biết việc trước, việc sau (đào → lót → móng → thân → xây → trát → ốp lát → sơn → cửa → điện, thiết bị), chia kín từ ngày khởi công tới ngày hoàn thành, không có ngày trống. Bảng bậc công tác ở `CAST_STEP`, `STEPS` trong `static/js/sheets.js`. Cọc khoan nhồi và khung nhiều tầng chạy cuốn chiếu. Dự án cũ: bấm **Xếp theo trình tự** ở sheet Tiến độ.
  - *Khối lượng hao phí* = định mức × khối lượng công tác: sửa khối lượng công tác thì vật liệu, công, ca máy, số ngày tính lại.
  - *Nhân công*: số ngày thi công = tổng công ÷ số người, ra Tiến độ và Nhật ký. Sửa số người, số ngày hoặc kéo thanh ở Tiến độ thì phần còn lại tính lại. Bỏ trống "Số người mỗi tổ" (sheet Thông tin) thì chia ngày như bản cũ.
  - *Máy*: số máy mỗi ngày = tổng ca ÷ số ngày thi công, ra Tiến độ và Nhật ký.
- **Tách đợt nghiệm thu**: cột "Số đợt" ở Danh mục công tác; mỗi đợt là một dòng con (`30-1`, `30-2`…) có khối lượng, ngày, phiếu yêu cầu, biên bản lấy mẫu và biên bản nghiệm thu riêng. Nhập dự toán: tick *Tách đợt nghiệm thu* và nhập *Số tầng*; dự án cũ: nút **Tách đợt**. Tiến độ chạy cuốn chiếu từng tầng, cốt thép và ván khuôn tầng nào nghiệm thu trước khi đổ bê tông tầng đó. Gõ số đợt khác (hoặc `1`) để đổi từng công tác, sửa được tên, khối lượng, ngày của từng đợt.
- **Chốt / Mở chốt**: chọn dòng rồi bấm **Chốt** (hoặc tick *Xuất xong thì chốt* khi xuất). Dòng đã chốt giữ nguyên số, ngày, giờ, khối lượng khi sửa dự toán, tiến độ; muốn sửa phải Mở chốt. Có ở Danh mục công tác, VL hiện trường, VL đầu vào.
- **Biên bản nghiệm thu công việc**: in khối lượng, thời gian thi công, bản vẽ, tiêu chuẩn, số biên bản lấy mẫu, kết quả kiểm tra. Ô chấp thuận chỉ được đánh dấu khi cột *Kết luận* ghi Đạt / Không đạt (chuột phải để ghi nhiều dòng). Phiếu yêu cầu ghi giờ gửi riêng, trong 24 giờ trước giờ nghiệm thu. Mã trộn cho mẫu Word riêng: `{dot}`, `{noi_nt}`, `{kl_nt}`, `{ngay_bd_tc}`, `{ngay_kt_tc}`, `{ban_ve}`, `{tieu_chuan}`, `{bb_lay_mau}`, `{ket_qua}`, `{ket_luan_nt}`, `{kl_1}`, `{kl_2}`, `{tg_gui_phieu}`.
- **Lưu tạm trên máy**: phần chưa gửi được lên máy chủ nằm ở localStorage (`qlcl_pending:<dự án>`), mở lại dự án thì tự khôi phục; nếu dự án đã được sửa từ nơi khác thì hỏi. Đăng xuất chờ lưu xong.
- **Mẫu Word tải lên**: tự xóa dòng nhắc như "(Ký, ghi rõ họ tên)" và đặt mã `{ky_…}` vào ô ký; tên lấy từ sheet Thông tin (người được tick "Ký", chưa tick thì người đầu tiên của bên đó). Bảng nhân lực, máy trong nhật ký tách tên và số lượng ra hai cột.
- **Xuất**: tải một file `.zip` gồm 5 file Word: list hồ sơ, nghiệm thu xây dựng, vật liệu hiện trường, vật liệu đầu vào, nhật ký thi công (theo dòng đã tick, không tick thì tất cả). Biểu mẫu nào có mẫu Word riêng của dự án thì xuất `.docx` theo mẫu đó, thành file riêng. Hộp thoại Xuất liệt kê chỗ thiếu hoặc ngày vô lý, bấm vào là tới đúng dòng.
- **Cọc khoan nhồi** (nút **Cọc nhồi** bên trái nút Xuất, bật/tắt theo từng dự án; tắt chỉ ẩn, không xóa số liệu; mã ở `static/js/coc-nhoi.js`):
  - Sheet *Cọc khoan nhồi*: mỗi cọc một dòng. **Thêm nhiều cọc** tạo số hiệu hàng loạt, **Thông số chung** nhập một lần cho mọi cọc (thiết kế, trị số yêu cầu, căn cứ). Tự tính chiều sâu, cao độ mũi, khối lượng bê tông lý thuyết, hệ số, ngày nén mẫu, giờ nghiệm thu gợi ý. Ô đỏ: không đạt yêu cầu hoặc sai thứ tự thời gian. Chuột phải để ghi kết luận.
  - Sheet *BB cọc khoan nhồi*: 14 biểu mẫu (nhật ký, 7 biên bản từng bước, 6 bảng tổng hợp), xem trước từng cọc, tải mẫu Word riêng, chèn trường `{so_hieu_coc}`, `{chieu_sau_tt}`… **Xuất hàng loạt** chọn biểu mẫu, mỗi biểu mẫu hoặc mỗi cọc một file.
  - Ô kết quả chỉ ghi số liệu đã nhập. Chưa ghi cột Kết luận, hoặc biên bản có chỉ tiêu không đạt, thì không tự tick "Chấp nhận".
- Phím tắt: mũi tên, Enter, Tab, F2, Delete, Insert (chèn hàng), Ctrl+C/X/V (dán từ Excel được; dán một giá trị vào vùng chọn thì điền cả vùng), Ctrl+Z; chuột phải để chèn/xóa hàng.
- **Hàng menu 1**: mở dự án cũ, dự án mới, lưu, hoàn tác/làm lại, Thông tin, Nhập Excel, Xuất Word, chọn tỉnh/thành (ghi vào nơi lập biên bản; chỉ quản trị dự án đổi được).
- **Hàng menu 2 (định dạng ô)**: phông, cỡ chữ, đậm/nghiêng/gạch chân, căn ngang/dọc, màu nền, màu chữ, đường viền, tăng/giảm/bỏ số thập phân. Áp dụng cho vùng đang chọn, lưu cùng dữ liệu (`_f` trong từng dòng).
- Dữ liệu nằm trong `projects.data.bang` (không cần chạy thêm SQL), lưu qua `PUT /api/projects/{id}/sheets`.

## Dùng thử không cần đăng nhập

Mở web là vào thẳng danh sách dự án, được tối đa 2 dự án, lập biên bản, tự lưu, in thử 10 biên bản có đóng dấu chìm; **chưa xuất được file Word**. Dữ liệu lưu ngay trên trình duyệt (`static/js/local.js`, localStorage), không gọi máy chủ. Hạn chế của chế độ dùng thử: một người dùng duy nhất, mất dữ liệu nếu xóa dữ liệu duyệt web.
Đăng nhập (nút trên thanh đầu trang) mới có lưu đám mây, nhiều người cùng làm và phân vai trò từng bên. Sau khi đăng nhập, app mời chuyển dự án dùng thử lên tài khoản (bản gốc còn dự phòng ở khóa `qlcl_local_v1_backup`).
Khi sửa `app/data/bieu-mau-nghiem-thu.json` phải chép sang `static/data/` (test CI kiểm tra hai file giống nhau).

## Kiến trúc (giống dự án Dự toán IO)

FastAPI + Supabase PostgreSQL + Supabase Auth, chạy trên Render với 2 dịch vụ tách riêng:

| Dịch vụ Render | Loại | Vai trò |
|---|---|---|
| `qlcl-frontend` | Static Site (thư mục `static/`, sinh `config.js` lúc build) | Giao diện, đăng nhập bằng supabase-js |
| `qlcl-api` | Web Service (Docker) | API FastAPI, kết nối Supabase PostgreSQL |

Trình duyệt đăng nhập trực tiếp với Supabase, rồi gọi API với header `Authorization: Bearer <access_token>`. API xác thực token bằng `GET {SUPABASE_URL}/auth/v1/user` (nhớ 5 phút) và phân quyền theo bảng `public.profiles`. Các bảng bật RLS không policy: khóa `anon` không đọc được dữ liệu, chỉ API (`DATABASE_URL`) truy cập.

```
app/        main.py · db.py (pool psycopg) · core/ (auth.py, config.py CORS+rate limit, security_headers.py) · routers/api.py · data/
static/     index.html · css/app.css · data/ · js/ (auth.js đăng nhập, local.js chế độ dùng thử, app.js giao diện, render.js dựng biên bản) · config.template.js
scripts/migrations/   001_init.sql (bảng + hồ sơ người dùng) · 003 → 010 (thiết bị, bình luận, bản quyền, lời mời, chỉ mục, khóa ngoại, mẫu Word) · 002_migrate_from_node.sql (chỉ khi nâng cấp từ bản Node cũ)
tests/      pytest (cần PostgreSQL: TEST_DATABASE_URL)
render.yaml · Dockerfile · generate-config.sh · .github/workflows/ci.yml
```

## Cài đặt

1. **Supabase**: tạo project. Mở **SQL Editor**, chạy lần lượt `scripts/migrations/001_init.sql` rồi `003` → `010` **trước khi deploy** (bỏ qua `002`, chỉ dùng khi nâng cấp từ bản Node cũ; thiếu `005` hoặc `010` thì API báo lỗi; chạy lại vẫn an toàn). Lấy `Project URL` và khóa `anon` (Project Settings → API); chuỗi kết nối **Session pooler** (Connect) làm `DATABASE_URL` (Render không có IPv6).
   **Authentication → URL Configuration**: đặt *Site URL* = địa chỉ `qlcl-frontend` (thư xác nhận và đặt lại mật khẩu quay về đây). Giữ "Confirm email" luôn bật (cần cho lời mời).
2. **Render**: New → Blueprint (đọc `render.yaml`), hoặc tạo tay 2 dịch vụ như bảng trên. Biến môi trường:
   - `qlcl-frontend`: `API_BASE_URL` (địa chỉ `qlcl-api`), `SUPABASE_URL`, `SUPABASE_ANON_KEY`.
   - `qlcl-api`: `DATABASE_URL`, `SUPABASE_URL`, `SUPABASE_ANON_KEY`, `FRONTEND_URL` (địa chỉ `qlcl-frontend`, nhiều địa chỉ cách nhau dấu phẩy; sai sẽ bị CORS chặn), `ADMIN_EMAILS`.
3. Mở `<qlcl-api>/api/health` phải thấy `database: supabase-postgresql`.
4. Đăng ký tài khoản bằng email trong `ADMIN_EMAILS`: đó là quản trị hệ thống. Người khác tự đăng ký, sau đó quản trị dự án thêm họ vào dự án (tab Thành viên). Quản trị khóa/mở khóa người dùng ở menu Người dùng.

Tải bản sao lưu JSON của một dự án ở tab Thông tin dự án.

### Nâng cấp từ bản Node cũ (mật khẩu trong CSDL)

Giữ nguyên `DATABASE_URL`, chạy `001_init.sql`. Mỗi người dùng cũ đăng ký tài khoản Supabase **cùng email** (quản trị dùng email trong `ADMIN_EMAILS`), rồi chạy `002_migrate_from_node.sql` (chạy lại nhiều lần vẫn an toàn): id người dùng cũ được đổi sang id Supabase, dự án, thành viên và biên bản giữ nguyên.

## Bản quyền

Chạy thêm `scripts/migrations/005_license.sql` **trước khi deploy**. Nên chạy thêm `006_indexes.sql` (chỉ mục tăng tốc). Kích hoạt sau khi nhận chuyển khoản, trong Supabase → SQL Editor:
`select public.activate_pro('khach@example.com', 'biz', 'ghi chú');` (gói 1m, 3m, 6m, 1y, biz).

### Phân quyền 3 lớp

1. **Gói** quyết định hạn mức:

| | Khách | Free | Pro | Admin |
|---|---|---|---|---|
| Lưu dữ liệu | Trình duyệt | Đám mây | Đám mây | Đám mây |
| Số dự án | 2 (cục bộ) | 2 | ∞ | ∞ |
| Xuất, in | In thử có đóng dấu chìm, 10 biên bản | 3 lần/ngày, 10 biên bản/lần | ∞ | ∞ |
| Mời thành viên / dự án | ✗ | 2 | 20 | ∞ |
| Thiết bị cùng lúc (đăng nhập sau đẩy máy trước ra) | – | 1 | 2 | ∞ |

2. **Vai trò trong dự án**: Quản trị dự án được sửa hồ sơ, quản lý thành viên; CĐT, TVQLDA, TVGS xem và bình luận; vai trò khác chỉ xem. Chỉ người tạo (hoặc admin) được xóa dự án.
3. **Admin hệ thống** chỉ theo `ADMIN_EMAILS`: menu Người dùng, xem mọi dự án (ghi `audit` hành động `admin_view`).

**Mời thành viên** (chạy `scripts/migrations/007_invites.sql`): quản trị dự án mời theo email, người được mời đăng nhập đúng email đó rồi chấp nhận hoặc từ chối; hạn 7 ngày. **Bắt buộc bật "Confirm email"** trong Supabase, nếu không ai cũng có thể đăng ký bằng email của người khác để nhận lời mời. Gửi thư tự động: đặt `RESEND_API_KEY`, `MAIL_FROM`, `APP_URL`; không đặt thì người mời tự nhắn cho người nhận.

In hàng loạt và sao lưu JSON được máy chủ trừ lượt và cắt theo gói. Mở từng biên bản thì thành viên vẫn đọc được nội dung.

**Cấp mật khẩu tạm** (menu Người dùng, chỉ email trong `ADMIN_EMAILS`): đặt `SUPABASE_SERVICE_ROLE_KEY` ở dịch vụ `qlcl-api`. Khóa này toàn quyền trên Supabase: không đưa vào static site hay GitHub.

Biến tùy chỉnh: `FREE_PROJECTS`, `FREE_EXPORTS_PER_DAY`, `FREE_PAGES`, `FREE_MEMBERS`, `PRO_MEMBERS`, `FREE_DEVICES`, `DEVICE_LIMIT`. Giới hạn số trang và in thử thực hiện ở trình duyệt nên người rành kỹ thuật có thể vượt qua.

## Chạy trên máy

```bash
pip install -r requirements.txt
export DATABASE_URL=... SUPABASE_URL=... SUPABASE_ANON_KEY=... ADMIN_EMAILS=ban@example.com FRONTEND_URL=http://localhost:8080 ALLOW_LOCAL_ORIGINS=1
uvicorn app.main:app --port 8000
# terminal khác (không có bước build của Render nên tự sinh config.js)
API_BASE_URL=http://localhost:8000 SUPABASE_URL=... SUPABASE_ANON_KEY=... sh generate-config.sh
cd static && python -m http.server 8080
```

Test: `TEST_DATABASE_URL=postgresql://... pytest` (dùng PostgreSQL trống; test xóa schema `public` của CSDL đó, **không trỏ vào Supabase thật**). CI chạy sẵn bằng service Postgres.

## Lỗi thường gặp ở giao diện

- **Đăng ký/đăng nhập báo thiếu biến SUPABASE_URL hoặc SUPABASE_ANON_KEY:** thêm hai biến vào Static Site trên Render rồi **Manual Deploy**. Thiếu biến thì build dừng và báo ngay trong Render Logs; mở `/config.js` của trang để xem giá trị đã được ghi vào.
- Thư viện Supabase được đặt sẵn trong `static/js/vendor/supabase.js` (v2.45.4), không phụ thuộc CDN bên ngoài.
- Chỉ chạy dùng thử, không cần đăng nhập: đặt `ALLOW_NO_SUPABASE=1` khi build.

## Thêm hoặc sửa biểu mẫu

Sửa `app/data/bieu-mau-nghiem-thu.json`: mỗi biểu mẫu khai báo trường, bảng, bên tham gia, người ký. Nhãn và kiểu ô nhập của trường nằm ở `FIELDS` trong `static/js/render.js`.

## Lưu ý

- Biên bản in ra dựng lại nội dung và thứ tự mục của file mẫu, chưa khớp từng pixel với file Word gốc.
- TN-CKN-01, 02, 03 (nén mẫu, siêu âm, sức chịu tải) mới có tên, chưa có thân biểu vì file mẫu không có.
- Tiêu chuẩn đánh dấu "chưa kiểm tra hiệu lực" cần đối chiếu trước khi in chính thức.
- Căn cứ pháp lý mặc định: Luật Xây dựng 135/2025/QH15, NĐ 207/2026/NĐ-CP. Điều khoản chi tiết từng biểu mẫu cần đối chiếu nguyên văn.
- Render gói free "ngủ" khi vắng khách: lần mở đầu tiên API có thể chậm vài chục giây.
