# Tài liệu tổng quan — Web App Kiểm soát Nhập khẩu & Tồn kho (FORMER VIỆT NAM)

> Tài liệu này viết cho người **không chuyên lập trình**. Mục tiêu: giúp bạn hiểu
> hệ thống làm gì, chạy ra sao, và **muốn sửa theo yêu cầu khách hàng thì vào đâu**.
> Đọc từ trên xuống một lần, sau đó dùng như sổ tra cứu.

---

## Mục lục

1. [Hệ thống này giải quyết việc gì](#1-hệ-thống-này-giải-quyết-việc-gì)
2. [Các khái niệm nghiệp vụ (từ điển thuật ngữ)](#2-các-khái-niệm-nghiệp-vụ-từ-điển-thuật-ngữ)
3. [Luồng sử dụng thực tế — từ A tới Z](#3-luồng-sử-dụng-thực-tế--từ-a-tới-z)
4. [Kiến trúc kỹ thuật (giải thích dễ hiểu)](#4-kiến-trúc-kỹ-thuật-giải-thích-dễ-hiểu)
5. [Dữ liệu được lưu như thế nào (các bảng)](#5-dữ-liệu-được-lưu-như-thế-nào-các-bảng)
6. [Công thức tính tồn kho & cảnh báo](#6-công-thức-tính-tồn-kho--cảnh-báo)
7. [Cách hệ thống đọc file Excel của bạn](#7-cách-hệ-thống-đọc-file-excel-của-bạn)
8. [Bản đồ mã nguồn — file nào làm gì](#8-bản-đồ-mã-nguồn--file-nào-làm-gì)
9. [Muốn sửa X thì vào đâu — cẩm nang chỉnh sửa](#9-muốn-sửa-x-thì-vào-đâu--cẩm-nang-chỉnh-sửa)
10. [Cách chạy, dừng, cập nhật hệ thống](#10-cách-chạy-dừng-cập-nhật-hệ-thống)
11. [Danh sách API (giao tiếp giữa giao diện và máy chủ)](#11-danh-sách-api)
12. [Những điều cần biết / hạn chế hiện tại](#12-những-điều-cần-biết--hạn-chế-hiện-tại)
13. [Thuật ngữ kỹ thuật rút gọn](#13-thuật-ngữ-kỹ-thuật-rút-gọn)

---

## 1. Hệ thống này giải quyết việc gì

Công ty FORMER VIỆT NAM **nhập hàng** (máy may, linh kiện) từ nhà cung cấp Trung
Quốc qua **tờ khai hải quan nhập khẩu**, rồi **giao hàng/xuất** linh kiện cho khách
qua **bảng đối chiếu/phiếu giao hàng**. Trước đây mọi thứ nằm rải rác trong các file
Excel.

Web app này gom tất cả lại một chỗ và tự động làm 3 việc:

1. **Kiểm soát đơn nhập** — xem từng tờ khai hải quan: nhập cái gì, số lượng bao
   nhiêu, trị giá, thuế.
2. **Quản lý tồn kho** — tính "còn lại bao nhiêu" theo công thức
   **Tồn = Đã nhập − Đã giao**, và **cảnh báo khi hàng sắp hết**.
3. **Nạp dữ liệu từ Excel** — bạn chỉ cần kéo thả đúng các file `.xls` quen thuộc,
   hệ thống tự đọc và lưu vào cơ sở dữ liệu.

Giao diện tiếng Việt, tiền hiển thị dạng VND, nhiều người dùng được qua mạng.

---

## 2. Các khái niệm nghiệp vụ (từ điển thuật ngữ)

| Thuật ngữ trong app | Nghĩa đời thường | Nguồn dữ liệu |
|---|---|---|
| **Tờ khai (Declaration)** | Một tờ khai hải quan nhập khẩu, mỗi tờ có 1 số duy nhất (vd `108620661810`) | File `ToKhaiHQ7N_...xls` |
| **Dòng hàng (Goods line)** | Một mặt hàng trong tờ khai: mã HS, mô tả, số lượng, đơn giá, thuế | Nằm trong tờ khai |
| **Mã HS** | Mã phân loại hàng hóa của hải quan (vd `84522900`). Dùng để tính thuế | Tờ khai |
| **Phiếu giao hàng (Delivery note)** | Một đợt giao hàng cho khách | File `...对账单....xls` |
| **Dòng giao hàng (Delivery line)** | Một mặt hàng đã giao: mã sản phẩm nội bộ, số lượng, đơn giá | Bảng giao hàng |
| **Mã sản phẩm nội bộ** | Mã riêng của công ty, dạng `V-Axx-xxxx` (vd `V-A05-0040`) | Bảng giao hàng |
| **Sản phẩm (Internal product)** | Một mặt hàng trong danh mục nội bộ, định danh bằng mã nội bộ | Sinh ra từ bảng giao hàng |
| **Mapping (Liên kết)** | Việc nối một *dòng hàng hải quan* với một *mã sản phẩm nội bộ*, vì hai bên dùng mã khác nhau | Người dùng tự tạo trong app |
| **Hệ số quy đổi (conversion_factor)** | Nếu đơn vị nhập khác đơn vị xuất (vd nhập 1 BỘ = 10 CÁI) thì nhập hệ số = 10 | Người dùng nhập khi mapping |
| **Tồn kho (Current stock)** | Số còn lại = đã nhập (đã map) − đã giao | Tính tự động |
| **Ngưỡng tối thiểu (min threshold)** | Mức bạn đặt cho mỗi sản phẩm; dưới mức này sẽ bị cảnh báo | Người dùng đặt trong app |

### Vì sao cần "Mapping"?

Đây là điểm **quan trọng nhất** để hiểu hệ thống:

- Tờ khai hải quan mô tả hàng kiểu chung chung + mã HS: *"MÁY MAY CÔNG NGHIỆP",
  mã `84522900`, đơn vị SET*.
- Bảng giao hàng dùng mã nội bộ chi tiết: *`V-A05-0040`, đơn vị CÁI*.

Hai cách gọi tên này **không tự khớp với nhau**. Máy không thể tự biết "MÁY MAY
CÔNG NGHIỆP" trong tờ khai chính là `V-A05-0040` nào trong kho. Vì vậy hệ thống để
**bạn tự nối** (mapping) trên trang *Mapping*. Chỉ sau khi nối xong, công thức
*Tồn = Nhập − Giao* mới chạy đúng cho sản phẩm đó.

> Khi mới nạp dữ liệu mà chưa map gì, **tất cả sản phẩm sẽ hiện màu đỏ "sắp hết"**
> — đó là bình thường, không phải lỗi, vì phần "đã nhập" chưa được nối vào.

---

## 3. Luồng sử dụng thực tế — từ A tới Z

1. **Đăng nhập** bằng tài khoản admin (lần đầu lấy từ cấu hình, nên đổi mật khẩu ngay).
2. **Nạp dữ liệu**: vào trang *Nhập dữ liệu (Imports)* → kéo thả file `.xls`.
   Hệ thống tự nhận biết file là *tờ khai* hay *bảng giao hàng* rồi lưu lại.
   - Nạp lại cùng một file **không tạo trùng** (hệ thống nhận ra và cập nhật, không nhân đôi).
3. **Xem đơn nhập**: trang *Tờ khai (Declarations)* liệt kê các tờ khai; bấm vào một
   tờ để xem chi tiết từng dòng hàng, thuế, trị giá.
4. **Liên kết hàng (Mapping)**: trang *Mapping* — nối dòng hàng hải quan với mã sản
   phẩm nội bộ, nhập hệ số quy đổi nếu đơn vị khác nhau.
5. **Theo dõi tồn kho**: trang *Tồn kho (Inventory)* — xem số còn lại từng mã,
   lọc nhanh hàng *sắp hết* (đỏ/vàng). Trang *Sản phẩm (Products)* để đặt ngưỡng tối thiểu.
6. **Tổng quan**: trang *Dashboard* — các con số tổng (số tờ khai, tổng trị giá nhập,
   số sản phẩm, số mặt hàng sắp hết), biểu đồ, danh sách cảnh báo.
7. **Quản lý người dùng**: trang *Người dùng (Users)* — thêm tài khoản cho nhân viên.

---

## 4. Kiến trúc kỹ thuật (giải thích dễ hiểu)

Hệ thống gồm **3 phần chạy trong 3 "container" Docker** riêng, nói chuyện với nhau:

```
   Trình duyệt của bạn
          │  (mở http://<ip>:8080)
          ▼
 ┌─────────────────────┐     Người dùng chỉ chạm tới phần này.
 │  web  (nginx+React)  │     Hiển thị giao diện; chuyển các yêu cầu
 │  — Giao diện (SPA)   │     bắt đầu bằng /api sang cho "api".
 └──────────┬──────────┘
            │  /api/...
            ▼
 ┌─────────────────────┐     "Bộ não": kiểm tra đăng nhập, đọc Excel,
 │  api  (FastAPI)      │     tính tồn kho, đọc/ghi dữ liệu.
 │  — Máy chủ xử lý     │
 └──────────┬──────────┘
            │  SQL
            ▼
 ┌─────────────────────┐     Nơi cất giữ toàn bộ dữ liệu lâu dài
 │  db  (PostgreSQL)    │     (tờ khai, sản phẩm, tồn kho, người dùng).
 │  — Cơ sở dữ liệu     │     Dữ liệu nằm trong "volume" pgdata, không mất khi tắt máy.
 └─────────────────────┘
```

- **Frontend (web)** = cái bạn nhìn thấy. Viết bằng **React + TypeScript**, giao diện
  dựng bằng **Tailwind + shadcn/ui**, biểu đồ bằng **Recharts**. Chỉ hiển thị, không
  giữ dữ liệu.
- **Backend (api)** = cái xử lý. Viết bằng **Python + FastAPI**. Mọi logic nghiệp vụ
  (đọc Excel, tính tồn, kiểm tra mật khẩu) nằm ở đây.
- **Database (db)** = **PostgreSQL**, nơi lưu trữ. Backend đọc/ghi vào đây.

Chỉ cổng của **web** (8080) được mở ra ngoài; **api** và **db** ẩn trong mạng nội bộ
của Docker cho an toàn.

> **Vì sao tách frontend và backend?** Để sửa giao diện (màu, chữ, bố cục) không đụng
> tới logic tính toán, và ngược lại. Khi khách yêu cầu đổi màu — bạn chỉ sửa frontend.
> Khi khách yêu cầu đổi công thức tồn kho — bạn chỉ sửa backend.

---

## 5. Dữ liệu được lưu như thế nào (các bảng)

Cơ sở dữ liệu có **8 bảng**. Mỗi bảng như một sheet Excel có cột cố định. Định nghĩa
nằm trong `backend/app/models/` (mỗi bảng một file).

| Bảng | File định nghĩa | Lưu gì |
|---|---|---|
| `users` | `models/users.py` | Tài khoản đăng nhập (tên, mật khẩu đã mã hóa, quyền admin) |
| `import_runs` | `models/import_runs.py` | Lịch sử mỗi lần nạp file (tên file, loại, thời điểm, cảnh báo) |
| `import_declarations` | `models/import_declarations.py` | Thông tin đầu tờ khai (số tờ khai, ngày, nhà xuất khẩu, tổng tiền, thuế) |
| `import_goods_lines` | `models/import_goods_lines.py` | Từng dòng hàng trong tờ khai (mã HS, mô tả, số lượng, đơn giá, thuế) |
| `delivery_notes` | `models/delivery_notes.py` | Đầu phiếu giao hàng (số phiếu, ngày, kỳ) |
| `delivery_lines` | `models/delivery_lines.py` | Từng dòng đã giao (mã sản phẩm, số lượng, đơn giá) |
| `internal_products` | `models/internal_products.py` | Danh mục sản phẩm nội bộ (mã `V-Axx-xxxx`, tên, đơn vị, ngưỡng tối thiểu) |
| `product_mappings` | `models/product_mappings.py` | Các liên kết dòng-hàng-hải-quan ↔ sản-phẩm-nội-bộ (kèm hệ số quy đổi) |

Quan hệ chính:
- Một **tờ khai** có nhiều **dòng hàng**.
- Một **phiếu giao** có nhiều **dòng giao hàng**; mỗi dòng giao gắn với một **sản phẩm nội bộ**.
- Một **mapping** nối một **dòng hàng hải quan** với một **sản phẩm nội bộ**.
- **Tồn kho không được lưu sẵn** — nó được **tính lại mỗi lần xem** từ các bảng trên,
  nên luôn khớp với dữ liệu thật (xem mục 6).

---

## 6. Công thức tính tồn kho & cảnh báo

Toàn bộ logic nằm ở **`backend/app/services/inventory.py`**.

### Công thức

```
Đã nhập (đã map)  =  Σ (số lượng dòng hàng hải quan × hệ số quy đổi)
                      — tính trên các mapping của sản phẩm đó
Đã giao           =  Σ (số lượng các dòng giao hàng của sản phẩm đó)
Tồn kho hiện tại   =  Đã nhập (đã map) − Đã giao
```

Nếu một sản phẩm **chưa có mapping nào** thì "Đã nhập" = 0, nên tồn kho = −(đã giao),
tức là số âm → bị xếp loại "sắp hết" (đỏ). Đây là lý do mọi thứ đỏ khi chưa map.

### Quy tắc màu cảnh báo (3 mức)

Mỗi sản phẩm có một **ngưỡng tối thiểu** (`min_stock_threshold`, mặc định 0) và hệ
thống có một hệ số **`NEAR_DEPLETION_RATIO`** (mặc định 1.2 = 120%):

| Màu | Điều kiện | Ý nghĩa |
|---|---|---|
| 🔴 **critical** (đỏ) | tồn ≤ ngưỡng | Hết / dưới mức, cần nhập gấp |
| 🟡 **warning** (vàng) | ngưỡng < tồn ≤ ngưỡng × 1.2 | Sắp chạm ngưỡng, nên chú ý |
| 🟢 **ok** (xanh) | tồn > ngưỡng × 1.2 | Đủ hàng |

> Lưu ý: nếu để ngưỡng = 0 (mặc định) thì **màu vàng không bao giờ xuất hiện** (vì
> không số nào vừa > 0 vừa ≤ 0). Màu vàng chỉ "sống dậy" khi bạn đặt ngưỡng > 0 cho
> sản phẩm. Muốn dùng cảnh báo vàng, hãy đặt ngưỡng tối thiểu dương ở trang *Sản phẩm*.

Con số **"số mặt hàng sắp hết"** trên Dashboard = số sản phẩm đang ở mức đỏ **hoặc** vàng.

---

## 7. Cách hệ thống đọc file Excel của bạn

Toàn bộ nằm ở **`backend/app/services/parsers/`** và `backend/app/services/detect.py`.

### Bước nhận biết loại file (`detect.py`)

Khi bạn tải một file lên, hệ thống:
1. Kiểm tra "chữ ký" đầu file để chắc chắn là `.xls` thật (định dạng cũ OLE2). File
   `.xlsx` đời mới **tạm thời chưa hỗ trợ** (sẽ báo lỗi rõ ràng).
2. Nhìn vào nội dung để đoán đây là **tờ khai hải quan** hay **bảng giao hàng**.

### Đọc bảng giao hàng (`parsers/delivery.py`)

- Sheet `零件` (Linh kiện): bỏ qua phần đầu trang (thông tin công ty), đọc từ dòng
  tiêu đề trở xuống, lấy: mã sản phẩm, tên, đơn vị, số lượng, đơn giá, ngày.
- Sheet máy vi tính: đọc thêm các dòng máy, bỏ qua dòng tổng cộng/VAT.
- Ngày trong Excel là dạng số (vd `46268`) nên được chuyển về ngày thật.
- Kết quả thực tế trên file của bạn: **111 sản phẩm, 136 dòng giao hàng**.

### Đọc tờ khai hải quan (`parsers/customs.py`)

Tờ khai là bản sao y hệt tờ giấy hải quan, lặp lại nhiều trang. Hệ thống:
- Đọc **phần đầu một lần** (số tờ khai, ngày đăng ký, nhà nhập/xuất khẩu, tổng tiền, thuế).
- Quét tìm từng **khối dòng hàng** (đánh dấu bằng ô "Mã số hàng hóa") để lấy mã HS,
  mô tả, số lượng, đơn giá, thuế suất.
- Kết quả thực tế: tờ khai có **1 / 50 / 43 dòng hàng** đúng như con số khai báo.

### Chống trùng lặp (idempotency)

Mỗi tờ khai nhận diện theo **số tờ khai**; mỗi dòng giao hàng theo một **khóa nghiệp
vụ** (kỳ + số phiếu + ngày + mã sản phẩm). Nạp lại cùng file → hệ thống cập nhật chứ
không tạo bản ghi mới. Logic này ở `backend/app/services/import_pipeline.py`.

---

## 8. Bản đồ mã nguồn — file nào làm gì

```
d:\PROJECT\DOISOAT_HOADON\
│
├─ docker-compose.yml        ← Khai báo 3 dịch vụ (db/api/web) và cách chạy chung
├─ .env.example              ← Mẫu cấu hình (mật khẩu, cổng...). Sao chép thành .env để chạy
├─ README.md                 ← Hướng dẫn cài đặt/chạy (song ngữ)
├─ TAI-LIEU-TONG-QUAN.md     ← Chính là tài liệu bạn đang đọc
│
├─ backend\                  ← MÁY CHỦ (Python/FastAPI) — mọi logic nghiệp vụ
│  ├─ Dockerfile             ← Cách đóng gói backend thành container
│  ├─ entrypoint.sh          ← Lệnh chạy khi container khởi động (tạo bảng + chạy server)
│  ├─ requirements.txt       ← Danh sách thư viện Python
│  ├─ alembic\               ← "Lịch sử" cấu trúc database; file versions\0001_initial.py tạo 8 bảng
│  └─ app\
│     ├─ main.py             ← Điểm khởi động app, gắn các nhóm API, tạo admin lần đầu
│     ├─ config.py           ← Đọc cấu hình từ .env (mật khẩu, JWT, ngưỡng, cổng...)
│     ├─ db.py               ← Kết nối tới PostgreSQL
│     ├─ deps.py             ← Kiểm tra đăng nhập/quyền cho mỗi yêu cầu
│     ├─ models\             ← Định nghĩa 8 BẢNG dữ liệu (xem mục 5)
│     ├─ schemas\            ← Khuôn dữ liệu vào/ra của API (kiểm tra hợp lệ)
│     ├─ api\                ← CÁC ĐƯỜNG API (xem mục 11), mỗi nhóm một file
│     │   ├─ auth.py         ← Đăng nhập
│     │   ├─ users.py        ← Quản lý người dùng
│     │   ├─ imports.py      ← Tải file + lịch sử nạp
│     │   ├─ declarations.py ← Danh sách & chi tiết tờ khai
│     │   ├─ imported_goods.py ← Danh sách dòng hàng nhập
│     │   ├─ products.py     ← Sản phẩm + đặt ngưỡng tối thiểu
│     │   ├─ mappings.py     ← Tạo/xóa liên kết (mapping)
│     │   ├─ inventory.py    ← Tồn kho + bộ lọc sắp hết
│     │   └─ dashboard.py    ← Các con số tổng quan
│     └─ services\           ← LOGIC CỐT LÕI
│         ├─ auth.py         ← Mã hóa/kiểm tra mật khẩu, tạo token đăng nhập
│         ├─ detect.py       ← Nhận biết loại file Excel
│         ├─ import_pipeline.py ← Quy trình nạp + chống trùng
│         ├─ inventory.py    ← CÔNG THỨC TỒN KHO & màu cảnh báo (mục 6)
│         └─ parsers\        ← Bộ đọc Excel: common.py, delivery.py, customs.py
│
└─ frontend\                 ← GIAO DIỆN (React/TypeScript) — cái người dùng nhìn thấy
   ├─ Dockerfile             ← Đóng gói giao diện + nginx
   ├─ nginx.conf             ← Phục vụ web + chuyển /api sang backend
   ├─ package.json           ← Danh sách thư viện giao diện
   ├─ tailwind.config.ts     ← Cấu hình MÀU SẮC, giao diện tổng thể
   └─ src\
      ├─ App.tsx             ← Khai báo các TRANG & đường dẫn (/login, /, /products...)
      ├─ main.tsx            ← Điểm khởi động giao diện
      ├─ index.css           ← Màu nền, biến màu chủ đạo (CSS)
      ├─ components\
      │   ├─ Layout.tsx      ← Khung chung: THANH MENU bên trái, tiêu đề (chỉnh tên menu ở đây)
      │   ├─ StatusBadge.tsx ← Huy hiệu màu đỏ/vàng/xanh của trạng thái tồn
      │   └─ ui\             ← Các nút, bảng, thẻ, hộp thoại dùng lại
      ├─ pages\              ← MỖI TRANG MỘT FILE (sửa nội dung trang ở đây)
      │   ├─ LoginPage.tsx
      │   ├─ DashboardPage.tsx
      │   ├─ DeclarationsPage.tsx / DeclarationDetailPage.tsx
      │   ├─ ImportsPage.tsx
      │   ├─ ProductsPage.tsx
      │   ├─ InventoryPage.tsx
      │   ├─ MappingPage.tsx
      │   └─ UsersPage.tsx
      ├─ hooks\queries.ts    ← Nơi gọi API lấy dữ liệu về cho các trang
      └─ lib\
          ├─ api.ts          ← Thiết lập gọi tới backend + đính kèm token
          ├─ format.ts       ← ĐỊNH DẠNG tiền VND, số, ngày tháng
          └─ types.ts        ← Khuôn dữ liệu (TypeScript) khớp với backend
```

---

## 9. Muốn sửa X thì vào đâu — cẩm nang chỉnh sửa

> Quy ước mức độ: 🟢 dễ (sửa chữ/màu) · 🟡 trung bình (cần hiểu chút logic) ·
> 🔴 khó (nên nhờ lập trình viên hoặc đưa yêu cầu cho mình).

### Giao diện / hiển thị

| Khách muốn | Mức | Sửa ở đâu |
|---|---|---|
| Đổi tên các mục menu (vd "Tồn kho" → "Kho hàng") | 🟢 | `frontend/src/components/Layout.tsx` |
| Đổi chữ/nhãn trên một trang | 🟢 | File trang tương ứng trong `frontend/src/pages/` |
| Đổi màu chủ đạo của app | 🟢 | `frontend/src/index.css` và `frontend/src/tailwind.config.ts` |
| Đổi cách hiện tiền/ngày (vd thêm "₫", đổi định dạng) | 🟢 | `frontend/src/lib/format.ts` |
| Đổi màu/nhãn huy hiệu trạng thái (đỏ/vàng/xanh) | 🟡 | `frontend/src/components/StatusBadge.tsx` |
| Thêm/bớt cột trong một bảng danh sách | 🟡 | File trang trong `pages/` + có thể cần sửa API tương ứng |
| Thêm một trang mới | 🔴 | `App.tsx` (khai báo đường dẫn) + file mới trong `pages/` + `hooks/queries.ts` |

### Nghiệp vụ / tính toán

| Khách muốn | Mức | Sửa ở đâu |
|---|---|---|
| Đổi hệ số cảnh báo "sắp hết" (mặc định 1.2) | 🟢 | Biến `NEAR_DEPLETION_RATIO` trong file `.env` (rồi khởi động lại) |
| Đổi ngưỡng tối thiểu của một sản phẩm | 🟢 | Làm ngay trong app, trang *Sản phẩm* (không cần sửa code) |
| Đổi **công thức tồn kho** hoặc **quy tắc màu** | 🔴 | `backend/app/services/inventory.py` |
| Đổi dung lượng tối đa khi tải file (mặc định 25MB) | 🟢 | Biến `MAX_UPLOAD_MB` trong `.env` |
| Đổi thời hạn phiên đăng nhập (mặc định 8 giờ) | 🟢 | Biến `ACCESS_TOKEN_EXPIRE_MINUTES` trong `.env` |

### Đọc Excel

| Khách muốn | Mức | Sửa ở đâu |
|---|---|---|
| File giao hàng đổi vị trí cột / thêm cột | 🔴 | `backend/app/services/parsers/delivery.py` |
| File tờ khai đổi bố cục | 🔴 | `backend/app/services/parsers/customs.py` |
| Hỗ trợ thêm định dạng `.xlsx` mới | 🔴 | Cần bổ sung bộ đọc mới (đưa yêu cầu cho mình) |

### Dữ liệu / cấu trúc

| Khách muốn | Mức | Sửa ở đâu |
|---|---|---|
| Thêm một cột mới vào một bảng (vd thêm "ghi chú" cho sản phẩm) | 🔴 | Sửa file trong `models/` + tạo "migration" mới trong `alembic/` + sửa schema + sửa giao diện |
| Thêm vai trò người dùng mới (vd "chỉ xem") | 🔴 | `models/users.py` + `deps.py` + giao diện |

> **Nguyên tắc an toàn khi sửa:** sửa chữ và màu (🟢) khá an toàn. Mọi thay đổi dính
> tới `models/` hoặc công thức (`inventory.py`, `parsers/`) nên được kiểm thử lại —
> cứ gửi yêu cầu cho mình kèm mô tả khách muốn gì, mình sẽ sửa và chạy kiểm tra giúp.

---

## 10. Cách chạy, dừng, cập nhật hệ thống

Tất cả lệnh chạy ở thư mục gốc `d:\PROJECT\DOISOAT_HOADON` (có file `docker-compose.yml`).

**Lần đầu (hoặc sau khi sửa code):**
```powershell
Copy-Item .env.example .env     # chỉ cần làm 1 lần; rồi sửa mật khẩu trong .env
docker compose up -d --build    # build lại và chạy nền
```

**Chạy lại (không sửa gì):**
```powershell
docker compose up -d
```

**Xem trạng thái / nhật ký:**
```powershell
docker compose ps               # xem 3 dịch vụ còn sống không
docker compose logs -f api      # xem log máy chủ (Ctrl+C để thoát)
```

**Dừng (giữ nguyên dữ liệu):**
```powershell
docker compose down
```

**Xóa luôn dữ liệu (cẩn thận — mất hết):**
```powershell
docker compose down -v
```

**Truy cập:** mở trình duyệt `http://localhost:8080` (hoặc `http://<IP-máy-chủ>:8080`
từ máy khác cùng mạng).

> Sau khi sửa **frontend** hoặc **backend**, phải chạy lại `docker compose up -d --build`
> để Docker đóng gói lại thì thay đổi mới có hiệu lực.

---

## 11. Danh sách API

API là các "đường" mà giao diện gọi tới máy chủ. Mọi đường đều bắt đầu bằng `/api`
và (trừ đăng nhập) đều yêu cầu đã đăng nhập.

| Phương thức & đường dẫn | Chức năng | File |
|---|---|---|
| `POST /api/auth/login` | Đăng nhập, trả token | `api/auth.py` |
| `GET /api/auth/me` | Thông tin người đang đăng nhập | `api/auth.py` |
| `GET/POST /api/users` | Xem/tạo người dùng (admin) | `api/users.py` |
| `POST /api/imports/upload` | Tải file Excel lên để nạp | `api/imports.py` |
| `GET /api/imports` | Lịch sử các lần nạp | `api/imports.py` |
| `GET /api/declarations` | Danh sách tờ khai | `api/declarations.py` |
| `GET /api/declarations/{id}` | Chi tiết một tờ khai | `api/declarations.py` |
| `GET /api/imported-goods` | Danh sách dòng hàng nhập | `api/imported_goods.py` |
| `GET /api/products` | Danh sách sản phẩm | `api/products.py` |
| `PATCH /api/products/{id}` | Đặt ngưỡng tối thiểu | `api/products.py` |
| `GET/POST/DELETE /api/mappings` | Quản lý liên kết | `api/mappings.py` |
| `GET /api/inventory` | Tồn kho (có lọc sắp hết) | `api/inventory.py` |
| `GET /api/inventory/unmapped` | Dòng hàng chưa map | `api/inventory.py` |
| `GET /api/dashboard` | Các con số tổng quan | `api/dashboard.py` |

> Mẹo kiểm tra nhanh: khi backend chạy, mở `http://localhost:8080/api/docs` để thấy
> trang tài liệu API tương tác (do FastAPI tự sinh), bấm thử từng đường ngay trên đó.

---

## 12. Những điều cần biết / hạn chế hiện tại

1. **Chưa map thì tồn kho chưa đúng.** Mọi sản phẩm hiện đỏ cho tới khi bạn nối
   (mapping) hàng nhập với mã nội bộ. Đây là thiết kế có chủ đích, không phải lỗi.
2. **Chỉ đọc file `.xls` (định dạng cũ).** File `.xlsx` sẽ bị từ chối. Nếu khách gửi
   `.xlsx`, cách tạm: mở bằng Excel rồi "Save As" về `.xls` — hoặc nhờ mình bổ sung.
3. **Cảnh báo màu vàng tắt khi ngưỡng = 0.** Muốn có cảnh báo "sắp chạm ngưỡng", phải
   đặt ngưỡng tối thiểu > 0 cho sản phẩm.
4. **Cảnh báo bcrypt trong log** (`error reading bcrypt version`) là vô hại; đăng nhập
   vẫn hoạt động. Có thể dọn sau bằng cách ghim phiên bản thư viện.
5. **Mật khẩu admin đầu tiên** lấy từ `.env` và chỉ tạo một lần. **Đổi ngay sau khi
   đăng nhập lần đầu** trong trang Người dùng.
6. **Chạy production nên có HTTPS.** Khi đưa ra Internet (VPS), nên đặt thêm một lớp
   reverse proxy có chứng chỉ TLS (Caddy/Nginx) phía trước — xem README.
7. **Sao lưu dữ liệu:** dữ liệu nằm trong volume `pgdata` của Docker. `docker compose down`
   KHÔNG mất dữ liệu, nhưng `down -v` thì MẤT. Trước khi nâng cấp lớn nên sao lưu.

---

## 13. Thuật ngữ kỹ thuật rút gọn

| Từ | Giải thích ngắn |
|---|---|
| **Docker / container** | Cách đóng gói phần mềm kèm mọi thứ nó cần, chạy giống nhau trên mọi máy |
| **docker compose** | Công cụ chạy nhiều container cùng lúc theo một file khai báo |
| **Frontend / SPA** | Phần giao diện chạy trong trình duyệt |
| **Backend / API** | Phần máy chủ xử lý logic, trả dữ liệu cho giao diện |
| **Database (PostgreSQL)** | Kho lưu trữ dữ liệu có cấu trúc |
| **Migration (Alembic)** | "Bản vá" thay đổi cấu trúc bảng, có đánh số thứ tự để lần theo |
| **JWT / token** | Tấm vé chứng minh đã đăng nhập, đính kèm mỗi yêu cầu |
| **bcrypt** | Thuật toán băm mật khẩu để không lưu mật khẩu dạng thô |
| **Idempotency** | Làm lại nhiều lần vẫn ra một kết quả, không nhân đôi dữ liệu |
| **nginx** | Phần mềm phục vụ web và chuyển tiếp yêu cầu |
| **.env** | File chứa cấu hình bí mật (mật khẩu, khóa), KHÔNG đưa lên git |
| **endpoint / route** | Một "đường" API cụ thể, vd `/api/dashboard` |

---

*Tài liệu này mô tả hệ thống tại thời điểm viết. Khi code thay đổi lớn, nên cập nhật
lại các mục 5, 6, 8, 9, 11 cho khớp. Có yêu cầu chỉnh sửa nào từ khách, bạn cứ mô tả
"khách muốn gì" — không cần tự dịch sang kỹ thuật — mình sẽ xác định đúng file và thực hiện.*
