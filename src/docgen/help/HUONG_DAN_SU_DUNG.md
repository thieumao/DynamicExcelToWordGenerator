# Hướng dẫn sử dụng DocGen

DocGen tạo hồ sơ, biên bản, phiếu… bằng Word từ dữ liệu trong Excel. Bạn nhập dữ liệu một lần trong Excel; mỗi dòng sẽ thành một bộ tài liệu Word đã điền sẵn, sẵn sàng để in.

- **Phần A** dành cho mọi người dùng, không cần biết IT. Bản đầu tiên tập trung cho **hồ sơ nghiệm thu ngành Xây dựng**.
- **Phần B** dành cho người cấu hình các trường hợp phức tạp (chế độ nâng cao).

---

# Phần A – Dùng hằng ngày

## A1. Cài đặt

1. Tải file **`DocGen-Setup-…-x64.exe`** (người quản lý gửi cho bạn, hoặc tải ở mục *Actions → Build Windows → Artifacts* trên GitHub).
2. Bấm đúp vào file và bấm *Next* cho đến hết.
   - **Không cần quyền quản trị (admin)**: ứng dụng được cài cho tài khoản của bạn.
   - Có thể tích ô tạo biểu tượng **DocGen** trên màn hình Desktop.
3. Nếu Windows hiện cảnh báo màu xanh "Windows protected your PC", bấm **More info → Run anyway**. Cảnh báo này xuất hiện vì bộ cài chưa được ký số.
4. Mở DocGen từ menu Start hoặc biểu tượng trên Desktop.
5. Khi cần gỡ: *Start → DocGen → Gỡ cài đặt DocGen*. Dữ liệu và tài liệu bạn đã tạo vẫn được giữ lại.

Ứng dụng chạy hoàn toàn trên máy, **không cần Internet**, không cần cài Microsoft Office.

## A2. Thử ngay trong 1 phút

1. Mở DocGen. Ở **Trang chủ**, bấm **3. Dùng thử hồ sơ mẫu**.
2. Ứng dụng tạo thư mục `Tài liệu (Documents)\DocGen\Mẫu - Hồ sơ nghiệm thu` gồm:
   - `data\HoSoNghiemThu.xlsx`: file Excel mẫu (thông tin công trình, danh mục công việc nghiệm thu, vật liệu đầu vào, nhân sự);
   - `templates\`: các mẫu Word *Phiếu yêu cầu nghiệm thu*, *Biên bản nghiệm thu công việc xây dựng* và *Biên bản nghiệm thu vật liệu đầu vào*.
3. Ứng dụng tạo luôn 6 bộ hồ sơ (mỗi công việc một file) và **một file tổng hợp để in**, lưu trong thư mục `Kết quả`. Bấm **Mở thư mục kết quả** để xem.
4. Mở file Excel và các mẫu Word ở trên để xem cách nhập dữ liệu và cách đánh dấu chỗ cần điền. Bạn có thể sửa thử file Excel rồi tạo lại.
5. Trong *Bộ hồ sơ đã lưu* còn có bộ **Nghiệm thu vật liệu đầu vào (mẫu)**: dùng chung file Excel đó (sheet *Vật liệu đầu vào*), mỗi vật liệu một biên bản. Một file Excel cho mỗi công trình có thể phục vụ nhiều bộ hồ sơ.
6. Cũng trong *Bộ hồ sơ đã lưu* có bộ **Hồ sơ KCS cọc khoan nhồi (mẫu)** (thư mục `Mẫu - Hồ sơ cọc khoan nhồi`). Mỗi cọc là một bộ hồ sơ gồm bìa, danh mục, phiếu yêu cầu, biên bản và phụ lục, kèm bảng nhật ký khoan, các xe bê tông và các mẫu lấy. Xem mục A8.

## A3. Chuẩn bị file Excel

Một file Excel thường có 3 loại sheet. Tên sheet và tên cột do bạn đặt, ứng dụng tự nhận ra.

**1. Sheet danh sách: mỗi dòng là một bộ tài liệu** (ví dụ mỗi công việc cần nghiệm thu là một biên bản). Dòng tiêu đề có thể nằm ở dòng 1, hoặc dòng 3 nếu phía trên có tên bảng.

| STT | Số biên bản | Tên công việc | Vị trí | Ngày nghiệm thu | Giờ bắt đầu | Mã giám sát | Mã kỹ thuật |
|---|---|---|---|---|---|---|---|
| 1 | 01/NTCV | Lắp dựng cốt thép cột tầng 1 | Trục A–D / 1–5 | 02/04/2024 | 8:00 | GS01 | KT01 |
| 2 | 02/NTCV | Lắp dựng ván khuôn cột tầng 1 | Trục A–D / 1–5 | 03/04/2024 | 8:00 | GS01 | KT01 |

**2. Sheet thông tin chung: nhập một lần, dùng cho mọi tài liệu.** Gồm hai cột *tên mục | nội dung*:

| | |
|---|---|
| Tên công trình | Nhà làm việc 5 tầng |
| Địa điểm xây dựng | Số 12 đường Lê Văn Lương, Hà Nội |
| Chủ đầu tư | Công ty Cổ phần Đầu tư DEF |
| Nhà thầu thi công | Công ty Cổ phần Xây dựng ABC |

**3. Sheet tra cứu**, ví dụ *Nhân sự*. Sheet danh sách chỉ cần ghi mã (`GS01`); họ tên và chức vụ được lấy từ sheet này.

| Mã | Họ và tên | Chức vụ |
|---|---|---|
| GS01 | Nguyễn Văn Hùng | Kỹ sư tư vấn giám sát |
| KT01 | Trần Minh Tuấn | Cán bộ kỹ thuật thi công |

**4. Sheet bảng chi tiết: nhiều dòng cho mỗi dòng của danh sách.** Ví dụ nhật ký khoan, các xe bê tông hay các mẫu lấy của từng cọc. Chỉ cần một cột có **cùng tên** với một cột của sheet danh sách (ví dụ *Tên cọc*):

| Tên cọc | Ngày | Từ giờ | Đến giờ | Cao độ từ (m) | Cao độ đến (m) | Mô tả |
|---|---|---|---|---|---|---|
| C1-T5P | 20/08/2026 | 7:00 | 8:00 | 4,50 | 2,83 | Đường hiện hữu |
| C1-T5P | 20/08/2026 | 8:00 | 9:00 | 2,83 | -2,77 | Sét ít dẻo, xám nâu |
| C2-T5P | 14/08/2026 | 7:00 | 8:00 | 4,50 | 2,83 | Đường hiện hữu |

Mỗi cọc có bao nhiêu dòng cũng được. Trong Word, dòng bảng dùng các cột này sẽ tự lặp lại cho đúng số dòng của cọc đó (xem A4).

Mẹo:
- **Số được in đúng như Excel hiển thị**, theo định dạng ô: `0.00` cho ra `4,76`; `#,##0.000` cho ra `1.938,165`; định dạng có chữ như `"Phụ lục số "00` cho ra `Phụ lục số 02`. Muốn số in ra khác thì đổi định dạng ô trong Excel.
- **Tiêu đề hai tầng** được ghép tên: nhóm *Xe 1* có cột *BIỂN SỐ* thành `Xe 1 ▸ BIỂN SỐ`. Cột `- độ nhớt (s)` nằm sau cột `Bentonite trước hạ lồng - tỷ trọng` thành `Bentonite trước hạ lồng - độ nhớt (s)`.
- **File Excel làm sẵn để in từng cọc** (có ô chọn cọc và các sheet trang in tính bằng công thức) vẫn dùng được:
  - ứng dụng tự lấy sheet danh sách thật (ví dụ *DS COC*) và bỏ qua các sheet trang in;
  - các ô kiểu *Dự án:* trong sheet *DATA* được dùng làm thông tin chung;
  - **người ký liệt kê theo khối** cũng được tự đọc. Ví dụ dòng tiêu đề viết hoa `ĐẠI DIỆN TƯ VẤN GIÁM SÁT | Công ty …`, bên dưới là các dòng `Trần Đức Thuận | Tư vấn giám sát viên`. Ứng dụng cho chọn *ĐẠI DIỆN TƯ VẤN GIÁM SÁT ▸ Tư vấn giám sát viên* (họ tên), phần *– chức vụ* và tên công ty. Trong Word chỉ cần gõ `<<Tư vấn giám sát viên>>`. Ứng dụng tìm theo tiêu đề khối và chức vụ, nên đổi người hay chèn thêm dòng vẫn lấy đúng;
  - ô nào là công thức chỉ đúng cho cọc đang chọn (ví dụ `=INDEX('DS COC'!…; DATA!H2)`) thì bị bỏ qua và được nêu tên. Hãy lấy giá trị đó từ sheet danh sách.
- Số liệu riêng của từng cọc (ngày giờ từng biên bản, số phiếu yêu cầu…) nên để ở sheet danh sách hoặc một sheet *1 dòng mỗi cọc* (ví dụ *Lịch nghiệm thu* có cột *Tên cọc*). Ứng dụng tự tra theo tên cọc.
- Ngày nên nhập đúng kiểu ngày của Excel (ví dụ `02/04/2024`), giờ nhập kiểu `8:00`.
- Ảnh (ví dụ ảnh 3x4): đặt file ảnh trong một thư mục cạnh file Excel, rồi ghi tên file vào cột, ví dụ `anh/NV01.png`.
- Ô đánh dấu (☒/☐): ghi `Có`/`Không` hoặc `x`.
- Không cần xóa các dòng tiêu đề, ghi chú phía trên bảng.

## A4. Chuẩn bị file Word mẫu

Dùng chính biểu mẫu Word của đơn vị bạn. Có hai cách đánh dấu chỗ cần điền; một file có thể dùng cả hai.

**Cách 1 (dễ nhất): gõ tên thông tin giữa `<<` và `>>`** ở đúng chỗ cần điền, ví dụ:

```
Công trình: <<Tên công trình>>
Đối tượng nghiệm thu: <<Tên công việc>> – Vị trí: <<Vị trí>>
Đại diện tư vấn giám sát: Ông/Bà <<Họ tên giám sát>> – Chức vụ: <<Chức vụ giám sát>>
Bắt đầu: <<Giờ bắt đầu>> <<Ngày nghiệm thu bằng chữ>>
```

- Nên đặt tên giống tên cột trong Excel. Ứng dụng tự ghép, không phân biệt chữ hoa/thường hay có dấu/không dấu.
- Thông tin tra theo mã thì ghép tên cột với vai trò: `<<Họ tên giám sát>>`, `<<Chức vụ kỹ thuật>>`.
- Ngày tháng:
  - `<<Ngày nghiệm thu>>` → `02/04/2024`;
  - `<<Ngày nghiệm thu bằng chữ>>` → `ngày 02 tháng 04 năm 2024`.
- Giờ: chọn một dạng ở bước ghép (xem A5): `16:00`, `16 giờ 00`, `16 giờ 00 phút`, `16h 00'` hoặc `16h00'`. Muốn tự ghép thì gõ luôn dạng đó vào tên, ví dụ `<<Giờ bắt đầu giờ phút>>`, `<<Giờ đến h>>`.
- Ngày hôm trước (ngày của phiếu yêu cầu, trước ngày nghiệm thu một ngày): `<<Ngày nghiệm thu hôm trước>>` hoặc `<<Ngày nghiệm thu hôm trước bằng chữ>>`.
- **Viết IN HOA thì được điền IN HOA**: `<<TÊN CỌC>>` cho ra `C1-T5P`, `<<CÔNG TRÌNH>>` cho ra `CẦU KM2+150 NHÁNH PHẢI`.
- Định dạng chữ (font, đậm, nghiêng) của `<<…>>` là định dạng của nội dung được điền vào.

**Bảng có số dòng thay đổi** (nhật ký khoan, các xe bê tông, các mẫu lấy): trong bảng Word, chỉ cần viết **một dòng** với tên các cột của sheet bảng chi tiết. Khi tạo hồ sơ, dòng đó được lặp lại cho từng dòng của cọc:

| TT | Từ giờ | Đến giờ | Cao độ từ (m) | Cao độ đến (m) | Mô tả |
|---|---|---|---|---|---|
| `<<Nhật ký khoan STT>>` | `<<Từ giờ h>>` | `<<Đến giờ h>>` | `<<Cao độ từ (m)>>` | `<<Cao độ đến (m)>>` | `<<Mô tả>>` |

- `<<… STT>>` đánh số 1, 2, 3… cho từng dòng.
- **Gộp ô giống nhau:** thêm `(gộp ô)` vào tên, ví dụ `<<Vị trí lấy mẫu (gộp ô)>>`. Các dòng liền nhau có cùng giá trị (ví dụ 3 mẫu của cùng một xe) được gộp thành một ô dọc, chữ nằm giữa ô.

**Biểu đồ vẽ theo số liệu của từng cọc** (ví dụ biểu đồ thể tích – cao độ bê tông ở PL10):
1. Trong mẫu Word, chèn biểu đồ như bình thường (*Insert → Chart*, ví dụ dạng đường hoặc *Scatter with lines*).
2. Bấm chuột phải vào biểu đồ, chọn *Edit Data* (*Chỉnh sửa dữ liệu*). Đặt **tên cột** của bảng dữ liệu đúng bằng tên cột của sheet bảng chi tiết: cột đầu tiên là trục ngang, các cột sau là các đường, ví dụ `Thể tích lũy kế (m3) | CĐ BT lý thuyết (m) | CĐ bê tông (m)`. Số liệu trong bảng chỉ là ví dụ, bao nhiêu dòng cũng được.
3. Khi tạo hồ sơ, mỗi cọc có biểu đồ vẽ bằng các dòng của chính cọc đó. Bảng *Edit Data* cũng được cập nhật. Màu, trục, tiêu đề của biểu đồ giữ nguyên.

Ở bước 3 của *Tạo hồ sơ nhanh*, biểu đồ hiện trong danh sách chỗ cần điền (loại *biểu đồ*), kèm sheet chi tiết được gợi ý. Biểu đồ dán dưới dạng ảnh, hoặc biểu đồ liên kết tới một file Excel khác, thì không cập nhật được.
- Dòng tổng ở dưới bảng: `<<Tổng Thể tích (m3)>>`, `<<Tổng Số mẫu>>`. Số dòng: `<<Số dòng Đổ bê tông>>`.
- Một dòng bảng chỉ lặp theo một sheet bảng chi tiết. Tên cột này đặt ngoài bảng thì ứng dụng báo lỗi.

**Cách 2: giữ nguyên biểu mẫu có sẵn.** Ứng dụng tự tìm các chỗ sau, kể cả trong header và footer:

| Loại chỗ nhập | Ví dụ trong file Word |
|---|---|
| Chỗ trống sau nhãn | `Họ và tên: ..................`, `Sinh ngày ...... tháng ...... năm ........`, `Địa chỉ: ________`; ô bảng trống nằm bên phải ô nhãn |
| Ô nhập liệu của Word | Tạo bằng *Developer → Controls*: ô chữ, ô ngày, danh sách chọn, ô đánh dấu ☐, khung ảnh |
| Form field kiểu cũ | Ô chữ, ô đánh dấu, danh sách chọn của *Legacy Forms* |

- Chỗ trống **chỉ được điền khi bạn chọn dữ liệu cho nó**. Dòng chữ ký, "Hà Nội, ngày … tháng … năm …", ô "Ý kiến khác"… mà bạn không chọn thì được giữ nguyên để viết tay.
- Danh sách chọn (ví dụ Giới tính: Nam / Nữ): ứng dụng chọn mục trùng với giá trị trong Excel. Nếu Excel ghi giá trị không có trong danh sách, ứng dụng báo lỗi cho dòng đó chứ không chọn bừa.
- Khung ảnh được điền bằng ảnh, co giãn vừa khung và giữ đúng tỉ lệ.

File Word gốc **không bao giờ bị sửa**: ứng dụng làm việc trên bản sao.

## A5. Tạo bộ hồ sơ mới (4 bước)

Ở **Trang chủ**, bấm **1. Tạo bộ hồ sơ mới** (hoặc mục *Tạo hồ sơ nhanh* bên trái):

1. **Chọn file Excel.** Ứng dụng đọc file và cho biết sheet nào là danh sách, sheet nào là thông tin chung, sheet nào là bảng tra cứu. Nếu đoán sai, đổi lại ở cột *Dùng làm*.
2. **Chọn file Word mẫu.** Có thể chọn nhiều file, ví dụ phiếu yêu cầu và biên bản, hoặc bấm **Thêm cả thư mục…** để lấy mọi file Word trong một thư mục. Các file được xếp theo tên (`00 - Bìa`, `01 - Danh mục`, `02 - PYC 01`, … `10`, `11` …), nên hãy đặt tên có số thứ tự. Dùng nút ↑ ↓ để sắp lại thứ tự trang khi gộp.
3. **Kiểm tra chỗ cần điền.** Bảng liệt kê mọi chỗ cần điền tìm được trong các file Word:
   - **Màu xanh**: đã tự ghép với dữ liệu. Cột *Ví dụ* cho thấy giá trị lấy từ dòng đầu tiên của Excel.
   - **Màu vàng**: chưa ghép. Nếu cần điền thì chọn giá trị ở cột *Lấy từ Excel*. Ví dụ, với `Sinh ngày … tháng … năm …` thì chọn *Ngày sinh – ngày*, *– tháng*, *– năm*.
   - Chỗ màu vàng không chọn gì thì được giữ nguyên (chỗ trống) hoặc để trống (`<<…>>`).
4. **Tạo tài liệu.** Đặt tên bộ hồ sơ (mặc định là tên công trình), chọn:
   - *Mỗi dòng Excel → 1 file Word gồm tất cả các mẫu theo đúng thứ tự*, ví dụ `01 - C1-T5P.docx` là cả bộ hồ sơ của cọc C1-T5P. Mỗi mẫu giữ nguyên khổ giấy, lề và hướng trang của nó;
   - *Thêm: mỗi mẫu một file riêng, mỗi dòng một thư mục*, ví dụ `01 - C1-T5P\03 - BB 01.docx`;
   - *Thêm: 1 file gồm tất cả các dòng để in* (mặc định chỉ chọn khi có tối đa 10 dòng);
   - *Xuất thêm PDF*: lưu bản PDF cạnh file Word, xem A9;
   - thư mục lưu kết quả.

   Bấm **Lưu và tạo tài liệu ✔**. Ứng dụng chuyển sang trang *Tạo tài liệu* và hiện tiến trình. Xong, bấm **Mở thư mục kết quả**.

Tên file kết quả được đánh số theo dòng, ví dụ `01 - Lắp dựng cốt thép cột tầng 1.docx`. File đã có **không bị ghi đè**; file mới được thêm số, ví dụ `(2)`.

## A6. Những lần sau

Bộ hồ sơ đã được lưu lại. Khi có thêm công việc cần nghiệm thu:

1. Thêm dòng mới vào file Excel rồi lưu lại.
2. Ở **Trang chủ**, chọn bộ hồ sơ trong danh sách *Bộ hồ sơ đã lưu* và bấm **2. Dùng bộ hồ sơ đã lưu** (hoặc bấm đúp vào tên).
3. Ở trang **Tạo tài liệu**, kiểm tra *File Excel đầu vào* và *Thư mục kết quả*, rồi bấm **Tạo tài liệu**.
   - Chỉ cần tạo một vài dòng thì ghi số dòng Excel vào ô *Bản ghi*, ví dụ `5,7-9`.

## A7. Khi có lỗi

Trang **Tạo tài liệu** (và trang **Lỗi và cảnh báo**) liệt kê mọi lỗi bằng tiếng Việt, kèm sheet, dòng, cột và gợi ý cách sửa. Tài liệu của các dòng không lỗi vẫn được tạo bình thường.

| Thông báo thường gặp | Cách xử lý |
|---|---|
| Không tìm thấy dòng nào trong sheet đích khớp khóa … | Mã (ví dụ `GS03`) ở sheet danh sách chưa có trong sheet tra cứu (*Nhân sự*). Thêm người đó vào sheet *Nhân sự* hoặc sửa mã. |
| Sheet thông tin chung … chưa có dữ liệu | Điền thông tin công trình vào sheet thông tin chung. |
| Giá trị '…' không có trong danh sách chọn … | Sửa giá trị trong Excel cho trùng một mục của danh sách chọn trong file Word. |
| Không ghi được file kết quả / file đang mở | Đóng file đó trong Word rồi bấm *Tạo tài liệu* lại. |
| Ô công thức chưa có kết quả được lưu | Mở file Excel bằng Excel, đợi tính xong, bấm **Lưu**, rồi tạo lại. |
| Không chèn được ảnh … | Kiểm tra tên file ảnh trong Excel và thư mục ảnh cạnh file Excel. |
| Cột … có … ô dùng hàm RANDBETWEEN() / NOW() … | Giá trị do công thức ngẫu nhiên (hoặc ngày giờ hiện tại) tạo ra, mỗi lần Excel tính lại sẽ khác, nên hồ sơ không khớp bản đã in. Số liệu đo hiện trường hãy nhập đúng theo sổ đo, nhật ký thi công. |
| Số … đang được định dạng thành ngày … | Ô chứa số (ví dụ khối lượng 11) nhưng định dạng ô là ngày nên hiện `11/01/1900`. Đổi định dạng ô sang *Số (Number)*. |
| Chỗ điền … lấy giá trị từ một bảng chi tiết nhưng không nằm trong dòng của bảng Word | Đặt chỗ điền đó vào một dòng bảng Word, hoặc chọn giá trị đơn như *Tổng …*, *Số dòng*. |
| Muốn xuất PDF cần có Microsoft Word hoặc LibreOffice … | Máy chưa có Word (Windows) hoặc LibreOffice. Các file Word vẫn đã được tạo; mở bằng Word rồi *Lưu thành PDF*, hoặc cài một trong hai phần mềm. |

Sau mỗi lần tạo, thư mục kết quả có thêm:
- `docgen-report-<mã>.csv`: mở bằng Excel, mỗi tài liệu một dòng, có lỗi đầu tiên và gợi ý sửa;
- `docgen-audit-<mã>.json`: nhật ký chi tiết của lần chạy.

## A8. Ví dụ: Hồ sơ KCS cọc khoan nhồi (mỗi cọc một bộ hồ sơ)

Bộ mẫu **Hồ sơ KCS cọc khoan nhồi (mẫu)** có cách tổ chức giống hồ sơ thật của nhà thầu: mỗi cọc là một bộ hồ sơ khoảng mười mấy đến vài chục trang.

**File Excel `HoSo_CocKhoanNhoi.xlsx`:**

| Sheet | Dùng làm | Nội dung |
|---|---|---|
| DS COC | Danh sách, mỗi dòng một cọc | Trụ, cọc, tên cọc, chiều dài, cao độ, khối lượng thiết kế, ngày thi công, số liệu đo hiện trường, các nhóm cột *Xe 1, Xe 2…* |
| Thông tin chung | Thông tin chung | Dự án, gói thầu, công trình, chủ đầu tư, tư vấn giám sát, nhà thầu, người ký |
| Lịch nghiệm thu | Tra cứu theo *Tên cọc* (1 dòng mỗi cọc) | Ngày, giờ bắt đầu, giờ kết thúc, số phiếu yêu cầu của từng biên bản (`BB01 Ngày`, `BB01 Giờ bắt đầu`…) |
| Nhật ký khoan, Đổ bê tông, Lấy mẫu | Bảng chi tiết theo *Tên cọc* | Mỗi cọc nhiều dòng, số dòng khác nhau |
| Bảng thép | Bảng chi tiết theo *Chiều dài cọc L (m)* | Bảng thép theo loại cọc L = 40/44/45 m |

**Thư mục `templates`:** mỗi trang một file Word, tên có số thứ tự: `00 - Bia`, `01 - Danh muc bien ban`, `02 - PYC 01`, `03 - BB 01`, `10 - PL 04`, `11 - PL 05`, `20 - PYC 10`, `21 - BB 10`, `22 - PL 10`, `23 - BB lay mau`.

**Kết quả:** `01 - C1-T5P.docx` (cả bộ hồ sơ của cọc C1-T5P, đúng thứ tự trang) và thư mục `01 - C1-T5P` chứa từng file riêng.
- Bảng nhật ký khoan, bảng xe bê tông, bảng mẫu có đúng số dòng của từng cọc, kèm dòng tổng.
- Biên bản lấy mẫu gộp ô *Vị trí lấy mẫu* theo từng xe.
- Biểu đồ đổ bê tông ở PL10 được vẽ theo các xe của từng cọc.
- Bảng thép lấy theo chiều dài của cọc.

Để làm hồ sơ của công trình mình:
1. **File Excel:** giữ sheet danh sách cọc và sheet *DATA* (dự án, người ký theo khối) như đang có. Chỉ thêm các sheet bảng chi tiết có cột *Tên cọc* (nhật ký khoan, đổ bê tông, lấy mẫu…) và, nếu cần, một sheet *1 dòng mỗi cọc* cho ngày giờ từng biên bản.
2. **Mẫu Word:** gõ `<<…>>` vào biểu mẫu đang dùng.
3. Chạy **Tạo hồ sơ nhanh**. Chọn file Excel, bấm **Thêm cả thư mục…** để lấy các mẫu Word, kiểm tra phần ghép, rồi tạo.

## A9. Xuất PDF

Chọn **Xuất thêm PDF** (ở bước 4 của *Tạo hồ sơ nhanh* hoặc ở trang *Tạo tài liệu*). Ứng dụng lưu bản PDF cạnh file Word, cùng tên, ví dụ `01 - C1-T5P.pdf`:
- Máy Windows có **Microsoft Word**: Word tự chạy ngầm để lưu PDF, giống khi bạn chọn *Lưu thành PDF*. Không có cửa sổ nào hiện ra.
- Máy không có Word nhưng có **LibreOffice**: dùng LibreOffice.
- Nếu đã chọn *mỗi dòng một file gộp*, PDF được tạo cho các file gộp (file để in và ký). Còn lại, mỗi file Word có một bản PDF.

## A10. Bảo mật

- Ứng dụng chạy hoàn toàn trên máy: không gửi dữ liệu lên mạng, không thu thập thông tin sử dụng.
- File Excel và Word gốc chỉ được đọc, không bao giờ bị sửa.
- File log chỉ ghi thông tin lần chạy (số lượng, thời gian, tên file), không ghi nội dung ô dữ liệu.

---

# Phần B – Dành cho người cấu hình (chế độ nâng cao)

Bật **Cài đặt → Chế độ nâng cao** để hiện các trang *Cấu hình Excel*, *Tra cứu giữa các sheet*, *Ghép dữ liệu*, *File Word mẫu* và *Xem trước*. Các trang này dùng cho trường hợp phức tạp: khóa ghép nhiều cột, bảng lặp, điều kiện, biểu thức, sinh theo nhóm…

Bộ hồ sơ tạo bằng *Tạo hồ sơ nhanh* cũng mở và chỉnh được ở các trang này.

## B1. Cấu hình chi tiết một bộ hồ sơ


1. **Bộ hồ sơ đã lưu → Tạo mới** (ở chế độ nâng cao). Nhập tên. Mỗi khách hàng hoặc mỗi loại hồ sơ có một bộ riêng.
2. **Cấu hình Excel**
   - Chọn file Excel rồi bấm *Đọc file Excel*. Ứng dụng tự liệt kê các sheet và đoán dòng tiêu đề (dòng được tô xanh trong bảng xem trước).
   - Chọn từng sheet cần dùng và bấm *Thêm sheet đã chọn vào bộ hồ sơ*.
   - Đặt sheet chứa dữ liệu chính (mỗi dòng ứng với một hồ sơ hoặc hợp đồng…) làm *sheet chính*.
   - Kiểm tra lại bảng cột:
     - **ID** là tên nội bộ, không dấu, ví dụ `ma_nv`.
     - **Tiêu đề cột** là chữ đúng như trong Excel.
     - **Tên khác** ghi các cách viết khác, cách nhau bằng dấu phẩy, ví dụ `Mã NV, Ma NV`.
     - **Kiểu** là kiểu dữ liệu: date, decimal…
   - Bấm *Áp dụng thay đổi sheet*.
3. **Tra cứu giữa các sheet.** Khai báo cách nối mã: sheet nguồn, sheet đích, cặp cột khóa. Nếu cần khóa ghép (ví dụ chi nhánh + mã phòng) thì thêm nhiều cặp. Bấm *Thử tất cả quan hệ* để xem số khóa và số khóa bị trùng.
4. **Ghép dữ liệu.** Tạo các trường mà file Word sẽ dùng, ví dụ `nhan_vien.phong_ban`. Có các cách lấy giá trị:
   - *Cột của sheet này*: lấy thẳng từ sheet chính.
   - *Tra cứu ở sheet khác*: chọn lần lượt các quan hệ rồi chọn cột trả về. Dòng chữ xanh bên dưới cho thấy toàn bộ đường tra cứu, ví dụ `Nhân viên.Mã PB → Phòng ban.Mã PB → Phòng ban.Tên phòng ban`.
   - *Biểu thức*, *Theo điều kiện*, *Giá trị đầu tiên không rỗng*, *Giá trị cố định*.

   Thêm các bước biến đổi nếu cần: viết hoa, định dạng ngày, tiền, đọc số thành chữ… Bấm *Thử ghép dữ liệu* với một dòng Excel để xem giá trị và nguồn gốc của nó.
5. **File Word mẫu**
   - Chọn file Word của bạn (`.docx`) bằng nút *Nhập…* ở trang này, hoặc nút **Thêm file Word…** ở trang *Tạo tài liệu*. Ứng dụng sao chép file vào bộ hồ sơ và không bao giờ sửa file gốc. File `.doc` cũ phải được lưu lại thành `.docx` bằng Word trước.
   - Chọn kiểu đánh dấu (xem mục 2) và kiểm tra bảng *Placeholder phát hiện được*. Bảng này liệt kê cả các **chỗ nhập liệu có sẵn** trong file (xem mục 2a).
   - Chỗ nào *chưa gắn* thì gắn với một trường ở cột *Gắn với trường*.
   - Sắp thứ tự các template bằng nút ↑ ↓.
   - Nếu template có hướng trang hoặc header/footer riêng, chọn "Khi gộp: giữ nguyên".
6. **Xem trước.** Kiểm tra dữ liệu, các vấn đề và danh sách file sẽ được tạo.
7. **Tạo tài liệu**
   - Chọn thư mục kết quả và chế độ sinh.
   - Bấm *Kiểm tra* trước, rồi *Tạo tài liệu*. Có thể bấm *Hủy* bất cứ lúc nào: tài liệu đang làm sẽ hoàn tất, các tài liệu sau sẽ không được tạo.
8. Nhấn **Ctrl+S** để lưu bộ hồ sơ. Mỗi lần lưu, phiên bản cũ được giữ trong thư mục `history`.


## B2. Các kiểu đánh dấu trong Word

| Kiểu | Cách viết trong Word | Khi nào dùng |
|---|---|---|
| Jinja (khuyên dùng) | `{{ nhan_vien.ho_ten }}` | Mọi trường hợp, đầy đủ tính năng |
| Ký hiệu tùy chỉnh | `<<Họ tên>>` (ký hiệu mở/đóng tự chọn) | File mẫu khách hàng đã có sẵn ký hiệu |
| MERGEFIELD | Field Mail Merge `«Ho_ten»` | File mẫu đã làm bằng Mail Merge của Word |

Với ký hiệu tùy chỉnh và MERGEFIELD, tên trong ký hiệu được gắn với trường dữ liệu ở trang *File Word mẫu*. Nếu tên trùng với tên trường thì ứng dụng tự gắn và có thông báo để bạn kiểm tra.

Biểu mẫu có chỗ trống, ô nhập liệu và form field (mục A4) được gắn dữ liệu ở trang **File Word mẫu**:
- Cột *Gắn với trường* chọn dữ liệu cho từng chỗ.
- *Nhận diện thêm* bật/tắt từng loại chỗ cần điền.
- Nếu chỗ trống ngắn quá không được nhận ra, hoặc dấu chấm trong câu bị nhận nhầm, chỉnh ô *số dấu chấm/gạch tối thiểu* (mặc định 5) rồi bấm *Áp dụng và quét lại*.
- Bảng kiểu danh sách (một dòng tiêu đề, nhiều dòng trống) không được nhận là chỗ trống; hãy dùng `{%tr for %}` (xem bên dưới).

### Bảng có số dòng thay đổi (mỗi dự án một dòng)

Tạo bảng 3 dòng trong Word:

| | | |
|---|---|---|
| `{%tr for p in nhan_vien.du_an %}` | | |
| `{{ p.ten }}` | `{{ p.vai_tro }}` | `{{ p.so_gio }}` |
| `{%tr endfor %}` | | |

Dòng 1 và dòng 3 sẽ biến mất khi tạo tài liệu. Dòng 2 được lặp lại cho mỗi dự án.

### Đoạn văn chỉ hiện khi có điều kiện

Mỗi thẻ phải nằm **một mình trên một đoạn**:

```
{%p if nhan_vien.du_an %}
... nội dung chỉ hiện khi có dự án ...
{%p else %}
Nhân viên chưa tham gia dự án nào.
{%p endif %}
```

### Danh sách gạch đầu dòng lặp

```
{%p for p in nhan_vien.du_an %}
{{ p.ten }} – {{ p.vai_tro }}        ← định dạng đoạn này là List Bullet / List Number
{%p endfor %}
```

### Định dạng ngay trong Word

- `{{ hop_dong.gia_tri | format_currency }}` cho ra `125.000.000 ₫`.
- `{{ hop_dong.gia_tri | number_to_words_vi(suffix="đồng") }}` cho ra `Một trăm hai mươi lăm triệu đồng`.
- `{{ ngay | format_date("%d/%m/%Y") }}`, `{{ ten | upper }}`, `{{ ghi_chu | default("—", true) }}` (hiện "—" khi rỗng).

### Dữ liệu chung của lần sinh

- `{{ report.generated_date }}` là ngày lập.
- `{{ report.profile.name }}` là tên bộ hồ sơ.
- `{{ unit.index }}` / `{{ unit.count }}` là số thứ tự / tổng số tài liệu.

### Lưu ý khi soạn template

- Định dạng chữ (font, đậm, màu) của placeholder chính là định dạng của giá trị được điền vào.
- Không cần lo Word tách placeholder thành nhiều đoạn chữ nhỏ (khi sửa chính tả, đổi định dạng): ứng dụng xử lý được.
- Ở chế độ "giữ nguyên", header/footer, hướng trang ngang/dọc và lề của từng template được giữ khi gộp.
- Mục lục (TOC) được Word cập nhật khi mở file; Word sẽ hỏi cập nhật trường.
- **Không hỗ trợ:** vùng MERGEFIELD `TableStart`/`TableEnd` (hãy dùng `{%tr for %}`), và MERGEFIELD lồng trong trường IF.


## B3. Các chế độ tạo tài liệu

| Chế độ | Ý nghĩa |
|---|---|
| A | Một dòng Excel → một tài liệu (nhập số dòng ở ô *Bản ghi*) |
| B | Mỗi dòng → các tài liệu riêng theo từng template |
| C | Nhóm các dòng liên quan (ví dụ theo phòng ban) → một tài liệu cho mỗi nhóm. Bộ hồ sơ cần `group_by`; template dùng `{% for r in group.records %}` |
| D | Tất cả các dòng → một tài liệu gộp |
| E | Mỗi dòng (hoặc nhóm) → một tài liệu gộp từ nhiều template |

Tên file lấy theo mẫu trong bộ hồ sơ, ví dụ `HoSo_{nhan_vien.ma}.docx`. Dấu `/` trong mẫu sẽ tạo thư mục con, ví dụ `{hop_dong.chi_nhanh}/HD_{hop_dong.so}.docx`. File đã có **không bị ghi đè**: file mới được thêm số thứ tự, ví dụ `(2)`.


File tổng hợp để in (`output.combined_filename` trong bộ hồ sơ, hoặc ô *Tạo thêm 1 file tổng hợp tất cả để in*) gộp mọi tài liệu đã tạo theo thứ tự thành một file.

## B4. Lỗi cấu hình thường gặp

Trang **Lỗi và cảnh báo** cho biết với mỗi lỗi: sheet, dòng, cột, quy tắc, placeholder và gợi ý cách sửa.

| Lỗi thường gặp | Nguyên nhân và cách xử lý |
|---|---|
| Không tìm thấy dòng nào trong sheet đích khớp khóa | Mã ở sheet chính không có trong sheet tra cứu. Sửa dữ liệu, hoặc đặt `on_missing: default` và giá trị mặc định. |
| Khóa xuất hiện nhiều lần | Sheet tra cứu có mã trùng. Xóa dòng trùng, dùng khóa ghép, hoặc chọn rõ `match: first`. |
| Ô công thức chưa có kết quả | File Excel được tạo bằng phần mềm khác nên chưa có kết quả tính sẵn. Mở file bằng Excel, để Excel tính lại, rồi **Lưu**. |
| Placeholder không có trong dữ liệu | Tên trong Word không khớp với trường nào. Sửa tên hoặc gắn placeholder ở trang File Word mẫu. |
| File đang được mở | Hãy đóng file trong Word. Ứng dụng không ghi đè file đang mở. |

Sau mỗi lần sinh, thư mục kết quả có thêm 2 file:
- `docgen-audit-<mã>.json`: thông tin lần chạy, đầu vào kèm mã băm, số lượng, lỗi, danh sách file.
- `docgen-report-<mã>.csv`: mỗi tài liệu một dòng, mở được bằng Excel.

