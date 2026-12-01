# Đối soát hoa hồng CTV và khách hàng chủ động

Ứng dụng React/Vite bằng tiếng Việt. Đọc Excel, lọc kỳ, kiểm tra hợp đồng và xuất biên bản từ **bản sao mẫu gốc**. Mọi xử lý Excel và lưu tài khoản diễn ra trên trình duyệt, không cần API hay máy chủ dữ liệu.

Menu bên trái có hai mục độc lập: **Lập biên bản** cho hoa hồng CTV và **Khách hàng chủ động** cho thống kê doanh thu chủ động. Chuyển mục giữ dữ liệu đang xem trong phiên. Mẫu Excel và tài khoản chủ động được lưu bằng khóa riêng, không dùng chung với CTV.

## Chạy trên máy

Cài Node.js 24 LTS, sau đó mở terminal trong thư mục dự án:

```sh
npm ci
npm run dev -- --port 5173
```

Mở http://127.0.0.1:5173. Có thể chạy các task sẵn có trong VS Code.

```sh
npm run build
npm run preview -- --port 5174
```

Lệnh preview phục vụ bản build tại http://127.0.0.1:5174. Không mở trực tiếp trang bằng `file://` vì ứng dụng cần Web Worker và IndexedDB.

## Sử dụng hàng tháng

1. Tải file chiết khấu đại lý `.xlsx`.
2. Nếu chưa có mẫu, bấm **Tải mẫu trống** ngay tại thẻ mẫu, kể cả lần đầu vào web. Điền thông tin đơn vị nếu cần, rồi chọn file đó làm mẫu đối soát. Mẫu được lưu vào IndexedDB, có nút **Thay mẫu**. Nút **Mẫu đã chọn** tải lại đúng file bạn đã chọn/lưu. Cả CTV và chủ động đều có mẫu trống riêng.
3. Nhập ngày bắt đầu và kết thúc. Hai ngày biên đều được tính, bao gồm mọi giờ trong ngày.
4. Xem chi tiết hợp đồng, tổng CTV, các dòng bị loại, cảnh báo và bảng ánh xạ.
5. Mở **Thông tin thanh toán**, chọn tài khoản CTV có sẵn trong mẫu hoặc nhập tên chủ tài khoản, số tài khoản và ngân hàng rồi bấm **Lưu thông tin**.
6. Trong phần **Người lập và người ký**, nhập **Nhân viên kinh doanh** và **Kế toán phụ trách** (bắt buộc); bộ phận mặc định **Phòng kinh doanh**. Người ký mặc định: Trưởng phòng kinh doanh **Nguyễn Hải Yến**, Giám đốc **Vũ Chính Thuý**, Kế toán trưởng **Nguyễn Hồng Nhung**, Kế toán thanh toán **Nguyễn Mai Liên**. Có thể mở **Người ký mặc định** để sửa. Bấm **Lưu người lập và người ký** để dùng lại; thông tin cũng tự lưu khi xuất và dùng chung hai mục. Tên NVKD được điền vào đầu bảng chi tiết, người đề nghị và chữ ký; tên từng người ký điền đúng vị trí trên giấy đề nghị, kể cả với mẫu cũ. Chọn ngày lập giấy đề nghị và bấm **Xuất file .xlsx**.

Mẫu, tài khoản và bản nháp lưu riêng theo **địa chỉ web, trình duyệt và thiết bị**. `localhost:5173`, `localhost:5174` và website Netlify có bộ nhớ riêng. Dùng **Sao lưu tài khoản / Khôi phục tài khoản** khi chuyển máy hoặc chuyển địa chỉ. Khôi phục bổ sung/cập nhật theo CTV, giữ các CTV khác. File nguồn trong phiên đang làm được lưu cục bộ trong bản nháp; không gửi lên máy chủ và không có trong bản build công khai.

## Tự lưu bản nháp

- CTV và chủ động có bản nháp độc lập. Tự lưu file nguồn gốc, mẫu đang dùng, kỳ đối soát, ngày lập, hợp đồng đã tích/bỏ tích, tab và bộ lọc. Thông tin người lập/người ký đang nhập cũng tự lưu; phần chủ động giữ cả tài khoản đang nhập chưa bấm Lưu.
- Đóng hoặc tải lại trang sẽ tự khôi phục phiên trước, đọc lại file gốc và tính lại tổng tiền. Không lấy tổng tiền cũ làm kết quả. Các lựa chọn của từng kỳ trên cùng file được nhớ riêng; đổi ngày rồi quay lại kỳ cũ sẽ khôi phục lựa chọn cũ.
- Thanh **Bản nháp** báo đang lưu, đã lưu hoặc lỗi lưu. Có nút **Lưu bản nháp ngay** để lưu trước khi đóng. Khi còn thay đổi chưa ghi xong, trình duyệt có thể nhắc trước khi rời trang. Nếu hết dung lượng hoặc không cho lưu, lỗi được hiển thị và có thể bấm lưu lại.
- **Bắt đầu phiên mới** xóa bản nháp của mục đang mở, đưa file nguồn và lựa chọn về trống. Giữ mẫu, tài khoản đã lưu và thông tin người ký; bản nháp của mục kia vẫn còn. Đây là một bản nháp hiện hành mỗi mục, chưa phải kho lịch sử nhiều kỳ/file.
- Tải file nguồn khác bắt đầu lựa chọn mới, không áp dụng ô tích của file cũ. Bản nháp chỉ có trên trình duyệt/thiết bị hiện tại; xóa dữ liệu trang sẽ xóa bản nháp.

## Tìm và lọc các dòng bị loại

Cả hai mục có tìm kiếm không phân biệt dấu/hoa thường trên tên nguồn, điện thoại, khách hàng, MST, số hợp đồng và lý do loại. Có bộ lọc nguồn (gồm **Chưa có tên nguồn**) và lý do; các bộ lọc kết hợp với nhau. Dùng **Xóa bộ lọc** để xem lại toàn bộ. Bảng hiển thị 20 dòng/trang và số dòng phù hợp.

Ở CTV, ô tích đầu bảng chỉ tác động đến toàn bộ kết quả đang lọc, gồm các trang khác. Đổi bộ lọc hoặc chuyển trang không bỏ những hợp đồng đã chọn. Tổng tiền vẫn tính mọi hợp đồng đã tích, kể cả hợp đồng đang bị ẩn bởi bộ lọc. Lý do vẫn chỉ hiển thị trên web, không ghi vào Excel xuất.

Kiểm tra hai chức năng bằng `npm run preview -- --port 5181` rồi `npm run test:drafts`. Script dùng Chrome với profile tạm: tải lại bản nháp cả hai mục, đổi kỳ, xuất và mở lại Excel, thử lỗi lưu/xóa, bắt đầu phiên mới, tìm/lọc và chọn qua nhiều trang. Cần các file kiểm thử riêng tư như phần Kiểm thử bên dưới.

## Quy tắc cố định

Giấy đề nghị của cả hai mục mặc định ghi **Kính gửi: Giám đốc Công ty Cổ phần đầu tư CN&TM Softdreams**. Nội dung này có trong mẫu trống tải sẵn và được cập nhật khi xuất, kể cả dùng mẫu đã lưu từ trước.

- Đọc **tên tiêu đề**, chuẩn hóa Unicode, khoảng trắng và chữ hoa/thường. Không dùng vị trí cột nguồn cố định. Hiển thị vị trí đọc thực tế tại tab **Ánh xạ**.
- Chỉ dùng **Ngày khách hàng TT HĐ** để lọc, không dùng trạng thái thanh toán hoặc ngày ký hợp đồng.
- Loại hoa hồng 0%, trống, chỉ `%` và 40%. Hoa hồng không hợp lệ hoặc ngày không hợp lệ được liệt kê với lý do rõ ràng.
- Lấy nguyên **Chiết khấu đại lý** cho chiết khấu và số tiền thanh toán. Không đọc **Thực nhận HH ĐL/CTV** để tính tiền, không trừ phí hoặc thuế.
- Nhận hoa hồng dạng `30%`, `30 %`, số `0.3` hoặc số `30`. Nhận ngày `yyyy/mm/dd`, `yyyy-mm-dd`, `dd/mm/yyyy`, có giờ hoặc Excel serial (hệ 1900/1904).
- Tiền VND phải là số nguyên trong giới hạn tính chính xác của JavaScript. Tiền thiếu/không hợp lệ vẫn được giữ để cảnh báo, **chặn xuất** để tránh tổng thiếu bị coi là đã đầy đủ. Không tự đổi thành 0.
- Nhóm CTV theo tên và điện thoại sau chuẩn hóa khoảng trắng. Cùng tên nhưng khác số điện thoại vẫn là hai CTV. Thiếu CTV được giữ riêng từng dòng để tránh gộp nhầm.
- Cảnh báo số hợp đồng trùng hoặc cùng MST/ngày/tiền/tỷ lệ. Giữ mọi dòng nghi trùng. Cảnh báo thiếu tên CTV, khách hàng, MST, số hợp đồng và điện thoại không hợp lệ.
- MST, số hợp đồng, điện thoại và tài khoản là văn bản. Nếu nguồn đã lưu mã dưới dạng số, chỉ phục hồi số 0 theo định dạng padding có sẵn trong file; không đoán số 0 đã mất và luôn cảnh báo để kiểm tra.
- Có thể chọn tài khoản cũ từ bảng HTT của mẫu để điền nhanh. Chỉ áp dụng sau khi người dùng chọn và bấm Lưu thông tin; không tự ghi đè tài khoản đã lưu khi tải/thay mẫu. Tài khoản chưa có hoặc còn thiếu thành phần được để trống tương ứng và cảnh báo; vẫn cho xuất theo yêu cầu.

## Ánh xạ đã xác minh với mẫu tháng 10

| Tiêu đề nguồn         | Tiêu đề tại Tổng_Hợp               |
| --------------------- | ---------------------------------- |
| Tên đại lý            | Tên CTV                            |
| Tên khách hàng        | Tên khách hàng                     |
| Mã số thuế            | Mã số thuế khách hàng              |
| Số hợp đồng           | Số hợp đồng                        |
| Gói dịch vụ           | Gói dịch vụ                        |
| Giá trị hợp đồng      | Giá trị hợp đồng                   |
| Giá trị thực hợp đồng | Giá trị thực hợp đồng              |
| Phí tích hợp          | Phí khởi tạo                       |
| Phí tạo mẫu hóa đơn   | Phí thiết kế mẫu hoá đơn           |
| Hoa hồng              | Hoa hồng                           |
| Chiết khấu đại lý     | Chiết khấu và Tổng tiền thanh toán |
| Ngày khách hàng TT HĐ | Ngày khách thanh toán              |

**Doanh thu tính hoa hồng = Giá trị thực hợp đồng − Phí khởi tạo − Phí chênh − Phí thiết kế mẫu hóa đơn.** Các khoản phí trống được tính là 0. Có công thức từng dòng và dòng tổng trong Excel; không dùng phép tính này để thay đổi chiết khấu thanh toán đã lấy từ nguồn. Phí chênh, các khoản khác và ghi chú không có cột tương ứng nên để trống. Nếu giá trị thực hợp đồng bị thiếu, doanh thu dòng đó để trống.

## Giữ mẫu Excel

Hai mẫu trống có sẵn tại `public/templates/`, được đóng gói trực tiếp trong web và gói Netlify. Mẫu CTV dựa trên file tham chiếu tháng 10 mới, chỉ giữ ba sheet hiện hành Tổng_Hợp, HTT và dntt; mẫu chủ động giữ DNTT và Chi tiết. Giữ định dạng, độ rộng cột, ô gộp và thiết lập trang của biểu mẫu; xóa dữ liệu khách hàng, hợp đồng, tài khoản, tên nhân sự, kỳ cũ, sheet lịch sử và chuỗi/siêu dữ liệu cũ. Mẫu có công thức doanh thu/tổng và các ô thông tin đơn vị để trống. Người dùng không cần tải mẫu của mình lên trước khi tải các mẫu trống này.

Dùng **JSZip** để tạo bản sao gói OOXML của `.xlsx`, và **@xmldom/xmldom** để chỉnh chính xác worksheet XML. Không dựng lại workbook bằng một thư viện làm mất các thành phần không được hỗ trợ.

- Giữ nguyên nội dung từng thành phần không liên quan trong ZIP, gồm năm sheet lịch sử, trạng thái ẩn, shared strings, theme, cấu hình máy in và relationships của sheet.
- Giữ độ rộng cột, font, viền, căn chỉnh và thiết lập in gốc. Sao chép kiểu từ dòng chi tiết và dòng tổng gốc khi thay đổi số dòng.
- Tổng_Hợp: mỗi hợp đồng một dòng, CTV liền nhau và gộp ô tên CTV theo chiều dọc, tổng và bộ lọc đổi theo số dòng mới.
- HTT: mỗi CTV một dòng, liên kết tổng từ Tổng_Hợp. Ghi tài khoản/chủ tài khoản/ngân hàng tại cột chuyển khoản. Thêm dòng tổng có công thức.
- Giấy đề nghị `dntt moi `: cập nhật kỳ, ngày lập, tổng tiền bằng số/chữ; **chỉ một dòng** “TT hoa hồng CTV kỳ …” cho toàn kỳ, số tiền liên kết với tổng HTT. Dòng tổng tại dòng 18, phần ký duyệt giữ vị trí gốc dù số CTV thay đổi. Gộp vùng trống B10:E10, B11:E11, B12:E12 để nội dung kỳ và tiền bằng chữ hiển thị đủ.
- Bổ sung vùng in hữu hạn cho ba sheet hiện hành để không in hàng trăm dòng trống có định dạng trong mẫu. Giữ nguyên hướng giấy, lề, tỷ lệ và cấu hình máy in.
- Có cached results cho công thức để xem ngay; đánh dấu tính lại khi Excel mở. Loại bỏ calcChain cũ để không giữ chỉ mục công thức lỗi thời.

**Phạm vi mẫu:** chấp nhận mẫu gốc và mẫu thay thế **cùng cấu trúc**: `Tổng_Hợp` có đủ 18 cột, dòng tổng sau phần chi tiết; HTT có hai dòng tiêu đề, dữ liệu từ dòng 3 (một hoặc nhiều CTV) và dòng tổng nếu có; một sheet đang hiện có tên bắt đầu bằng `dntt`, với các mốc biểu mẫu như mẫu gốc. Có thể dùng file đã xuất làm mẫu kỳ tiếp theo. File sai cấu trúc hoặc có nhiều bảng nguồn phù hợp sẽ bị từ chối rõ ràng, không xuất theo suy đoán. Nếu thay bố cục HTT/ĐNTT cần cập nhật adapter trong [src/lib/export.js](src/lib/export.js).

### Tài khoản CTV trong mẫu

Ứng dụng đọc tên CTV ở cột B và thông tin chuyển khoản ở cột E của bảng HTT. Hỗ trợ ô ba dòng **số tài khoản / chủ tài khoản / ngân hàng** và các dòng có nhãn STK, Chủ tài khoản, Ngân hàng. Số tài khoản luôn giữ dạng văn bản, gồm số 0 đầu. Dòng thiếu hoặc không tách rõ được giữ nội dung gốc để xem và bổ sung; không đoán chủ tài khoản/ngân hàng từ hai dòng không rõ nghĩa.

Trong **Thông tin thanh toán**, mỗi CTV có mục **Chọn tài khoản từ mẫu**. Danh sách ưu tiên tài khoản khớp tên/điện thoại CTV. Tài khoản của CTV khác được tách nhóm và báo rõ khi chọn. Chọn một mục sẽ điền ba trường, có thể sửa hoặc bổ sung phần thiếu rồi bấm **Lưu thông tin**. Nếu không có tài khoản trong mẫu thì nhập mới. Các tài khoản đã lưu dùng lại như trước; thay mẫu không tự thay tài khoản đã lưu. Không lấy tài khoản của người đề nghị trong các sheet DNTT lịch sử để gán cho CTV.

Giới hạn: file tải lên 25 MB, dữ liệu giải nén 100 MB, tối đa 50.000 dòng/worksheet; file có mật khẩu không được hỗ trợ. Kiểm tra điện thoại chỉ là cảnh báo định dạng, không xác minh chủ thuê bao.

## Kiểm thử

```sh
npm test
npm run test:fixtures
npm run test:browser
```

`npm test` kiểm tra quy tắc ngày biên, phần trăm, mã dạng văn bản, đổi thứ tự cột nguồn, trùng dữ liệu, số tiền bằng chữ, lỗi file và thay đổi số dòng xuất. Phần thử mẫu thật chạy khi có `.private/fixtures/template.xlsx` và `.private/fixtures/source.xlsx`. Hai file cá nhân này không được đưa vào Git hay gói phát hành.

`test:fixtures` xuất bản kiểm tra tại `.private/outputs/`, so sánh từng hợp đồng với kết quả kỳ 21/10/2026–20/11/2026: **8 hợp đồng, 3 CTV, 4.974.000 đồng**, kiểm tra các phần ZIP không liên quan không thay đổi. `ExcelJS` chỉ dùng trong kiểm thử để mở file xuất bằng bộ đọc độc lập; không có trong ứng dụng trình duyệt.

`test:browser` cần Google Chrome, hai file kiểm thử và bản build đang chạy ở cổng 5174 (`npm run build`, `npm run preview -- --port 5174`). Script tạo profile trình duyệt tạm, kiểm tra tải file, cảnh báo, tìm kiếm, lưu/tải lại mẫu và tài khoản, xuất/tải workbook và màn hình nhỏ. Tài khoản giả trong kiểm thử chỉ tồn tại ở profile tạm và file có tên `browser-export-test-accounts.xlsx`; **không dùng file đó để thanh toán**.

Các script xem trước Excel trong `scripts/` dành cho QA trên macOS, không tham gia build và không bắt buộc để chạy ứng dụng.

## Đối soát khách hàng chủ động

Tại menu **Khách hàng chủ động**, tải file **Thống kê doanh thu** và mẫu có hai sheet **DNTT - Chủ động** / **Chi tiết - Chủ động**. Mẫu cần cùng cấu trúc với BBDS_CĐ t11: chi tiết có 12 tiêu đề ở dòng 2, dữ liệu từ dòng 3, dòng TỔNG TIỀN phía dưới; DNTT có bảng từ dòng 14 và tổng dòng 16. Mẫu được kiểm tra tiêu đề trước khi xuất.

Quy tắc đọc theo tên cột, không theo vị trí cố định:

| Cột thống kê doanh thu | Sử dụng |
| --- | --- |
| Thông tin nguồn | Chỉ lấy “Chủ động”, chuẩn hóa khoảng trắng/chữ hoa thường |
| Ngày khách hàng thanh toán hợp đồng | Lọc kỳ, bao gồm cả ngày đầu/cuối và giờ trong ngày |
| Tên khách hàng / MST / Số hợp đồng / Gói dịch vụ | Dữ liệu chi tiết; MST và số hợp đồng luôn là văn bản |
| Giá trị thực hợp đồng | Giá trị thực và cơ sở doanh thu hoa hồng |
| Phí tích hợp phần mềm / Phí thiết kế mẫu hóa đơn | Trừ khỏi cơ sở doanh thu; ô phí trống tính là 0 |
| Hoa hồng khách hàng | Tỷ lệ hoa hồng chủ động; loại 0%, trống, chỉ “%” hoặc không hợp lệ |
| Chiết khấu khách hàng | Số tiền chiết khấu và tổng đề nghị thanh toán; lấy nguyên từ nguồn |

Không dùng Hoa hồng đại lý, Chiết khấu Đại lý/mối quan hệ, Hoa hồng kinh doanh hoặc Doanh thu thực tế để tính hoa hồng chủ động. Doanh thu thực tế trong nguồn đã trừ chiết khấu khách hàng. **Quy tắc loại hoa hồng đại lý 40% của CTV không áp dụng vào tỷ lệ hoa hồng khách hàng.** Trạng thái khách hàng không thay thế ngày thanh toán để quyết định kỳ.

Giao diện có xem trước chi tiết, các dòng loại, cảnh báo, ánh xạ và **Đối chiếu mẫu**. Hợp đồng chỉ có trong mẫu cũ được liệt kê để kiểm tra, không tự cộng vào kết quả nguồn mới. Hợp đồng trùng vẫn giữ và cảnh báo. Thiếu/sai chiết khấu hoặc giá trị thực hợp đồng sẽ chặn xuất để tránh tổng chưa đầy đủ. Nếu chiết khấu khác cơ sở doanh thu × tỷ lệ, hiển thị cảnh báo và vẫn giữ số tiền nguồn.

Thông tin thanh toán chủ động được nhập/lưu riêng. Tài khoản trong mẫu được hiển thị để kiểm tra, chỉ đưa vào thông tin đang nhập khi bấm **Dùng tài khoản từ mẫu**. Có thể chỉnh sửa, lưu dùng lại và sao lưu/khôi phục riêng. File xuất dùng thông tin đang hiển thị; bấm Lưu để giữ thông tin cho kỳ sau. Thành phần còn thiếu để trống và cảnh báo.

Xuất file từ bản sao mẫu: mỗi hợp đồng một dòng, tổng và vùng in giãn theo số hợp đồng, tài khoản gộp dọc cột STK CTV; DNTT ghi một dòng **“TT hoa hồng chủ động kỳ …”**, cập nhật ngày, tổng tiền bằng số/chữ, các công thức tham chiếu và phần duyệt thanh toán. Không sử dụng lại hợp đồng cũ hoặc số tiền cũ của mẫu.

Đối chiếu hai file ngày 28/11/2026, kỳ **21/10/2026–20/11/2026**:

- Nguồn có 5 hợp đồng; loại Tinh Hoa vì Hoa hồng khách hàng 0%; còn **4 hợp đồng**.
- Tổng doanh thu tính hoa hồng **22.860.000 đồng**, hoa hồng **3.429.000 đồng**.
- Mẫu cũ có **3.540.000 đồng**, cao hơn nguồn mới **111.000 đồng**. Mẫu có BLIVEE 180.000 đồng nhưng nguồn không có; nguồn có HAL Hà Nội 69.000 đồng nhưng mẫu không có. Kết quả xuất lấy nguồn mới làm chuẩn.

```sh
npm run test:proactive
npm run build
npm run preview -- --port 5176
node scripts/browser-proactive.mjs http://127.0.0.1:5176/
```

Hai file thật dùng kiểm thử đặt tại `.private/fixtures/proactive-source.xlsx` và `.private/fixtures/proactive-template.xlsx`, không đưa vào Git hoặc bản build. `test:proactive` đối chiếu từng hợp đồng, mở lại bằng ExcelJS độc lập, kiểm tra công thức số/chữ và các phần ZIP không liên quan vẫn nguyên vẹn. `npm test` có thêm ca đổi thứ tự cột, ngày biên, trùng dữ liệu và xuất 1/4/9 hợp đồng, đồng thời giữ kiểm thử CTV hiện có. Script trình duyệt dùng profile tạm và tài khoản giả; không dùng workbook có hậu tố `test-account` để thanh toán.

Mã đọc/lọc chủ động ở [src/lib/proactive.js](src/lib/proactive.js), adapter mẫu ở [src/lib/proactive-export.js](src/lib/proactive-export.js), giao diện ở [src/ProactivePage.jsx](src/ProactivePage.jsx).

## Tích chọn hợp đồng để xuất

Cả mục CTV và Khách hàng chủ động đều có ô tích ở từng hợp đồng. Mặc định chọn toàn bộ dòng hợp lệ trong kỳ; các dòng bị loại mặc định không chọn. Bỏ tích không xóa dữ liệu: dòng vẫn ở bảng để chọn lại; số hợp đồng, tổng tiền, doanh thu chủ động và tổng theo CTV chỉ tính các dòng đang chọn. Các sheet Excel, dòng tổng, ô gộp và giấy đề nghị thanh toán cũng chỉ chứa các hợp đồng/CTV đã chọn. Không chọn dòng nào thì không thể xuất.

- **Chọn tất cả / Bỏ chọn tất cả** áp dụng toàn bộ dòng có thể chọn: ở CTV gồm cả các dòng Bị loại, ở chủ động chỉ gồm các dòng hợp lệ trong kỳ. Ô đầu bảng chỉ áp dụng các dòng trong bảng đang xem.
- Ô tích ở đầu bảng áp dụng toàn bộ kết quả tìm kiếm, bao gồm các trang khác. Dấu gạch biểu thị chỉ chọn một phần kết quả.
- Tìm kiếm, chuyển trang, sửa tài khoản hoặc chuyển qua lại hai mục giữ lựa chọn. Hai mục có lựa chọn độc lập.
- Tải file nguồn mới sẽ bắt đầu lại với toàn bộ dòng hợp lệ được chọn. Đổi sang kỳ chưa làm dùng lựa chọn mặc định; quay lại kỳ đã làm hoặc tải lại trang sẽ phục hồi lựa chọn từ bản nháp của file đang dùng.
- Dòng nghi trùng được chọn độc lập theo vị trí dòng nguồn, không gộp theo số hợp đồng.
- Riêng CTV, có thể tích dòng ở tab **Bị loại** để chủ động đưa vào đối soát, kể cả 0%, 40%, ngoài kỳ hoặc ngày/tỷ lệ chưa hợp lệ. Dòng đã chọn thêm xuất hiện trong Chi tiết và được cộng vào tổng; lý do loại chỉ hiển thị trên web, không ghi vào file Excel xuất. Ngày/tỷ lệ không hợp lệ được giữ nguyên dạng văn bản, không tự sửa. Bỏ tích sẽ đưa ra khỏi biên bản. Quy tắc mặc định vẫn giữ nguyên; dòng thiếu số tiền hợp lệ vẫn chặn xuất cho đến khi sửa hoặc bỏ tích.
- Nếu dòng đang chọn thiếu dữ liệu tài chính thì chặn xuất. Có thể sửa nguồn hoặc chủ động bỏ tích dòng lỗi. Cảnh báo dữ liệu vẫn được giữ để kiểm tra.
- Mục **Đối chiếu mẫu** so sánh toàn bộ nguồn hợp lệ trong kỳ trước khi tích chọn, nên không thay đổi khi chỉ bỏ tích một hợp đồng.

Kiểm tra tương tác và mở lại cả hai file Excel sau khi bỏ chọn:

```sh
node scripts/browser-selection.mjs http://127.0.0.1:5176/
node scripts/browser-ctv-payments.mjs http://127.0.0.1:5176/
```

Script kiểm tra tổng và nhóm CTV, Excel/HTT/ĐNTT, lựa chọn rỗng, hợp đồng trùng, tìm kiếm, phân trang 25 dòng, đổi kỳ/file, chuyển mục, bàn phím và màn hình nhỏ. Các file kiểm thử nằm trong `.private/outputs/`, không đóng gói hoặc dùng thanh toán.

## Triển khai Netlify

Giao diện dùng chung hệ màu navy–xanh ngọc cho hai mục đối soát. Thanh bốn bước dẫn tới tải tệp, chọn kỳ, kiểm tra và xuất; thanh xuất cố định hiển thị số tiền đang chọn và điều kiện còn thiếu. Bảng có tiêu đề cố định trong vùng cuộn; bấm tên CTV ở bảng tổng hợp để mở danh sách hợp đồng. Trên điện thoại, bảng cuộn ngang trong khung, còn điều hướng và nút xuất luôn dễ tiếp cận.

Các tab hỗ trợ phím mũi tên trái/phải, Home và End. Popup thanh toán giữ focus bên trong và đóng bằng Escape. Hiệu ứng số liệu giữ nguyên giá trị thực, chỉ chuyển opacity/transform; các hiệu ứng trang và thương hiệu kết thúc sau khi xuất hiện. Chế độ giảm chuyển động của thiết bị được tôn trọng. Font hệ thống hỗ trợ tiếng Việt, không tải font hoặc thư viện từ CDN.

Kiểm thử giao diện trên bản build đang chạy (cần Chrome và các fixture riêng):

```sh
npm run test:ui -- http://127.0.0.1:5182/
```

Script kiểm tra desktop/mobile, trạng thái trống/lỗi/đang xử lý/xuất thành công, kéo thả, bàn phím, popup, độ tương phản WCAG A/AA, giảm chuyển động và mở lại Excel độc lập. Ảnh kiểm tra và file thử nằm trong `.private/`, không đóng gói công khai.

Đã có [netlify.toml](netlify.toml): build `npm run build`, thư mục công khai `dist`, Node 24, SPA redirect và các header bảo mật. Không cần biến môi trường.

**Qua Netlify CLI:**

```sh
npm ci
npm test
npm run build
npx netlify-cli login
npx netlify-cli deploy --prod --dir=dist
```

Chọn site hiện có hoặc tạo site mới khi CLI hỏi. Cần đăng nhập Netlify bằng tài khoản của bạn; không đưa token vào mã nguồn.

**Qua Git:** đưa mã nguồn lên repository, chọn Import project tại Netlify. Netlify tự đọc cấu hình trong `netlify.toml`. Chỉ `dist` được công khai.

**Triển khai thủ công:** chạy build, kéo thư mục `dist` vào https://app.netlify.com/drop hoặc tải gói ZIP bản build tại `outputs/` nếu đã tạo. Sau khi chuyển địa chỉ, chọn lại mẫu và khôi phục tài khoản từ bản sao lưu nếu cần.

## Mã nguồn chính

- [src/lib/reconcile.js](src/lib/reconcile.js): đọc cột nguồn, kiểm tra dữ liệu, lọc kỳ và gom CTV.
- [src/lib/ooxml.js](src/lib/ooxml.js): đọc gói Excel và thao tác XML có namespace.
- [src/lib/export.js](src/lib/export.js): kiểm tra mẫu, điền/giãn bảng, công thức, vùng in.
- [src/lib/storage.js](src/lib/storage.js): IndexedDB và tải file.
- [src/worker.js](src/worker.js): xử lý Excel ngoài luồng giao diện.
- [src/App.jsx](src/App.jsx): luồng sử dụng và danh bạ thanh toán.
