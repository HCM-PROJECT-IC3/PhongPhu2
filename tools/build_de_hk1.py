# -*- coding: utf-8 -*-
"""Tạo de-hk1.js (đề KTĐK cuối HK1 lớp 3–5 + danh sách học sinh) cho tinhoc-nhi.html.

Chạy:  python tools/build_de_hk1.py [roster.json | thư-mục-Excel ...]
- roster.json: {"3.1": ["Họ tên", ...], ...}  (CHỈ họ tên + lớp, KHÔNG đưa số định danh / mật khẩu vào đây)
- thư mục Excel (vd. "DS lop"): mỗi tệp .xlsx là danh sách một lớp xuất từ phần mềm quản lí trường
  (dòng tiêu đề "DANH SÁCH HỌC SINH LỚP 3.10", bảng có cột "Họ tên" và "Trạng thái").
  Chỉ lấy HỌ TÊN; bỏ học sinh có trạng thái "Chuyển đi…". Lớp trong Excel thay lớp cùng tên đang có,
  các lớp khác giữ nguyên. Cần: pip install openpyxl
- Nếu không truyền gì, giữ nguyên danh sách đang có trong de-hk1.js.
Sửa câu hỏi ngay trong file này rồi chạy lại, sau đó mở nhap-du-lieu.html để nạp lên Firebase + Google Sheet.
"""
import json, os, re, sys, datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "de-hk1.js")
LET = "ABCD"
TRUONG = "Trường Tiểu học Phong Phú 2"
NAM_HOC = "2026-2027"

# Mỗi câu: (câu hỏi, [phương án], chữ cái đáp án đúng, giải thích[, ảnh cho từng phương án])
K3_D1 = [
 ("Bộ phận nào đóng vai trò là bộ não của máy tính, thực hiện xử lí thông tin?", ["Chuột máy tính", "Màn hình", "Thân máy"], "C",
  "Thân máy chứa bộ xử lí – “bộ não” của máy tính. Chuột dùng để điều khiển, màn hình dùng để hiển thị."),
 ("Khi gõ bàn phím, tư thế ngồi nào dưới đây là đúng?", ["Ngồi thẳng lưng, mắt nhìn màn hình, hai chân đặt thoải mái.", "Cúi sát mặt vào màn hình.", "Nằm trên bàn để gõ phím."], "A",
  "Ngồi thẳng lưng, mắt nhìn màn hình, hai chân thoải mái giúp em không bị đau lưng và mỏi mắt."),
 ("Em hãy cho biết Internet là gì?", ["Một trò chơi trên máy tính.", "Mạng kết nối các máy tính trên phạm vi rộng.", "Một bộ phận của bàn phím."], "B",
  "Internet là mạng kết nối rất nhiều máy tính trên khắp thế giới."),
 ("Cho tình huống: “Trên ti vi thông báo hôm nay có bụi mịn trong không khí nên gia đình em mang khẩu trang khi ra ngoài”. Em hãy chọn thông tin trong tình huống?", ["Bụi mịn trong không khí.", "Em mang khẩu trang.", "Không khí ẩm."], "A",
  "Thông tin nhận được từ ti vi là “có bụi mịn trong không khí”. Mang khẩu trang là quyết định sau khi xử lí thông tin."),
 ("Hành động nào sau đây là thao tác xử lí thông tin?", ["Lắng nghe cô giáo giảng bài.", "Suy nghĩ trả lời câu hỏi.", "Nhìn lên bảng."], "B",
  "Suy nghĩ là bộ não đang xử lí thông tin. Lắng nghe và nhìn là thu nhận thông tin."),
 ("Em hãy cho biết các phím A, S, D, F thuộc hàng phím nào?", ["Hàng phím trên.", "Hàng phím cơ sở.", "Hàng phím dưới."], "B",
  "A S D F G H J K L là hàng phím cơ sở – nơi đặt các ngón tay khi bắt đầu gõ."),
 ("Em hãy chọn thông tin có trên Internet phù hợp với lứa tuổi của em?", ["Phim kinh dị.", "Phim hành động.", "Phim hoạt hình."], "C",
  "Phim hoạt hình phù hợp với lứa tuổi tiểu học; phim kinh dị, hành động có thể gây sợ hãi hoặc bạo lực."),
 ("Để bật máy tính để bàn, em cần nhấn vào nút nào trên thân máy?", ["Nút nguồn", "Nút Enter", "Nút trái chuột"], "A",
  "Nút nguồn (Power) trên thân máy dùng để bật máy tính."),
 ("Sau khi nghe tiếng chuông báo giờ vào lớp, em đã ra quyết định gì?", ["Xếp hàng vào lớp", "Mua thức ăn", "Tiếp tục chơi"], "A",
  "Nghe chuông vào lớp (thông tin) → em quyết định xếp hàng vào lớp."),
 ("Trên bàn phím, hai phím có gờ là hai phím nào?", ["F và J", "H và J", "F và G"], "A",
  "Hai phím F và J có gờ nổi để ngón trỏ tìm đúng vị trí mà không cần nhìn bàn phím."),
]
K3_D2 = [
 ("Bộ xử lý trong thân máy giống như cái gì để điều khiển mọi hoạt động của máy tính?", ["Bộ não", "Đôi mắt", "Đôi tai"], "A",
  "Bộ xử lí giống như bộ não, điều khiển mọi hoạt động của máy tính."),
 ("Trong phòng thực hành Tin học, khi phát hiện dây chuột hoặc phích cắm điện bị lỏng, em cần làm gì?", ["Tự tay cắm chặt lại vào ổ điện.", "Báo ngay cho thầy cô giáo hoặc người lớn biết.", "Dùng bút chì chọc thử vào ổ cắm."], "B",
  "Điện rất nguy hiểm. Em cần báo thầy cô hoặc người lớn, không tự xử lí."),
 ("Em hãy cho biết Internet là gì?", ["Một trò chơi trên máy tính.", "Mạng kết nối các máy tính trên phạm vi rộng.", "Một bộ phận của bàn phím."], "B",
  "Internet là mạng kết nối rất nhiều máy tính trên khắp thế giới."),
 ("Cho tình huống: “Trên ti vi thông báo hôm nay trời nắng nóng nên gia đình em mang áo chống nắng khi ra ngoài”. Em hãy chọn thông tin trong tình huống?", ["Nắng nóng.", "Mang áo chống nắng.", "Không khí ẩm."], "A",
  "Thông tin nhận được từ ti vi là “trời nắng nóng”. Mang áo chống nắng là quyết định của gia đình."),
 ("Hành động nào sau đây là thao tác xử lí thông tin?", ["Lắng nghe thông báo xếp hàng.", "Xếp hàng.", "Xem ti vi."], "B",
  "Lắng nghe, xem ti vi là thu nhận thông tin; xếp hàng là kết quả sau khi em xử lí thông báo."),
 ("Em hãy cho biết các phím Q, W, E, R thuộc hàng phím nào?", ["Hàng phím trên.", "Hàng phím cơ sở.", "Hàng phím dưới."], "A",
  "Q W E R T Y U I O P nằm ở hàng phím trên."),
 ("Trong các trang thông tin sau trên Internet, trang nào có nội dung KHÔNG phù hợp với học sinh lớp 3?", ["Trang thông tin về các trò chơi dân gian.", "Trang thông tin về lịch sử, địa lí Việt Nam.", "Trang thông tin có nội dung bạo lực, doạ nạt."], "C",
  "Nội dung bạo lực, doạ nạt không phù hợp với học sinh. Em nên rời trang và báo người lớn."),
 ("Nên sử dụng máy tính trong khoảng thời gian bao lâu?", ["Thời gian dài", "Thời gian vừa đủ", "Bao lâu tuỳ thích"], "B",
  "Dùng máy tính vừa đủ thời gian để bảo vệ mắt và sức khoẻ."),
 ("Sau khi nghe tiếng chuông báo giờ vào lớp, em ra quyết định thế nào?", ["Xếp hàng vào lớp", "Mua thức ăn", "Tiếp tục chơi"], "A",
  "Nghe chuông vào lớp (thông tin) → em quyết định xếp hàng vào lớp."),
 ("Trên bàn phím, hai phím có gờ là hai phím nào?", ["F và J", "H và J", "F và G"], "A",
  "Hai phím F và J có gờ nổi để ngón trỏ tìm đúng vị trí."),
]
APPS = ["excel", "word", "powerpoint", "unikey"]
APP_IMG = ["img/hk1/%s.png" % a for a in APPS]
K4_COMMON_5_8 = [
 ("Trong máy tính, thư mục được sử dụng để làm gì?", ["Chỉ để nghe nhạc.", "Chỉ để xem hình ảnh.", "Chứa các tệp, thư mục khác.", "Để tắt máy tính."], "C",
  "Thư mục giống như chiếc hộp, dùng để chứa các tệp và thư mục khác cho gọn gàng."),
 ("Đâu là tên một tệp bài trình chiếu?", ["Baihat.mp3", "Hinhve.png", "Baitap.pptx", "Video.mp4"], "C",
  "Tệp trình chiếu PowerPoint có phần mở rộng .pptx. Tệp .mp3 là âm thanh, .png là hình ảnh, .mp4 là video."),
 ("Phần mềm nào là phần mềm trình chiếu?", ["Microsoft Excel", "Microsoft Word", "Microsoft PowerPoint", "Unikey"], "C",
  "PowerPoint là phần mềm trình chiếu. Excel là bảng tính, Word là soạn thảo văn bản, Unikey là bộ gõ tiếng Việt.", APP_IMG),
 ("Để định dạng dấu đầu dòng, em sử dụng nút lệnh nào?", ["Numbering", "Bullets", "Sort", "Shading"], "B",
  "Bullets tạo dấu đầu dòng (•). Numbering tạo số thứ tự 1, 2, 3."),
]
K4_D1 = [
 ("Thiết bị nào của máy tính dùng để hiển thị thông tin và kết quả làm việc của máy tính?", ["Bàn phím.", "Chuột máy tính.", "Màn hình.", "Loa."], "C",
  "Màn hình hiển thị thông tin và kết quả làm việc của máy tính."),
 ("Khi gõ bàn phím, tư thế ngồi nào dưới đây là đúng?", ["Ngồi thẳng lưng, mắt nhìn màn hình, hai chân đặt thoải mái.", "Cúi sát mặt vào màn hình.", "Nằm trên bàn để gõ phím.", "Ngồi nghiêng người, mắt nhìn bàn phím liên tục."], "A",
  "Ngồi thẳng lưng, mắt nhìn màn hình, hai chân thoải mái là tư thế đúng."),
 ("Khi truy cập một trang web, em có thể nhận được những dạng thông tin nào?", ["Chỉ có văn bản.", "Chỉ có âm thanh.", "Chỉ có hình ảnh.", "Văn bản, hình ảnh, âm thanh và video."], "D",
  "Trang web có thể chứa đủ các dạng: văn bản, hình ảnh, âm thanh và video."),
 ("Em muốn tìm kiếm thông tin về vòng đời của con bướm trên Internet. Từ khóa nào dưới đây phù hợp nhất?", ["Con vật.", "Vòng đời của bướm.", "Thiên nhiên.", "Những điều em thích."], "B",
  "Từ khoá nên ngắn gọn và đúng nội dung cần tìm: “vòng đời của bướm”."),
] + K4_COMMON_5_8 + [
 ("Thông tin nào dưới đây em cần bảo vệ, không nên tùy tiện chia sẻ trên Internet?", ["Tên một loài hoa.", "Địa chỉ nhà em.", "Tên một ngôi trường.", "Tên một quyển sách."], "B",
  "Địa chỉ nhà là thông tin cá nhân, cần giữ bí mật để bảo vệ an toàn cho em."),
 ("Khi muốn sử dụng một phần mềm có bản quyền trên máy tính, em nên làm gì?", ["Tự ý sao chép phần mềm của người khác.", "Tìm cách sử dụng phần mềm mà không cần được phép.", "Sử dụng phần mềm khi được chủ sở hữu cho phép.", "Chia sẻ phần mềm có bản quyền cho mọi người mà không cần xin phép."], "C",
  "Phần mềm có bản quyền chỉ được dùng khi được chủ sở hữu cho phép."),
]
K4_D2 = [
 ("Thiết bị nào của máy tính giúp em điều khiển con trỏ trên màn hình và chọn một biểu tượng?", ["Bàn phím.", "Chuột máy tính.", "Màn hình.", "Loa."], "B",
  "Chuột máy tính dùng để di chuyển con trỏ và chọn biểu tượng."),
 ("Khi sử dụng máy tính, khoảng cách phù hợp từ mắt đến màn hình là khoảng bao nhiêu?", ["Mắt gần sát màn hình.", "Khoảng một gang tay.", "Khoảng 50 cm đến 80 cm.", "Càng xa càng tốt."], "C",
  "Mắt nên cách màn hình khoảng 50–80 cm (khoảng một sải tay)."),
 ("Internet có thể giúp em làm việc nào sau đây?", ["Tra cứu thông tin phục vụ học tập.", "Tự động làm hết bài tập thay em.", "Thay thế hoàn toàn học tập ở trường.", "Bảo đảm mọi thông tin trên mạng đều chính xác."], "A",
  "Internet giúp em tra cứu thông tin học tập, nhưng không làm bài thay em và không phải thông tin nào cũng đúng."),
 ("Em cần tìm thông tin về cách chăm sóc cây xanh để làm bài học. Từ khóa nào phù hợp nhất?", ["Cây.", "Bài học.", "Cách chăm sóc cây xanh.", "Những điều thú vị."], "C",
  "Từ khoá “cách chăm sóc cây xanh” đúng và đủ nội dung em cần tìm."),
] + K4_COMMON_5_8 + [
 ("Thông tin nào dưới đây không được đăng công khai trên mạng?", ["Tên một món ăn.", "Số điện thoại của em.", "Tên một nhà thờ.", "Tên một ngôi làng."], "B",
  "Số điện thoại là thông tin cá nhân, không đăng công khai trên mạng."),
 ("Khi muốn sử dụng một phần mềm có bản quyền trên máy tính, em nên làm gì?", ["Tự ý sao chép phần mềm của người khác.", "Tìm cách sử dụng phần mềm mà không cần được phép.", "Sử dụng phần mềm khi được chủ sở hữu cho phép.", "Chia sẻ phần mềm có bản quyền cho mọi người mà không cần xin phép."], "C",
  "Phần mềm có bản quyền chỉ được dùng khi được chủ sở hữu cho phép."),
]
K5_D1 = [
 ("Phần mềm nào sau đây không dùng để họp, thảo luận trực tuyến với bạn bè?", ["Zoom.", "Google Meet.", "Google Translate.", "Microsoft Teams."], "C",
  "Google Translate là phần mềm dịch. Zoom, Google Meet, Microsoft Teams dùng để họp trực tuyến."),
 ("Phát biểu nào sau đây là sai?", ["Máy tính giúp em học tập và giải trí.", "Máy tính chỉ dùng để chơi trò chơi.", "Sử dụng máy tính thành thạo, em sẽ làm được nhiều việc hơn.", "Máy tính giúp em tìm kiếm và trao đổi thông tin."], "B",
  "Máy tính không chỉ để chơi trò chơi mà còn giúp học tập, tìm kiếm và trao đổi thông tin."),
 ("Nút về trang chủ của website thường có hình gì?", ["Mũi tên.", "Ngôi nhà.", "Kính lúp.", "Dấu cộng."], "B",
  "Nút trang chủ (Home) thường có hình ngôi nhà. Kính lúp là nút tìm kiếm."),
 ("Để quyết định mang hoặc không mang áo mưa đi học vào sáng mai, thông tin nào sau đây là phù hợp nhất?", ["Thông tin trên tivi dự báo thời tiết ngày mai tại địa phương em đang sinh sống.", "Thông tin dự báo thời tiết ngày hôm qua.", "Thông tin trên tivi dự báo thời tiết ngày mai tại một địa phương khác.", "Thông tin về lịch thi đấu bóng đá ngày mai."], "A",
  "Cần thông tin đúng thời gian (ngày mai) và đúng nơi (địa phương em)."),
 ("Cấu trúc cây thư mục giúp em làm gì?", ["Làm cho máy tính chạy nhanh hơn.", "Lưu tất cả tệp vào một thư mục.", "Làm cho ổ đĩa đẹp hơn.", "Sắp xếp thư mục và tệp một cách khoa học, dễ tìm."], "D",
  "Cây thư mục giúp sắp xếp tệp và thư mục khoa học, dễ tìm kiếm."),
 ("Khi sử dụng một bài thơ không rõ tên tác giả, em nên ghi nguồn thế nào?", ["Ghi \"Sưu tầm\".", "Không cần ghi gì.", "Ghi tên của mình.", "Ghi tên một nhà thơ em thích."], "A",
  "Khi không rõ tác giả, em ghi “Sưu tầm” để tôn trọng bản quyền."),
 ("Các lệnh định dạng kí tự nằm trong nhóm lệnh nào của dải lệnh Home?", ["Font.", "Clipboard.", "Paragraph.", "Styles."], "A",
  "Nhóm Font chứa các lệnh định dạng kí tự: phông chữ, cỡ chữ, in đậm, in nghiêng, màu chữ…"),
 ("Khi gõ nhầm, em dùng phím nào để xoá?", ["Enter.", "Shift.", "Delete hoặc Backspace.", "Ctrl."], "C",
  "Backspace xoá kí tự bên trái con trỏ, Delete xoá kí tự bên phải con trỏ."),
 ("Khi muốn di chuyển một đoạn văn bản sang vị trí khác, em cần thực hiện thao tác nào?", ["Chọn rồi đổi màu chữ.", "Chọn rồi cắt và dán.", "Chọn rồi xoá.", "Sao chép rồi dán."], "B",
  "Di chuyển = chọn → Cắt (Ctrl+X) → Dán (Ctrl+V). Sao chép rồi dán sẽ giữ lại đoạn văn ở chỗ cũ."),
 ("Hành động nào sau đây thể hiện sự tôn trọng tính riêng tư và bản quyền nội dung thông tin?", ["Sao chép bài của bạn để nộp bài cho nhanh.", "Sao chép và sử dụng thông tin trên Internet mà không ghi nguồn.", "Xem thư điện tử của bạn khi chưa được phép.", "Tải hình ảnh trên mạng và ghi rõ nguồn khi sử dụng."], "D",
  "Ghi rõ nguồn khi dùng hình ảnh trên mạng là tôn trọng bản quyền."),
]
K5_D2 = [
 ("Phần mềm nào sau đây để họp, thảo luận trực tuyến với bạn bè?", ["Google Forms.", "Google Translate.", "Google Meet.", "Google Sheets."], "C",
  "Google Meet dùng để họp trực tuyến. Forms để làm khảo sát, Translate để dịch, Sheets là bảng tính."),
 ("Phát biểu nào sau đây là sai?", ["Máy tính giúp em học tập và giải trí.", "Máy tính chỉ giúp em nghe nhạc, xem phim.", "Sử dụng máy tính thành thạo, em sẽ làm được nhiều việc hơn.", "Máy tính giúp em tìm kiếm và trao đổi thông tin."], "B",
  "Máy tính không chỉ để nghe nhạc, xem phim mà còn giúp học tập và trao đổi thông tin."),
 ("Nút tìm kiếm của website thường có hình gì?", ["Kính lúp.", "Mũi tên.", "Ngôi nhà.", "Dấu cộng."], "A",
  "Nút tìm kiếm thường có hình kính lúp. Ngôi nhà là nút về trang chủ."),
 ("Khi làm việc nhóm để tạo một bài trình chiếu, cách làm nào hợp lí nhất?", ["Ai thích làm thì làm hộ cả nhóm.", "Mỗi bạn tự làm một bài, không trao đổi với nhau.", "Bạn giỏi nhất làm toàn bộ.", "Chia công việc và phân công theo điểm mạnh của mỗi người."], "D",
  "Làm việc nhóm hiệu quả là chia việc theo điểm mạnh của từng bạn và cùng trao đổi."),
 ("Công cụ tìm kiếm thư mục và tệp trên máy tính được cung cấp trong cửa sổ của phần mềm nào?", ["Scratch.", "Paint.", "Word.", "File Explorer."], "D",
  "Ô tìm kiếm trong cửa sổ File Explorer giúp tìm thư mục và tệp."),
 ("Bản quyền nội dung thông tin là gì?", ["Quyền của tác giả cho phép hoặc không cho phép người khác sử dụng nội dung thông tin.", "Quyền của người sử dụng Internet.", "Quyền được sao chép mọi nội dung trên mạng.", "Quyền chia sẻ thông tin mà không cần xin phép."], "A",
  "Bản quyền là quyền của tác giả cho phép hay không cho phép người khác sử dụng sản phẩm của mình."),
 ("Trước khi định dạng một phần văn bản, em cần làm gì đầu tiên?", ["Chọn phần văn bản đó.", "Lưu văn bản.", "In văn bản.", "Đóng tệp văn bản."], "A",
  "Phải chọn (bôi đen) phần văn bản trước, rồi mới định dạng."),
 ("Để gõ chữ hoa, em nhấn giữ phím nào rồi gõ phím chữ?", ["Delete.", "Enter.", "Shift.", "Tab."], "C",
  "Nhấn giữ Shift rồi gõ phím chữ để được chữ hoa."),
 ("Lệnh nào dùng để lưu tệp đang mở với tên khác?", ["File → Open.", "File → Close.", "File → Save.", "File → Save As."], "D",
  "Save As (Lưu thành) lưu tệp với tên hoặc vị trí khác. Save lưu đè lên tệp cũ."),
 ("Bản quyền nội dung thông tin là gì?", ["Quyền của người sử dụng Internet.", "Quyền được sao chép mọi nội dung trên mạng.", "Quyền chia sẻ thông tin mà không cần xin phép.", "Quyền của tác giả cho phép hoặc không cho phép người khác sử dụng nội dung thông tin."], "D",
  "Bản quyền là quyền của tác giả cho phép hay không cho phép người khác sử dụng sản phẩm của mình."),
]

# ===== Phần II – Thực hành (không chấm tự động; thầy cô chấm trên máy) =====
POEMS = {
 "k3d1": ("Mặt trời nhỏ", "(Trích)", "Mỹ Linh",
          "Chào mặt trời nhỏ\nThắp lửa trên cây\nMá đỏ hây hây\nĐung đưa trưa nắng\n\nGọi ong ủ mật\nRủ ve chơi đàn\nTu hú kêu vang\nMùa hè rực rỡ."),
 "k3d2": ("Em yêu mùa hè", "(Trích)", "Nguyễn Thanh Toàn",
          "Em yêu mùa hè,\nCó hoa sim tím\nMọc trên đồi quê,\nRung rinh bướm lượn.\n\nThong thả dắt trâu\nTrong chiều nắng xế,\nEm hái sim ăn\nTrời, sao ngọt thế!"),
 "k5d1": ("Mùa cơm mới", "", "Bảo Ngọc",
          "Mặt trời chắc cũng ham chơi\nGiữa trưa mới vội mang nồi nấu cơm\nMây vàng như những sợi rơm\nVừa châm lửa đã cháy thơm bập bùng.\nKhói trời hun nắng như nung\nGió vung từng nắm xuống đồng sém cây\nMẹ em lượm cả bóng mây\nMang theo cái nắng đỏ gay về nhà.\nBên hiên ủ sẵn ấm trà\nNước tươi biêng biếc như là gương soi\nGhế mây em nhủ mẹ ngồi\nĐể em gọi gió bằng đôi tay mềm…"),
 "k5d2": ("Nay em mười tuổi", "", "Hoài Khánh",
          "Nắng hồi hộp thức suốt đêm\nĐợi ban mai tới mừng em lên mười\nTrống trường vang tiếng nói cười\nThu đi học cõng khoảng trời dễ thương.\nTrăng khuya lóng lánh ven đường\nCỏ xanh hớn hở đính sương làm quà\nChú gà dậy sớm nhất nhà\nÓ o gọi cả bao la rực hồng.\nLúa phơi bông khắp cánh đồng\nGió thơm bay giữa mênh mông thảm vàng\nĐể trang cổ tích mơ màng\nCăng tròn trái thị dịu dàng tỏa hương…"),
}
def practice(k, d):
    key = "k%dd%d" % (k, d)
    if k == 3:
        t, sub, au, body = POEMS[key]
        return {"app": "Microsoft Word", "intro": "Em hãy khởi động phần mềm Microsoft Word tạo văn bản có nội dung như sau:",
                "poem": {"title": t, "sub": sub, "author": au, "text": body},
                "tasks": ["Em nhập nội dung bài thơ “%s” có dấu tiếng Việt theo mẫu như trên." % t,
                          "Em gõ đúng từ, không sai chính tả, xuống dòng đúng.",
                          "Lưu bài với họ, chữ lót, tên và lớp của em trong ổ đĩa D (Ví dụ: D:/KTĐK-Nguyen Van An lop 3.1)."],
                "rubric": [{"t": "Nhập nội dung bài thơ có dấu tiếng Việt, in đậm tựa bài", "d": 3}, {"t": "Gõ đúng chính tả, xuống dòng đúng", "d": 1}, {"t": "Lưu bài đúng tên, đúng ổ đĩa D", "d": 1}]}
    if k == 4:
        topic, p1, p2, p3 = (("giới thiệu về một quyển sách hay mà em đã đọc", "Tên quyển sách", "Ảnh quyển sách", "Tóm tắt nội dung sách") if d == 1
                             else ("giới thiệu về một món ăn em thích", "Tên món ăn", "Ảnh món ăn", "Giá trị dinh dưỡng của món ăn"))
        return {"app": "Microsoft PowerPoint", "intro": "Em hãy khởi động phần mềm Microsoft PowerPoint tạo một bài trình chiếu có chủ đề %s." % topic,
                "slides": ["Trang 1: " + p1, "Trang 2: " + p2, "Trang 3: " + p3],
                "tasks": ["Sử dụng máy tìm kiếm để tìm thông tin và hình ảnh, tạo ba trang trình chiếu theo gợi ý.",
                          "Trình bày bố cục đẹp, nội dung chính xác.",
                          "Lưu bài với họ, chữ lót, tên và lớp của em trong ổ đĩa E (Ví dụ: KTĐK-Nguyen Van An lop 4.1)."],
                "rubric": [{"t": "Tạo được 3 trang trình chiếu (trang 2 chèn được hình ảnh)", "d": 3}, {"t": "Gõ đúng chính tả, bố cục hợp lí", "d": 1}, {"t": "Lưu bài đúng tên, đúng ổ đĩa E", "d": 1}]}
    t, sub, au, body = POEMS[key]
    return {"app": "Microsoft Word", "intro": "Em hãy khởi động phần mềm Microsoft Word tạo văn bản có nội dung như sau:",
            "poem": {"title": t, "sub": sub, "author": au, "text": body},
            "tasks": ["Em nhập nội dung bài thơ “%s” có dấu tiếng Việt như trên." % t,
                      "Em hãy sử dụng máy tìm kiếm để tìm và chèn hình ảnh minh hoạ phù hợp.",
                      "Lưu bài với họ, chữ lót, tên và lớp của em trong ổ đĩa E (Ví dụ: KTĐK-Nguyen Van An lop 5.1)."],
            "rubric": [{"t": "Nhập đúng nội dung bài thơ có dấu tiếng Việt", "d": 3}, {"t": "Tìm và chèn hình ảnh phù hợp", "d": 1}, {"t": "Lưu bài đúng tên, đúng ổ đĩa E", "d": 1}]}

SETS = {3: (K3_D1, K3_D2), 4: (K4_D1, K4_D2), 5: (K5_D1, K5_D2)}

def build_level(k):
    qs, groups = {}, []
    per_de = []
    for d, data in enumerate(SETS[k], 1):
        assert len(data) == 10, (k, d)
        ids = []
        for i, item in enumerate(data, 1):
            q, opts, ans, exp = item[:4]
            assert ans in LET[:len(opts)], (k, d, i)
            qid = "hk1k%dd%dq%02d" % (k, d, i)
            rec = {"type": "single", "question": q, "options": opts, "correct": [opts[LET.index(ans)]], "explanation": exp,
                   "src": "Đề %d – Câu %d" % (d, i)}
            if len(item) > 4: rec["optImgs"] = item[4]
            qs[qid] = rec; ids.append(qid)
        per_de.append(ids)
        groups.append({"kind": "test", "title": "Đề %d – Kiểm tra cuối HK1" % d, "qids": ids, "fixed": True, "minutes": 35,
                       "exam": {"school": TRUONG, "year": NAM_HOC, "grade": k, "de": d,
                                "heading": "KIỂM TRA ĐỊNH KỲ CUỐI HỌC KỲ 1", "subject": "MÔN TIN HỌC – LỚP %d – ĐỀ %d" % (k, d),
                                "part1": "PHẦN I. TRẮC NGHIỆM (5 điểm)", "perQ": 0.5,
                                "part2": "PHẦN II. THỰC HÀNH (5 điểm)", "practice": practice(k, d)}})
    for d, ids in enumerate(per_de, 1):
        groups.append({"kind": "review", "title": "Ôn tập Đề %d" % d, "qids": ids, "minutes": 35})
    # ôn tổng hợp: bỏ câu trùng nội dung giữa 2 đề
    seen, mix = set(), []
    for ids in per_de:
        for i in ids:
            key = (qs[i]["question"], qs[i]["correct"][0])
            if key not in seen: seen.add(key); mix.append(i)
    groups.append({"kind": "review", "title": "Ôn tổng hợp cả 2 đề", "qids": mix, "minutes": 35})
    # luyện gõ (Thực hành) – chỉ khối 3 và 5 có bài thơ
    for d in (1, 2):
        key = "k%dd%d" % (k, d)
        if key in POEMS:
            t, sub, au, body = POEMS[key]
            qid = "hk1k%dd%dgo" % (k, d)
            qs[qid] = {"type": "typing", "question": "Gõ lại bài thơ “%s” (%s) có dấu tiếng Việt, xuống dòng đúng như mẫu." % (t, au),
                       "text": body, "title": t, "pass": 90,
                       "explanation": "Mẹo: đặt tay đúng hàng phím cơ sở, gõ chậm mà chắc. Khi làm bài thi thật, em gõ trong Microsoft Word và in đậm tựa bài."}
            groups.append({"kind": "lesson", "title": "Luyện gõ: %s (Đề %d)" % (t, d), "qids": [qid]})
    return {"name": "Đề KT cuối HK1 – Khối %d" % k, "questions": qs, "groups": groups}

def cls_key(c):
    return tuple(int(x) for x in c.split(".") if x.isdigit())

def roster_from_excel(folder):
    """Đọc mọi tệp .xlsx trong thư mục (kể cả thư mục con). CHỈ trả về {lớp: [họ tên]}."""
    import glob, openpyxl
    out = {}
    for f in sorted(glob.glob(os.path.join(folder, "**", "*.xlsx"), recursive=True)):
        if os.path.basename(f).startswith("~$"): continue
        rows = list(openpyxl.load_workbook(f, data_only=True).worksheets[0].iter_rows(values_only=True))
        title = next((str(r[0]) for r in rows if r and r[0] and "LỚP" in str(r[0]).upper()), os.path.basename(f))
        m = re.search(r"(\d)\s*\.+\s*(\d+)", title) or re.search(r"(\d)\s*\.+\s*(\d+)", os.path.basename(f))
        if not m: print("  Bỏ qua (không rõ lớp):", f); continue
        cls = "%s.%d" % (m.group(1), int(m.group(2)))
        h = next((i for i, r in enumerate(rows) if r and any(str(x or "").strip() == "Họ tên" for x in r)), None)
        if h is None: print("  Bỏ qua (không có cột Họ tên):", f); continue
        hd = [str(x or "").strip() for x in rows[h]]
        ci, si = hd.index("Họ tên"), (hd.index("Trạng thái") if "Trạng thái" in hd else None)
        names = [re.sub(r"\s+", " ", str(r[ci])).strip() for r in rows[h + 1:]
                 if len(r) > ci and r[ci] and not (si is not None and str(r[si] or "").strip().lower().startswith("chuyển đi"))]
        cnt = {n: names.count(n) for n in names}; k = {}; res = []
        for n in names:  # trùng tên trong lớp: thêm (1), (2)
            if cnt[n] > 1: k[n] = k.get(n, 0) + 1; res.append("%s (%d)" % (n, k[n]))
            else: res.append(n)
        out[cls] = res
    return out

def main():
    try: sys.stdout.reconfigure(encoding="utf-8")
    except Exception: pass
    roster = {}
    if os.path.exists(OUT):
        m = re.search(r"/\*ROSTER\*/(\{.*?\})/\*END\*/", open(OUT, encoding="utf-8").read(), re.S)
        roster = json.loads(m.group(1)) if m else {}
    for arg in sys.argv[1:]:
        if os.path.isdir(arg):
            new = roster_from_excel(arg)
            for c in sorted(new, key=cls_key):
                print("  Lớp %-5s %2d học sinh%s" % (c, len(new[c]), " (mới)" if c not in roster else ""))
            roster.update(new)
        else:
            roster = json.load(open(arg, encoding="utf-8"))
    roster = dict(sorted(roster.items(), key=lambda x: cls_key(x[0])))
    # bảo vệ: danh sách chỉ được có họ tên (chuỗi), không có số
    for c, names in roster.items():
        assert all(isinstance(n, str) and not re.search(r"\d{6,}", n) for n in names), c
    bank = {"version": "hk1-" + datetime.date.today().isoformat(),
            "levels": {"HK1_K%d" % k: build_level(k) for k in (3, 4, 5)}}
    js = ("/* Đề KTĐK cuối HK1 môn Tin học lớp 3–5 (%s) + danh sách học sinh (chỉ họ tên, lớp).\n"
          "   File được tạo bởi tools/build_de_hk1.py — sửa trong file đó rồi chạy lại. */\n"
          "window.DE_HK1=%s;\nwindow.DS_HOCSINH=/*ROSTER*/%s/*END*/;\n") % (
        TRUONG, json.dumps(bank, ensure_ascii=False, separators=(",", ":")),
        json.dumps(roster, ensure_ascii=False, separators=(",", ":")))
    open(OUT, "w", encoding="utf-8").write(js)
    n = sum(len(L["questions"]) for L in bank["levels"].values())
    print("Đã ghi", OUT, "-", n, "câu,", sum(len(v) for v in roster.values()), "học sinh,", len(roster), "lớp")

if __name__ == "__main__":
    main()
