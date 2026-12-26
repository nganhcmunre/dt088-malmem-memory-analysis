# Ghi chú người nói: Phân tích bộ nhớ malware trên CIC-MalMem-2022

## Slide 1: Phân tích bộ nhớ malware trên CIC-MalMem-2022

Em chào thầy và các bạn. Em là Đinh Ngọc Kim Ngân. Đề tài của em là phân tích bộ nhớ malware trên bộ dữ liệu CIC-MalMem-2022. Em xây dựng mô hình phân loại Benign và Malware, điểm số rất cao, gần như tuyệt đối. Phần em muốn trình bày kỹ nhất là quá trình đi tìm xem điểm đó từ đâu ra.

## Slide 2: Malware né được sandbox, nhưng đang chạy thì phải nằm trong RAM

Antivirus so chữ ký nên dễ bỏ sót mẫu đã bị làm rối mã hoặc mẫu mới. Sandbox thì chạy thử tệp trong máy ảo, nhưng nhiều mẫu malware nhận ra mình đang ở trong máy ảo và nằm im. Phân tích bộ nhớ đi theo hướng khác: chụp lại toàn bộ RAM của máy rồi tìm dấu vết trong đó. Đồ án của em dùng CIC-MalMem-2022, là bộ dữ liệu đã trích sẵn đặc trưng từ các bản chụp như vậy.

## Slide 3: Mượn cách làm của bài báo nền, không mượn điểm số

Bài báo nền là của Vouvoutsis, Casino và Patsakis, đăng năm 2025 trên Computers and Security. Họ dùng symbolic execution để lần theo lời gọi API, và có 21,7% mẫu qua mặt được một sandbox thương mại. Bài báo này không dùng CIC-MalMem-2022. Em chỉ học cách làm: có baseline, có mô hình cải tiến, phải giải thích được và đánh giá bằng nhiều chỉ số. Vì khác dữ liệu và khác đặc trưng nên điểm của em cao hơn không có nghĩa là vượt bài báo.

## Slide 4: Điểm cao thì hỏi tiếp, đừng dừng lại

Mục tiêu đầu tiên là xây dựng và so sánh ba mô hình. Nhưng em đặt ra ba câu hỏi, câu sau quan trọng hơn câu trước. Một, baseline đơn giản đã đủ chưa. Hai, mô hình mạnh hơn thì hơn được bao nhiêu. Và ba, câu em dành nhiều thời gian nhất: đặc trưng quan trọng nhất có đáng tin không, hay chỉ là dấu vết của cách người ta tạo ra bộ dữ liệu.

## Slide 5: Hai lớp dữ liệu được tạo ra theo hai cách khác nhau

CIC-MalMem-2022 có 58.596 dòng, chia đều hai lớp, mỗi dòng là một bản chụp bộ nhớ rút thành 55 đặc trưng. Phía malware, tác giả chạy 2.916 mẫu trong máy ảo Windows 10, mỗi mẫu chụp 10 lần, cách nhau 15 giây. Phía benign thì ghi lại hoạt động bình thường của người dùng, rồi sinh thêm dòng bằng SMOTE cho đủ số. Bài báo gốc không nói có bao nhiêu dòng benign là bản chụp thật. Chi tiết này sẽ quan trọng ở phần sau.

## Slide 6: Gần 29 nghìn dòng malware chỉ đến từ 2.887 mẫu, nên phải gom rồi mới chia

Đây là vấn đề lớn nhất em gặp khi làm sạch dữ liệu. Nhìn tên tệp thì thấy gần 29 nghìn dòng malware thực ra chỉ đến từ 2.887 mẫu, mỗi mẫu khoảng 10 bản chụp gần giống hệt nhau. Nếu chia ngẫu nhiên, cùng một mẫu sẽ nằm ở cả train lẫn test, mô hình chỉ cần nhớ mặt. Em gom theo mẫu rồi mới chia. Ngoài ra em bỏ 569 dòng trùng và 3 cột chỉ có một giá trị. Riêng phía benign không có mã mẫu, lại có dòng SMOTE, nên rò rỉ ở phía này em không chặn hết được.

## Slide 7: Ba mô hình, chung một cách chia 10 fold

Em dùng StratifiedGroupKFold với 10 fold và seed cố định là 42. Mỗi hàng trong hình là một lượt: chín phần để huấn luyện, một phần để kiểm tra. Các bản chụp trong cùng một nhóm luôn đi với nhau. Ba mô hình là Logistic Regression làm baseline, Random Forest với 300 cây và LightGBM với 400 cây. Điểm báo cáo là trung bình cả 10 lượt, em không chọn lượt đẹp nhất. Cuối kỳ em làm thêm demo, leave-one-family-out, bootstrap và kiểm tra độ nhạy.

## Slide 8: Mô hình đơn giản nhất cũng gần tuyệt đối. Bài toán dễ, hay mô hình giỏi?

Kết quả chính. Logistic Regression không tinh chỉnh gì đã đạt macro-F1 0,9988. Random Forest và LightGBM đều đạt 0,9998. Khác biệt rõ hơn ở tỉ lệ báo nhầm: FPR của baseline là 0,089%, tức khoảng 89 dòng trên 100.000 dòng benign, Random Forest là 0,017%, LightGBM còn 0,010%. Phát hiện malware ngoài thực tế khó hơn thế nhiều, nên khi mô hình đơn giản nhất cũng gần tuyệt đối thì em nghi ngờ bộ dữ liệu trước.

## Slide 9: Mô hình nhìn vào số dịch vụ của cả máy, không phải một tiến trình khả nghi

Em dùng SHAP để xem LightGBM dựa vào đâu. Đứng đầu là svcscan.nservices, tức tổng số dịch vụ đang có trên máy, gấp 3,7 lần đặc trưng thứ hai. Các vị trí tiếp theo cũng là số đếm của cả máy. Ba thanh màu hồng thuộc nhóm malfind và ldrmodules, vốn là dấu hiệu quen thuộc của malware, lại nằm cuối bảng. Chưa hết, chúng còn ngược chiều: trung vị số module ẩn ở máy benign là 74, ở máy malware chỉ 46. Thứ hạng khá ổn định giữa 5 fold, Spearman trung bình 0,888.

## Slide 10: Chỉ một ngưỡng đã tách được gần hết hai lớp

Đây là phát hiện quan trọng nhất của em. Trục ngang là số dịch vụ trên máy. 93% dòng malware có đúng 389 dịch vụ, còn phần lớn benign có 392 hoặc 395. Em thử một mô hình chỉ có đúng một ngưỡng: dưới 390,5 thì đoán malware, trên thì đoán benign. Macro-F1 đạt 0,9964. Bỏ hẳn nhóm đặc trưng svcscan thì LightGBM vẫn đạt 0,9997, vì nhiều số đếm khác cũng lệch theo hai lớp. Nghĩa là bộ dữ liệu này quá dễ.

## Slide 11: Demo đoán đúng, nhưng lý do đưa ra toàn là về cái máy

Đây là kết quả chạy thật của chương trình demo, mất khoảng 10 đến 15 giây. Em lấy một mẫu thuộc họ Ransomware-Ako, mô hình đoán đúng là Malware. Nhưng hãy nhìn năm lý do: 389 dịch vụ, trung bình 208,5 handle mỗi tiến trình, 116 dịch vụ dùng chung, 86 callback, 24 dịch vụ dạng tiến trình. Không có lý do nào nói về việc mã hoá tệp, trong khi đây là ransomware.

## Slide 12: Gặp họ malware lạ, mô hình chỉ trượt khi máy trông giống benign

Leave-one-family-out nghĩa là giấu hẳn một họ malware khỏi lúc huấn luyện, rồi kiểm tra trên đúng họ đó, lặp lại cho cả 15 họ. LightGBM phát hiện đủ 100% ở 13 họ, recall trung bình 0,9980. Nó chỉ bỏ sót 69 dòng, mỗi con trong hình là một dòng. Và cả 69 dòng đều có đúng 392 dịch vụ và 222 driver, là con số thường gặp ở máy benign. Tức là mô hình nhận ra trạng thái của máy, chứ chưa chắc nhận ra malware.

## Slide 13: Mô hình mạnh hơn có hơn thật, nhưng chỉ hơn khoảng 0,001

Để so sánh ba mô hình cho chặt, em lấy mẫu lại 10 kết quả theo fold 10.000 lần và tính khoảng tin cậy 95% của phần chênh lệch. Thanh phía trên vẽ đúng tỉ lệ: cả thanh là điểm 1, còn phần LightGBM hơn baseline chỉ mảnh bằng vạch đỏ. Phóng to ra thì thấy Random Forest và LightGBM đều hơn baseline một cách có ý nghĩa, vì khoảng tin cậy không chạm số 0. Giữa hai mô hình này với nhau thì chưa phân thắng bại. Bootstrap chỉ dựa trên 10 fold nên đây là ước lượng gần đúng.

## Slide 14: Khó nhất là tìm ra vì sao điểm lại đẹp như vậy

Khó khăn lớn nhất không phải là chạy mô hình, mà là cả ba đều gần tuyệt đối nên khó so sánh, em phải làm thêm nhiều kiểm tra mới thấy vấn đề. Tài liệu về cách tạo dữ liệu cũng thiếu chi tiết, nhất là phía benign. Về kế hoạch, việc quan trọng nhất là thử mô hình trên một bộ dữ liệu bộ nhớ khác. Sau đó em muốn bỏ các số đếm của cả máy, phân loại theo từng họ, và làm demo thành trang web.

## Slide 15: 0,9998 là điểm trên bộ dữ liệu này, chưa phải khả năng bắt malware ngoài thực tế

Em xin kết lại bằng ba câu trả lời. Một, trên bộ dữ liệu này baseline đã đủ, thậm chí một ngưỡng cũng đạt 0,9964. Hai, mô hình mạnh hơn chỉ hơn khoảng 0,001, có ý nghĩa thống kê nhưng nhỏ. Ba, đặc trưng quan trọng nhất phản ánh trạng thái của máy lúc chụp, chưa có bằng chứng mô hình học được hành vi của malware. CIC-MalMem-2022 vẫn tốt để học quy trình, miễn là đừng đọc quá điểm số. Em cảm ơn thầy cô và các bạn đã theo dõi.
