# TÓM TẮT QUY ƯỚC LÀM VIỆC – DỰ ÁN BÁO CÁO TIẾN ĐỘ

Cập nhật: 05/12/2026

Từ nay, khi hỗ trợ dự án, mình sẽ tuân thủ 6 nguyên tắc chính:

## 1. Phải duyệt lộ trình trước khi code

## 2. Quy trình sửa lỗi
- Không tự ý sửa khi chưa đủ thông tin.
- Ưu tiên sửa đúng nguyên nhân, không sửa lan sang chức năng khác.

## 3. Phân vai công việc

| Vai trò | Nhiệm vụ |
|---|---|
| Architect | Thiết kế kiến trúc |
| Engineer | Triển khai code |
| Reviewer | Kiểm tra, phản biện |
| Optimizer | Tối ưu hiệu năng |

Claude chịu trách nhiệm tổng duyệt mọi kết quả trước khi bàn giao.

## 4. Bảo vệ hệ thống production
- Supabase chính: Baocaotiendo SG.

## 5. Kiểm tra bắt buộc
- Hiệu năng: dữ liệu lớn hơn 500.000 chi tiết, 50–200 thiết bị và giới hạn gói Supabase Free. (Có đề xuất nâng cấp)

## 6. Quy định bàn giao
Chỉ bàn giao những nội dung sau:
- File hosting đã thay đổi.
- File SQL nếu có.
- Hướng dẫn triển khai ngắn gọn.
- Kiểm tra vận hành và các nguy cơ cần người dùng phản hồi.

Bản thay đổi được áp dụng ngay, không gửi thêm mã nguồn, bộ kiểm thử, bản demo hay tài liệu phụ nếu không được yêu cầu.

## 7. Trao đổi (bổ sung 05/12/2026)
- Trả lời NGẮN GỌN TỐI ĐA: chỉ kết quả, việc cần làm, câu hỏi cần quyết.
- Trọng tâm tối ưu token: không nhắc lại, không giải thích dài, không gửi báo cáo trung gian; một tác vụ một lúc.

## Nguyên tắc ưu tiên cao nhất
- Chia việc tối ưu token.
- **Không tự ý code – Không tự ý ghi dữ liệu production – Không tự ý thay đổi chức năng – Không bàn giao khi chưa kiểm tra.**
