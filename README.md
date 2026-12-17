# Trò chơi lớp học — PowerPoint Online Add-in (Office 365 macOS / Windows / Web)

Add-in Office.js giúp giáo viên tạo nhanh **10 trò chơi tương tác PowerPoint** (xuất slide `.pptx` chuẩn có hiệu ứng & bấm chọn, **không cần macro**, mở trên mọi máy không có mạng vẫn chơi bình thường).

- **Trang web / Dùng trực tiếp trên trình duyệt:** https://binhsphoa2026.github.io/trochoipowerpoint-addin/
- **Tệp manifest.xml:** https://binhsphoa2026.github.io/trochoipowerpoint-addin/manifest.xml

## Cài đặt siêu nhanh trên Office 365 macOS (1 dòng lệnh)

Mở **Terminal** trên Mac và dán lệnh sau rồi nhấn **Enter**:

```bash
mkdir -p ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef && curl -sL https://binhsphoa2026.github.io/trochoipowerpoint-addin/manifest.xml -o ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/trochoipowerpoint-manifest.xml
```

Sau đó mở **PowerPoint** → thẻ **Home** (hoặc **Insert > Add-ins > My Add-ins**) → bấm **Trò chơi lớp học** → chọn trò chơi → bấm **✨ Chèn vào bài giảng**!

## Cài trên PowerPoint Web (Office.com)

1. Tải tệp `manifest.xml` tại https://binhsphoa2026.github.io/trochoipowerpoint-addin/manifest.xml
2. Mở PowerPoint trên web → **Home > Add-ins > More Add-ins > My Add-ins > Upload My Add-in** → chọn `manifest.xml`.

## 10 trò chơi có sẵn (phiên bản 1.0)
1. **Trắc nghiệm loại trừ** (A, B, C, D — bấm sai tự mờ đi, bấm đúng sáng xanh + giải thích)
2. **Đúng hay Sai**
3. **Hộp quà bí mật** (bảng hộp quà liên kết tới câu hỏi + nút Quay lại)
4. **Bảng ô điểm (Jeopardy)**
5. **Lật thẻ trí nhớ** (bấm để lật mở / úp lại)
6. **Ô chữ hàng ngang** (bấm số hàng để mở chữ cái)
7. **Mảnh ghép bí ẩn** (hỗ trợ tải ảnh bí ẩn từ máy tính)
8. **Hái quả**
9. **Thẻ ghi nhớ (Flashcards)**
10. **Hai thật một giả**
