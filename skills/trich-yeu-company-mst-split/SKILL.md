---
name: trich-yeu-company-mst-split
description: >-
  Tách cột "Trích yếu" (văn bản tự do) trong các file báo cáo Excel (.xlsx) thành 2 cột
  "Tên công ty" và "Mã số thuế" (MST 10 số), theo framework SIPOC và cổng đối chiếu số liệu.
  Kích hoạt khi chị Ngân yêu cầu tách/trích xuất tên công ty, MST từ cột trích yếu, tóm tắt văn bản,
  hoặc xử lý các file "BAO CAO ..." Period Kiểm tra/Thanh tra — kể cả khi không nói rõ "tách cột".
---

# Tách cột Trích yếu → Tên công ty + Mã số thuế (SIPOC)

Kỹ năng tái sử dụng cho mọi file báo cáo Excel có cột **Trích yếu** chứa tên công ty và MST viết tự do
(ví dụ giả lập: `Kiểm tra thuế tại Công Ty TNHH ALPHA Việt Nam, MST: 0300000001`).

## 1. SIPOC

| Khâu | Nội dung |
|---|---|
| **Suppliers** | Cán bộ Phòng Kiểm tra soạn báo cáo; hệ thống TMS/sổ theo dõi công văn xuất file `.xlsx` cho chị Ngân. |
| **Inputs** | File `.xlsx` gốc (read-only tuyệt đối); cột "Trích yếu" văn bản tự do, có thể xuống dòng, sai chính tả, MST với nhiều cách viết (`MST:`, `mã số thuế`, `- MST`, số liền sau tên). |
| **Process** | (1) Inspect cấu trúc → (2) Chuẩn hóa bỏ dấu NFD + index-map → (3) Trích MST → (4) Trích tên công ty → (5) Nối 2 cột mới bên phải → (6) Cổng đối chiếu → (7) Xuất `output/` + timestamp. |
| **Outputs** | File `.xlsx` mới `<tên>_TachTrichYeu_<YYYYMMDD_HHMMSS>.xlsx`; bảng thống kê tỷ lệ trích xuất; cảnh báo dòng trống/sai chính tả gốc. |
| **Customers** | Chị Ngân & Đoàn Kiểm tra (theo dõi, đối chiếu MST); các skill hạ nguồn `nha-thau-tax-audit`, `tax-qhns-reconciliation`; GitHub "Bộ Não Thứ 2". |

## 2. Cách chạy

```bat
"C:\Users\Admin\AppData\Local\Programs\Python\Python312\python.exe" -I "<skill>\scripts\split_trich_yeu.py" "<file_goc.xlsx>" [ten_sheet] [thu_muc_output]
```

- Auto-detect sheet + cột "Trích yếu" (so khớp bỏ dấu, quét 5 dòng đầu).
- Mặc định xuất ra `<thư_mục_chứa_file_goc>\output\`; không bao giờ ghi đè file gốc.
- 2 cột mới luôn **nối tiếp bên phải** `ws.max_column` (bảo toàn 100% cột/dòng cũ).

## 3. Logic trích xuất (đã kiểm chứng trên 23 dòng thực tế)

- **Chuẩn hóa dấu:** NFD + loại dấu tổ hợp, giữ **index-map** về vị trí ký tự gốc để cắt chuỗi gốc nguyên văn (file có thể NFC/NFD lẫn lộn).
- **MST:** ưu tiên `\d{10}` nằm sau từ khóa `mst` / `ma so thue` (bỏ dấu, `\D{0,15}?`); fallback `\d{10}` độc lập. Mọi nhánh regex PHẢI có capture group.
- **Tên công ty:** điểm bắt đầu `cty\b|cong\s*ty\b|cong\s*t\b` (tránh khớp nhầm "công nghệ"); điểm dừng gần nhất trong `\n`, `;`, từ khóa MST, số 10 chữ số; strip dấu câu thừa hai đầu.
- **Trung thực dữ liệu gốc:** giữ nguyên typo của bản gốc (VD `TNHh`, `Công t  TNHH`), KHÔNG tự sửa — chỉ nêu trong báo cáo.

## 4. Xử lý ngoại lệ (bài học bắt buộc)

| Ngoại lệ | Cách xử |
|---|---|
| `UnicodeEncodeError cp1252` khi in tiếng Việt | Cờ `-I` bỏ qua `PYTHONIOENCODING` → dùng `sys.stdout.reconfigure(encoding='utf-8')` trong script. |
| Dòng không có công ty/MST (VD "Về gia hạn thời gian kiểm tra") | Để trống 2 cột, đếm vào stats, liệt kê số dòng trong báo cáo — không đoán bừa. |
| Sai chính tả tên/MST trong trích yếu | Trích nguyên văn, gắn cảnh báo; chị Ngân quyết định chuẩn hóa. |
| Lỗi cùng nguyên nhân ≥ 2 lần | Dừng ngay, inspect lại dữ liệu đầu vào, báo rõ nguyên nhân (max 2 retries). |
| File có công thức/format | Load `openpyxl` KHÔNG `data_only`; copy style tiêu đề từ ô header hiện có. |

## 5. Cổng đối chiếu (bắt buộc trước khi giao)

1. `max_column` đầu ra = đầu vào + 2; số dòng không đổi.
2. So từng ô 7 cột (hoặc N cột) cũ trước/sau: **0 ô chênh lệch**.
3. Tỷ lệ trích xuất in ra terminal (tên/MST trên tổng dòng) + tối đa 20 dòng mẫu.
4. MST phải đúng 10 chữ số; dòng trống phải được giải thích.

## 6. Đồng bộ

Sau khi test PASS: nhân bản nguyên thư mục skill sang
`C:\Users\Admin\.gemini\antigravity\scratch\<repo>\skills\<tên_skill>\` kèm README.md,
commit & push theo skill `github-second-brain-sync` (tài khoản `ngantnvn-XINH`).
Không đưa dữ liệu khách hàng thật (file `.xlsx` kết quả) lên GitHub — chỉ mã nguồn skill.