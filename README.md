# trich-yeu-company-mst-split

Skill ZCode/Gemini: tách cột **Trích yếu** (văn bản tự do) trong file báo cáo Excel thành 2 cột
**Tên công ty** + **Mã số thuế** (MST 10 số), theo framework **SIPOC** kèm cổng đối chiếu số liệu.

## Cấu trúc

```
trich-yeu-company-mst-split/
├── README.md
├── .gitignore
└── skills/
    └── trich-yeu-company-mst-split/
        ├── SKILL.md                    # quy trình SIPOC + xử lý ngoại lệ
        └── scripts/
            └── split_trich_yeu.py      # script tách cột (tham số hóa)
```

## Cách chạy

```bat
"C:\Users\Admin\AppData\Local\Programs\Python\Python312\python.exe" -I skills\trich-yeu-company-mst-split\scripts\split_trich_yeu.py "<file_goc.xlsx>" [ten_sheet] [thu_muc_output]
```

- Auto-detect sheet và cột "Trích yếu" (so khớp bỏ dấu).
- Không sửa file gốc; xuất `<tên>_TachTrichYeu_<YYYYMMDD_HHMMSS>.xlsx` vào `output/`.
- 2 cột mới nối tiếp bên phải; cổng đối chiếu in kết quả ra terminal trước khi giao.

## Yêu cầu

- Python 3.12 + `openpyxl` (`pip install openpyxl`).

## Lưu ý bảo mật

Repo chỉ chứa mã nguồn skill — **tuyệt đối không commit** file `.xlsx` dữ liệu khách hàng thật
(đã loại trừ trong `.gitignore`). Mọi ví dụ trong tài liệu đều là dữ liệu giả lập.