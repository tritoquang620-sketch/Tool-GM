# ASN TOOL GM EXPORT - bản sửa lỗi Excel + icon màn hình

## Điểm đã sửa
- Đọc đúng `Item No.` là 9 số.
- Đọc đúng `Rev.` dạng `01-09`.
- Lấy đúng cột `Quantity`.
- Tách `Packing`, `Thùng Chẵn`, `PCS lẻ` từ `Packing Spec.` theo format `A*B+C`.
- Lấy đúng `Line No.` cuối dòng.
- Xuất Excel theo 3 sheet: `CPT`, `OP`, `GP`.
- Có `manifest.json` + `apple-mobile-web-app-capable` để thêm icon ra màn hình.
- Khi mở từ icon ngoài màn hình, app chạy ở chế độ standalone để ẩn thanh công cụ trình duyệt.

## Chạy local
```bash
pip install -r requirements.txt
uvicorn app.main:app --reload
```

## Deploy Render
- Build Command:
```bash
pip install -r requirements.txt
```
- Start Command:
```bash
uvicorn app.main:app --host 0.0.0.0 --port $PORT
```

## Lưu ý iPhone
Safari chỉ ẩn thanh công cụ hoàn toàn khi:
1. mở web bằng Safari
2. chọn **Share > Add to Home Screen**
3. mở app từ icon ngoài màn hình
