# Cổng AI cho app Khảo Sát Thực Địa GPS

Giữ khóa API thật ở phía máy chủ. Người dùng app chỉ cần **một mật khẩu chung**,
không ai phải tự mua khóa, và khóa thật không bao giờ lọt lên GitHub.

## Cách dựng nhanh nhất (không cần cài gì, làm trên trình duyệt)

1. Vào `dash.cloudflare.com`, đăng ký tài khoản miễn phí.
2. Menu trái chọn **Workers & Pages** > **Create** > **Workers** > **Create Worker**.
3. Đặt tên `gps-survey-ai` rồi **Deploy** (kệ code mẫu).
4. Bấm **Edit code**, xóa sạch, dán toàn bộ nội dung file `worker.js` trong thư mục này, bấm **Deploy**.
5. Quay ra, vào tab **Settings** > **Variables and Secrets**, thêm:

   | Tên | Kiểu | Giá trị |
   |---|---|---|
   | `UPSTREAM_KEY` | Secret | khóa `sk-...` thật của ShopAIKey |
   | `APP_PASS` | Secret | mật khẩu chung tự đặt, ví dụ `khaosat2026` |
   | `UPSTREAM_BASE` | Text | `https://api.shopaikey.com` |
   | `ALLOWED_MODELS` | Text | `gemini-2.5-flash,gemini-3-flash-preview` |

   Bấm **Deploy** lại sau khi thêm.
6. Copy địa chỉ Worker, dạng `https://gps-survey-ai.<tên>.workers.dev`.
7. Mở **app khảo sát**, bấm **🔑 Bật AI**:
   - Nhà cung cấp: **Cổng riêng Cloudflare**
   - Địa chỉ máy chủ: địa chỉ Worker vừa copy
   - Model: `gemini-2.5-flash`
   - Mật khẩu chung: giá trị `APP_PASS`
   - Bấm **🔎 Gọi thử**, thấy ✅ là xong, bấm **💾 Lưu**.

Từ đây phát mật khẩu chung cho anh em đi khảo sát là họ dùng được ngay.

## Cách dựng bằng dòng lệnh

```bash
cd worker
npx wrangler login
npx wrangler secret put APP_PASS
npx wrangler secret put UPSTREAM_KEY
npx wrangler deploy
```

## Kiểm tra cổng còn sống

Mở `https://<worker>.workers.dev/health` trên trình duyệt.
Trả về `{"ok":true,"ready":true}` là đã đặt đủ hai secret.

## Những chốt chặn đã có sẵn trong worker

- Sai mật khẩu chung thì trả 401, không đụng tới khóa thật.
- Chỉ cho gọi model nằm trong `ALLOWED_MODELS`, tránh ai đó gọi model đắt tiền.
- Chặn body trên 8 MB, tức chặn người ta đẩy file lớn để đốt tiền.
- Chỉ mở đúng đường `/v1beta/models/<model>:generateContent`, không phải proxy mở.
- Muốn siết thêm: đặt `ALLOWED_ORIGIN = https://aquaphong1105.github.io` để chỉ trang đó gọi được.
  Lưu ý khi đó bản mở bằng `file:///D:/...` sẽ không gọi được nữa.

## Chi phí

Workers gói free: 100.000 lượt gọi mỗi ngày. Tiền AI vẫn trừ vào tài khoản ShopAIKey
theo mức 32 token mỗi giây ghi âm.

## Đổi mật khẩu chung

Vào Settings > Variables and Secrets, sửa `APP_PASS`, Deploy lại.
Mọi máy đang dùng mật khẩu cũ sẽ báo lỗi 401 và phải nhập lại mật khẩu mới.
