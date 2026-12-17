# Cổng AI cho app Khảo Sát Thực Địa GPS

Giữ khóa API thật ở phía máy chủ. Người dùng app chỉ cần **một mật khẩu chung**,
không ai phải tự mua khóa, và khóa thật không bao giờ lọt lên GitHub.

## Cách dựng: dùng dòng lệnh (khuyên dùng)

Dashboard Cloudflare cuối 2026 đã bỏ nút tạo Worker trống, mọi lựa chọn trên đó
đều gắn với Git. Đường dòng lệnh nhanh và chắc hơn.

Mở terminal ngay trong thư mục này (`D:\gps-field-survey\worker`) rồi chạy lần lượt:

```bash
npx wrangler login      # mở trình duyệt, bấm Allow
npx wrangler deploy     # đẩy worker lên, in ra địa chỉ workers.dev
```

Deploy xong nó in địa chỉ dạng `https://gps-survey-ai.<tên>.workers.dev`. Ghi lại.

Tiếp theo đặt hai bí mật. Giá trị gõ vào sẽ không hiện trên màn hình:

```bash
npx wrangler secret put UPSTREAM_KEY   # dán khóa sk-... thật của ShopAIKey
npx wrangler secret put APP_PASS       # đặt mật khẩu chung, vd khaosat2026
```

Kiểm tra: mở `https://<địa chỉ worker>/health`, thấy `{"ok":true,"ready":true}` là xong.

## Cách dựng: nối thẳng với repo GitHub

Cũng được, vì repo này đã nằm trên GitHub.

1. Dashboard > **Workers & Pages** > **Create application** > chọn **GitHub**.
2. Chọn repo `gps-field-survey`.
3. Ở phần cấu hình, đặt **root directory** là `worker` (bắt buộc, vì cấu hình nằm
   trong thư mục con). Tên Worker trên dashboard phải đúng là `gps-survey-ai`,
   khớp với `name` trong `wrangler.jsonc`, nếu lệch thì build hỏng.
4. **Save and Deploy**.
5. Vào Worker vừa tạo > **Settings** > **Variables and Secrets** > **Add**,
   chọn kiểu **Secret**, thêm `UPSTREAM_KEY` và `APP_PASS`, rồi bấm **Deploy**.

## Nối app với cổng

Mở app khảo sát, bấm **🔑 Bật AI**:

- Nhà cung cấp: **Cổng riêng Cloudflare**
- Địa chỉ máy chủ: địa chỉ `workers.dev` vừa có
- Model: `gemini-3-flash-preview`
- Mật khẩu chung: giá trị `APP_PASS`
- Bấm **🔎 Gọi thử**, thấy ✅ là xong, bấm **💾 Lưu**.

Từ đây phát mật khẩu chung cho anh em đi khảo sát là họ dùng được ngay.

## Những chốt chặn đã có sẵn trong worker

- Sai mật khẩu chung thì trả 401, không đụng tới khóa thật.
- Chỉ cho gọi model nằm trong `ALLOWED_MODELS`, tránh ai đó gọi model đắt tiền.
- Chặn body trên 8 MB, tức chặn người ta đẩy file lớn để đốt tiền.
- Chỉ mở đúng đường `/v1beta/models/<model>:generateContent`, không phải proxy mở.
- Muốn siết thêm: sửa `ALLOWED_ORIGIN` thành `https://aquaphong1105.github.io` rồi
  deploy lại, để chỉ trang đó gọi được. Lưu ý khi đó bản mở bằng `file:///D:/...`
  sẽ không gọi được nữa.

## Chi phí

Workers gói free: 100.000 lượt gọi mỗi ngày. Tiền AI vẫn trừ vào tài khoản ShopAIKey
theo mức 32 token mỗi giây ghi âm.

## Đổi mật khẩu chung

```bash
npx wrangler secret put APP_PASS
```

Mọi máy đang dùng mật khẩu cũ sẽ báo lỗi 401 và phải nhập lại mật khẩu mới.
