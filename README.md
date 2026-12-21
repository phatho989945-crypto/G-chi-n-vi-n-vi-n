# Bot nghiên cứu đối thủ & trending → Telegram

Mỗi ngày 8h sáng (và thứ Hai hàng tuần), bot tự quét tin tức đối thủ, tin ngành, Google Trends và gửi báo cáo về Telegram. Chạy miễn phí trên GitHub Actions, không cần server.

## Bước 1 – Tạo bot Telegram
1. Mở Telegram, chat với **@BotFather** → gõ `/newbot` → đặt tên → nhận **TOKEN**.
2. Chat với bot vừa tạo 1 tin bất kỳ (hoặc thêm bot vào group và nhắn trong group).
3. Mở trình duyệt: `https://api.telegram.org/bot<TOKEN>/getUpdates` → tìm `"chat":{"id": ...}` → đó là **CHAT_ID** (group thì có dấu `-`).

## Bước 2 – Đưa code lên GitHub
1. Tạo repo **private** mới trên GitHub, upload toàn bộ file trong thư mục này (giữ nguyên `.github/workflows/report.yml`).
2. Vào **Settings → Secrets and variables → Actions → New repository secret**, thêm:
   - `TELEGRAM_BOT_TOKEN`
   - `TELEGRAM_CHAT_ID`
   - `ANTHROPIC_API_KEY` *(tuỳ chọn – có thì báo cáo được AI tóm tắt + gợi ý hành động, không có thì gửi dữ liệu thô)*

## Bước 3 – Tuỳ chỉnh & test
- Sửa `config.yaml`: ngành, danh sách đối thủ, từ khoá.
- Vào tab **Actions → Market report → Run workflow** để chạy thử ngay.

## Đổi giờ gửi
Sửa dòng `cron` trong `.github/workflows/report.yml` (giờ UTC, VN = UTC+7).

## Dữ liệu bot lấy
- Tin tức đối thủ & ngành (Google News)
- Chủ đề đang trending hôm nay (Google Trends)
- Mức quan tâm & truy vấn đang tăng theo từ khoá (Google Trends)

## Mở rộng sau này
Facebook Ads Library, TikTok trending, giá đối thủ... cần API/scraper riêng, có thể thêm thành hàm mới trong `bot.py`.
