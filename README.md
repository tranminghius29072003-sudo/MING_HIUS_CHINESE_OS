# MING HIUS CHINESE LEARNING OS — GitHub Pages PWA

## 3 bước đưa lên GitHub Pages (miễn phí, mất hẳn thanh banner Google & không lỗi đa tài khoản Gmail)

1. Vào [github.com/new](https://github.com/new) → đặt tên repo (vd: `ming-hius-chinese-os`), chọn **Public** → bấm **Create repository**.
2. Bấm **uploading an existing file** → kéo thả 4 file sau vào repo rồi bấm **Commit changes**:
   - `index.html`
   - `manifest.json`
   - `icon.svg`
   - `sw.js`
3. Vào tab **Settings** → **Pages** (cột trái) → mục **Branch** chọn `main` / `/ (root)` → bấm **Save**. Chờ ~60 giây là có link web app chính thức dạng:
   `https://<ten-github-cua-ban>.github.io/ming-hius-chinese-os/`

## Bật đồng bộ 2 chiều với Google Sheet & Calendar (tùy chọn)
1. Trong dự án Google Apps Script, cập nhật `Code.gs` bằng file `Code.gs` trong gói này (đã thêm `doPost`) → **Deploy → Manage deployments → Edit → New version** (nhớ để quyền **Who has access: Anyone**).
2. Mở link GitHub Pages của bạn → vào mục **Workspace** → dán link `/exec` của Apps Script vào ô **Kết nối 2 chiều từ GitHub Pages** → bấm **Lưu & Đồng bộ Sheet**.
3. Trên điện thoại/Chrome: bấm **Cài đặt ứng dụng / Thêm vào màn hình chính** để dùng full-screen như app thật!
