# 原價屋 × 欣亞 限時下殺比價網站（GitHub Pages，免費）

## 部署步驟（約 10 分鐘）
1. 在 GitHub 建立新 repository（公開 repo 才能使用免費的 GitHub Pages）。
2. 把本資料夾的檔案全部上傳，**包含隱藏資料夾 `.github/workflows/update.yml`**：
   - flash_sale_all.py、build_site.py、requirements.txt、README.md
   - .github/workflows/update.yml
3. Repo → Settings → Pages → **Build and deployment → Source 選「GitHub Actions」**。
4. Repo → Actions → 選 `update-flash-sale` → **Run workflow**（第一次手動執行）。
5. 完成後網址為 `https://<你的帳號>.github.io/<repo名稱>/`，之後每 6 小時自動更新。

## 本機預覽
    pip install -r requirements.txt
    python build_site.py                 # 抓取並產生 docs/
    python build_site.py --no-deep       # 欣亞只抓限時下殺（較快）
    python build_site.py --from-excel 原價屋.xlsx 欣亞.xlsx   # 不上網預覽
然後用瀏覽器開啟 docs/index.html。

## 注意
- 任一家店抓到 0 筆時，程式會中止，網站維持上一次的內容。
- 公開 repo 若 60 天沒有任何活動，GitHub 會自動停用排程，需到 Actions 頁面重新啟用。
- 排程頻率在 `.github/workflows/update.yml` 的 cron 修改；請勿設太頻繁，對店家網站友善。
- GitHub 的機房 IP 可能被店家擋下；若 Actions 失敗，請看執行紀錄的錯誤訊息。
