# 薪資單批處理工具 (salary)

管理員工清單、批量重新命名 PDF 薪資單、批次寄送薪資單郵件。

## 介面(四個分頁)

1. **員工設定** — 員工清單管理(編號 / 姓名 / 英文名 / Email)
   - 可從 **xlsx / csv / json** 匯入,或下載 Excel 範本
2. **批量重命名** — 掃描 PDF 資料夾,依員工編號比對,套用前綴重新命名
   - 例:`薪資單_202404` → `薪資單_202404_E001_王小明.pdf`
3. **發送郵件** — 掃描已命名的 PDF,比對員工,批次寄送薪資單(自動帶附件)
4. **郵件設定** — SMTP 伺服器、寄件帳號、郵件主旨 / 內容範本
   - 「設定檔轉移」可匯出 / 匯入整份郵件設定

## 結構

```
salary/
├── app.py            # 主程式(Tkinter UI + 寄信邏輯)
├── main_frame.py     # 供 MyTools Launcher 嵌入載入的入口
├── build.bat         # PyInstaller 打包
├── requirements.txt  # 依賴:openpyxl
└── PROJECT_PLAN.md   # 開發規劃
```

## 資料存放

- 員工清單 / 郵件設定存在使用者家目錄(`.salary_tool_employees.json`、
  `.salary_tool_settings.json`),工具更新不會被清掉。
- 郵件密碼以明碼存在設定檔,匯出設定檔時請妥善保管。

## 執行方式

**透過 MyTools Launcher**(建議):在 launcher 工具清單安裝後直接開啟。

**獨立執行**:
```powershell
pip install -r requirements.txt
python app.py
```

需要 Python 3.8+(內建 tkinter)。

## Gmail 寄信設定

1. Google 帳戶 → 安全性 → 開啟兩步驟驗證
2. 建立「應用程式密碼」(16 碼),填入「郵件設定」的郵件密碼欄(非 Google 帳號密碼)
3. SMTP 伺服器 `smtp.gmail.com`,埠 `587`
