# 薪資單批處理工具 - 項目文件

## 項目概述

一個給 HR 使用的桌面 GUI 工具，用於：
1. **員工資料管理**：維護員工編號、姓名、英文名、Email 清單
2. **批量重命名**：掃描 PDF 資料夾，依員工清單自動比對並重命名
3. **批量發送郵件**：將重命名後的 PDF 自動寄送給對應員工

---

## 專案結構

```
salary/
├── app.py                # 主程式（GUI + 所有邏輯，單一檔案）
├── requirements.txt      # 執行時依賴（openpyxl）
├── build.bat             # 一鍵打包成 .exe 的腳本
├── settings.json         # 郵件設定（執行後自動產生）
├── employees.json        # 員工清單（執行後自動產生）
├── PROJECT_PLAN.md       # 本文件
└── dist/
    └── 薪資單批處理工具.exe   # 打包後的執行檔
```

---

## 功能說明

### 分頁一：員工設定

| 功能 | 說明 |
|------|------|
| 新增員工 | 彈出對話框，填入員工編號、姓名、英文名、Email |
| 編輯員工 | 選取後編輯，雙擊列也可快速開啟 |
| 刪除員工 | 選取後刪除，需確認 |
| 從 Excel 匯入 | 批量匯入（欄位：員工編號、姓名、英文名、Email） |
| 下載 Excel 範本 | 產生標準格式的範本 |
| 自動儲存 | 新增、編輯、刪除、匯入後立即寫入 `employees.json` |

### 分頁二：批量重命名

**新檔名格式：** `{前綴文字}_{員工編號}_{姓名}.pdf`

例：前綴輸入 `薪資單_202404` → `薪資單_202404_E001_王小明.pdf`

**比對規則（原始檔名）：**
- 以員工編號開頭（`E001.pdf`）
- 以員工編號 + 英文名開頭（`E001JohnWang.pdf`）
- 以員工編號 + 分隔符號開頭（`E001_xxx.pdf`）

未匹配的檔案以橘色標示，不會被處理。

操作步驟：
1. 輸入前綴文字
2. 選擇來源 PDF 資料夾
3. 選擇輸出資料夾
4. 按「掃描並預覽」確認對照結果
5. 按「執行重命名」（複製並重命名，不刪除原檔）

### 分頁三：發送郵件

從已重命名的 PDF 資料夾掃描，依員工編號與姓名反向比對員工清單，自動帶入 Email 地址。

操作步驟：
1. 選擇 PDF 資料夾（或點「使用重命名輸出資料夾」自動填入）
2. 按「掃描並預覽」確認發送清單
3. 按「開始發送郵件」

### 分頁四：郵件設定

- SMTP 伺服器、埠、寄件者帳號、密碼（存於 `settings.json`）
- 郵件主旨與內文範本，支援變數：`{姓名}`、`{year}`、`{month}`
- 測試 SMTP 連線按鈕

---

## 技術架構

| 項目 | 內容 |
|------|------|
| 開發語言 | Python 3.8+ |
| GUI 框架 | tkinter + ttk（內建，無需額外安裝） |
| Excel 讀寫 | openpyxl >= 3.1.0 |
| 郵件發送 | smtplib + ssl（內建） |
| 設定存儲 | JSON 檔案（`settings.json`、`employees.json`） |
| 打包工具 | PyInstaller 6.x（`--onefile --windowed`） |

---

## 使用流程

### 開發環境執行

```bash
pip install openpyxl
py app.py
```

### 打包成 .exe

```bash
# 雙擊執行 build.bat，或：
py -m PyInstaller --onefile --windowed --name "薪資單批處理工具" ^
    --hidden-import=openpyxl ^
    --hidden-import=openpyxl.styles ^
    --hidden-import=openpyxl.cell._writer ^
    --clean app.py
```

打包完成後，執行檔位於 `dist\薪資單批處理工具.exe`（約 12 MB）。

### 給同事使用

只需複製 `dist\薪資單批處理工具.exe` 單一檔案，對方不需安裝 Python 或任何套件。  
`settings.json` 與 `employees.json` 會自動建立在 .exe 同一個資料夾。

---

## Gmail 設定說明

Gmail 不允許直接使用帳號密碼，需改用「應用程式密碼」：

1. 前往 Google 帳戶 → 安全性 → 開啟兩步驟驗證
2. 搜尋「應用程式密碼」→ 建立，取得 16 碼密碼
3. 將 16 碼密碼填入工具的「郵件密碼」欄位

---

## 資料檔格式

### employees.json
```json
{
  "employees": [
    {
      "id": "E001",
      "name": "王小明",
      "english_name": "John Wang",
      "email": "john.wang@company.com"
    }
  ]
}
```

### settings.json
```json
{
  "smtp_server": "smtp.gmail.com",
  "smtp_port": "587",
  "sender_email": "hr@company.com",
  "sender_password": "xxxx xxxx xxxx xxxx",
  "email_subject": "您的 {year}年{month}月 薪資單",
  "email_body": "{姓名} 您好：\n\n附件為本月薪資單，請查收。"
}
```

---

## 功能清單

- [x] 員工資料 CRUD（新增、編輯、刪除）
- [x] 員工資料自動儲存（新增/編輯/刪除/匯入後立即寫檔）
- [x] 從 Excel 匯入員工清單
- [x] 下載 Excel 範本
- [x] PDF 掃描 + 員工編號自動比對
- [x] 自訂前綴文字，重命名為 `前綴_編號_姓名.pdf`
- [x] 重命名預覽（含未匹配提示）
- [x] 執行重命名（複製，保留原檔）
- [x] 郵件發送清單掃描與預覽
- [x] SMTP 郵件發送（支援 TLS 587 / SSL 465）
- [x] 郵件主旨與內文支援變數替換
- [x] SMTP 連線測試
- [x] 郵件設定儲存
- [x] 進度條與即時執行記錄
- [x] 打包為單一 .exe（免安裝）

---

**開始日期**：2026年4月23日
**完成日期**：2026年4月23日
