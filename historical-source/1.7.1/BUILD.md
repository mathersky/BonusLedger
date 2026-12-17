# 維護與重新封裝

正式使用者直接啟動交付的 exe，不需要本文件中的開發工具。

開發環境：Windows x64、Python 3.12（含 tkinter）、openpyxl 3.1.5。建置工具使用 PyInstaller 6.22.3。

在此原始碼資料夾建立 Python 虛擬環境後，安裝 requirements.txt。啟動 app.py 即可；預設正式資料位置與 exe 相同。開發測試請先將環境變數 `BONUS_LEDGER_DATA` 設為獨立測試資料夾，避免使用正式資料庫。

測試命令：`python -m unittest discover -s . -p "test_*.py" -v`。

若要重做真實範本的 324 格比對，將使用者授權的來源 Excel 存為本資料夾上層的 `source.xlsx`。沒有此檔時，來源相關測試會明確跳過，不代表通過。依使用者要求，references 資料夾包含原「參考圖」六張圖片，供本機操作查閱。

封裝前安裝指定版 PyInstaller，從原始碼資料夾執行：

```powershell
python -m PyInstaller --noconfirm --onefile --windowed --name 獎勵金計算系統 --add-data 'schema.sql;.' --add-data 'seed.json;.' --add-data 'template.xlsx;.' --add-data 'references;references' app.py
```

預設輸出為 dist/獎勵金計算系統.exe。執行檔接受 `--smoke-test` 參數，可在指定測試資料目錄啟動並結束，用來確認資源與 Tk 可載入。

seed.json 含使用者提供的員工初始名冊，template.xlsx 僅含已清除歷史付款值的報表版型。請依原資料權限保管，不要當成公開範例上傳。

資料庫 schema_version=1；更改正式資料結構應新增遷移程序，不應直接覆蓋使用者資料庫。所有金額使用千分之一元整數及 Decimal 計算。

1.1.0 相容原 schema_version=1；启动時以 CREATE TABLE IF NOT EXISTS 增加 editor_sessions 草稿表，既有批次不改寫。還原舊備份後也會補建。
