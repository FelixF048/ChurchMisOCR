# ChurchMisOCR

把紙本收據的照片、掃描影像或 PDF 辨識成結構化資料，經人工確認後寫入
台灣基督長老教會會計系統（`ChrAccount.exe`）的支出傳票。

## 目前狀態

設計階段，尚無程式碼。

- 已確認：來源是各種格式的收據（照片、影像、PDF）；目標是支出傳票（`invo` 表）。
- 已確認：第一版採連網辨識，接 Claude 或 Gemini 的 API。
- 待決定：實作技術（見設計文件，尚未撰寫）。
- 待確認：傳票的編號與借貸規則，見
  [docs/reference/chraccount-database.md](docs/reference/chraccount-database.md) 的「尚未確認」一節。

## 這個 repo 裡沒有什麼，以及為什麼

此 repo 是公開的，下列東西只存在開發者本機，**不會也不該**進版控：

| 不在 repo 的東西 | 原因 |
|---|---|
| `ChrAccount.exe` 與其 DLL | 第三方軟體 |
| `dbsample/*.mdb` 等資料庫 | 含教會資料、會友個資、密碼欄位 |
| 收據影像與辨識結果 | 真實帳務資料 |
| API 金鑰 | 機密 |

在沒有這些檔案的裝置上開發時（例如雲端的 Claude Code），請以
`docs/reference/` 的文件為準，不要臆測資料庫結構。

## 跨裝置開發須知

- 會計系統只能在 Windows 上執行，資料庫是 Access（Jet 4.0）。
  讀寫 `.mdb` 的程式碼與整合測試只能在 Windows 上跑。
- 與資料庫無關的邏輯（辨識結果解析、科目對應、傳票組成、借貸平衡檢查）
  應能在任何作業系統上建置與測試。
