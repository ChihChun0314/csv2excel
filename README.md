# CSV 合併轉 XLSX 工具

使用 **Java + Apache POI + Gradle** 將多個 CSV 檔案合併成一個 XLSX 檔案。

## 功能說明

| 功能 | 說明 |
|------|------|
| 多 CSV 合併 | 每個 CSV 檔案成為 XLSX 中的一個 Sheet |
| Sheet 命名 | 自動使用 CSV 檔名（去掉 `.csv` 副檔名）|
| 自動調整欄寬 | 依據最長內容字元數自動計算（支援全形/半形字元）|
| 自動調整列高 | 依據儲存格內容行數自動調整 |
| 標題列樣式 | 第一列套用粗體 + 淺藍背景 + 置中對齊 |
| 框線 | 所有儲存格套用細框線 |
| 編碼支援 | 自動偵測 UTF-8 / UTF-8 BOM / UTF-16 編碼 |

## 專案結構

```
csv2excel/
├── build.gradle                  # Gradle 建置腳本
├── settings.gradle               # 專案設定
├── src/
│   └── main/
│       └── java/
│           └── com/
│               └── tool/
│                   └── CsvToExcelConverter.java  # 主程式
└── sample_data/                  # 範例 CSV 資料
    ├── 員工資料.csv
    ├── 部門資料.csv
    └── 業績報表.csv
```

## 建置與執行

### 方式一：使用 `gradle run`（搭配範例資料）

```powershell
# 切換到專案目錄
cd "g:\我的雲端硬碟\java_tool\csv2excel"

# 執行（將三個 CSV 合併成一個 XLSX）
gradle run --args="output.xlsx sample_data/員工資料.csv sample_data/部門資料.csv sample_data/業績報表.csv"
```

### 方式二：打包成 Fat JAR 後執行

```powershell
# 打包
gradle jar

# 執行 jar
java -jar build/libs/csv2excel-1.0.0.jar output.xlsx sample_data/員工資料.csv sample_data/部門資料.csv
```

### 方式三：直接傳入任意 CSV 檔案

```powershell
java -jar build/libs/csv2excel-1.0.0.jar "C:\輸出\合併結果.xlsx" "C:\data\A.csv" "C:\data\B.csv" "C:\data\C.csv"
```

## 相依套件

| 套件 | 版本 | 用途 |
|------|------|------|
| `org.apache.poi:poi` | 5.3.0 | Apache POI 核心 |
| `org.apache.poi:poi-ooxml` | 5.3.0 | XLSX (.xlsx) 格式支援 |
| `org.apache.commons:commons-csv` | 1.12.0 | CSV 解析 |
| `org.slf4j:slf4j-simple` | 2.0.16 | 日誌（POI 依賴）|

## 注意事項

- Java 11 或以上版本
- CSV 檔案若有標題列，第一列會自動套用標題樣式
- Excel Sheet 名稱限制最多 31 個字元，超過則自動截短
- CSV 中若有換行符號（`\n`），列高會自動加高以顯示完整內容
