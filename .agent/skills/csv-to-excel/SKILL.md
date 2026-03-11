---
name: csv-to-excel
description: 針對 Java Apache POI + Gradle 專案，協助將多個 CSV 檔合併成單一 XLSX 檔（每個 CSV 成為一個 Sheet）。當使用者提到「CSV 轉 Excel」、「CSV 合併成 xlsx」、「多個 CSV 變成多個 Sheet」、「用 Java 處理 Excel」、「Apache POI 合併 CSV」、「調整 Excel 欄寬」等需求時，一律觸發此 Skill。即使使用者只說「幫我把這幾個 CSV 合起來輸出 Excel」，也應主動使用此 Skill。
---

# CSV 轉 XLSX 工具 Skill（Java Apache POI + Gradle）

此 Skill 的目的是讓 AI 在面對「將多個 CSV 合併成一個 XLSX」的 Java 開發需求時，能以**一致的方式**快速理解專案結構、修改或生成程式碼、並正確建置與驗證執行結果。

---

## 專案概覽

| 項目 | 說明 |
|------|------|
| 語言 | Java 11+ |
| 建置工具 | Gradle（使用 `gradlew.bat` 或 `./gradlew`）|
| 核心依賴 | `org.apache.poi:poi-ooxml:5.3.0`、`org.apache.commons:commons-csv:1.12.0` |
| 主程式位置 | `src/main/java/com/tool/CsvToExcelConverter.java` |
| 執行方式 | `.\gradlew.bat run --args="output.xlsx a.csv b.csv c.csv"` |
| 打包方式 | `.\gradlew.bat jar` → `build/libs/csv2excel-1.0.0.jar` |

---

## 核心功能說明

### 1. 多 CSV → 多 Sheet 合併邏輯

入口方法 `convertCsvsToExcel(List<String> csvFilePaths, String outputPath)` 負責：
- 建立一個 `XSSFWorkbook`
- 對每個 CSV 呼叫 `getSheetName()` 取得 Sheet 名稱（CSV 檔名去掉 `.csv`）
- 呼叫 `processCSVFile()` 解析 CSV 並寫入對應 Sheet

### 2. 自動調整欄寬（支援全形/半形字元）

`adjustColumnWidths(sheet, maxColCharWidths)` 的計算邏輯：
- 全形字元（中文、日文、韓文等）計為 2 個寬度單位
- 半形字元（ASCII）計為 1 個寬度單位
- POI 欄寬公式：`(displayWidth * 256 * 1.2) + 512`（單位：1/256 個字元寬）
- 最小欄寬：8 個字元；最大欄寬：255 個字元

### 3. 自動調整列高

`adjustRowHeight(row, lineCount, isHeader)` 的計算邏輯：
- 依照儲存格中換行符號 `\n` 的數量決定行高
- 標題列固定高度 450（16pt 約）
- 資料列最小高度 300（twips = 1/20 pt），每行增加 400 twips

### 4. 儲存格樣式

| 欄目 | 標題列（第 0 列） | 資料列 |
|------|------------------|--------|
| 字體 | 粗體 11pt | 一般 11pt |
| 背景 | 淺藍（LIGHT_CORNFLOWER_BLUE）| 無 |
| 水平對齊 | 置中 | 靠左 |
| 垂直對齊 | 置中 | 置中 |
| 自動換行 | 是 | 是 |
| 框線 | 細框線（四邊）| 細框線（四邊）|

### 5. CSV 編碼自動偵測

`detectEncoding(filePath)` 讀取首 4 個 byte 判斷 BOM：
- `EF BB BF` → UTF-8 with BOM
- `FF FE` → UTF-16LE
- `FE FF` → UTF-16BE
- 預設 → UTF-8

---

## 修改指引

### 新增或修改欄寬計算邏輯

修改 `calculateDisplayWidth(String text)` 方法或 `adjustColumnWidths()` 方法中的公式。
- 若要調整全形字元的倍數，修改 `width += 2` 的係數
- 若要調整留白空間，修改 `COLUMN_WIDTH_EXTRA_PADDING`（預設 512，等於 2 個字元）
- 若要整體加寬，調大 `adjustColumnWidths()` 中的 `* 1.2` 比例係數（例如改為 `* 1.5`）

**欄寬偏窄時的快速修正範例**（在 `adjustColumnWidths()` 中）：
```java
// 原本：
int columnWidth = (int) (charWidth * 256 * 1.2) + COLUMN_WIDTH_EXTRA_PADDING;
// 改為（加大 1.5 倍，留白從 512 改為 1024）：
int columnWidth = (int) (charWidth * 256 * 1.5) + 1024;
```

### 新增自訂樣式

在 `createHeaderStyle()` 或 `createDataStyle()` 內修改，或新增額外的 `CellStyle` 物件（注意：一個 Workbook 最多 64000 個樣式，需共用而非每格各建一個）。

**常用背景色參考**（`IndexedColors` 列舉值）：

| 樣式常數 | 顏色 |
|---------|------|
| `LIGHT_CORNFLOWER_BLUE` | 淺藍（目前預設）|
| `LIGHT_YELLOW` | 淺黃 |
| `LIGHT_GREEN` | 淺綠 |
| `LIGHT_ORANGE` | 淺橘 |
| `ROSE` | 玫瑰粉 |
| `LAVENDER` | 薰衣草紫 |
| `TAN` | 淺棕 |

**修改標題列背景色範例**（在 `createHeaderStyle()` 中）：
```java
// 原本（淺藍）：
style.setFillForegroundColor(IndexedColors.LIGHT_CORNFLOWER_BLUE.getIndex());
// 改為淺黃：
style.setFillForegroundColor(IndexedColors.LIGHT_YELLOW.getIndex());
// setFillPattern 必須保留，不可省略：
style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
```

### 修改 Sheet 命名規則

修改 `getSheetName(String csvFilePath, Workbook workbook)` 方法，例如加入日期時間戳記。

---

## 常見問題與解法

### 問題：Windows 環境編譯失敗（`unmappable character`）
**原因**：Windows 預設編碼 Big5 (`x-windows-950`)。
**解法**：`build.gradle` 必須加入：
```groovy
tasks.withType(JavaCompile).configureEach {
    options.encoding = 'UTF-8'
}
```

### 問題：執行時中文輸出亂碼
**原因**：Windows 控制台預設 Big5 輸出。
**解法**：`build.gradle` 加入：
```groovy
applicationDefaultJvmArgs = ['-Dfile.encoding=UTF-8', '-Dstdout.encoding=UTF-8']
```

### 問題：Sheet 名稱含特殊字元導致 POI Exception
**原因**：Excel Sheet 名稱不可含 `\ / ? * [ ] :` 且上限 31 字元。
**解法**：已由 `sanitizeSheetName()` 處理，若有額外需求在此方法中修改。

### 問題：欄寬看起來太窄或太寬
**原因**：不同字型的字元寬度比例不同，11pt 的全形字元不一定是半形的 2 倍。
**解法**：調整 `COLUMN_WIDTH_EXTRA_PADDING` 常數，或改變 `* 1.2` 的比例係數。

---

## 執行範例

```powershell
# 進入專案目錄
cd "g:\我的雲端硬碟\java_tool\csv2excel"

# 方式一：直接 gradle run（適合開發測試）
.\gradlew.bat run --args="output.xlsx sample_data/員工資料.csv sample_data/部門資料.csv"

# 方式二：打包成 fat JAR 後獨立執行
.\gradlew.bat jar
java -jar build/libs/csv2excel-1.0.0.jar output.xlsx a.csv b.csv c.csv

# 方式三：傳入絕對路徑
java -Dfile.encoding=UTF-8 -jar build/libs/csv2excel-1.0.0.jar "C:\報表\output.xlsx" "C:\data\A.csv" "C:\data\B.csv"
```

---

## 重要檔案一覽

```
csv2excel/
├── build.gradle                              ← 依賴與編譯設定
├── settings.gradle                           ← 專案名稱
├── gradlew.bat                               ← Windows Gradle Wrapper
├── src/main/java/com/tool/
│   └── CsvToExcelConverter.java              ← 主程式（所有邏輯在此）
└── sample_data/
    ├── 員工資料.csv                           ← 範例：中文欄位資料
    ├── 部門資料.csv                           ← 範例：含數字與日期
    └── 業績報表.csv                           ← 範例：含百分比
```

---

## 程式碼修改後的驗證步驟

1. 執行 `.\gradlew.bat build` 確認編譯成功（`BUILD SUCCESSFUL`）
2. 執行 `.\gradlew.bat run --args="test_output.xlsx sample_data/員工資料.csv sample_data/部門資料.csv sample_data/業績報表.csv"` 驗證功能
3. 確認輸出 `test_output.xlsx` 存在且大小合理（通常 > 4KB）
4. 用 Excel 開啟確認：Sheet 數量、欄寬、列高、標題樣式是否正確
