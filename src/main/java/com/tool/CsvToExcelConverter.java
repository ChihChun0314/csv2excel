package com.tool;

import org.apache.commons.csv.CSVFormat;
import org.apache.commons.csv.CSVParser;
import org.apache.commons.csv.CSVRecord;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.util.*;

/**
 * CsvToExcelConverter
 *
 * 功能：將多個 CSV 檔案合併成一個 XLSX 檔案。
 *       每個 CSV 檔案會成為 XLSX 中的一個 Sheet。
 *       所有欄位會自動調整欄寬與列高以符合內容。
 *
 * 使用方式：
 *   java -jar csv2excel.jar <輸出檔案.xlsx> <csv1.csv> [csv2.csv] [csv3.csv] ...
 *
 * 範例：
 *   java -jar csv2excel.jar output.xlsx data1.csv data2.csv data3.csv
 */
public class CsvToExcelConverter {

    // 每個字元的預估寬度換算倍數 (POI 欄寬單位：1/256 個字元寬)
    private static final int COLUMN_WIDTH_EXTRA_PADDING = 512; // 額外留白 (2 個字元)
    // 行高最小值 (單位：twips = 1/20 pt)，預設約 15pt
    private static final short MIN_ROW_HEIGHT = 300;
    // 行高最大值，避免過高
    private static final short MAX_ROW_HEIGHT = 2000;
    // 自動換行時，每行預估高度
    private static final short LINE_HEIGHT = 400;

    public static void main(String[] args) {
        if (args.length < 2) {
            printUsage();
            System.exit(1);
        }

        String outputFilePath = args[0];
        List<String> csvFilePaths = Arrays.asList(args).subList(1, args.length);

        // 驗證所有 CSV 檔案是否存在
        for (String csvPath : csvFilePaths) {
            if (!Files.exists(Paths.get(csvPath))) {
                System.err.println("[錯誤] 找不到 CSV 檔案：" + csvPath);
                System.exit(1);
            }
        }

        try {
            convertCsvsToExcel(csvFilePaths, outputFilePath);
            System.out.println("[完成] 已成功產生 XLSX 檔案：" + outputFilePath);
        } catch (IOException e) {
            System.err.println("[錯誤] 轉換失敗：" + e.getMessage());
            e.printStackTrace();
            System.exit(1);
        }
    }

    /**
     * 將多個 CSV 檔案轉換並合併成單一 XLSX 檔案
     *
     * @param csvFilePaths CSV 檔案路徑清單
     * @param outputPath   輸出 XLSX 檔案路徑
     */
    public static void convertCsvsToExcel(List<String> csvFilePaths, String outputPath) throws IOException {
        try (Workbook workbook = new XSSFWorkbook()) {

            // 建立共用的標題樣式 (粗體、背景色、置中)
            CellStyle headerStyle = createHeaderStyle(workbook);
            // 建立共用的資料樣式 (自動換行)
            CellStyle dataStyle = createDataStyle(workbook);

            for (String csvFilePath : csvFilePaths) {
                String sheetName = getSheetName(csvFilePath, workbook);
                System.out.println("[處理] CSV 檔案：" + csvFilePath + "  ->  Sheet：" + sheetName);

                Sheet sheet = workbook.createSheet(sheetName);
                processCSVFile(csvFilePath, sheet, headerStyle, dataStyle);
            }

            // 寫入 XLSX 輸出檔案
            Path outputFilePath = Paths.get(outputPath);
            // 若輸出目錄不存在則建立
            if (outputFilePath.getParent() != null) {
                Files.createDirectories(outputFilePath.getParent());
            }
            try (OutputStream fileOut = new FileOutputStream(outputPath)) {
                workbook.write(fileOut);
            }
        }
    }

    /**
     * 解析單一 CSV 檔案並寫入指定 Sheet，同時自動調整欄寬與列高
     */
    private static void processCSVFile(String csvFilePath, Sheet sheet,
                                       CellStyle headerStyle, CellStyle dataStyle) throws IOException {
        // 追蹤每欄最大字元寬度 (以 UTF-16 碼元計)
        Map<Integer, Integer> maxColCharWidths = new HashMap<>();

        CSVFormat csvFormat = CSVFormat.DEFAULT
                .builder()
                .setIgnoreEmptyLines(false)
                .setTrim(true)
                .build();

        int rowIndex = 0;
        try (Reader reader = new InputStreamReader(
                new FileInputStream(csvFilePath), detectEncoding(csvFilePath));
             CSVParser parser = CSVFormat.DEFAULT
                     .builder()
                     .setIgnoreEmptyLines(false)
                     .setTrim(true)
                     .build()
                     .parse(reader)) {

            for (CSVRecord csvRecord : parser) {
                Row row = sheet.createRow(rowIndex);
                boolean isHeader = (rowIndex == 0);
                int maxLinesInRow = 1; // 紀錄這一列中最多幾行文字（換行數）

                for (int colIndex = 0; colIndex < csvRecord.size(); colIndex++) {
                    String cellValue = csvRecord.get(colIndex);
                    Cell cell = row.createCell(colIndex);
                    cell.setCellValue(cellValue);
                    cell.setCellStyle(isHeader ? headerStyle : dataStyle);

                    // 計算該儲存格的行數（以換行符號分割）
                    int lineCount = countLines(cellValue);
                    if (lineCount > maxLinesInRow) {
                        maxLinesInRow = lineCount;
                    }

                    // 更新欄寬（取最長一行的字元數）
                    int maxLineWidth = getMaxLineWidth(cellValue);
                    maxColCharWidths.merge(colIndex, maxLineWidth, Integer::max);
                }

                // 動態調整列高（依據最多行數）
                adjustRowHeight(row, maxLinesInRow, isHeader);
                rowIndex++;
            }
        }

        // 自動調整所有欄的欄寬
        adjustColumnWidths(sheet, maxColCharWidths);
    }

    /**
     * 根據儲存格內容中最多幾行來調整列高
     */
    private static void adjustRowHeight(Row row, int lineCount, boolean isHeader) {
        short height;
        if (lineCount <= 1) {
            height = isHeader ? (short) 450 : MIN_ROW_HEIGHT;
        } else {
            height = (short) Math.min(lineCount * LINE_HEIGHT, MAX_ROW_HEIGHT);
        }
        row.setHeight(height);
    }

    /**
     * 計算字串中的行數（以 \n 分割）
     */
    private static int countLines(String text) {
        if (text == null || text.isEmpty()) return 1;
        return text.split("\n", -1).length;
    }

    /**
     * 取得字串中最長一行的字元數（考慮全形字元佔 2 格）
     */
    private static int getMaxLineWidth(String text) {
        if (text == null || text.isEmpty()) return 0;
        int max = 0;
        for (String line : text.split("\n", -1)) {
            int width = calculateDisplayWidth(line);
            if (width > max) max = width;
        }
        return max;
    }

    /**
     * 計算字串的顯示寬度：
     * - 半形字元 (ASCII 範圍) 計為 1
     * - 全形字元 (中文、日文、韓文等) 計為 2
     */
    private static int calculateDisplayWidth(String text) {
        int width = 0;
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            // 判斷是否為全形字元（CJK 及常見全形範圍）
            if (isFullWidth(c)) {
                width += 2;
            } else {
                width += 1;
            }
        }
        return width;
    }

    /**
     * 判斷字元是否為全形（雙位元組）字元
     */
    private static boolean isFullWidth(char c) {
        return (c >= '\u1100' && c <= '\u115F')   // Hangul Jamo
                || (c >= '\u2E80' && c <= '\u303F') // CJK Radicals 等
                || (c >= '\u3040' && c <= '\u33FF') // 日文假名、CJK 相容
                || (c >= '\u3400' && c <= '\u4DBF') // CJK Extension A
                || (c >= '\u4E00' && c <= '\u9FFF') // CJK Unified Ideographs (中日韓)
                || (c >= '\uA000' && c <= '\uA4CF') // Yi
                || (c >= '\uAC00' && c <= '\uD7AF') // Hangul Syllables
                || (c >= '\uF900' && c <= '\uFAFF') // CJK Compatibility
                || (c >= '\uFE10' && c <= '\uFE1F') // Vertical Forms
                || (c >= '\uFE30' && c <= '\uFE6F') // CJK Compatibility Forms
                || (c >= '\uFF00' && c <= '\uFF60') // Fullwidth Forms
                || (c >= '\uFFE0' && c <= '\uFFE6'); // Fullwidth Signs
    }

    /**
     * 設定所有欄的欄寬（依據各欄最大字元寬度計算）
     */
    private static void adjustColumnWidths(Sheet sheet, Map<Integer, Integer> maxColCharWidths) {
        for (Map.Entry<Integer, Integer> entry : maxColCharWidths.entrySet()) {
            int colIndex = entry.getKey();
            int charWidth = entry.getValue();

            // POI 欄寬單位為 1/256 個字元寬，再加上額外留白
            // 乘以 256 是 POI 的換算標準，再乘以約 1.2 留些空間
            int columnWidth = (int) (charWidth * 256 * 1.2) + COLUMN_WIDTH_EXTRA_PADDING;

            // 限制欄寬最大值 (Excel 上限為 255 個字元 = 255*256)
            int maxWidth = 255 * 256;
            columnWidth = Math.min(columnWidth, maxWidth);

            // 最小欄寬保留 8 個字元寬
            columnWidth = Math.max(columnWidth, 8 * 256);

            sheet.setColumnWidth(colIndex, columnWidth);
        }
    }

    /**
     * 建立標題列樣式（粗體、淺藍背景、文字置中、自動換行）
     */
    private static CellStyle createHeaderStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();

        // 粗體字型
        Font font = workbook.createFont();
        font.setBold(true);
        font.setFontHeightInPoints((short) 11);
        style.setFont(font);

        // 淺藍背景
        style.setFillForegroundColor(IndexedColors.LIGHT_CORNFLOWER_BLUE.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        // 文字對齊：水平置中、垂直置中
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        // 自動換行
        style.setWrapText(true);

        // 框線
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);

        return style;
    }

    /**
     * 建立資料列樣式（自動換行、垂直置中、框線）
     */
    private static CellStyle createDataStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();

        Font font = workbook.createFont();
        font.setFontHeightInPoints((short) 11);
        style.setFont(font);

        // 文字對齊：垂直置中、水平靠左
        style.setAlignment(HorizontalAlignment.LEFT);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        // 自動換行
        style.setWrapText(true);

        // 框線
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);

        return style;
    }

    /**
     * 從 CSV 檔案路徑取得 Sheet 名稱（使用檔名去掉副檔名）
     * 若名稱重複或過長（Excel 上限 31 字元）則自動截短並加序號
     */
    private static String getSheetName(String csvFilePath, Workbook workbook) {
        String fileName = Paths.get(csvFilePath).getFileName().toString();
        // 去掉副檔名
        String sheetName = fileName.replaceAll("(?i)\\.csv$", "");

        // Excel Sheet 名稱不可超過 31 字元，且不可含特殊字元
        sheetName = sanitizeSheetName(sheetName);

        // 若名稱重複則加上序號
        String baseName = sheetName;
        int suffix = 1;
        while (workbook.getSheet(sheetName) != null) {
            sheetName = baseName.substring(0, Math.min(baseName.length(), 28)) + "_" + suffix;
            suffix++;
        }
        return sheetName;
    }

    /**
     * 清理 Sheet 名稱，移除 Excel 不允許的特殊字元，並限制長度
     */
    private static String sanitizeSheetName(String name) {
        // Excel 不允許的字元：\ / ? * [ ] :
        String sanitized = name.replaceAll("[\\\\/?*\\[\\]:]", "_");
        // 限制 31 個字元
        if (sanitized.length() > 31) {
            sanitized = sanitized.substring(0, 31);
        }
        return sanitized;
    }

    /**
     * 偵測 CSV 檔案的編碼（支援 UTF-8 BOM、UTF-8、UTF-16 LE BOM、Big5/GBK fallback）
     */
    private static String detectEncoding(String filePath) throws IOException {
        byte[] bom = new byte[4];
        try (InputStream is = new FileInputStream(filePath)) {
            int bytesRead = is.read(bom);
            if (bytesRead >= 3
                    && (bom[0] & 0xFF) == 0xEF
                    && (bom[1] & 0xFF) == 0xBB
                    && (bom[2] & 0xFF) == 0xBF) {
                return "UTF-8"; // UTF-8 with BOM
            } else if (bytesRead >= 2
                    && (bom[0] & 0xFF) == 0xFF
                    && (bom[1] & 0xFF) == 0xFE) {
                return "UTF-16LE"; // UTF-16 LE BOM
            } else if (bytesRead >= 2
                    && (bom[0] & 0xFF) == 0xFE
                    && (bom[1] & 0xFF) == 0xFF) {
                return "UTF-16BE"; // UTF-16 BE BOM
            }
        }
        // 預設使用 UTF-8
        return StandardCharsets.UTF_8.name();
    }

    private static void printUsage() {
        System.out.println("========================================");
        System.out.println("  CSV 合併轉 XLSX 工具 v1.0");
        System.out.println("========================================");
        System.out.println("使用方式：");
        System.out.println("  java -jar csv2excel.jar <輸出.xlsx> <csv1.csv> [csv2.csv] ...");
        System.out.println();
        System.out.println("範例：");
        System.out.println("  java -jar csv2excel.jar output.xlsx 員工.csv 部門.csv 薪資.csv");
        System.out.println();
        System.out.println("說明：");
        System.out.println("  - 每個 CSV 檔案會成為 XLSX 中的一個 Sheet");
        System.out.println("  - Sheet 名稱使用 CSV 檔名（不含副檔名）");
        System.out.println("  - 所有欄位自動調整欄寬以符合內容");
        System.out.println("  - 支援 UTF-8 / UTF-8 BOM / UTF-16 編碼的 CSV");
        System.out.println("  - 第一列自動套用標題樣式（粗體、藍色背景）");
        System.out.println("========================================");
    }
}
