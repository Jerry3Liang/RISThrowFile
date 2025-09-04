package com.uitc;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.*;

public class TransferMethods {

    public static ParamsContent getParamsContent(String paramsFilePath) {

        ParamsContent paramsContent = new ParamsContent();
        File file = new File(paramsFilePath);
        if(file.isFile() && isValidExcelFile(file)) {
            String filePathString = file.getAbsolutePath();
            System.out.println("讀取到的參數檔：" + file.getName());
            try (FileInputStream fileInputStream = new FileInputStream(filePathString)) {
                Workbook workbook = WorkbookFactory.create(fileInputStream);
                Sheet sheet = workbook.getSheetAt(0);

                Integer filePathPositionRowIndex = findRowIndexByCellValue(sheet, "File Path URL", 0);
                paramsContent.setFilePathURL(findValueByRowIndex(sheet, filePathPositionRowIndex));

                Integer folderPathPositionRowIndex = findRowIndexByCellValue(sheet, "Folder Path URL", 0);
                paramsContent.setFolderPathURL(findValueByRowIndex(sheet, folderPathPositionRowIndex));

                Integer copyToFolderPathPositionRowIndex = findRowIndexByCellValue(sheet, "Copy To Folder Path URL", 0);
                paramsContent.setCopyToFolderPathURL(findValueByRowIndex(sheet, copyToFolderPathPositionRowIndex));

                Integer reportInYearRowIndex = findRowIndexByCellValue(sheet, "Report In Year", 0);
                paramsContent.setReportInYear(findValueByRowIndex(sheet, reportInYearRowIndex));

                Integer RPAVersionRowIndex = findRowIndexByCellValue(sheet, "RPA Version", 0);
                paramsContent.setRPAVersion(findValueByRowIndex(sheet, RPAVersionRowIndex));

                Integer exportPathRowIndex = findRowIndexByCellValue(sheet, "Export Path", 0);
                paramsContent.setExportPath(findValueByRowIndex(sheet, exportPathRowIndex));

                workbook.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }

        return paramsContent;
    }

    public static Map<String, Double> getReportCounts(String paramsFilePath, String reportInYear) {

        Map<String, Double> reportNameVSCount = new HashMap<>();
        File folder = new File(paramsFilePath);
        File[] files = folder.listFiles();
        assert files != null;
        for(File file : files) {
            if(file.isFile() && isValidExcelFile(file)) {
                String filePathString = file.getAbsolutePath();
                String finalFileName = file.getName().substring(0, file.getName().indexOf("萬"));
                try (FileInputStream fileInputStream = new FileInputStream(filePathString)) {
                    Workbook workbook = WorkbookFactory.create(fileInputStream);
                    for(int i = 0; i < workbook.getNumberOfSheets(); i++) {
                        Sheet sheet = workbook.getSheetAt(i);
                        if(sheet.getSheetName().equals(reportInYear)) {
                            double total = 0.0;
                            Integer onDemandSearchCountPositionRowIndex = findRowIndexByCellValue(sheet, "系統搜尋份數", 0);
                            if(onDemandSearchCountPositionRowIndex != null) {
                                for(Cell cell : sheet.getRow(onDemandSearchCountPositionRowIndex)) {
                                    if(cell.getCellType() == CellType.NUMERIC) {
                                        total += cell.getNumericCellValue();
                                    }
                                }

                                reportNameVSCount.put(finalFileName, total);
                            }
                        }
                    }
                } catch (IOException e) {
                    e.printStackTrace();
                }
            }
        }

        return reportNameVSCount;
    }

    public static Map<String, String> getMonthsTrueOrFalse(String paramsFilePath, String reportInYear, String RPAVersion) {
        Map<String, String> falseMonthsMap = new HashMap<>();

        File file = new File(paramsFilePath);
        if(file.isFile() && isValidExcelFile(file)) {
            String filePathString = file.getAbsolutePath();
            try (FileInputStream fileInputStream = new FileInputStream(filePathString)) {
                Workbook workbook = WorkbookFactory.create(fileInputStream);
                for(int i = 0; i < workbook.getNumberOfSheets(); i++) {
                    Sheet sheet = workbook.getSheetAt(i);
                    if(sheet.getSheetName().equals(reportInYear)) {
                        Integer actualDownloadCountPositionRowIndex = findRowIndexByCellValue(sheet, "實際下載份數", 0);
                        int trueFalseRowIndex = actualDownloadCountPositionRowIndex + 1;
                        Row trueFalseRow = sheet.getRow(trueFalseRowIndex);
                        int increaseValue = 1;
                        if("A".equals(RPAVersion)) {
                            String[] monthsArray = {
                                    "1月", "2月", "3月", "4月",
                                    "5月", "6月", "7月", "8月",
                                    "9月", "10月", "11月", "12月"
                            };
                            for(int j = 0; j < monthsArray.length; j++) {
                                Cell valueCell = trueFalseRow.getCell(j + increaseValue);
                                falseMonthsMap.put(monthsArray[j], valueCell.toString());
                                increaseValue++;
                            }
                        } else {
                            int lastCellIndex = trueFalseRow.getLastCellNum();
                            for(int j = 0; j < (lastCellIndex / 2); j++) {
                                Cell valueCell = trueFalseRow.getCell(j + increaseValue);
                                String columnName = CellReference.convertNumToColString(j + increaseValue);
                                falseMonthsMap.put(columnName, valueCell.toString());
                                increaseValue++;
                            }
                        }
                    }
                }
            } catch (IOException e) {
                e.printStackTrace();
            }
        }

        return falseMonthsMap;
    }

    private static Integer findRowIndexByCellValue(Sheet sheet, String keyWord, Integer columnIndex) {

        for (Row row : sheet) {
            if (row == null) continue;
            Cell cell = row.getCell(columnIndex);
            if (cell != null && cell.getCellType() == CellType.STRING) {
                String cellValue = cell.getStringCellValue();
                if (cellValue.contains(keyWord)) {
                    return row.getRowNum(); // 返回匹配關鍵字的 row index
                }
            }
        }

        return null;
    }

    private static String findValueByRowIndex(Sheet sheet, Integer rowIndex) {

        Row row = sheet.getRow(rowIndex);
        Cell valueCell = row.getCell(1);

        if(valueCell.getCellType() == CellType.STRING) {
            return getStringCellValue(valueCell);
        } else if(valueCell.getCellType() == CellType.NUMERIC) {
            return getNumericCellValue(valueCell);
        }

        return null;
    }

    /**
     * 獲得讀取到的儲存格值。
     * @param cell: 所讀取的 Excel 檔裡的儲存格。
     * @return : 讀取的儲存格如為 String 資料型態就傳回該值，若不為 String 資料型態則傳回 null。
     */
    private static String getStringCellValue(Cell cell) {

        if (cell != null) {
            if (cell.getCellType() == CellType.STRING) {

                return cell.getStringCellValue();
            }
        }

        return null; // Return Null for non-string cells or errors
    }

    public static Boolean exportCWaveXlsx(String exportPath, Map<String, List<Object>> exportExcelDataMap) {
        //產生當前時間 yyyy年MM月dd日
        String generateTime = DatetimeConverter.getSYSTime(4);

        //設定Excel表頭
        List<List<String>> header = new ArrayList<>();
        //欄位名稱
        header.add(Arrays.asList("Report Name", "Count of Ondemand Search", "Count of Actual Download by RPA Robot", "Status of Complete Download"));

        try{
            createCWaveXlsxFile(exportPath, header, exportExcelDataMap, generateTime, "Times New Roman");

            return true;
        } catch (Exception e) {
            return false;
        }
    }

    private static void createCWaveXlsxFile(
            String exportPath,
            List<List<String>> header,
            Map<String, List<Object>> exportExcelDataMap,
            String generateTime,
            String fontName
    ) throws IOException {
        SXSSFWorkbook workbook = new SXSSFWorkbook(100);
        SXSSFSheet sheet = workbook.createSheet("Result");

        Map<Integer, Double> columnWidthMultiplier = new HashMap<>();
        columnWidthMultiplier.put(0, 1.3);
        columnWidthMultiplier.put(1, 1.3);
        columnWidthMultiplier.put(2, 1.3);
        columnWidthMultiplier.put(3, 1.3);// 第 3 列用 2.5 倍

        createHeaderAndStyleForExcel(header, workbook, sheet, fontName, columnWidthMultiplier);

        CellStyle contentStyle = createContentAndStyleForExcel(workbook, fontName);

        //設定內容
        List<String> exportExcelDataMapKeys = new ArrayList<>(exportExcelDataMap.keySet());
        Collections.sort(exportExcelDataMapKeys);

        //將 data 寫入 Excel
        for (int i = 0; i < exportExcelDataMapKeys.size(); i++) {

            String key = exportExcelDataMapKeys.get(i);

            List<Object> values = exportExcelDataMap.get(key);

            // 建立第二列 (Row)
            Row row = sheet.createRow(i + 1);
            createCell(row, 0, key, contentStyle);

            for(int j = 0; j < values.size(); j++){
                if ("Failure".equalsIgnoreCase(values.get(j).toString())) {
                    CellStyle failStyle = workbook.createCellStyle();
                    failStyle.cloneStyleFrom(contentStyle);
                    Font failFont = workbook.createFont();
                    failFont.setBold(true);
                    failFont.setItalic(true);
                    failFont.setColor(IndexedColors.RED.getIndex());
                    failStyle.setFont(failFont);
                    createCell(row, (j + 1), values.get(j), failStyle);
                    continue;
                }

                createCell(row, (j + 1), values.get(j), contentStyle);
            }
        }

        //寫出檔案
        FileOutputStream fileOut = new FileOutputStream(exportPath + "/Result_" + generateTime + ".xlsx");
        workbook.write(fileOut);
        workbook.close();
        fileOut.close();
    }

    /**
     * 所有 Excel 表頭部分的通用樣式
     * @param header: 表頭內容陣列
     * @param workbook: .xlsx 的 Excel
     * @param sheet: Excel 的內頁
     * @param columnWidthMultiplier: 動態設定列寬的索引與倍數
     */
    private static void createHeaderAndStyleForExcel(
            List<List<String>> header,
            SXSSFWorkbook workbook,
            SXSSFSheet sheet,
            String fontName,
            Map<Integer, Double> columnWidthMultiplier //動態設定列寬的索引與倍數
    ){
        //設定自適應列寬
        sheet.trackAllColumnsForAutoSizing();

        byte[] rgb = new byte[] {
                (byte) 255,
                (byte) 255,
                (byte) 255 };

        Font font = workbook.createFont();
        font.setFontName(fontName);

        XSSFFont headerFont = (XSSFFont) workbook.createFont();
        headerFont.setColor(new XSSFColor(rgb, null));
        headerFont.setFontName(fontName);
        headerFont.setFontHeightInPoints((short) 14);
        headerFont.setBold(true);

        CellStyle headerStyle = workbook.createCellStyle();
        headerStyle.setBorderBottom(BorderStyle.MEDIUM);
        headerStyle.setBorderTop(BorderStyle.MEDIUM);
        headerStyle.setBorderRight(BorderStyle.MEDIUM);
        headerStyle.setBorderLeft(BorderStyle.MEDIUM);
        headerStyle.setAlignment(HorizontalAlignment.CENTER);
        headerStyle.setVerticalAlignment(VerticalAlignment.CENTER);
        headerStyle.setFont(headerFont);

        //背景顏色
        headerStyle.setFillForegroundColor(IndexedColors.GREEN.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        //設定表頭
        for (int i = 0; i < header.size(); i++) {
            Row row = sheet.createRow(i);

            for (int j = 0; j < header.get(i).size(); j++) {
                Cell cell = row.createCell(j);
                cell.setCellStyle(headerStyle);
                cell.setCellValue(header.get(i).get(j)==null ? "" : header.get(i).get(j));
                //設定自適應列寬
                sheet.autoSizeColumn(j);

                //檢查是否有特定列需要使用倍數調整寬度
                if (columnWidthMultiplier.containsKey(j)) {
                    double multiplier = columnWidthMultiplier.get(j);
                    sheet.setColumnWidth(j, (int) (sheet.getColumnWidth(j) * multiplier));
                } else {
                    sheet.setColumnWidth(j, (sheet.getColumnWidth(j) * 12 / 10));
                }
            }
        }
    }

    /**
     * 所有 Excel 內容部分的通用樣式
     * @param workbook: .xlsx 的 Excel
     * @return : CellStyle
     */
    private static CellStyle createContentAndStyleForExcel(SXSSFWorkbook workbook, String fontName){

        CellStyle contentStyle = workbook.createCellStyle();
        contentStyle.setAlignment(HorizontalAlignment.CENTER);
        contentStyle.setVerticalAlignment(VerticalAlignment.CENTER);

        Font contentFont = workbook.createFont();
        contentFont.setFontName(fontName);
        contentFont.setFontHeightInPoints((short) 12);
        contentStyle.setFont(contentFont);

        return contentStyle;
    }

    /**
     * 獲得讀取到的儲存格值。
     * @param cell: 所讀取的 Excel 檔裡的儲存格。
     * @return : 讀取的儲存格如為 double 資料型態就傳回該值，若不為 double 資料型態則傳回 0.0。
     */
    private static String getNumericCellValue(Cell cell) {
        if (cell != null && cell.getCellType() == CellType.NUMERIC) {
            double numericValue = cell.getNumericCellValue();
            // 檢查是否為整數
            if (numericValue == Math.floor(numericValue)) {
                return String.valueOf((long) numericValue);
            } else {
                return String.valueOf(numericValue);
            }
        }

        return null;
    }

    /**
     * 設置 Excel 儲存格的通用方法
     * @param row: 已創建好的 row
     * @param columnIndex: 欲寫入 Excel 的 Column 索引
     * @param value: 欲寫入 Excel 的值
     * @param style: 欲使用的樣式
     */
    private static void createCell(Row row, int columnIndex, Object value, CellStyle style) {

        Cell cell = row.createCell(columnIndex);
        if (value instanceof String) {
            cell.setCellValue((String) value);
        } else if (value instanceof Double) {
            cell.setCellValue((Double) value);
        } else if (value instanceof Integer) {
            cell.setCellValue((Integer) value);
        }

        cell.setCellStyle(style);
    }

    /**
     * 檢查檔案名稱是否以 ".xlsx" 或 ".xls" 結尾 (符合 Excel 檔的副檔名)，及過濾掉檔名開頭是 ._ 或 ~$。
     * @param file：所有讀取到的檔案。
     * @return boolean: true (是 Excel 檔) 或 false (不是 Excel 檔)。
     */
    public static boolean isValidExcelFile(File file) {
        //檢查檔案名稱的副檔名是否為 ".xlsx" 或 ".xls"。
        if (!(file.getName().endsWith(".xlsx") || file.getName().endsWith(".xls"))) {
            return false;
        }

        // 檢查檔案名稱是否以 "._" 或 "~$" 開頭。
        if (file.getName().startsWith("._") || file.getName().startsWith("~$")) {
            return false;
        }
        return true;
    }

    /**
     * 檢查檔案名稱是否以 ".txt" 或 ".TXT" 結尾 (符合 Excel 檔的副檔名)，及過濾掉檔名開頭是 ._ 或 ~$ 或 .DS。
     * @param file：所有讀取到的檔案。
     * @return boolean: true (是 txt 檔) 或 false (不是 txt 檔)。
     */
    public static boolean isValidFile(File file) {
        //檢查檔案名稱的副檔名是否為 ".txt" 或 ".TXT"。
//        if (!(file.getName().endsWith(".txt") || file.getName().endsWith(".TXT"))) {
//            return false;
//        }

        // 檢查檔案名稱是否以 "._" 或 "~$" 或 ".DS"開頭。
        if (file.getName().startsWith("._") || file.getName().startsWith("~$") || file.getName().startsWith(".DS")) {
            return false;
        }
        return true;
    }
}
