package com.uitc;

import org.apache.poi.ss.util.CellReference;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.File;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.*;
import java.util.stream.Collectors;

public class Main {
    private static final Logger logger = LoggerFactory.getLogger(Main.class);

    public static void main(String[] args) throws IOException {
        //Mac 用
//        final String PARAMS_PATH = "/Users/liangchejui/Desktop/程式語言相關/RIS 丟檔小程式資料/參數檔/params_for_RIS.xlsx";
        //Windows 用
        final String PARAMS_PATH = "C:/丟檔小程式/Config/params_for_RIS.xlsx";
        logger.info("開始讀取參數檔，參數檔 URL： {}", PARAMS_PATH);
        //讀取參數檔得到小萬年曆的 URL
        ParamsContent paramsContent = TransferMethods.getParamsContent(PARAMS_PATH);
        String filePathUrl = paramsContent.getFilePathURL();
        System.out.println("報表小萬年曆所在檔案路徑：" + filePathUrl);
        logger.info("A. 報表小萬年曆所在檔案路徑： {}", filePathUrl);

        //讀取參數檔路徑下的小萬年曆，得到該年份報表在 ONDEMAND 上的總數，形成 報表名稱：數量 的 Map<String, Integer>
        Map<String, Double> reportNameCountMap = TransferMethods.getReportCounts(filePathUrl, paramsContent.getReportInYear());
        List<String> reportNameCountMapKeys = new ArrayList<>(reportNameCountMap.keySet());

        //讀取參數檔得到所有對應的報表名稱資料夾 URL
        String folderPathUrl = paramsContent.getFolderPathURL();
        System.out.println("報表所在資料夾路徑：" + folderPathUrl);
        System.out.println("RPA 版本：" + paramsContent.getRPAVersion());
        System.out.println();
        logger.info("B. 報表所在資料夾路徑： {}", folderPathUrl);
        logger.info("C. RPA 版本： {}", paramsContent.getRPAVersion());
        String copyToFolderPathURL = paramsContent.getCopyToFolderPathURL();

        //比對
        logger.info("D. 開始比對檔案數量");
        //以 Map<String, List<Object>> 存要彙整成 Excel 的資料
        Map<String, List<Object>> exportExcelDataMap = new HashMap<>();
        for (String reportNameCountMapKey : reportNameCountMapKeys) {
            List<Object> exportExcelData = new ArrayList<>();
            //讀取對應的報表名稱資料夾內的檔案數量
            File reportFolders = new File(folderPathUrl + "/" + reportNameCountMapKey);
            if (!reportFolders.exists() || !reportFolders.isDirectory()) {
                System.out.println("資料夾不存在或不是資料夾：" + reportFolders.getAbsolutePath());
                logger.debug("* 資料夾不存在或不是資料夾： {}", reportFolders.getAbsolutePath());
                continue; // 跳過這個 key
            }

            File[] reportFiles = reportFolders.listFiles();
            if (reportFiles == null) {
                System.out.println("無法列出檔案：" + reportFolders.getAbsolutePath());
                logger.debug("* 無法列出檔案： {}", reportFolders.getAbsolutePath());
                continue; // 避免 NullPointerException
            }

            exportExcelData.add(reportNameCountMap.get(reportNameCountMapKey).intValue());
            System.out.println("讀取到的小萬年曆：" + reportNameCountMapKey + "，有 " +  reportNameCountMap.get(reportNameCountMapKey).intValue() + "個檔案");
            logger.info("D-1. 讀取到的小萬年曆： {}，有 {}個檔案", reportNameCountMapKey, reportNameCountMap.get(reportNameCountMapKey).intValue());
            logger.info("E-1. 儲存要彙整成 Excel 的資料： {}", reportNameCountMap.get(reportNameCountMapKey).intValue());

            int correctReportInYearCount = 0;
            for(File reportFile : reportFiles) {
                int startIndex = reportFile.getName().lastIndexOf("_") + 1;
                int endIndex = reportFile.getName().lastIndexOf("_") + 5;
                if(reportFile.isHidden()) {
                    System.out.println("隱藏的檔案：" + reportFile.getName());
                    logger.info("* 隱藏的檔案： {}", reportFile.getName());
                } else if(reportFile.getName().substring(startIndex, endIndex).equals(paramsContent.getReportInYear())) {
                    correctReportInYearCount++;
                }
            }
            exportExcelData.add(correctReportInYearCount);
            System.out.println("所對應的資料夾 ：" + reportNameCountMapKey + "，有 " + correctReportInYearCount + "個檔案");
            logger.info("D-2. 所對應的資料夾 ： {}，有 {}個檔案", reportNameCountMapKey, correctReportInYearCount);
            logger.info("E-2. 儲存要彙整成 Excel 的資料： {}", correctReportInYearCount);

            if(reportNameCountMap.get(reportNameCountMapKey).intValue() == correctReportInYearCount) {
                for(File reportFile : reportFiles) {
                    if(TransferMethods.isValidFile(reportFile)) {
                        int startIndex = reportFile.getName().lastIndexOf("_") + 1;
                        int endIndex = reportFile.getName().lastIndexOf("_") + 5;
                        if(reportFile.getName().substring(startIndex, endIndex).equals(paramsContent.getReportInYear())) {
                            Path sourcePath = reportFile.toPath();
                            Path targetPath = Path.of(copyToFolderPathURL + "/" + reportFile.getName());
                            Files.copy(sourcePath, targetPath, StandardCopyOption.REPLACE_EXISTING);
                        }
                    }
                }
                exportExcelData.add("Success");
                logger.info("E-3. 儲存要彙整成 Excel 的資料： {}", "Success");
                System.out.println("檔案已成功複製到 " + copyToFolderPathURL.substring(copyToFolderPathURL.lastIndexOf("/") + 1) + " 資料夾");
                logger.info("D-3. 檔案已成功複製到 {} 資料夾", copyToFolderPathURL.substring(copyToFolderPathURL.lastIndexOf("/") + 1));
                Files.delete(Path.of(filePathUrl + "/" + reportNameCountMapKey + "萬年曆.xlsx"));
                System.out.println(reportNameCountMapKey + " 小萬年曆刪除成功");
                logger.info("D-4. 成功刪除 {} 的小萬年", reportNameCountMapKey);
                System.out.println();
            }else if(reportNameCountMap.get(reportNameCountMapKey).intValue() < correctReportInYearCount) {
                exportExcelData.add("Failure");
                System.out.println("小萬年的數量小於對應資料夾的數量，請檢查小萬年曆");
                logger.info("D-Bug1. 小萬年的數量小於對應資料夾的數量，請檢查小萬年曆");
                logger.info("E-3. 儲存要彙整成 Excel 的資料： {}", "Failure");
            } else {
                exportExcelData.add("Failure");
                System.out.println("檔案下載不完全，缺了 " + (reportNameCountMap.get(reportNameCountMapKey).intValue() - correctReportInYearCount) + "份");
                logger.debug("D-Bug2. 檔案下載不完全，缺了 {}份", (reportNameCountMap.get(reportNameCountMapKey).intValue() - correctReportInYearCount));
                logger.info("E-3. 儲存要彙整成 Excel 的資料： {}", "Failure");
                if("A".equals(paramsContent.getRPAVersion())) {
                    Map<String, String> monthsTrueOrFalseMap = TransferMethods.getMonthsTrueOrFalse(filePathUrl + "/"+ reportNameCountMapKey + "萬年曆.xlsx", paramsContent.getReportInYear(), paramsContent.getRPAVersion());
                    String result = monthsTrueOrFalseMap.entrySet()
                            .stream()
                            .filter(entry -> "FALSE".equalsIgnoreCase(entry.getValue()))
                            .sorted(Comparator.comparingInt(e -> Integer.parseInt(e.getKey().replace("月", ""))))
                            .map(Map.Entry :: getKey)
                            .collect(Collectors.joining(" ", "檔案下載不完全月份：", ""));
                    System.out.println(result);
                    logger.debug("D-Bug3. {}", result);
                } else {
                    Map<String, String> columnTrueOrFalseMap = TransferMethods.getMonthsTrueOrFalse(filePathUrl + "/"+ reportNameCountMapKey + "萬年曆.xlsx", paramsContent.getReportInYear(), paramsContent.getRPAVersion());
                    String result = columnTrueOrFalseMap.entrySet()
                            .stream()
                            .filter(entry -> "FALSE".equalsIgnoreCase(entry.getValue()))
                            .sorted(Comparator.comparingInt(e -> CellReference.convertColStringToIndex(e.getKey())))
                            .map(Map.Entry :: getKey)
                            .collect(Collectors.joining(" ", "檔案下載不完全欄位：", ""));
                    System.out.println(result);
                    logger.debug("D-Bug3. {}", result);
                }

                System.out.println();
            }

            exportExcelDataMap.put(reportNameCountMapKey, exportExcelData);
        }

        logger.info("E-4. 存要彙整成 Excel 的 Map： {}", exportExcelDataMap);
        String exportPath = paramsContent.getExportPath();
        System.out.println("資料彙整後的 Excel 存放路徑：" + exportPath);
        logger.info("E-5. 資料彙整後的 Excel 存放路徑： {}", exportPath);

        boolean dataExportResult = TransferMethods.exportCWaveXlsx(exportPath, exportExcelDataMap);

        if(dataExportResult) {
            System.out.println("Excel 匯出成功");
            logger.info("E-6. Excel 匯出成功");
        } else {
            System.out.println("Excel 匯出失敗");
            logger.info("E-6. Excel 匯出失敗");
        }
    }
}