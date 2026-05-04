package keywords;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.robotframework.javalib.annotation.RobotKeyword;
import org.robotframework.javalib.annotation.RobotKeywords;

import java.io.*;
import java.text.SimpleDateFormat;
import java.util.*;

@RobotKeywords
public class MonthEndKeywords {

    @RobotKeyword("Reads parameters from Excel Config sheet.")
    public List<Map<String, String>> readExcelConfig(String filePath)
            throws IOException {

        List<Map<String, String>> paramList = new ArrayList<>();

        System.out.println("------------------------------------------");
        System.out.println(" PHASE 1 — Reading Excel Config");
        System.out.println("------------------------------------------");
        System.out.println(" File : " + filePath);

        FileInputStream fis = new FileInputStream(new File(filePath));
        Workbook workbook   = new XSSFWorkbook(fis);
        Sheet sheet         = workbook.getSheet("Sheet1");

        if (sheet == null) {
            throw new RuntimeException(
                "Sheet 'Config' not found in: " + filePath
            );
        }

        Row row = sheet.getRow(1);

        if (row == null) {
            throw new RuntimeException(
                "No data found in Row 2 of sheet 'Config'."
            );
        }

        Map<String, String> params = new LinkedHashMap<>();
        params.put("ProfitCenter",    getCellValue(row, 0));
        params.put("AsOfDate",        getDateValue(row, 1));
        params.put("Variant",         getCellValue(row, 2));
        params.put("FinancialYear",   getNumericValue(row, 3));
        params.put("FinancialPeriod", getNumericValue(row, 4));

        paramList.add(params);
        workbook.close();

        System.out.println("------------------------------------------");
        System.out.println(" Profit Center  : " + params.get("ProfitCenter"));
        System.out.println(" As of Date     : " + params.get("AsOfDate"));
        System.out.println(" Variant        : " + params.get("Variant"));
        System.out.println(" Financial Year : " + params.get("FinancialYear"));
        System.out.println(" Financial Period: " + params.get("FinancialPeriod"));
        System.out.println("------------------------------------------");
        System.out.println(" Phase 1 Complete. 1 row loaded.");
        System.out.println("------------------------------------------");

        return paramList;
    }

    private String getCellValue(Row row, int col) {
        Cell cell = row.getCell(col,
                        Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return "";
        return new DataFormatter().formatCellValue(cell).trim();
    }

    private String getDateValue(Row row, int col) {
        Cell cell = row.getCell(col,
                        Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return "";
        if (cell.getCellType() == CellType.NUMERIC
                && DateUtil.isCellDateFormatted(cell)) {
            return new SimpleDateFormat("M/d/yyyy")
                           .format(cell.getDateCellValue());
        }
        return getCellValue(row, col);
    }

    private String getNumericValue(Row row, int col) {
        Cell cell = row.getCell(col,
                        Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return "";
        if (cell.getCellType() == CellType.NUMERIC) {
            return String.valueOf((long) cell.getNumericCellValue());
        }
        return getCellValue(row, col);
    }
}