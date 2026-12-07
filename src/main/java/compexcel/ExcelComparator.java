package compexcel;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.LinkedHashSet;
import java.util.Locale;
import java.util.Set;

public class ExcelComparator {

    private static final String DEFAULT_FILE_1 = "datei1.xlsx";
    private static final String DEFAULT_FILE_2 = "datei2.xlsx";
    private static final String DEFAULT_OUTPUT_FILE = "diff.xlsx";

    public static void main(String[] args) throws IOException {
        if (args.length != 0 && args.length != 2 && args.length != 3) {
            throw new IllegalArgumentException(
                "Verwendung: ExcelComparator [Datei1.xlsx Datei2.xlsx [Ausgabe.xlsx]]"
            );
        }

        String file1 = args.length >= 2 ? args[0] : DEFAULT_FILE_1;
        String file2 = args.length >= 2 ? args[1] : DEFAULT_FILE_2;
        String outputFile = args.length == 3 ? args[2] : DEFAULT_OUTPUT_FILE;

        try (FileInputStream input1 = new FileInputStream(file1);
             FileInputStream input2 = new FileInputStream(file2);
             Workbook wb1 = new XSSFWorkbook(input1);
             Workbook wb2 = new XSSFWorkbook(input2);
             Workbook resultWb = new XSSFWorkbook()) {

            CellStyle changedStyle = createFillStyle(resultWb, IndexedColors.LIGHT_ORANGE);
            CellStyle removedStyle = createFillStyle(resultWb, IndexedColors.ROSE);
            CellStyle addedStyle = createFillStyle(resultWb, IndexedColors.LIGHT_GREEN);
            CellStyle headerStyle = createHeaderStyle(resultWb);
            DataFormatter formatter = new DataFormatter(Locale.getDefault());

            Set<String> sheetNames = new LinkedHashSet<>();
            for (int i = 0; i < wb1.getNumberOfSheets(); i++) {
                sheetNames.add(wb1.getSheetName(i));
            }
            for (int i = 0; i < wb2.getNumberOfSheets(); i++) {
                sheetNames.add(wb2.getSheetName(i));
            }

            String summarySheetName = "Ergebnisübersicht";
            int suffix = 2;
            while (containsSheetName(sheetNames, summarySheetName)) {
                summarySheetName = "Ergebnisübersicht (" + suffix++ + ")";
            }
            Sheet summarySheet = resultWb.createSheet(summarySheetName);
            createSummaryHeader(summarySheet, headerStyle);
            int summaryRow = 1;

            for (String sheetName : sheetNames) {
                Sheet sheet1 = wb1.getSheet(sheetName);
                Sheet sheet2 = wb2.getSheet(sheetName);
                Sheet resultSheet = resultWb.createSheet(sheetName);
                ComparisonSummary summary = compareSheets(
                    sheet1, sheet2, resultSheet, formatter,
                    changedStyle, removedStyle, addedStyle
                );
                writeSummaryRow(summarySheet, summaryRow++, sheetName, summary,
                    sheet1 == null ? "Fehlt in Datei 1" : sheet2 == null ? "Fehlt in Datei 2" : ""
                );
            }

            for (int i = 0; i < 5; i++) {
                summarySheet.autoSizeColumn(i);
            }

            try (FileOutputStream out = new FileOutputStream(outputFile)) {
                resultWb.write(out);
            }
        }

        System.out.println("Vergleich abgeschlossen. Ergebnisse in: " + outputFile);
    }

    private static ComparisonSummary compareSheets(
        Sheet s1,
        Sheet s2,
        Sheet result,
        DataFormatter formatter,
        CellStyle changedStyle,
        CellStyle removedStyle,
        CellStyle addedStyle
    ) {
        int maxRows = Math.max(lastRowNum(s1), lastRowNum(s2));
        int changed = 0;
        int onlyInFile1 = 0;
        int onlyInFile2 = 0;

        for (int i = 0; i <= maxRows; i++) {
            Row row1 = s1 == null ? null : s1.getRow(i);
            Row row2 = s2 == null ? null : s2.getRow(i);
            if (row1 == null && row2 == null) {
                continue;
            }

            int maxCols = Math.max(lastCellNum(row1), lastCellNum(row2));
            Row resultRow = result.createRow(i);
            for (int j = 0; j < maxCols; j++) {
                Cell cell1 = row1 == null ? null : row1.getCell(j);
                Cell cell2 = row2 == null ? null : row2.getCell(j);
                String value1 = getCellValueAsString(cell1, formatter);
                String value2 = getCellValueAsString(cell2, formatter);
                if (value1.equals(value2)) {
                    if (!value1.isEmpty()) {
                        resultRow.createCell(j).setCellValue(value1);
                        result.setColumnWidth(j, 24 * 256);
                    }
                    continue;
                }

                Cell resultCell = resultRow.createCell(j);
                resultCell.setCellStyle(value1.isEmpty() ? addedStyle
                    : value2.isEmpty() ? removedStyle : changedStyle);
                resultCell.setCellValue("Datei 1: " + displayValue(value1)
                    + "\nDatei 2: " + displayValue(value2));
                result.setColumnWidth(j, 24 * 256);

                if (value1.isEmpty()) {
                    onlyInFile2++;
                } else if (value2.isEmpty()) {
                    onlyInFile1++;
                } else {
                    changed++;
                }
            }
        }
        return new ComparisonSummary(changed, onlyInFile1, onlyInFile2);
    }

    private static int lastRowNum(Sheet sheet) {
        return sheet == null ? -1 : sheet.getLastRowNum();
    }

    private static int lastCellNum(Row row) {
        return row == null || row.getLastCellNum() < 0 ? 0 : row.getLastCellNum();
    }

    private static boolean containsSheetName(Set<String> names, String candidate) {
        return names.stream().anyMatch(name -> name.equalsIgnoreCase(candidate));
    }

    private static String getCellValueAsString(Cell cell, DataFormatter formatter) {
        if (cell == null) {
            return "";
        }
        return switch (cell.getCellType()) {
            case STRING -> cell.getStringCellValue();
            case NUMERIC -> formatter.formatCellValue(cell);
            case BOOLEAN -> Boolean.toString(cell.getBooleanCellValue());
            case FORMULA -> "=" + cell.getCellFormula();
            case ERROR -> FormulaError.forInt(cell.getErrorCellValue()).getString();
            default -> "";
        };
    }

    private static String displayValue(String value) {
        return value.isEmpty() ? "(leer)" : value;
    }

    private static CellStyle createFillStyle(Workbook workbook, IndexedColors color) {
        CellStyle style = workbook.createCellStyle();
        style.setFillForegroundColor(color.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        style.setWrapText(true);
        return style;
    }

    private static CellStyle createHeaderStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();
        Font font = workbook.createFont();
        font.setBold(true);
        style.setFont(font);
        style.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        return style;
    }

    private static void createSummaryHeader(Sheet sheet, CellStyle headerStyle) {
        Row row = sheet.createRow(0);
        String[] headers = {"Tabellenblatt", "Geänderte Zellen", "Nur in Datei 1", "Nur in Datei 2", "Hinweis"};
        for (int i = 0; i < headers.length; i++) {
            Cell cell = row.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }
        sheet.createFreezePane(0, 1);
    }

    private static void writeSummaryRow(
        Sheet sheet,
        int rowIndex,
        String sheetName,
        ComparisonSummary summary,
        String note
    ) {
        Row row = sheet.createRow(rowIndex);
        row.createCell(0).setCellValue(sheetName);
        row.createCell(1).setCellValue(summary.changed());
        row.createCell(2).setCellValue(summary.onlyInFile1());
        row.createCell(3).setCellValue(summary.onlyInFile2());
        int differenceCount = summary.changed() + summary.onlyInFile1() + summary.onlyInFile2();
        String status = note.isEmpty()
            ? differenceCount == 0 ? "Keine Unterschiede" : "Unterschiede gefunden"
            : note;
        row.createCell(4).setCellValue(status);
    }

    private record ComparisonSummary(int changed, int onlyInFile1, int onlyInFile2) {
    }
}
