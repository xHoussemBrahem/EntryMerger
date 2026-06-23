package com.cts.tools;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.util.*;

public class XLSXStyler {

    public static void styleFile(File input, File output) throws Exception {
        if (input.getName().toLowerCase().endsWith(".csv")) {
            styleCsv(input, output);
        } else {
            styleXlsx(input, output);
        }
    }

    private static void styleXlsx(File input, File output) throws Exception {
        try (FileInputStream fis = new FileInputStream(input);
             Workbook workbook = WorkbookFactory.create(fis)) {

            Sheet sheet = workbook.getSheetAt(0);
            applyStyle(workbook, sheet);

            try (FileOutputStream fos = new FileOutputStream(output)) {
                workbook.write(fos);
            }
        }
    }

    private static void styleCsv(File input, File output) throws Exception {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Sheet1");

        try (BufferedReader br = new BufferedReader(new FileReader(input))) {
            String line;
            int rowIdx = 0;

            while ((line = br.readLine()) != null) {
                Row row = sheet.createRow(rowIdx++);
                String[] cells = line.split(",", -1);

                for (int i = 0; i < cells.length; i++) {
                    row.createCell(i).setCellValue(cells[i]);
                }
            }
        }

        applyStyle(workbook, sheet);

        try (FileOutputStream fos = new FileOutputStream(output)) {
            workbook.write(fos);
        }
    }

    private static void applyStyle(Workbook workbook, Sheet sheet) {

        int lastCol = sheet.getRow(1) != null ? sheet.getRow(1).getLastCellNum() : 10;

        // -------- Styles --------
        CellStyle titleStyle = workbook.createCellStyle();
        Font titleFont = workbook.createFont();
        titleFont.setBold(true);
        titleFont.setFontHeightInPoints((short) 16);
        titleFont.setFontName("Arial");
        titleStyle.setFont(titleFont);
        titleStyle.setAlignment(HorizontalAlignment.CENTER);

        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerFont.setFontName("Arial");
        headerStyle.setFont(headerFont);
        headerStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        setBorders(headerStyle);

        CellStyle dataStyle = workbook.createCellStyle();
        Font dataFont = workbook.createFont();
        dataFont.setFontName("Arial");
        dataStyle.setFont(dataFont);
        setBorders(dataStyle);

        // -------- Title row (row 0) --------
        Row titleRow = sheet.getRow(0);
        if (titleRow != null) {
            Cell titleCell = titleRow.getCell(0);
            if (titleCell != null) titleCell.setCellStyle(titleStyle);

            sheet.addMergedRegion(new org.apache.poi.ss.util.CellRangeAddress(
                    0, 0, 0, lastCol
            ));
        }

        // -------- Header row (row 1) --------
        Row headerRow = sheet.getRow(1);
        if (headerRow != null) {
            for (Cell cell : headerRow) {
                cell.setCellStyle(headerStyle);
            }
        }

        // -------- Data rows --------
        for (int i = 2; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row == null) continue;

            for (Cell cell : row) {
                cell.setCellStyle(dataStyle);
            }
        }

        // -------- Auto-size columns --------
        if (headerRow != null) {
            for (int i = 0; i < headerRow.getLastCellNum(); i++) {
                sheet.autoSizeColumn(i);
            }
        }
    }

    private static void setBorders(CellStyle style) {
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);
    }

    // -------- CLI entry point --------
    public static void main(String[] args) throws Exception {
        if (args.length < 2) {
            System.out.println("Usage: java XLSXStyler <input-file> <output-file>");
            return;
        }

        File input = new File(args[0]);
        File output = new File(args[1]);

        if (!output.exists()) {
            output.getParentFile().mkdirs();
            output.createNewFile();
        }

        styleFile(input, output);
        System.out.println("Styled file written to: " + output.getAbsolutePath());
    }
}
