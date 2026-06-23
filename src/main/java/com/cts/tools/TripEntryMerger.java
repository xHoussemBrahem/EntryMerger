package com.cts.tools;


import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.time.Duration;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.List;
import java.io.File;

import static java.lang.Math.abs;

public class TripEntryMerger {

    private static final int START_DATE_COL = 0;
    private static final int END_DATE_COL = 1;
    private static final int START_PLACE_COL = 4;
    private static final int END_PLACE_COL = 5;
    private static final int START_KM_COL = 6;
    private static final int END_KM_COL = 7;
    private static final int DURATION = 8;

    private static final DateTimeFormatter DATE_FORMAT =
            DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss");

    private static final LocalDateTime CUT_OFF_DATE =
            LocalDateTime.of(2026, 1, 1, 0, 0, 0);

    public static void main(String[] args) throws Exception {

        if (args.length != 2) {
            System.out.println("Usage:");
            System.out.println("java TripMerger <input.xlsx> <output.xlsx>");
            System.exit(1);
        }

        String inputFile = args[0];
        String outputFile = args[1];

        File input = new File(inputFile);

        if (!input.exists()) {
            throw new IllegalArgumentException(
                    "Input file does not exist: " + inputFile);
        }

        File output = new File(outputFile);

        // Create parent directories if needed
        File parent = output.getParentFile();
        if (parent != null && !parent.exists()) {
            parent.mkdirs();
        }

        try (
                FileInputStream fis = new FileInputStream(input);
                Workbook inputWorkbook = WorkbookFactory.create(fis);
                Workbook outputWorkbook = new XSSFWorkbook()
        ) {

            Sheet inputSheet = inputWorkbook.getSheetAt(0);
            Sheet outputSheet = outputWorkbook.createSheet("Merged");

            int outputRowIndex = 0;

            // Copy header
            Row header = inputSheet.getRow(0);
            Row outputHeader = outputSheet.createRow(outputRowIndex++);
            copyRow(header, outputHeader);

            List<Row> pendingRows = new ArrayList<>();

            for (int i = 2; i <= inputSheet.getLastRowNum(); i++) {

                Row row = inputSheet.getRow(i);

                if (row == null) {
                    continue;
                }

                if(LocalDateTime.parse(row.getCell(START_DATE_COL).getStringCellValue(),DATE_FORMAT).isBefore(CUT_OFF_DATE)){
                    continue;
                }

                else if((row.getCell(END_KM_COL).getNumericCellValue()-row.getCell(START_KM_COL).getNumericCellValue())/row.getCell(DURATION).getNumericCellValue()>2.5){
                    continue;
                }
                else
                if((row.getCell(START_KM_COL).getNumericCellValue())>=row.getCell(END_KM_COL).getNumericCellValue()){
                    continue;
                }
                if(row.getCell(DURATION).getNumericCellValue()<5){
                    continue;
                }

//                else {
//                    continue;
//                }


                if (isComplete(row)) {

                    if (pendingRows.isEmpty()) {
                        Row outRow = outputSheet.createRow(outputRowIndex++);
                        copyRow(row, outRow);
                    } else {

                        pendingRows.add(row);

                        Row merged = outputSheet.createRow(outputRowIndex++);
                        writeMergedRow(pendingRows, merged);

                        pendingRows.clear();
                    }

                } else {
                    pendingRows.add(row);
                }
            }

            // Optional: write remaining incomplete rows untouched
            for (Row row : pendingRows) {
                Row outRow = outputSheet.createRow(outputRowIndex++);
                copyRow(row, outRow);
            }

            try (FileOutputStream fos = new FileOutputStream(outputFile)) {
                outputWorkbook.write(fos);
            }

            XLSXStyler.main(new String[]{outputFile,outputFile});

            System.out.println("Done. Output written to " + outputFile);
        }
    }

    private static boolean isComplete(Row row) {

        String endDate = getString(row.getCell(END_DATE_COL));
        double endKm = getDouble(row.getCell(END_KM_COL));
        return !endDate.isBlank() && endKm > 0;
    }

    private static void writeMergedRow(List<Row> rows, Row output) {

        Row template = rows.get(rows.size() - 1);

        // Copy everything from final complete row first
        copyRow(template, output);

        LocalDateTime earliestStart = null;
        String startPlace = "";

        LocalDateTime latestEnd = null;
        String endPlace = "";

        double lowestStartKm = Double.MAX_VALUE;
        double highestEndKm = 0;

        for (Row row : rows) {

            String startDateStr = getString(row.getCell(START_DATE_COL));
            String endDateStr = getString(row.getCell(END_DATE_COL));

            String currentStartPlace =
                    getString(row.getCell(START_PLACE_COL));

            String currentEndPlace =
                    getString(row.getCell(END_PLACE_COL));

            double startKm =
                    getDouble(row.getCell(START_KM_COL));

            double endKm =
                    getDouble(row.getCell(END_KM_COL));

            if (!startDateStr.isBlank()) {

                LocalDateTime startDate =
                        LocalDateTime.parse(startDateStr, DATE_FORMAT);

                if (earliestStart == null ||
                        startDate.isBefore(earliestStart)) {

                    earliestStart = startDate;
                    startPlace = currentStartPlace;
                }

            }

            if (startKm > 0 && startKm < lowestStartKm) {
                lowestStartKm = startKm;
            }

            if (!endDateStr.isBlank()) {

                LocalDateTime endDate =
                        LocalDateTime.parse(endDateStr, DATE_FORMAT);

                if (latestEnd == null ||
                        endDate.isAfter(latestEnd)) {

                    latestEnd = endDate;
                    endPlace = currentEndPlace;
                }
            }

            if (endKm > highestEndKm) {
                highestEndKm = endKm;
            }
        }

        output.getCell(START_DATE_COL)
                .setCellValue(earliestStart.format(DATE_FORMAT));

        output.getCell(END_DATE_COL)
                .setCellValue(latestEnd.format(DATE_FORMAT));

        output.getCell(START_PLACE_COL)
                .setCellValue(startPlace);

        output.getCell(END_PLACE_COL)
                .setCellValue(endPlace);

        output.getCell(START_KM_COL)
                .setCellValue(lowestStartKm);

        output.getCell(END_KM_COL)
                .setCellValue(highestEndKm);
        output.getCell(DURATION)
                .setCellValue(abs(Duration.between(latestEnd,earliestStart).toMinutes()));
    }

    private static void copyRow(Row source, Row target) {

        for (int i = 0; i < source.getLastCellNum(); i++) {

            Cell src = source.getCell(i);
            Cell dst = target.createCell(i);

            if (src == null) {
                continue;
            }

            switch (src.getCellType()) {

                case STRING ->
                        dst.setCellValue(src.getStringCellValue());

                case NUMERIC ->
                        dst.setCellValue(src.getNumericCellValue());

                case BOOLEAN ->
                        dst.setCellValue(src.getBooleanCellValue());

                default -> {
                }
            }
        }
    }

    private static String getString(Cell cell) {

        if (cell == null) {
            return "";
        }

        return switch (cell.getCellType()) {
            case STRING -> cell.getStringCellValue().trim();
            case NUMERIC -> String.valueOf(cell.getNumericCellValue());
            default -> "";
        };
    }

    private static double getDouble(Cell cell) {

        if (cell == null) {
            return 0;
        }

        try {

            if (cell.getCellType() == CellType.NUMERIC) {
                return cell.getNumericCellValue();
            }

            String value = cell.getStringCellValue()
                    .replace(",", ".")
                    .trim();

            if (value.isEmpty()) {
                return 0;
            }

            return Double.parseDouble(value);

        } catch (Exception e) {
            return 0;
        }
    }
}

