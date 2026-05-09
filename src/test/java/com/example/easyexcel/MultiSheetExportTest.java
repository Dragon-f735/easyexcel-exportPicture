package com.example.easyexcel;

import com.example.easyexcel.util.EasyExcelImageExporter;
import org.apache.poi.ss.usermodel.*;
import org.junit.jupiter.api.Test;

import java.io.*;
import java.util.*;

public class MultiSheetExportTest {

    @Test
    public void testMultiSheetExport() throws Exception {
        // Prepare test data
        List<Map<String, Object>> sheetDataList = new ArrayList<>();
        List<String> sheetNames = new ArrayList<>();

        // Sheet 1
        Map<String, Object> data1 = new HashMap<>();
        data1.put("productName", "iPhone 15");
        data1.put("productPrice", "¥9,999");
        data1.put("productDescription", "Apple phone");
        data1.put("productImages", Arrays.asList(
                "img.png"
        ));
        sheetDataList.add(data1);
        sheetNames.add("iPhone");

        // Sheet 2
        Map<String, Object> data2 = new HashMap<>();
        data2.put("productName", "MacBook Pro");
        data2.put("productPrice", "¥14,999");
        data2.put("productDescription", "Apple laptop");
        data2.put("productImages", Arrays.asList(
                "img.png",
                "img_1.png"
        ));
        sheetDataList.add(data2);
        sheetNames.add("MacBook");

        // Sheet 3
        Map<String, Object> data3 = new HashMap<>();
        data3.put("productName", "iPad Pro");
        data3.put("productPrice", "¥8,999");
        data3.put("productDescription", "Apple tablet");
        data3.put("productImages", Arrays.asList(
                "img_1.png"
        ));
        sheetDataList.add(data3);
        sheetNames.add("iPad");

        // Export
        File outputFile = new File("output/test-multi-sheet.xlsx");
        outputFile.getParentFile().mkdirs();

        try (FileOutputStream fos = new FileOutputStream(outputFile)) {
            EasyExcelImageExporter.exportMultiSheet(
                    "src/main/resources/templates/product_export_template.xlsx",
                    sheetDataList,
                    sheetNames,
                    "./src/main/resources/static/images/",
                    fos
            );
        }

        // Verify
        try (FileInputStream fis = new FileInputStream(outputFile);
             Workbook wb = WorkbookFactory.create(fis)) {

            System.out.println("=== VERIFICATION ===");
            System.out.println("Number of sheets: " + wb.getNumberOfSheets());

            assert wb.getNumberOfSheets() == 3 : "Expected 3 sheets, got " + wb.getNumberOfSheets();

            for (int i = 0; i < wb.getNumberOfSheets(); i++) {
                Sheet sheet = wb.getSheetAt(i);
                String expectedName = sheetNames.get(i);
                System.out.println("Sheet " + i + ": " + sheet.getSheetName() + " (expected: " + expectedName + ")");
                assert sheet.getSheetName().equals(expectedName) :
                        "Sheet " + i + " name mismatch: " + sheet.getSheetName() + " != " + expectedName;

                // Check product name in sheet
                Row row = sheet.getRow(1); // Product name should be in row 1 (after header)
                if (row != null) {
                    Cell cell = row.getCell(1);
                    if (cell != null && cell.getCellType() == CellType.STRING) {
                        System.out.println("  Product name: " + cell.getStringCellValue());
                    }
                }

                // Check images - POI stores images at workbook level
                List<?> allPictures = wb.getAllPictures();
                System.out.println("  Total pictures in workbook: " + allPictures.size());

                // Also check for drawing
                org.apache.poi.xssf.usermodel.XSSFDrawing drawing = ((org.apache.poi.xssf.usermodel.XSSFSheet)sheet).getDrawingPatriarch();
                System.out.println("  Drawing exists: " + (drawing != null));
                if (drawing != null) {
                    System.out.println("    Drawing shapes count: " + drawing.getShapes().size());
                }
            }

            System.out.println("\nAll checks passed!");
        }
    }

    @Test
    public void testSingleSheetHasImages() throws Exception {
        // First verify single sheet export creates images
        Map<String, Object> data = new HashMap<>();
        data.put("productName", "iPhone 15");
        data.put("productPrice", "¥9,999");
        data.put("productDescription", "Apple phone");
        data.put("productImages", Arrays.asList(
                "img.png"
        ));

        File outputFile = new File("output/test-single.xlsx");
        outputFile.getParentFile().mkdirs();

        try (FileOutputStream fos = new FileOutputStream(outputFile)) {
            EasyExcelImageExporter.export(
                    "src/main/resources/templates/product_export_template.xlsx",
                    data,
                    "./src/main/resources/static/images/",
                    fos
            );
        }

        try (FileInputStream fis = new FileInputStream(outputFile);
             Workbook wb = WorkbookFactory.create(fis)) {

            Sheet sheet = wb.getSheetAt(0);
            List<?> allPictures = wb.getAllPictures();
            System.out.println("Single sheet - total pictures in workbook: " + allPictures.size());
            org.apache.poi.xssf.usermodel.XSSFDrawing drawing = ((org.apache.poi.xssf.usermodel.XSSFSheet)sheet).getDrawingPatriarch();
            System.out.println("Single sheet - drawing exists: " + (drawing != null));
            if (drawing != null) {
                System.out.println("Single sheet - drawing shapes: " + drawing.getShapes().size());
            }
            assert allPictures.size() > 0 : "Single sheet should have images";
        }
    }

    public static void main(String[] args) throws Exception {
        MultiSheetExportTest test = new MultiSheetExportTest();
        test.testSingleSheetHasImages();
        System.out.println("---");
        test.testMultiSheetExport();
    }
}
