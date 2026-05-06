package com.example.easyexcel.util;

import com.alibaba.excel.EasyExcel;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;

import javax.imageio.ImageIO;
import java.awt.image.BufferedImage;
import java.io.*;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.*;

/**
 * 轻量版 EasyExcel 图片导出工具
 */
public class EasyExcelImageExporter {

    private static final int MAX_IMAGES = 9;

    // 记录每个图片字段的信息
    private static class ImageField {
        String fieldName;
        int row;
        int col;
        CellRangeAddress range;
        List<String> imagePaths;

        ImageField(String fieldName, int row, int col, CellRangeAddress range, List<String> imagePaths) {
            this.fieldName = fieldName;
            this.row = row;
            this.col = col;
            this.range = range;
            this.imagePaths = imagePaths;
        }
    }

    public static void export(String templatePath, Map<String, Object> data,
                               String imageBasePath, OutputStream outputStream) throws IOException {

        System.out.println("==== 开始处理Excel导出 ====");

        List<ImageField> imageFields = new ArrayList<>();

        // ============== 第一步: 打开模板，识别所有图片占位符 ============
        try (FileInputStream fis = new FileInputStream(templatePath);
             Workbook workbook = WorkbookFactory.create(fis)) {

            Sheet sheet = workbook.getSheetAt(0);
            System.out.println("模板已打开，最后一行: " + sheet.getLastRowNum());

            int maxRow = Math.min(sheet.getLastRowNum(), 100);
            int foundCount = 0;

            for (int r = 0; r <= maxRow; r++) {
                Row row = sheet.getRow(r);
                if (row == null) continue;

                for (Cell cell : row) {
                    if (cell.getCellType() != CellType.STRING) continue;

                    String value = cell.getStringCellValue();
                    Optional<String> fieldOpt = ImagePlaceholderParser.parse(value);

                    if (fieldOpt.isPresent()) {
                        String fieldName = fieldOpt.get();
                        foundCount++;

                        // 获取图片数据
                        Object imgData = data.get(fieldName);
                        if (imgData instanceof List) {
                            @SuppressWarnings("unchecked")
                            List<String> paths = (List<String>) imgData;
                            CellRangeAddress range = getMergedRange(sheet, r, cell.getColumnIndex());

                            imageFields.add(new ImageField(fieldName, r, cell.getColumnIndex(), range, paths));
                            System.out.println("[" + foundCount + "] 图片字段: " + fieldName + ", 图片数: " + paths.size());
                        } else {
                            System.out.println("[" + foundCount + "] 警告: 字段 '" + fieldName + "' 不是List类型");
                        }

                        // 清空占位符
                        cell.setCellValue("");
                    }
                }
            }

            System.out.println("共找到 " + imageFields.size() + " 个图片占位符");

            // ============== 第二步: 保存清空后的模板 ============
            File tempTemplate = File.createTempFile("excel-tpl-", ".xlsx");
            try (FileOutputStream fos = new FileOutputStream(tempTemplate)) {
                workbook.write(fos);
            }

            // ============== 第三步: EasyExcel填充普通字段 ============
            File tempFilled = File.createTempFile("excel-filled-", ".xlsx");
            try (FileOutputStream fos = new FileOutputStream(tempFilled)) {
                EasyExcel.write(fos).withTemplate(tempTemplate.getAbsolutePath()).sheet().doFill(data);
            }

            // ============== 第四步: 插入所有图片 ============
            try (FileInputStream fis2 = new FileInputStream(tempFilled);
                 Workbook filledWorkbook = WorkbookFactory.create(fis2)) {

                Sheet filledSheet = filledWorkbook.getSheetAt(0);
                Drawing<?> drawing = filledSheet.createDrawingPatriarch();
                CreationHelper helper = filledWorkbook.getCreationHelper();

                for (ImageField field : imageFields) {
                    insertImages(filledSheet, drawing, helper, field, imageBasePath);
                }

                // ============== 第五步: 输出最终文件 ============
                filledWorkbook.write(outputStream);
                System.out.println("==== 导出完成 ====");
            }

            // 清理临时文件
            tempTemplate.delete();
            tempFilled.delete();
        }
    }

    private static void insertImages(Sheet sheet, Drawing<?> drawing, CreationHelper helper,
                                      ImageField field, String imageBasePath) {
        if (field.imagePaths == null || field.imagePaths.isEmpty()) {
            System.out.println("跳过字段 '" + field.fieldName + "': 无图片");
            return;
        }

        List<String> limitedPaths = field.imagePaths.stream().limit(MAX_IMAGES).toList();

        // 先获取合并单元格范围
        int cellStartCol = field.range.getFirstColumn();
        int cellStartRow = field.range.getFirstRow();
        int cellEndCol = field.range.getLastColumn();
        int cellEndRow = field.range.getLastRow();
        int totalCellCols = cellEndCol - cellStartCol + 1;  // 总列数
        int totalCellRows = cellEndRow - cellStartRow + 1;   // 总行数

        // 计算网格布局
        int imgCount = limitedPaths.size();

        // ✅ 根据合并单元格形状智能选择排列方向
        // 高 > 宽（竖长）→ 上下排列
        // 宽 > 高（横长）→ 左右排列
        boolean isVertical = totalCellRows > totalCellCols;

        int cols, rows;
        if (isVertical) {
            // 竖长单元格 → 上下排列：1列 × N行
            cols = 1;
            rows = imgCount;
        } else {
            // 横长单元格 → 左右排列：N列 × 1行
            cols = imgCount;
            rows = 1;
        }

        System.out.println("处理字段 '" + field.fieldName + "': 插入 " + imgCount + " 张图片");
        System.out.println("  合并单元格范围: 列" + cellStartCol + "-" + cellEndCol
                + " (共" + totalCellCols + "列), 行" + cellStartRow + "-" + cellEndRow
                + " (共" + totalCellRows + "行)");
        System.out.println("  单元格形状: " + (isVertical ? "竖长" : "横长") + ", 排列方式: " + (isVertical ? "上下" : "左右"));
        System.out.println("  网格布局: " + rows + "行 × " + cols + "列");

        // 每个网格占据多少个单元格
        double cellsPerCol = (double) totalCellCols / cols;
        double cellsPerRow = (double) totalCellRows / rows;

        // 边距 (在每个网格单元格内的边距)
        int margin = 30;

        for (int i = 0; i < imgCount; i++) {
            String path = limitedPaths.get(i);
            try {
                java.nio.file.Path imgPath = path.contains(":") || path.startsWith("/")
                        ? Paths.get(path)
                        : Paths.get(imageBasePath, path);

                byte[] bytes = Files.readAllBytes(imgPath);

                // ✅ 读取图片原始尺寸，保持长宽比
                BufferedImage bufferedImage = ImageIO.read(imgPath.toFile());
                double imgRatio = (double) bufferedImage.getWidth() / bufferedImage.getHeight();

                int picType = path.toLowerCase().endsWith(".jpg") || path.toLowerCase().endsWith(".jpeg")
                        ? Workbook.PICTURE_TYPE_JPEG
                        : Workbook.PICTURE_TYPE_PNG;

                int picIdx = sheet.getWorkbook().addPicture(bytes, picType);

                // 计算当前图片在网格中的位置
                int gridRowIdx = i / cols;
                int gridColIdx = i % cols;

                // 为每张图片计算独立的单元格范围
                int imgCol1 = cellStartCol + (int) (gridColIdx * cellsPerCol);
                int imgRow1 = cellStartRow + (int) (gridRowIdx * cellsPerRow);
                int imgCol2 = cellStartCol + (int) ((gridColIdx + 1) * cellsPerCol);
                int imgRow2 = cellStartRow + (int) ((gridRowIdx + 1) * cellsPerRow);

                ClientAnchor anchor = helper.createClientAnchor();
                anchor.setCol1(imgCol1);
                anchor.setRow1(imgRow1);
                anchor.setCol2(imgCol2);
                anchor.setRow2(imgRow2);

                // ✅ 严格保持原始比例，只等比缩小，居中
                // 网格可用空间 (以单元格为单位)
                int gridCellCols = imgCol2 - imgCol1;
                int gridCellRows = imgRow2 - imgRow1;

                // 计算图片在网格内能放的最大尺寸（等比缩小，不拉伸）
                double scaleByWidth = (double) gridCellCols / bufferedImage.getWidth();
                double scaleByHeight = (double) gridCellRows / bufferedImage.getHeight();
                double scale = Math.min(scaleByWidth, scaleByHeight);

                // 图片在网格中实际占据的单元格数
                double imgActualCols = bufferedImage.getWidth() * scale;
                double imgActualRows = bufferedImage.getHeight() * scale;

                // 计算居中偏移（dx/dy 单位 = 1/256 字符宽度/行高度）
                int dxOffset = (int) ((gridCellCols - imgActualCols) * 256 / 2);
                int dyOffset = (int) ((gridCellRows - imgActualRows) * 256 / 2);

                // 最终坐标
                int dx1 = dxOffset + margin;
                int dy1 = dyOffset + margin;
                int dx2 = (int) (imgActualCols * 256) + dxOffset - margin;
                int dy2 = (int) (imgActualRows * 256) + dyOffset - margin;

                anchor.setDx1(dx1);
                anchor.setDy1(dy1);
                anchor.setDx2(dx2);
                anchor.setDy2(dy2);

                anchor.setAnchorType(ClientAnchor.AnchorType.MOVE_AND_RESIZE);
                drawing.createPicture(anchor, picIdx);

                System.out.println("  ✓ 图片 " + (i+1) + " → 单元格: 列" + imgCol1 + "-" + imgCol2
                        + ", 行" + imgRow1 + "-" + imgRow2 + ", 比例: " + String.format("%.2f", imgRatio));

            } catch (Exception e) {
                System.out.println("  ✗ 插入失败: " + path + " -> " + e.getMessage());
                e.printStackTrace();
            }
        }
    }

    private static CellRangeAddress getMergedRange(Sheet sheet, int row, int col) {
        for (CellRangeAddress region : sheet.getMergedRegions()) {
            if (region.isInRange(row, col)) {
                System.out.println("  找到合并区域: " + region);
                return region;
            }
        }
        System.out.println("  未找到合并区域，使用单个单元格");
        return new CellRangeAddress(row, row, col, col);
    }
}
