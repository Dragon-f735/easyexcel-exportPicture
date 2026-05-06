package com.example.easyexcel.handler;

import com.alibaba.excel.write.handler.WorkbookWriteHandler;
import com.alibaba.excel.write.metadata.holder.WriteSheetHolder;
import com.alibaba.excel.write.metadata.holder.WriteWorkbookHolder;
import com.example.easyexcel.util.ImageLayoutUtil;
import com.example.easyexcel.util.ImagePlaceholderParser;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.util.IOUtils;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.imageio.ImageIO;
import java.awt.image.BufferedImage;
import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.util.List;
import java.util.Map;
import java.util.Optional;

public class ImageWriteHandler implements WorkbookWriteHandler {

    private static final Logger log = LoggerFactory.getLogger(ImageWriteHandler.class);
    private static final int MAX_IMAGE_COUNT = 9;
    private static final double PADDING_RATIO = 0.9; // 图片占网格90%空间，留边距

    private final Map<String, Object> dataMap;
    private final String imageBasePath;

    public ImageWriteHandler(Map<String, Object> dataMap, String imageBasePath) {
        this.dataMap = dataMap;
        this.imageBasePath = imageBasePath;
    }

    @Override
    public void afterWorkbookDispose(WriteWorkbookHolder writeWorkbookHolder) {
        Sheet sheet = writeWorkbookHolder.getWorkbook().getSheetAt(0);
        Workbook workbook = writeWorkbookHolder.getWorkbook();
        Drawing<?> drawing = sheet.createDrawingPatriarch();
        CreationHelper helper = workbook.getCreationHelper();

        // 遍历所有行和单元格，查找图片占位符
        for (Row row : sheet) {
            for (Cell cell : row) {
                if (cell.getCellType() != CellType.STRING) {
                    continue;
                }

                String cellValue = cell.getStringCellValue();
                Optional<String> fieldNameOpt = ImagePlaceholderParser.parse(cellValue);

                if (fieldNameOpt.isEmpty()) {
                    continue;
                }

                String fieldName = fieldNameOpt.get();
                Object imageData = dataMap.get(fieldName);

                if (!(imageData instanceof List)) {
                    log.warn("Field {} is not a list, skipping", fieldName);
                    cell.setCellValue("");
                    continue;
                }

                @SuppressWarnings("unchecked")
                List<String> imagePaths = (List<String>) imageData;

                if (imagePaths.isEmpty()) {
                    cell.setCellValue("");
                    continue;
                }

                // 限制图片数量
                List<String> limitedPaths = imagePaths.stream()
                        .limit(MAX_IMAGE_COUNT)
                        .toList();

                // 获取单元格范围（考虑合并）
                CellRangeAddress mergedRegion = findMergedRegion(sheet,
                        cell.getRowIndex(), cell.getColumnIndex());

                // 插入图片
                insertImages(drawing, helper, cell, mergedRegion, limitedPaths);

                // 清除占位符文本
                cell.setCellValue("");
            }
        }
    }

    private CellRangeAddress findMergedRegion(Sheet sheet, int rowIndex, int colIndex) {
        for (CellRangeAddress region : sheet.getMergedRegions()) {
            if (region.isInRange(rowIndex, colIndex)) {
                return region;
            }
        }
        // 没有合并，返回单个单元格范围
        return new CellRangeAddress(rowIndex, rowIndex, colIndex, colIndex);
    }

    private void insertImages(Drawing<?> drawing, CreationHelper helper,
                               Cell cell, CellRangeAddress region, List<String> imagePaths) {
        int startRow = region.getFirstRow();
        int endRow = region.getLastRow();
        int startCol = region.getFirstColumn();
        int endCol = region.getLastColumn();

        // 计算网格布局
        int[] grid = ImageLayoutUtil.calculateGrid(imagePaths.size());
        int rows = grid[0];
        int cols = grid[1];

        // 获取合并单元格的像素尺寸（估算）
        // POI中列宽单位是1/256字符宽度，约等于8像素
        // 行高单位是1/20点，约等于1.33像素
        int totalWidthPixels = calculateCellWidthPixels(cell.getSheet(), startCol, endCol);
        int totalHeightPixels = calculateCellHeightPixels(cell.getSheet(), startRow, endRow);

        // 每个网格的尺寸
        int gridWidth = (int) (totalWidthPixels / cols * PADDING_RATIO);
        int gridHeight = (int) (totalHeightPixels / rows * PADDING_RATIO);

        for (int i = 0; i < imagePaths.size(); i++) {
            String imagePath = imagePaths.get(i);
            try {
                byte[] imageBytes = readImage(imagePath);
                if (imageBytes == null) {
                    continue;
                }

                // 计算图片在网格中的位置
                int[] gridPos = ImageLayoutUtil.calculateGridPosition(i, rows, cols);
                int gridRow = gridPos[0];
                int gridCol = gridPos[1];

                // 计算图片实际尺寸
                int[] imageDim = getImageDimension(imagePath);
                int[] scaledDim = ImageLayoutUtil.calculateScaledDimension(
                        imageDim[0], imageDim[1], gridWidth, gridHeight);

                // 计算在合并单元格内的偏移位置（居中）
                int cellWidthUnits = totalWidthPixels * 256 / 8; // 转换为POI单位
                int cellHeightUnits = totalHeightPixels * 128 / 13; // 转换为POI单位

                int gridWidthUnits = cellWidthUnits / cols;
                int gridHeightUnits = cellHeightUnits / rows;

                // 居中放置
                int dx1 = gridCol * gridWidthUnits + (gridWidthUnits - scaledDim[0] * 256 / 8) / 2;
                int dy1 = gridRow * gridHeightUnits + (gridHeightUnits - scaledDim[1] * 128 / 13) / 2;
                int dx2 = dx1 + scaledDim[0] * 256 / 8;
                int dy2 = dy1 + scaledDim[1] * 128 / 13;

                // 创建锚点并插入图片
                ClientAnchor anchor = helper.createClientAnchor();
                anchor.setCol1(startCol);
                anchor.setRow1(startRow);
                anchor.setCol2(endCol + 1);
                anchor.setRow2(endRow + 1);
                anchor.setDx1(dx1);
                anchor.setDy1(dy1);
                anchor.setDx2(dx2);
                anchor.setDy2(dy2);
                anchor.setAnchorType(ClientAnchor.AnchorType.MOVE_AND_RESIZE);

                int pictureIdx = cell.getSheet().getWorkbook().addPicture(
                        imageBytes, Workbook.PICTURE_TYPE_PNG);
                drawing.createPicture(anchor, pictureIdx);

            } catch (Exception e) {
                log.error("Failed to insert image: {}", imagePath, e);
            }
        }
    }

    private int calculateCellWidthPixels(Sheet sheet, int startCol, int endCol) {
        int totalWidth = 0;
        for (int col = startCol; col <= endCol; col++) {
            totalWidth += sheet.getColumnWidthInPixels(col);
        }
        return totalWidth;
    }

    private int calculateCellHeightPixels(Sheet sheet, int startRow, int endRow) {
        int totalHeight = 0;
        for (int row = startRow; row <= endRow; row++) {
            Row sheetRow = sheet.getRow(row);
            if (sheetRow != null) {
                totalHeight += sheetRow.getHeightInPoints() * 4 / 3; // 点转像素近似
            } else {
                totalHeight += sheet.getDefaultRowHeightInPoints() * 4 / 3;
            }
        }
        return totalHeight;
    }

    private byte[] readImage(String imagePath) throws IOException {
        File imageFile = new File(imageBasePath, imagePath);
        if (!imageFile.exists()) {
            log.warn("Image file not found: {}", imageFile.getAbsolutePath());
            return null;
        }
        try (FileInputStream fis = new FileInputStream(imageFile)) {
            return IOUtils.toByteArray(fis);
        }
    }

    private int[] getImageDimension(String imagePath) throws IOException {
        File imageFile = new File(imageBasePath, imagePath);
        BufferedImage img = ImageIO.read(imageFile);
        if (img == null) {
            return new int[]{100, 100}; // 默认尺寸
        }
        return new int[]{img.getWidth(), img.getHeight()};
    }
}
