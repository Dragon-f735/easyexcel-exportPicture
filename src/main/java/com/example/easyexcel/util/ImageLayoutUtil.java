package com.example.easyexcel.util;

public class ImageLayoutUtil {

    /**
     * 根据图片数量计算最佳网格布局
     * @param imageCount 图片数量
     * @return [行数, 列数]
     */
    public static int[] calculateGrid(int imageCount) {
        if (imageCount <= 0) {
            return new int[]{0, 0};
        }
        // 取平方根，列数向上取整
        int cols = (int) Math.ceil(Math.sqrt(imageCount));
        // 行数 = 总数 / 列数，向上取整
        int rows = (int) Math.ceil((double) imageCount / cols);
        return new int[]{rows, cols};
    }

    /**
     * 计算缩放后的图片尺寸，保持宽高比
     * @param originalWidth 原图宽度
     * @param originalHeight 原图高度
     * @param maxWidth 目标最大宽度
     * @param maxHeight 目标最大高度
     * @return [缩放后宽度, 缩放后高度]
     */
    public static int[] calculateScaledDimension(int originalWidth, int originalHeight,
                                                  int maxWidth, int maxHeight) {
        if (originalWidth <= 0 || originalHeight <= 0) {
            return new int[]{maxWidth, maxHeight};
        }

        double widthRatio = (double) maxWidth / originalWidth;
        double heightRatio = (double) maxHeight / originalHeight;
        double scaleFactor = Math.min(widthRatio, heightRatio);

        int scaledWidth = (int) (originalWidth * scaleFactor);
        int scaledHeight = (int) (originalHeight * scaleFactor);

        return new int[]{scaledWidth, scaledHeight};
    }

    /**
     * 计算图片在网格中的行列位置
     * @param index 图片索引(从0开始)
     * @param rows 总行数
     * @param cols 总列数
     * @return [行位置, 列位置]
     */
    public static int[] calculateGridPosition(int index, int rows, int cols) {
        if (index < 0 || rows <= 0 || cols <= 0) {
            return new int[]{0, 0};
        }
        int rowPos = index / cols;
        int colPos = index % cols;
        return new int[]{rowPos, colPos};
    }
}
