package com.example.easyexcel.util;

import org.junit.jupiter.api.Test;
import static org.junit.jupiter.api.Assertions.*;

class ImageLayoutUtilTest {

    @Test
    void calculateGrid_1Image_returns1x1() {
        int[] grid = ImageLayoutUtil.calculateGrid(1);
        assertEquals(1, grid[0]); // rows
        assertEquals(1, grid[1]); // cols
    }

    @Test
    void calculateGrid_2Images_returns1x2() {
        int[] grid = ImageLayoutUtil.calculateGrid(2);
        assertEquals(1, grid[0]);
        assertEquals(2, grid[1]);
    }

    @Test
    void calculateGrid_3Images_returns2x2() {
        int[] grid = ImageLayoutUtil.calculateGrid(3);
        assertEquals(2, grid[0]);
        assertEquals(2, grid[1]);
    }

    @Test
    void calculateGrid_4Images_returns2x2() {
        int[] grid = ImageLayoutUtil.calculateGrid(4);
        assertEquals(2, grid[0]);
        assertEquals(2, grid[1]);
    }

    @Test
    void calculateGrid_5Images_returns2x3() {
        int[] grid = ImageLayoutUtil.calculateGrid(5);
        assertEquals(2, grid[0]);
        assertEquals(3, grid[1]);
    }

    @Test
    void calculateGrid_9Images_returns3x3() {
        int[] grid = ImageLayoutUtil.calculateGrid(9);
        assertEquals(3, grid[0]);
        assertEquals(3, grid[1]);
    }

    @Test
    void calculateScaledDimension_keepAspectRatio() {
        // 原图 800x600，目标网格 100x100
        int[] scaled = ImageLayoutUtil.calculateScaledDimension(800, 600, 100, 100);
        assertEquals(100, scaled[0]); // width
        assertEquals(75, scaled[1]);  // height (保持4:3比例)
    }

    @Test
    void calculateGridPosition_validIndex_returnsCorrectPosition() {
        // 2x2网格，索引0(左上), 1(右上), 2(左下), 3(右下)
        int[] pos = ImageLayoutUtil.calculateGridPosition(1, 2, 2);
        assertEquals(0, pos[0]); // row index
        assertEquals(1, pos[1]); // col index
    }
}
