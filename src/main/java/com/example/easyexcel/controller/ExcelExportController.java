package com.example.easyexcel.controller;

import com.example.easyexcel.service.ExcelExportService;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;

import java.io.IOException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

@RestController
@RequestMapping("/api/excel")
public class ExcelExportController {

    private final ExcelExportService excelExportService;

    public ExcelExportController(ExcelExportService excelExportService) {
        this.excelExportService = excelExportService;
    }

    /**
     * 单Sheet导出演示
     */
    @GetMapping("/save-demo")
    public String saveDemo() throws IOException {
        // 准备演示数据
        Map<String, Object> data = new HashMap<>();
        data.put("productName", "iPhone 15 Pro Max");
        data.put("productPrice", "¥9,999");
        data.put("productDescription", "新一代苹果旗舰手机");

        // 图片路径列表 - 在模板中占位符为 {.images:productImages}
        data.put("productImages", Arrays.asList(
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\img.png",
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\Snipaste_2025-07-30_20-53-07.png",
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\img_1.png"
        ));

        // 保存到本地
        String filePath = excelExportService.saveToLocal(
                "templates/product_export_template.xlsx",
                "产品导出",
                data
        );

        return "文件已保存到: " + filePath;
    }

    /**
     * 多Sheet导出演示
     * 每个Sheet使用相同模板，但填充不同产品的数据
     */
    @GetMapping("/save-multi-sheet-demo")
    public String saveMultiSheetDemo() throws IOException {
        // 准备多个Sheet的数据
        List<Map<String, Object>> sheetDataList = new ArrayList<>();
        List<String> sheetNames = new ArrayList<>();

        // Sheet 1: iPhone
        Map<String, Object> iphoneData = new HashMap<>();
        iphoneData.put("productName", "iPhone 15 Pro Max");
        iphoneData.put("productPrice", "¥9,999");
        iphoneData.put("productDescription", "苹果旗舰手机");
        iphoneData.put("productImages", Arrays.asList(
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\img.png",
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\Snipaste_2025-07-30_20-53-07.png"
        ));
        sheetDataList.add(iphoneData);
        sheetNames.add("iPhone产品");

        // Sheet 2: MacBook
        Map<String, Object> macbookData = new HashMap<>();
        macbookData.put("productName", "MacBook Pro 14");
        macbookData.put("productPrice", "¥14,999");
        macbookData.put("productDescription", "苹果专业笔记本");
        macbookData.put("productImages", Arrays.asList(
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\img.png",
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\img_1.png"
        ));
        sheetDataList.add(macbookData);
        sheetNames.add("MacBook产品");

        // Sheet 3: iPad
        Map<String, Object> ipadData = new HashMap<>();
        ipadData.put("productName", "iPad Pro 12.9");

        ipadData.put("productPrice", "¥8,999");
        ipadData.put("productDescription", "苹果平板电脑");
        ipadData.put("productImages", Arrays.asList(
                "E:\\AI_PROJECT\\JAVA\\easyexcel\\src\\main\\resources\\static\\images\\img.png"
        ));
        sheetDataList.add(ipadData);
        sheetNames.add("iPad产品");

        // 多Sheet导出到本地
        String filePath = excelExportService.saveMultiSheetToLocal(
                "templates/product_export_template.xlsx",
                "多Sheet产品导出",
                sheetDataList,
                sheetNames
        );

        return "多Sheet文件已保存到: " + filePath + "（共 " + sheetDataList.size() + " 个Sheet）";
    }
}