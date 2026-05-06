package com.example.easyexcel.controller;

import com.example.easyexcel.service.ExcelExportService;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;

import java.io.IOException;
import java.util.Arrays;
import java.util.HashMap;
import java.util.Map;

@RestController
@RequestMapping("/api/excel")
public class ExcelExportController {

    private final ExcelExportService excelExportService;

    public ExcelExportController(ExcelExportService excelExportService) {
        this.excelExportService = excelExportService;
    }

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
}