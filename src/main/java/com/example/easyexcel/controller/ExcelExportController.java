package com.example.easyexcel.controller;

import com.example.easyexcel.service.ExcelExportService;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;

import jakarta.servlet.http.HttpServletResponse;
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

    @GetMapping("/export-demo")
    public void exportDemo(HttpServletResponse response) throws IOException {
        // 准备演示数据
        Map<String, Object> data = new HashMap<>();
        data.put("productName", "iPhone 15 Pro Max");
        data.put("productPrice", "¥9,999");
        data.put("productDescription", "新一代苹果旗舰手机");

        // 图片路径列表 - 在模板中占位符为 {.images:productImages}
        data.put("productImages", Arrays.asList(
                "iphone1.jpg",
                "iphone2.jpg",
                "iphone3.jpg",
                "iphone4.jpg"
        ));

        excelExportService.exportWithImages(
                "templates/product_export_template.xlsx",
                "产品导出",
                data,
                response
        );
    }
}