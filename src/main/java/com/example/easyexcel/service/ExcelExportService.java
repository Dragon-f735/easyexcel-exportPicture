package com.example.easyexcel.service;

import com.alibaba.excel.EasyExcel;
import com.example.easyexcel.handler.ImageWriteHandler;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.core.io.ClassPathResource;
import org.springframework.stereotype.Service;

import jakarta.servlet.http.HttpServletResponse;
import java.io.IOException;
import java.io.InputStream;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.util.Map;

@Service
public class ExcelExportService {

    @Value("${image.base-path:./src/main/resources/static/images/}")
    private String imageBasePath;

    public void exportWithImages(String templatePath, String fileName,
                                  Map<String, Object> data,
                                  HttpServletResponse response) throws IOException {

        response.setContentType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        response.setCharacterEncoding("utf-8");
        String encodedFileName = URLEncoder.encode(fileName, StandardCharsets.UTF_8).replaceAll("\\+", "%20");
        response.setHeader("Content-disposition", "attachment;filename*=utf-8''" + encodedFileName + ".xlsx");

        ClassPathResource templateResource = new ClassPathResource(templatePath);

        try (InputStream templateInputStream = templateResource.getInputStream()) {
            EasyExcel.write(response.getOutputStream())
                    .withTemplate(templateInputStream)
                    .registerWriteHandler(new ImageWriteHandler(data, imageBasePath))
                    .sheet()
                    .doFill(data);
        }
    }
}