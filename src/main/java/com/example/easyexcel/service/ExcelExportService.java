package com.example.easyexcel.service;

import com.example.easyexcel.util.EasyExcelImageExporter;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.core.io.ClassPathResource;
import org.springframework.stereotype.Service;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Map;

@Service
public class ExcelExportService {

    @Value("${image.base-path:./src/main/resources/static/images/}")
    private String imageBasePath;

    @Value("${export.output-path:./output/}")
    private String outputPath;

    /**
     * 保存Excel到本地
     * @param templatePath 模板路径(classpath下)
     * @param outputFileName 输出文件名
     * @param data 填充数据
     * @return 保存后的文件路径
     */
    public String saveToLocal(String templatePath, String outputFileName,
                               Map<String, Object> data) throws IOException {

        // 确保输出目录存在
        File outputDir = new File(outputPath);
        if (!outputDir.exists()) {
            outputDir.mkdirs();
        }

        ClassPathResource template = new ClassPathResource(templatePath);
        File outputFile = new File(outputDir, outputFileName + ".xlsx");

        try (FileOutputStream fos = new FileOutputStream(outputFile)) {
            EasyExcelImageExporter.export(
                    template.getFile().getAbsolutePath(),
                    data,
                    imageBasePath,
                    fos
            );
        }

        return outputFile.getAbsolutePath();
    }
}