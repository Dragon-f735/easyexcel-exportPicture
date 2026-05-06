package com.example.easyexcel.util;

import java.util.Optional;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class ImagePlaceholderParser {

    private static final Pattern IMAGE_PLACEHOLDER_PATTERN =
            Pattern.compile("\\{\\.images:([a-zA-Z0-9_]+)\\}");

    /**
     * 解析图片占位符
     * @param cellValue 单元格内容
     * @return 字段名，如果不是图片占位符则返回empty
     */
    public static Optional<String> parse(String cellValue) {
        if (cellValue == null || cellValue.trim().isEmpty()) {
            return Optional.empty();
        }

        Matcher matcher = IMAGE_PLACEHOLDER_PATTERN.matcher(cellValue.trim());
        if (matcher.find()) {
            return Optional.of(matcher.group(1));
        }
        return Optional.empty();
    }

    /**
     * 判断是否是图片占位符
     * @param cellValue 单元格内容
     * @return true如果是图片占位符
     */
    public static boolean isImagePlaceholder(String cellValue) {
        return parse(cellValue).isPresent();
    }
}
