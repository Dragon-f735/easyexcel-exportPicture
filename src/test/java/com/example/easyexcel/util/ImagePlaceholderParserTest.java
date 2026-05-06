package com.example.easyexcel.util;

import org.junit.jupiter.api.Test;
import static org.junit.jupiter.api.Assertions.*;
import java.util.Optional;

class ImagePlaceholderParserTest {

    @Test
    void parse_validPlaceholder_returnsFieldName() {
        Optional<String> result = ImagePlaceholderParser.parse("{.images:productImages}");
        assertTrue(result.isPresent());
        assertEquals("productImages", result.get());
    }

    @Test
    void parse_invalidPlaceholder_empty() {
        Optional<String> result = ImagePlaceholderParser.parse("{productName}");
        assertFalse(result.isPresent());
    }

    @Test
    void parse_emptyString_empty() {
        Optional<String> result = ImagePlaceholderParser.parse("");
        assertFalse(result.isPresent());
    }

    @Test
    void parse_null_empty() {
        Optional<String> result = ImagePlaceholderParser.parse(null);
        assertFalse(result.isPresent());
    }

    @Test
    void isImagePlaceholder_valid_true() {
        assertTrue(ImagePlaceholderParser.isImagePlaceholder("{.images:field}"));
    }

    @Test
    void isImagePlaceholder_normalPlaceholder_false() {
        assertFalse(ImagePlaceholderParser.isImagePlaceholder("{field}"));
    }
}
