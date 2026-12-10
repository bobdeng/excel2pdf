package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.pdfbox.pdmodel.font.PDType0Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;

import java.awt.*;
import java.util.ArrayList;
import java.util.List;
import java.util.logging.Level;
import java.util.logging.Logger;

public class CellTextRenderer {
    private static final Logger LOGGER = Logger.getLogger(CellTextRenderer.class.getName());

    private static final float TEXT_PADDING = 2f;
    private static final float LINE_HEIGHT_FACTOR = 1.2f;
    private static final float MIN_CELL_WIDTH = 20f;
    private static final int MAX_LINE_CHARS = 10;

    public static void renderText(PDPageContentStream contentStream, PDFont font, float fontSize,
                                  String text, Color fontColor, float x, float y,
                                  float cellWidth, float cellHeight, boolean autoWrap,
                                  HorizontalAlignment hAlign, VerticalAlignment vAlign) throws Exception {
        if (text == null || text.trim().isEmpty()) {
            return;
        }
        contentStream.saveGraphicsState();
        setupClipping(contentStream, x, y, cellWidth, cellHeight);
        setupTextStyle(contentStream, font, fontSize, fontColor);

        String safeText = stripNonBmpCharacters(text);
        if (font != null) {
            safeText = filterUnsupportedCharacters(safeText, font);
        }
        if (safeText.trim().isEmpty()) {
            contentStream.restoreGraphicsState();
            return;
        }
        List<String> lines;

        if (autoWrap) {
            lines = wrapText(safeText, font, fontSize, cellWidth - 2 * TEXT_PADDING);
        } else {
            lines = new ArrayList<>();
            lines.add(safeText);
        }

        float lineHeight = fontSize * LINE_HEIGHT_FACTOR;
        float totalTextHeight = lines.size() * lineHeight;

        float topPadding = fontSize * 0.5f;
        float textStartY;
        if (vAlign == VerticalAlignment.CENTER) {
            float textBlockHeight = lineHeight * lines.size();
            textStartY = y - (cellHeight - textBlockHeight) / 2 - TEXT_PADDING - (lineHeight - fontSize) - topPadding;
        } else if (vAlign == VerticalAlignment.BOTTOM) {
            textStartY = y - cellHeight + totalTextHeight - TEXT_PADDING - (lineHeight - fontSize) - topPadding;
        } else {
            textStartY = y - TEXT_PADDING - (lineHeight - fontSize) - topPadding;
        }

        renderTextLines(contentStream, lines, font, fontSize, x, cellWidth, textStartY, hAlign);

        contentStream.restoreGraphicsState();
    }

    // Overloaded method for backward compatibility - defaults to auto-wrap enabled
    public static void renderText(PDPageContentStream contentStream, PDFont font, float fontSize,
                                  String text, Color fontColor, float x, float y,
                                  float cellWidth, float cellHeight) throws Exception {
        renderText(contentStream, font, fontSize, text, fontColor, x, y, cellWidth, cellHeight, true,
                HorizontalAlignment.LEFT, VerticalAlignment.TOP);
    }

    public static void renderText(PDPageContentStream contentStream, PDFont font, float fontSize,
                                  String text, Color fontColor, float x, float y,
                                  float cellWidth, float cellHeight, boolean autoWrap) throws Exception {
        renderText(contentStream, font, fontSize, text, fontColor, x, y, cellWidth, cellHeight, autoWrap,
                HorizontalAlignment.LEFT, VerticalAlignment.TOP);
    }

    private static void setupClipping(PDPageContentStream contentStream, float x, float y,
                                      float cellWidth, float cellHeight) throws Exception {
        contentStream.addRect(x, y - cellHeight, cellWidth, cellHeight);
        contentStream.clip();
    }

    private static void setupTextStyle(PDPageContentStream contentStream, PDFont font,
                                       float fontSize, Color fontColor) throws Exception {
        if (fontColor != null) {
            contentStream.setNonStrokingColor(fontColor);
        } else {
            contentStream.setNonStrokingColor(Color.BLACK);
        }

        if (font != null) {
            contentStream.setFont(font, fontSize);
        }
    }

    private static void renderTextLines(PDPageContentStream contentStream, List<String> lines,
                                        PDFont font, float fontSize, float cellX, float cellWidth,
                                        float startY, HorizontalAlignment hAlign) throws Exception {
        float currentY = startY;
        float lineHeight = fontSize * LINE_HEIGHT_FACTOR;

        for (String line : lines) {
            if (!line.trim().isEmpty()) {
                float textX = calculateTextX(line, font, fontSize, cellX, cellWidth, hAlign);
                contentStream.beginText();
                contentStream.newLineAtOffset(textX, currentY);
                contentStream.showText(line);
                contentStream.endText();
            }
            currentY -= lineHeight;
        }
    }

    private static float calculateTextX(String text, PDFont font, float fontSize,
                                        float cellX, float cellWidth, HorizontalAlignment hAlign) throws Exception {
        if (hAlign == HorizontalAlignment.LEFT || font == null) {
            return cellX + TEXT_PADDING;
        }

        float textWidth = font.getStringWidth(text) / 1000 * fontSize;

        if (hAlign == HorizontalAlignment.CENTER) {
            return cellX + (cellWidth - textWidth) / 2;
        } else if (hAlign == HorizontalAlignment.RIGHT) {
            return cellX + cellWidth - textWidth - TEXT_PADDING;
        }

        return cellX + TEXT_PADDING;
    }

    private static List<String> wrapText(String text, PDFont font, float fontSize, float maxWidth) throws Exception {
        List<String> lines = new ArrayList<>();

        if (text == null || text.trim().isEmpty() || maxWidth <= 0) {
            return lines;
        }

        maxWidth = Math.max(maxWidth, MIN_CELL_WIDTH);
        String[] textLines = text.split("\\r?\\n");

        for (String line : textLines) {
            lines.addAll(wrapSingleLine(line, font, fontSize, maxWidth));
        }

        return lines;
    }

    private static List<String> wrapSingleLine(String line, PDFont font, float fontSize, float maxWidth) throws Exception {
        List<String> wrappedLines = new ArrayList<>();

        if (line.trim().isEmpty()) {
            wrappedLines.add("");
            return wrappedLines;
        }

        String[] words = line.split("\\s+");
        StringBuilder currentLine = new StringBuilder();

        for (String word : words) {
            // 对于超长单词，先检查是否可以在特定位置断开（如连字符、数字后）
            if (isWordTooLong(word, font, fontSize, maxWidth)) {
                if (currentLine.length() > 0) {
                    wrappedLines.add(currentLine.toString());
                    currentLine = new StringBuilder();
                }

                // 尝试智能断行
                List<String> brokenWords = smartBreakLongWord(word, font, fontSize, maxWidth);
                wrappedLines.addAll(brokenWords);
                continue;
            }

            String testLine = currentLine.length() == 0 ? word : currentLine + " " + word;

            if (fitsInWidth(testLine, font, fontSize, maxWidth)) {
                currentLine = new StringBuilder(testLine);
            } else {
                if (currentLine.length() > 0) {
                    wrappedLines.add(currentLine.toString());
                    currentLine = new StringBuilder(word);
                } else {
                    // 如果单个单词也太长，强制断行
                    if (!fitsInWidth(word, font, fontSize, maxWidth)) {
                        wrappedLines.addAll(smartBreakLongWord(word, font, fontSize, maxWidth));
                    } else {
                        wrappedLines.add(word);
                    }
                }
            }
        }

        if (currentLine.length() > 0) {
            wrappedLines.add(currentLine.toString());
        }

        return wrappedLines;
    }

    private static boolean isWordTooLong(String word, PDFont font, float fontSize, float maxWidth) {
        try {
            return font != null && font.getStringWidth(word) / 1000 * fontSize > maxWidth;
        } catch (Exception e) {
            return word.length() > MAX_LINE_CHARS;
        }
    }

    private static boolean fitsInWidth(String text, PDFont font, float fontSize, float maxWidth) {
        try {
            return font == null || font.getStringWidth(text) / 1000 * fontSize <= maxWidth;
        } catch (Exception e) {
            return text.length() <= MAX_LINE_CHARS;
        }
    }

    private static List<String> breakLongWord(String word, PDFont font, float fontSize, float maxWidth) {
        List<String> lines = new ArrayList<>();
        StringBuilder currentLine = new StringBuilder();

        for (char c : word.toCharArray()) {
            String testLine = currentLine.toString() + c;

            if (fitsInWidth(testLine, font, fontSize, maxWidth)) {
                currentLine.append(c);
            } else {
                if (currentLine.length() > 0) {
                    lines.add(currentLine.toString());
                    currentLine = new StringBuilder(String.valueOf(c));
                } else {
                    lines.add(String.valueOf(c));
                }
            }
        }

        if (currentLine.length() > 0) {
            lines.add(currentLine.toString());
        }

        return lines;
    }

    private static List<String> smartBreakLongWord(String word, PDFont font, float fontSize, float maxWidth) {
        List<String> lines = new ArrayList<>();

        // 尝试在自然断点处分割（连字符、下划线、数字后等）
        String[] smartBreaks = word.split("(?<=[-./_])|(?<=\\d)(?=[a-zA-Z])|(?<=[a-zA-Z])(?=\\d)");

        if (smartBreaks.length > 1) {
            StringBuilder currentLine = new StringBuilder();

            for (String part : smartBreaks) {
                String testLine = currentLine.length() == 0 ? part : currentLine + part;

                if (fitsInWidth(testLine, font, fontSize, maxWidth)) {
                    currentLine.append(part);
                } else {
                    if (currentLine.length() > 0) {
                        lines.add(currentLine.toString());
                        currentLine = new StringBuilder();
                    }

                    // 如果单个部分仍然太长，继续分割
                    if (!fitsInWidth(part, font, fontSize, maxWidth)) {
                        lines.addAll(breakLongWord(part, font, fontSize, maxWidth));
                    } else {
                        currentLine.append(part);
                    }
                }
            }

            if (currentLine.length() > 0) {
                lines.add(currentLine.toString());
            }
        } else {
            // 如果没有找到自然断点，使用原有的强制断行逻辑
            lines.addAll(breakLongWord(word, font, fontSize, maxWidth));
        }

        return lines;
    }

    public static void renderTextWithFallback(PDPageContentStream contentStream, List<PDFont> fonts, float fontSize,
                                              String text, Color fontColor, float x, float y,
                                              float cellWidth, float cellHeight, boolean autoWrap,
                                              HorizontalAlignment hAlign, VerticalAlignment vAlign) throws Exception {
        String safeText = stripNonBmpCharacters(text);
        if (safeText.trim().isEmpty() || fonts.isEmpty()) {
            return;
        }

        contentStream.saveGraphicsState();
        setupClipping(contentStream, x, y, cellWidth, cellHeight);

        if (fontColor != null) {
            contentStream.setNonStrokingColor(fontColor);
        } else {
            contentStream.setNonStrokingColor(Color.BLACK);
        }

        List<String> lines;
        if (autoWrap) {
            lines = wrapTextForFallback(safeText, fonts.get(0), fontSize, cellWidth - 2 * TEXT_PADDING);
        } else {
            lines = new ArrayList<>();
            lines.add(safeText);
        }

        float lineHeight = fontSize * LINE_HEIGHT_FACTOR;
        float totalTextHeight = lines.size() * lineHeight;

        float topPadding = fontSize * 0.5f;
        float textStartY;
        if (vAlign == VerticalAlignment.CENTER) {
            float textBlockHeight = lineHeight * lines.size();
            textStartY = y - (cellHeight - textBlockHeight) / 2 - TEXT_PADDING - (lineHeight - fontSize) - topPadding;
        } else if (vAlign == VerticalAlignment.BOTTOM) {
            textStartY = y - cellHeight + totalTextHeight - TEXT_PADDING - (lineHeight - fontSize) - topPadding;
        } else {
            textStartY = y - TEXT_PADDING - (lineHeight - fontSize) - topPadding;
        }

        renderTextLinesWithFallback(contentStream, lines, fonts, fontSize, x, cellWidth, textStartY, hAlign);

        contentStream.restoreGraphicsState();
    }

    public static void renderTextWithFallback(PDPageContentStream contentStream, List<PDFont> fonts, float fontSize,
                                              String text, Color fontColor, float x, float y,
                                              float cellWidth, float cellHeight, boolean autoWrap) throws Exception {
        renderTextWithFallback(contentStream, fonts, fontSize, text, fontColor, x, y, cellWidth, cellHeight, autoWrap,
                HorizontalAlignment.LEFT, VerticalAlignment.TOP);
    }

    private static String filterUnsupportedCharacters(String text, PDFont font) {
        if (text == null || text.isEmpty()) {
            return text;
        }

        if (font instanceof PDType0Font) {
            return text;
        }

        StringBuilder result = new StringBuilder();
        for (int i = 0; i < text.length(); ) {
            int codePoint = text.codePointAt(i);
            String charStr = new String(Character.toChars(codePoint));

            try {
                font.encode(charStr);
                result.append(charStr);
            } catch (Exception e) {
                LOGGER.log(Level.FINE, "code: " + codePoint + "  message: " + e.getMessage());
                result.append('?');
            }

            i += Character.charCount(codePoint);
        }
        return result.toString();
    }

    private static String stripNonBmpCharacters(String text) {
        if (text == null || text.isEmpty()) {
            return text;
        }
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < text.length(); ) {
            int cp = text.codePointAt(i);
            if (Character.charCount(cp) == 1) {
                sb.appendCodePoint(cp);
            }
            i += Character.charCount(cp);
        }
        return sb.toString();
    }

    private static PDFont findFontForCharacter(String character, List<PDFont> fonts) {
        for (PDFont font : fonts) {
            if (canFontRenderCharacter(font, character)) {
                return font;
            }
        }
        return null;
    }

    private static boolean canFontRenderCharacter(PDFont font, String character) {
        try {
            font.encode(character);
            return true;
        } catch (Exception e) {
            return false;
        }
    }

    private static List<String> wrapTextForFallback(String text, PDFont primaryFont, float fontSize, float maxWidth) throws Exception {
        List<String> lines = new ArrayList<>();

        if (text == null || text.trim().isEmpty() || maxWidth <= 0) {
            return lines;
        }

        maxWidth = Math.max(maxWidth, MIN_CELL_WIDTH);
        String[] textLines = text.split("\\r?\\n");

        for (String line : textLines) {
            lines.addAll(wrapSingleLine(line, primaryFont, fontSize, maxWidth));
        }

        return lines;
    }

    private static void renderTextLinesWithFallback(PDPageContentStream contentStream, List<String> lines,
                                                    List<PDFont> fonts, float fontSize, float cellX, float cellWidth,
                                                    float startY, HorizontalAlignment hAlign) throws Exception {
        float currentY = startY;
        float lineHeight = fontSize * LINE_HEIGHT_FACTOR;

        for (String line : lines) {
            if (!line.trim().isEmpty()) {
                float textX = calculateAlignedStartX(line, fonts, fontSize, cellX, cellWidth, hAlign);
                renderLineWithFallback(contentStream, line, fonts, fontSize, textX, currentY);
            }
            currentY -= lineHeight;
        }
    }

    private static float calculateAlignedStartX(String text, List<PDFont> fonts, float fontSize,
                                                float cellX, float cellWidth, HorizontalAlignment hAlign) throws Exception {
        if (hAlign == HorizontalAlignment.LEFT) {
            return cellX + TEXT_PADDING;
        }

        float textWidth = calculateTextWidth(text, fonts, fontSize);

        if (hAlign == HorizontalAlignment.CENTER) {
            return cellX + (cellWidth - textWidth) / 2;
        } else if (hAlign == HorizontalAlignment.RIGHT) {
            return cellX + cellWidth - textWidth - TEXT_PADDING;
        }

        return cellX + TEXT_PADDING;
    }

    private static float calculateTextWidth(String text, List<PDFont> fonts, float fontSize) throws Exception {
        float totalWidth = 0;
        for (int i = 0; i < text.length(); ) {
            int codePoint = text.codePointAt(i);
            String charStr = new String(Character.toChars(codePoint));

            PDFont font = findFontForCharacter(charStr, fonts);
            if (font != null) {
                totalWidth += font.getStringWidth(charStr) / 1000 * fontSize;
            }

            i += Character.charCount(codePoint);
        }
        return totalWidth;
    }

    private static void renderLineWithFallback(PDPageContentStream contentStream, String line,
                                               List<PDFont> fonts, float fontSize, float x, float y) throws Exception {
        if (fonts.isEmpty()) {
            return;
        }

        float currentX = x;
        PDFont currentFont = null;
        StringBuilder segment = new StringBuilder();

        for (int i = 0; i < line.length(); ) {
            int codePoint = line.codePointAt(i);
            String charStr = new String(Character.toChars(codePoint));

            PDFont fontForChar = findFontForCharacter(charStr, fonts);

            if (fontForChar != null) {
                if (currentFont != null && !currentFont.equals(fontForChar)) {
                    if (segment.length() > 0) {
                        currentX = renderSegment(contentStream, segment.toString(), currentFont, fontSize, currentX, y);
                        segment = new StringBuilder();
                    }
                }

                currentFont = fontForChar;
                segment.append(charStr);
            }

            i += Character.charCount(codePoint);
        }

        if (segment.length() > 0 && currentFont != null) {
            renderSegment(contentStream, segment.toString(), currentFont, fontSize, currentX, y);
        }
    }

    private static float renderSegment(PDPageContentStream contentStream, String text, PDFont font,
                                       float fontSize, float x, float y) throws Exception {
        contentStream.setFont(font, fontSize);
        contentStream.beginText();
        contentStream.newLineAtOffset(x, y);
        contentStream.showText(text);
        contentStream.endText();

        return x + font.getStringWidth(text) / 1000 * fontSize;
    }

    public static float calculateTextHeight(String text, PDFont font, float fontSize, float maxWidth, boolean autoWrap) throws Exception {
        if (text == null || text.trim().isEmpty()) {
            return fontSize * LINE_HEIGHT_FACTOR + 2 * TEXT_PADDING;
        }

        List<String> lines;
        if (autoWrap) {
            lines = wrapText(text, font, fontSize, maxWidth - 2 * TEXT_PADDING);
        } else {
            lines = new ArrayList<>();
            lines.add(text);
        }

        // 计算总高度：行数 × 行高 + 上下padding + 额外缓冲
        float lineHeight = fontSize * LINE_HEIGHT_FACTOR;
        int actualLines = Math.max(1, lines.size());

        // 对于多行文本，增加额外的行间距和缓冲
        float extraSpacing = actualLines > 1 ? (actualLines - 1) * 2 : 0;
        float totalHeight = actualLines * lineHeight + 2 * TEXT_PADDING + extraSpacing;

        // 对于包含长单词的文本，预留更多空间
        if (containsLongWords(text)) {
            totalHeight *= 1.15f;
        }

        return totalHeight;
    }

    private static boolean containsLongWords(String text) {
        if (text == null || text.trim().isEmpty()) {
            return false;
        }

        String[] words = text.split("\\s+");
        for (String word : words) {
            if (word.length() > 10 || word.matches(".*[a-zA-Z]{8,}.*")) {
                return true;
            }
        }
        return false;
    }
}
