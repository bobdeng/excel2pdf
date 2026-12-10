package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.pdfbox.pdmodel.graphics.state.PDExtendedGraphicsState;

import java.awt.*;

public class WatermarkRenderer {
    private static final float WATERMARK_FONT_SIZE = 20f;
    private static final Color WATERMARK_COLOR = new Color(200, 200, 200);
    private static final float WATERMARK_OPACITY = 0.3f; // 30% 透明度
    private static final double ROTATION_ANGLE = Math.toRadians(30);
    private static final float MIN_SPACING_X = 150f;
    private static final float MIN_SPACING_Y = 100f;
    private static final float SPACING_OFFSET = 50f;
    private static final float FONT_WIDTH_RATIO = 0.6f;

    public static void addWatermark(PDDocument document, PDPage page, PDFont font, String watermarkText) {
        try (PDPageContentStream contentStream = new PDPageContentStream(document, page,
                PDPageContentStream.AppendMode.APPEND, true, true)) {

            WatermarkConfig config = createWatermarkConfig(page, font, watermarkText);
            renderWatermarks(contentStream, font, config);

        } catch (Exception e) {
            // Watermark failure should not break the conversion
        }
    }

    private static WatermarkConfig createWatermarkConfig(PDPage page, PDFont font, String watermarkText) {
        String safeText = filterWatermarkText(font, watermarkText);
        PDRectangle pageSize = page.getMediaBox();
        float textWidth = calculateTextWidth(font, safeText);
        WatermarkSpacing spacing = calculateSpacing(textWidth);
        WatermarkGrid grid = calculateGrid(pageSize, spacing);

        return new WatermarkConfig(pageSize, textWidth, spacing, grid, safeText);
    }

    private static float calculateTextWidth(PDFont font, String watermarkText) {
        if (font != null) {
            try {
                return font.getStringWidth(watermarkText) / 1000 * WATERMARK_FONT_SIZE;
            } catch (Exception e) {
                // Fall back to estimation
            }
        }
        return watermarkText.length() * WATERMARK_FONT_SIZE * FONT_WIDTH_RATIO;
    }

    private static WatermarkSpacing calculateSpacing(float textWidth) {
        float spacingX = Math.max(MIN_SPACING_X, textWidth + SPACING_OFFSET);
        float spacingY = Math.max(MIN_SPACING_Y, WATERMARK_FONT_SIZE + 30);
        return new WatermarkSpacing(spacingX, spacingY);
    }

    private static WatermarkGrid calculateGrid(PDRectangle pageSize, WatermarkSpacing spacing) {
        float diagonal = (float) Math.sqrt(
            pageSize.getWidth() * pageSize.getWidth() +
            pageSize.getHeight() * pageSize.getHeight()
        );

        int cols = (int) Math.ceil(diagonal / spacing.x()) + 2;
        int rows = (int) Math.ceil(diagonal / spacing.y()) + 2;

        return new WatermarkGrid(cols, rows);
    }

    private static void renderWatermarks(PDPageContentStream contentStream, PDFont font, WatermarkConfig config) throws Exception {
        setupWatermarkStyle(contentStream, font);

        for (int row = -1; row < config.grid().rows(); row++) {
            for (int col = -1; col < config.grid().cols(); col++) {
                renderSingleWatermark(contentStream, config, config.text(), row, col);
            }
        }
    }

    private static void setupWatermarkStyle(PDPageContentStream contentStream, PDFont font) throws Exception {
        contentStream.saveGraphicsState();

        // 创建透明度图形状态
        PDExtendedGraphicsState graphicsState = new PDExtendedGraphicsState();
        graphicsState.setNonStrokingAlphaConstant(WATERMARK_OPACITY);
        graphicsState.setStrokingAlphaConstant(WATERMARK_OPACITY);
        contentStream.setGraphicsStateParameters(graphicsState);

        contentStream.setNonStrokingColor(WATERMARK_COLOR);
        if (font != null) {
            contentStream.setFont(font, WATERMARK_FONT_SIZE);
        }
    }

    private static void renderSingleWatermark(PDPageContentStream contentStream, WatermarkConfig config,
                                            String safeText, int row, int col) throws Exception {
        WatermarkPosition position = calculateWatermarkPosition(config.spacing(), row, col);

        contentStream.saveGraphicsState();
        applyRotationTransform(contentStream, position);
        drawWatermarkText(contentStream, safeText);
        contentStream.restoreGraphicsState();
    }

    private static WatermarkPosition calculateWatermarkPosition(WatermarkSpacing spacing, int row, int col) {
        float x = col * spacing.x() - spacing.x() / 2;
        float y = row * spacing.y() + spacing.y() / 2;

        if (row % 2 == 1) {
            x += spacing.x() / 2;
        }

        return new WatermarkPosition(x, y);
    }

    private static void applyRotationTransform(PDPageContentStream contentStream, WatermarkPosition position) throws Exception {
        contentStream.transform(new org.apache.pdfbox.util.Matrix(
            (float) Math.cos(ROTATION_ANGLE), (float) Math.sin(ROTATION_ANGLE),
            (float) -Math.sin(ROTATION_ANGLE), (float) Math.cos(ROTATION_ANGLE),
            position.x(), position.y()
        ));
    }

    private static void drawWatermarkText(PDPageContentStream contentStream, String text) throws Exception {
        contentStream.beginText();
        contentStream.newLineAtOffset(0, 0);
        contentStream.showText(text);
        contentStream.endText();
    }

    private static String filterWatermarkText(PDFont font, String text) {
        if (text == null || text.isEmpty()) {
            return text;
        }
        StringBuilder result = new StringBuilder();
        for (int i = 0; i < text.length(); ) {
            int cp = text.codePointAt(i);
            if (Character.charCount(cp) > 1) {
                i += 2;
                continue;
            }
            String cpStr = new String(Character.toChars(cp));
            try {
                if (font != null && cp <= 127) {
                    result.append(cpStr);
                } else if (font != null) {
                    font.encode(cpStr);
                    result.append(cpStr);
                } else {
                    result.append(cpStr);
                }
            } catch (Exception e) {
                result.append('?');
            }
            i++;
        }
        return result.toString();
    }

    private record WatermarkConfig(PDRectangle pageSize, float textWidth, WatermarkSpacing spacing,
                                  WatermarkGrid grid, String text) {}
    private record WatermarkSpacing(float x, float y) {}
    private record WatermarkGrid(int cols, int rows) {}
    private record WatermarkPosition(float x, float y) {}
}
