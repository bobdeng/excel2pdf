package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellStyle;

import java.awt.*;

public class BorderRenderer {
    private static final float BORDER_WIDTH = 0.5f;
    private static final Color BORDER_COLOR = Color.BLACK;

    public static void renderBorders(PDPageContentStream contentStream, CellStyle cellStyle,
                                   float x, float y, float width, float height) throws Exception {
        if (hasBorder(cellStyle.getBorderTop())) {
            drawTopBorder(contentStream, x, y, width);
        }

        if (hasBorder(cellStyle.getBorderBottom())) {
            drawBottomBorder(contentStream, x, y, width, height);
        }

        if (hasBorder(cellStyle.getBorderLeft())) {
            drawLeftBorder(contentStream, x, y, height);
        }

        if (hasBorder(cellStyle.getBorderRight())) {
            drawRightBorder(contentStream, x, y, width, height);
        }
    }

    private static boolean hasBorder(BorderStyle borderStyle) {
        return borderStyle != null && borderStyle != BorderStyle.NONE;
    }

    private static void drawTopBorder(PDPageContentStream contentStream, float x, float y, float width) throws Exception {
        setupBorderStyle(contentStream);
        contentStream.moveTo(x, y);
        contentStream.lineTo(x + width, y);
        contentStream.stroke();
    }

    private static void drawBottomBorder(PDPageContentStream contentStream, float x, float y,
                                       float width, float height) throws Exception {
        setupBorderStyle(contentStream);
        contentStream.moveTo(x, y - height);
        contentStream.lineTo(x + width, y - height);
        contentStream.stroke();
    }

    private static void drawLeftBorder(PDPageContentStream contentStream, float x, float y, float height) throws Exception {
        setupBorderStyle(contentStream);
        contentStream.moveTo(x, y);
        contentStream.lineTo(x, y - height);
        contentStream.stroke();
    }

    private static void drawRightBorder(PDPageContentStream contentStream, float x, float y,
                                      float width, float height) throws Exception {
        setupBorderStyle(contentStream);
        contentStream.moveTo(x + width, y);
        contentStream.lineTo(x + width, y - height);
        contentStream.stroke();
    }

    private static void setupBorderStyle(PDPageContentStream contentStream) throws Exception {
        contentStream.setStrokingColor(BORDER_COLOR);
        contentStream.setLineWidth(BORDER_WIDTH);
    }
}
