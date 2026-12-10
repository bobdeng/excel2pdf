package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.poi.ss.usermodel.*;

import java.awt.*;
import java.awt.Color;
import java.util.ArrayList;
import java.util.List;

public class TableRenderer {
    private final PDPageContentStream contentStream;
    private final PDFont font;
    private final List<PDFont> fonts;
    private final float fontSize;

    public TableRenderer(PDPageContentStream contentStream, PDFont font, float fontSize) {
        this.contentStream = contentStream;
        this.font = font;
        this.fonts = new ArrayList<>();
        this.fonts.add(font);
        this.fontSize = fontSize;
    }

    public TableRenderer(PDPageContentStream contentStream, List<PDFont> fonts, float fontSize) {
        this.contentStream = contentStream;
        this.font = fonts.isEmpty() ? null : fonts.get(0);
        this.fonts = new ArrayList<>(fonts);
        this.fontSize = fontSize;
    }

    public void renderRows(Sheet sheet, List<Integer> rowIndexes, float startX, float startY,
                           float[] columnWidths, float[] rowHeights) throws Exception {
        CellValueFormatter cellValueFormatter = new CellValueFormatter(sheet.getWorkbook());

        float yPosition = startY;
        for (int rowIndex : rowIndexes) {
            Row row = sheet.getRow(rowIndex);
            float rowHeight = rowHeights[rowIndex];

            renderRow(sheet, row, rowIndex, startX, yPosition, columnWidths, rowHeight, cellValueFormatter);
            yPosition -= rowHeight;
        }
    }

    private void renderRow(Sheet sheet, Row row, int rowIndex, float startX, float yPosition,
                          float[] columnWidths, float rowHeight, CellValueFormatter cellValueFormatter) throws Exception {
        renderRowBackground(sheet, row, rowIndex, startX, yPosition, columnWidths, rowHeight);
        renderRowContent(row, startX, yPosition, columnWidths, rowHeight, cellValueFormatter);
    }

    private void renderRowBackground(Sheet sheet, Row row, int rowIndex, float startX,
                                   float yPosition, float[] columnWidths, float rowHeight) throws Exception {
        float currentX = startX;

        for (int colIndex = 0; colIndex < columnWidths.length; colIndex++) {
            Cell cell = (row != null) ? row.getCell(colIndex) : null;

            renderCellBackground(cell, currentX, yPosition, columnWidths[colIndex], rowHeight);
            renderCellBorders(cell, currentX, yPosition, columnWidths[colIndex], rowHeight);

            currentX += columnWidths[colIndex];
        }
    }

    private void renderCellBackground(Cell cell, float x, float y, float width, float height) throws Exception {
        Color backgroundColor = CellStyleExtractor.getBackgroundColor(cell);
        if (backgroundColor != null) {
            contentStream.setNonStrokingColor(backgroundColor);
            contentStream.addRect(x, y - height, width, height);
            contentStream.fill();
        }
    }

    private void renderCellBorders(Cell cell, float x, float y, float width, float height) throws Exception {
        if (cell == null) return;

        CellStyle cellStyle = cell.getCellStyle();
        if (cellStyle == null) return;

        BorderRenderer.renderBorders(contentStream, cellStyle, x, y, width, height);
    }

    private void renderRowContent(Row row, float startX, float yPosition,
                                float[] columnWidths, float rowHeight,
                                CellValueFormatter cellValueFormatter) throws Exception {
        float currentX = startX;

        for (int colIndex = 0; colIndex < columnWidths.length; colIndex++) {
            Cell cell = (row != null) ? row.getCell(colIndex) : null;
            CellStyleExtractor.MergedCellInfo mergedInfo = CellStyleExtractor.getMergedCellInfo(cell);

            // 只在合并单元格的左上角渲染文本，普通单元格正常渲染
            if (!mergedInfo.isMerged() || CellStyleExtractor.isTopLeftOfMergedCell(cell)) {
                String cellValue = cellValueFormatter.format(cell);
                Color fontColor = CellStyleExtractor.getFontColor(cell);
                boolean wrapText = CellStyleExtractor.getWrapText(cell);
                HorizontalAlignment hAlign = CellStyleExtractor.getHorizontalAlignment(cell);
                VerticalAlignment vAlign = CellStyleExtractor.getVerticalAlignment(cell);

                // 计算渲染宽度：合并单元格使用跨列的总宽度
                float renderWidth = columnWidths[colIndex];
                if (mergedInfo.isMerged()) {
                    renderWidth = calculateMergedCellWidth(colIndex, mergedInfo.getColumnSpan(), columnWidths);
                }

                if (fonts.size() > 1) {
                    CellTextRenderer.renderTextWithFallback(
                        contentStream, fonts, fontSize, cellValue, fontColor,
                        currentX, yPosition, renderWidth, rowHeight, wrapText, hAlign, vAlign
                    );
                } else {
                    CellTextRenderer.renderText(
                        contentStream, font, fontSize, cellValue, fontColor,
                        currentX, yPosition, renderWidth, rowHeight, wrapText, hAlign, vAlign
                    );
                }
            }

            currentX += columnWidths[colIndex];
        }
    }

    private float calculateMergedCellWidth(int startColumnIndex, int columnSpan, float[] columnWidths) {
        float totalWidth = 0;
        int endIndex = Math.min(startColumnIndex + columnSpan, columnWidths.length);

        for (int i = startColumnIndex; i < endIndex; i++) {
            totalWidth += columnWidths[i];
        }

        return totalWidth;
    }
}
