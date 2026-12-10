package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;

import java.util.List;

public class RowHeightCalculator {
    private final Sheet sheet;
    private final float[] columnWidths;
    private final PDFont measureFont;
    private final float fontSize;
    private final CellValueFormatter cellValueFormatter;

    public RowHeightCalculator(Sheet sheet, float[] columnWidths, List<PDFont> fonts, float fontSize) {
        this.sheet = sheet;
        this.columnWidths = columnWidths;
        this.measureFont = fonts == null || fonts.isEmpty() ? null : fonts.get(0);
        this.fontSize = fontSize;
        this.cellValueFormatter = new CellValueFormatter(sheet.getWorkbook());
    }

    public float[] calculateAll() {
        int lastRowNum = sheet.getLastRowNum();
        float[] rowHeights = new float[Math.max(lastRowNum + 1, 0)];
        for (int rowIndex = sheet.getFirstRowNum(); rowIndex <= lastRowNum; rowIndex++) {
            rowHeights[rowIndex] = calculate(sheet.getRow(rowIndex));
        }
        return rowHeights;
    }

    public float calculate(Row row) {
        float lineHeight = fontSize + 2;
        if (row == null) {
            return lineHeight;
        }

        float maxTextHeight = lineHeight;
        for (int columnIndex = 0; columnIndex < Math.min(row.getLastCellNum(), columnWidths.length); columnIndex++) {
            Cell cell = row.getCell(columnIndex);
            if (cell == null || !CellStyleExtractor.getWrapText(cell)) {
                continue;
            }

            CellStyleExtractor.MergedCellInfo mergedInfo = CellStyleExtractor.getMergedCellInfo(cell);
            if (mergedInfo.isMerged() && !CellStyleExtractor.isTopLeftOfMergedCell(cell)) {
                continue;
            }

            String cellValue = cellValueFormatter.format(cell);
            if (cellValue == null || cellValue.trim().isEmpty()) {
                continue;
            }

            try {
                float width = mergedInfo.isMerged()
                        ? calculateMergedCellWidth(columnIndex, mergedInfo.getColumnSpan())
                        : columnWidths[columnIndex];
                float textHeight = CellTextRenderer.calculateTextHeight(cellValue, measureFont, fontSize, width, true);
                maxTextHeight = Math.max(maxTextHeight, textHeight);
            } catch (Exception ignored) {
            }
        }

        float excelHeight = row.getHeightInPoints() > 0 ? row.getHeightInPoints() : lineHeight;
        return Math.max(Math.max(excelHeight, maxTextHeight), fontSize * 1.5f + 4);
    }

    private float calculateMergedCellWidth(int startColumnIndex, int columnSpan) {
        float totalWidth = 0;
        int endIndex = Math.min(startColumnIndex + columnSpan, columnWidths.length);
        for (int i = startColumnIndex; i < endIndex; i++) {
            totalWidth += columnWidths[i];
        }
        return totalWidth;
    }
}
