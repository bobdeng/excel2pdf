package cn.beagile.excel2pdf;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;

import java.awt.*;
import java.awt.Color;

public class CellStyleExtractor {

    public static Color getBackgroundColor(Cell cell) {
        if (cell == null) return null;
        CellStyle cellStyle = cell.getCellStyle();
        if (cellStyle == null) return null;

        if (cell instanceof XSSFCell && cellStyle instanceof XSSFCellStyle) {
            XSSFCellStyle xssfCellStyle = (XSSFCellStyle) cellStyle;
            XSSFColor xssfColor = xssfCellStyle.getFillForegroundColorColor();
            if (xssfColor != null) {
                return createColorFromXSSF(xssfColor);
            }
        }
        return null;
    }

    public static Color getFontColor(Cell cell) {
        if (cell == null) return null;
        CellStyle cellStyle = cell.getCellStyle();
        if (cellStyle == null) return null;

        try {
            Workbook workbook = cell.getSheet().getWorkbook();
            Font cellFont = workbook.getFontAt(cellStyle.getFontIndex());

            if (cellFont instanceof XSSFFont) {
                XSSFFont xssfFont = (XSSFFont) cellFont;
                XSSFColor xssfColor = xssfFont.getXSSFColor();

                if (xssfColor != null) {
                    byte[] rgb = xssfColor.getRGB();
                    if (rgb != null && rgb.length >= 3) {
                        int r = rgb[0] & 0xFF;
                        int g = rgb[1] & 0xFF;
                        int b = rgb[2] & 0xFF;

                        if (r == 0 && g == 0 && b == 0) {
                            return null;
                        }
                        return new Color(r, g, b);
                    }
                }
            }
        } catch (Exception e) {
            // Return null if font color extraction fails
        }
        return null;
    }

    private static Color createColorFromXSSF(XSSFColor xssfColor) {
        byte[] rgb = xssfColor.getRGB();
        if (rgb != null && rgb.length >= 3) {
            double tint = xssfColor.getTint();
            return applyExcelTint(rgb, tint);
        }
        return null;
    }

    private static Color applyExcelTint(byte[] originalRGB, double tint) {
        int r = originalRGB[0] & 0xFF;
        int g = originalRGB[1] & 0xFF;
        int b = originalRGB[2] & 0xFF;

        if (tint > 0) {
            r = (int) (r * (1 - tint) + 255 * tint);
            g = (int) (g * (1 - tint) + 255 * tint);
            b = (int) (b * (1 - tint) + 255 * tint);
        } else if (tint < 0) {
            r = (int) (r * (1 + tint));
            g = (int) (g * (1 + tint));
            b = (int) (b * (1 + tint));
        }

        r = Math.min(255, Math.max(0, r));
        g = Math.min(255, Math.max(0, g));
        b = Math.min(255, Math.max(0, b));

        return new Color(r, g, b);
    }

    public static boolean getWrapText(Cell cell) {
        if (cell == null) return false;
        CellStyle cellStyle = cell.getCellStyle();
        if (cellStyle == null) return false;

        return cellStyle.getWrapText();
    }

    public static class MergedCellInfo {
        private final boolean isMerged;
        private final int columnSpan;
        private final int rowSpan;
        private final CellRangeAddress mergedRange;

        public MergedCellInfo(boolean isMerged, int columnSpan, int rowSpan, CellRangeAddress mergedRange) {
            this.isMerged = isMerged;
            this.columnSpan = columnSpan;
            this.rowSpan = rowSpan;
            this.mergedRange = mergedRange;
        }

        public boolean isMerged() { return isMerged; }
        public int getColumnSpan() { return columnSpan; }
        public int getRowSpan() { return rowSpan; }
        public CellRangeAddress getMergedRange() { return mergedRange; }
    }

    public static MergedCellInfo getMergedCellInfo(Cell cell) {
        if (cell == null) {
            return new MergedCellInfo(false, 1, 1, null);
        }

        Sheet sheet = cell.getSheet();
        int row = cell.getRowIndex();
        int col = cell.getColumnIndex();

        for (CellRangeAddress mergedRange : sheet.getMergedRegions()) {
            if (mergedRange.isInRange(row, col)) {
                int columnSpan = mergedRange.getLastColumn() - mergedRange.getFirstColumn() + 1;
                int rowSpan = mergedRange.getLastRow() - mergedRange.getFirstRow() + 1;
                return new MergedCellInfo(true, columnSpan, rowSpan, mergedRange);
            }
        }

        return new MergedCellInfo(false, 1, 1, null);
    }

    public static boolean isTopLeftOfMergedCell(Cell cell) {
        if (cell == null) return false;

        MergedCellInfo info = getMergedCellInfo(cell);
        if (!info.isMerged()) return false;

        CellRangeAddress range = info.getMergedRange();
        return cell.getRowIndex() == range.getFirstRow() &&
               cell.getColumnIndex() == range.getFirstColumn();
    }

    public static HorizontalAlignment getHorizontalAlignment(Cell cell) {
        if (cell == null) return HorizontalAlignment.LEFT;
        CellStyle cellStyle = cell.getCellStyle();
        if (cellStyle == null) return HorizontalAlignment.LEFT;

        return cellStyle.getAlignment();
    }

    public static VerticalAlignment getVerticalAlignment(Cell cell) {
        if (cell == null) return VerticalAlignment.TOP;
        CellStyle cellStyle = cell.getCellStyle();
        if (cellStyle == null) return VerticalAlignment.TOP;

        return cellStyle.getVerticalAlignment();
    }
}
