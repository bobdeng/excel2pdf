package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFPicture;

import java.io.OutputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * 把 Excel 工作表转换为 PDF。
 *
 * <p>典型用法：</p>
 * <pre>{@code
 * try (XSSFWorkbook workbook = new XSSFWorkbook(inputStream)) {
 *     new ExcelToPdfConverter(workbook, "内部资料").convertToPdf(outputStream);
 * }
 * }</pre>
 *
 * <p>支持的特性：单元格背景色 / 边框 / 字体颜色 / 水平与垂直对齐 / 自动换行、合并单元格、
 * 公式计算、内嵌图片与水印。页面高度自适应内容，超出 {@link ExcelToPdfOptions#getMaxPageContentHeight()} 自动分页。</p>
 */
public class ExcelToPdfConverter {

    private final Workbook workbook;
    private final ExcelToPdfOptions options;

    public ExcelToPdfConverter(Workbook workbook, String watermark) {
        this(workbook, ExcelToPdfOptions.builder().watermark(watermark).build(), true);
    }

    public ExcelToPdfConverter(Workbook workbook, String watermark, float maxPageContentHeight) {
        this(workbook, ExcelToPdfOptions.builder()
                .watermark(watermark)
                .maxPageContentHeight(maxPageContentHeight)
                .build(), true);
    }

    /**
     * 使用自定义参数创建转换器。
     *
     * <p>使用静态工厂而非公开构造器，是为了让 {@code new ExcelToPdfConverter(workbook, null)} 这类
     * “不设置水印”的写法保持唯一可用的重载，避免调用方因 null 字面量产生歧义。</p>
     */
    public static ExcelToPdfConverter create(Workbook workbook, ExcelToPdfOptions options) {
        return new ExcelToPdfConverter(workbook, options, true);
    }

    private ExcelToPdfConverter(Workbook workbook, ExcelToPdfOptions options, boolean useOptions) {
        if (workbook == null) {
            throw new IllegalArgumentException("workbook 不能为空");
        }
        this.workbook = workbook;
        this.options = options == null ? ExcelToPdfOptions.defaults() : options;
    }

    /** 便捷方法：无水印转换。 */
    public static void convert(Workbook workbook, OutputStream outputStream) throws Exception {
        create(workbook, ExcelToPdfOptions.defaults()).convertToPdf(outputStream);
    }

    /** 便捷方法：带水印转换。 */
    public static void convert(Workbook workbook, OutputStream outputStream, String watermark) throws Exception {
        new ExcelToPdfConverter(workbook, watermark).convertToPdf(outputStream);
    }

    public void convertToPdf(OutputStream outputStream) throws Exception {
        if (outputStream == null) {
            throw new IllegalArgumentException("outputStream 不能为空");
        }

        Sheet sheet = resolveSheet();
        int maxColumns = calculateMaxColumns(sheet);
        float[] columnWidths = calculateColumnWidths(sheet, maxColumns);
        float contentWidth = calculateTotalWidth(columnWidths);

        try (PDDocument document = new PDDocument()) {
            List<PDFont> fonts = loadFonts(document);
            float baseFontSize = options.getBaseFontSize();
            float[] rowHeights = new RowHeightCalculator(sheet, columnWidths, fonts, baseFontSize).calculateAll();
            List<List<Integer>> pages = buildPages(sheet, rowHeights);
            Map<Integer, List<XSSFPicture>> picturesByPage = groupPicturesByPage(sheet, pages);

            List<PDPage> pdfPages = new ArrayList<>();
            for (List<Integer> rows : pages) {
                PDPage page = createPage(contentWidth, calculateTotalHeight(rows, rowHeights));
                document.addPage(page);
                pdfPages.add(page);
            }

            for (int pageIndex = 0; pageIndex < pages.size(); pageIndex++) {
                renderPage(document, pdfPages.get(pageIndex), sheet, fonts, columnWidths, rowHeights,
                        pages.get(pageIndex), picturesByPage.getOrDefault(pageIndex, List.of()));
            }

            if (hasWatermark()) {
                PDFont watermarkFont = fonts.isEmpty() ? null : fonts.get(0);
                for (PDPage page : pdfPages) {
                    WatermarkRenderer.addWatermark(document, page, watermarkFont, options.getWatermark());
                }
            }

            document.save(outputStream);
        }
    }

    private Sheet resolveSheet() {
        int sheetIndex = options.getSheetIndex();
        if (sheetIndex >= 0 && sheetIndex < workbook.getNumberOfSheets()) {
            return workbook.getSheetAt(sheetIndex);
        }
        return workbook.getSheetAt(0);
    }

    private List<PDFont> loadFonts(PDDocument document) throws Exception {
        List<PDFont> fonts = FontLoader.loadAllFonts(document, options.getExtraFontPaths());
        if (fonts.isEmpty()) {
            PDFont font = FontLoader.loadChineseFont(document);
            if (font != null) {
                fonts.add(font);
            }
        }
        return fonts;
    }

    private int calculateMaxColumns(Sheet sheet) {
        int maxColumns = 0;
        for (int i = sheet.getFirstRowNum(); i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row != null && row.getLastCellNum() > maxColumns) {
                maxColumns = row.getLastCellNum();
            }
        }
        for (CellRangeAddress mergedRegion : sheet.getMergedRegions()) {
            maxColumns = Math.max(maxColumns, mergedRegion.getLastColumn() + 1);
        }
        return Math.max(maxColumns, 1);
    }

    private float[] calculateColumnWidths(Sheet sheet, int maxColumns) {
        float[] columnWidths = new float[maxColumns];
        for (int i = 0; i < maxColumns; i++) {
            columnWidths[i] = sheet.getColumnWidthInPixels(i) * 72.0f / 96.0f;
        }
        return columnWidths;
    }

    private float calculateTotalWidth(float[] columnWidths) {
        float totalWidth = 0;
        for (float columnWidth : columnWidths) {
            totalWidth += columnWidth;
        }
        return totalWidth;
    }

    private float calculateTotalHeight(List<Integer> rows, float[] rowHeights) {
        float totalHeight = 0;
        for (int row : rows) {
            totalHeight += rowHeights[row];
        }
        return totalHeight;
    }

    private List<List<Integer>> buildPages(Sheet sheet, float[] rowHeights) {
        int firstRow = sheet.getFirstRowNum();
        int lastRow = sheet.getLastRowNum();
        if (lastRow < firstRow) {
            return List.of(new ArrayList<>());
        }

        List<List<Integer>> pages = new ArrayList<>();
        List<Integer> currentPage = new ArrayList<>();
        float usedHeight = 0;
        for (int row = firstRow; row <= lastRow; row++) {
            float rowHeight = rowHeights[row];
            if (!currentPage.isEmpty() && usedHeight + rowHeight > options.getMaxPageContentHeight()) {
                pages.add(currentPage);
                currentPage = new ArrayList<>();
                usedHeight = 0;
            }
            currentPage.add(row);
            usedHeight += rowHeight;
        }
        pages.add(currentPage);
        return pages;
    }

    private Map<Integer, List<XSSFPicture>> groupPicturesByPage(Sheet sheet, List<List<Integer>> pages) {
        Map<Integer, List<XSSFPicture>> picturesByPage = new HashMap<>();
        for (XSSFPicture picture : extractPictures(sheet)) {
            XSSFClientAnchor anchor = (XSSFClientAnchor) picture.getAnchor();
            int pageIndex = 0;
            for (int i = 0; i < pages.size(); i++) {
                if (pages.get(i).contains(anchor.getRow1())) {
                    pageIndex = i;
                    break;
                }
            }
            picturesByPage.computeIfAbsent(pageIndex, key -> new ArrayList<>()).add(picture);
        }
        return picturesByPage;
    }

    private PDPage createPage(float contentWidth, float contentHeight) {
        float margin = options.getMargin();
        PDRectangle pageSize = new PDRectangle(contentWidth + 2 * margin, contentHeight + 2 * margin);
        return new PDPage(pageSize);
    }

    private void renderPage(PDDocument document, PDPage page, Sheet sheet, List<PDFont> fonts,
                            float[] columnWidths, float[] rowHeights, List<Integer> rows,
                            List<XSSFPicture> pictures) throws Exception {
        float margin = options.getMargin();
        try (PDPageContentStream contentStream = new PDPageContentStream(document, page)) {
            Map<Integer, Float> rowTopYs = calculateRowTopYs(page, rows, rowHeights);

            TableRenderer tableRenderer = new TableRenderer(contentStream, fonts, options.getBaseFontSize());
            tableRenderer.renderRows(sheet, rows, margin, page.getMediaBox().getHeight() - margin,
                    columnWidths, rowHeights);

            ImageRenderer imageRenderer = new ImageRenderer(contentStream, document);
            imageRenderer.renderImages(pictures, sheet, page, margin, columnWidths, rowTopYs);
        }
    }

    private Map<Integer, Float> calculateRowTopYs(PDPage page, List<Integer> rows, float[] rowHeights) {
        Map<Integer, Float> rowTopYs = new HashMap<>();
        float y = page.getMediaBox().getHeight() - options.getMargin();
        for (int row : rows) {
            rowTopYs.put(row, y);
            y -= rowHeights[row];
        }
        return rowTopYs;
    }

    private List<XSSFPicture> extractPictures(Sheet sheet) {
        List<XSSFPicture> pictures = new ArrayList<>();
        if (sheet.getDrawingPatriarch() != null) {
            sheet.getDrawingPatriarch().forEach(shape -> {
                if (shape instanceof XSSFPicture) {
                    pictures.add((XSSFPicture) shape);
                }
            });
        }
        return pictures;
    }

    private boolean hasWatermark() {
        String watermark = options.getWatermark();
        return watermark != null && !watermark.trim().isEmpty();
    }
}
