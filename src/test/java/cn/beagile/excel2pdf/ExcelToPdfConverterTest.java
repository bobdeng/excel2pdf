package cn.beagile.excel2pdf;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.PDResources;
import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.pdfbox.pdmodel.font.PDType0Font;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.pdfbox.text.TextPosition;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.awt.Color;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.Base64;
import java.util.List;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

class ExcelToPdfConverterTest {

    private static final String CONTENT_URL = "https://www.xiaohongshu.com/discovery/item/6adf557e0000000017036ce4"
            + "?app_platform=android&ignoreEngage=true&app_version=9.52.0&share_from_user_hidden=true"
            + "&xsec_source=app_share&type=normal&xsec_token=CBSjJg_CmHrzg3YJA7DMHWL7MLx4mJEnd8ZPg2lMlwjPo%3D"
            + "&author_share=1&xhsshare=CopyLink&shareRedId=N0s5MUhIOU82NzUyOTgwNjY0OTc9Rkg6"
            + "&apptime=1793678778&share_id=3ea7de42cf1d48298eb2ff46c00b6c25&share_channel=copy_link"
            + "&track_code=4PTYFLCZGDV&code=011NZk0w38R2383he51w3t5ahP0NZk02&state=wx_oauth";

    @Test
    void lastRowShouldStayInsidePageWhenWrappedTextIsTallerThanExcelRowHeight() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 18 * 256);
            CellStyle wrapStyle = workbook.createCellStyle();
            wrapStyle.setWrapText(true);

            Row textRow = sheet.createRow(0);
            textRow.setHeightInPoints(15f);
            Cell textCell = textRow.createCell(0);
            textCell.setCellStyle(wrapStyle);
            textCell.setCellValue("作品链接".repeat(30));

            Row lastRow = sheet.createRow(1);
            lastRow.createCell(0).setCellValue("最后一行内容");

            ByteArrayOutputStream output = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, null).convertToPdf(output);

            try (PDDocument document = Loader.loadPDF(output.toByteArray())) {
                assertEquals(1, document.getNumberOfPages());
                float pageHeight = document.getPage(0).getMediaBox().getHeight();
                TextPosition lastRowPosition = findFirstCharacterPosition(document, "最");

                assertTrue(lastRowPosition.getY() >= 0, "最后一行不应位于页面顶部之外，实际 y=" + lastRowPosition.getY());
                assertTrue(lastRowPosition.getY() <= pageHeight,
                        "最后一行应位于页面内，实际 y=" + lastRowPosition.getY() + "，页面高度=" + pageHeight);
            }
        }
    }

    @Test
    void mergedCellHeightShouldBeMeasuredWithMergedWidth() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook(); PDDocument document = new PDDocument()) {
            Sheet sheet = workbook.createSheet("sheet");
            for (int columnIndex = 0; columnIndex < 4; columnIndex++) {
                sheet.setColumnWidth(columnIndex, 8 * 256);
            }
            CellStyle wrapStyle = workbook.createCellStyle();
            wrapStyle.setWrapText(true);

            Row row = sheet.createRow(0);
            row.setHeightInPoints(25f);
            Cell cell = row.createCell(0);
            cell.setCellStyle(wrapStyle);
            cell.setCellValue("一二三四五六七八九十");
            sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 3));

            float[] columnWidths = new float[4];
            for (int columnIndex = 0; columnIndex < columnWidths.length; columnIndex++) {
                columnWidths[columnIndex] = sheet.getColumnWidthInPixels(columnIndex) * 72.0f / 96.0f;
            }
            List<PDFont> fonts = FontLoader.loadAllFonts(document);

            float[] rowHeights = new RowHeightCalculator(sheet, columnWidths, fonts, 10f).calculateAll();

            assertEquals(25f, rowHeights[0], 0.01f);
        }
    }

    @Test
    void grSummaryRowsShouldStayInsidePageWhenContentUrlsWrap() throws Exception {
        try (XSSFWorkbook workbook = createGrWorkbook(34)) {
            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, null).convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                assertEquals(1, document.getNumberOfPages());
                float pageHeight = document.getPage(0).getMediaBox().getHeight();
                float maxY = readTextPositions(document).stream()
                        .map(TextPosition::getY)
                        .max(Float::compare)
                        .orElseThrow();
                assertTrue(maxY <= pageHeight,
                        "存在超出页面底部的文本，maxY=" + maxY + "，页面高度=" + pageHeight);
            }
        }
    }

    @Test
    void shouldPaginateWithoutSplittingRows() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 20 * 256);
            for (int index = 0; index < 10; index++) {
                Row row = sheet.createRow(index);
                row.setHeightInPoints(400f);
                row.createCell(0).setCellValue(String.format("R%04d", index));
            }

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, null, 1000f).convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                assertEquals(5, document.getNumberOfPages());
                for (int pageIndex = 0; pageIndex < 5; pageIndex++) {
                    assertEquals(840f, document.getPage(pageIndex).getMediaBox().getHeight(), 0.1f);
                    String text = extractText(document, pageIndex + 1, pageIndex + 1);
                    assertTrue(text.contains(String.format("R%04d", pageIndex * 2)));
                    assertTrue(text.contains(String.format("R%04d", pageIndex * 2 + 1)));
                }
            }
        }
    }

    @Test
    void shouldRenderImageOnPageContainingItsAnchorRow() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 20 * 256);
            for (int index = 0; index < 10; index++) {
                Row row = sheet.createRow(index);
                row.setHeightInPoints(400f);
                row.createCell(0).setCellValue(String.format("R%04d", index));
            }

            byte[] png = Base64.getDecoder().decode(
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=");
            int pictureIndex = workbook.addPicture(png, Workbook.PICTURE_TYPE_PNG);
            XSSFDrawing drawing = (XSSFDrawing) sheet.createDrawingPatriarch();
            XSSFClientAnchor anchor = (XSSFClientAnchor) workbook.getCreationHelper().createClientAnchor();
            anchor.setCol1(0);
            anchor.setRow1(6);
            anchor.setCol2(0);
            anchor.setRow2(6);
            anchor.setDx1(0);
            anchor.setDy1(0);
            anchor.setDx2(50000);
            anchor.setDy2(50000);
            drawing.createPicture(anchor, pictureIndex);

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, null, 1000f).convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                assertEquals(5, document.getNumberOfPages());
                for (int pageIndex = 0; pageIndex < 5; pageIndex++) {
                    int imageCount = countImages(document.getPage(pageIndex));
                    if (pageIndex == 3) {
                        assertTrue(imageCount > 0, "第4页应包含锚定在第7行的图片");
                    } else {
                        assertEquals(0, imageCount, "第" + (pageIndex + 1) + "页不应包含图片");
                    }
                }
            }
        }
    }

    @Test
    void shouldRenderWatermarkOnEveryPage() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 20 * 256);
            for (int index = 0; index < 10; index++) {
                Row row = sheet.createRow(index);
                row.setHeightInPoints(400f);
                row.createCell(0).setCellValue(String.format("R%04d", index));
            }

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, "内部资料", 1000f).convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                assertEquals(5, document.getNumberOfPages());
                // 水印是旋转文字，抽取时会被拆成多行，去掉空白后再比对
                String all = extractText(document, 1, 5).replaceAll("\\s", "");
                assertTrue(all.contains("内部资料"), "PDF 中应包含水印文字");
            }
        }
    }

    @Test
    void shouldConvertSelectedSheetOnly() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet first = workbook.createSheet("first");
            first.createRow(0).createCell(0).setCellValue("第一张表");
            Sheet second = workbook.createSheet("second");
            second.createRow(0).createCell(0).setCellValue("第二张表");

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            ExcelToPdfConverter.create(workbook, ExcelToPdfOptions.builder().sheetIndex(1).build())
                    .convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                String text = extractText(document, 1, 1);
                assertTrue(text.contains("第二张表"), "应只转换指定的工作表");
                assertTrue(!text.contains("第一张表"), "不应包含其它工作表的内容");
            }
        }
    }

    @Test
    void shouldApplyCustomMarginAndFontSize() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 20 * 256);
            sheet.createRow(0).createCell(0).setCellValue("内容");

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            ExcelToPdfConverter.create(workbook, ExcelToPdfOptions.builder()
                    .margin(40f)
                    .baseFontSize(12f)
                    .build()).convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                float expectedWidth = sheet.getColumnWidthInPixels(0) * 72.0f / 96.0f + 2 * 40f;
                assertEquals(expectedWidth, document.getPage(0).getMediaBox().getWidth(), 0.5f);
            }
        }
    }

    @Test
    void shouldRenderEmojiWithFallbackFont() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 30 * 256);
            sheet.createRow(0).createCell(0).setCellValue("😀 表情测试");

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, null).convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                assertTrue(extractText(document, 1, 1).contains("😀"), "非 BMP 的 emoji 应由 Emoji 字体回退渲染");
            }
        }
    }

    @Test
    void shouldNotFailWhenFontCannotRenderCharacter() throws Exception {
        // 单字体路径下，字体没有的字符应被丢弃，而不是抛异常导致整个转换失败
        try (PDDocument document = new PDDocument()) {
            PDPage page = new PDPage();
            document.addPage(page);

            PDFont font;
            try (InputStream input = getClass().getResourceAsStream("/fonts/NotoSansSC-Regular.ttf")) {
                font = PDType0Font.load(document, input);
            }

            try (PDPageContentStream contentStream = new PDPageContentStream(document, page)) {
                CellTextRenderer.renderText(contentStream, font, 10f, "A\uE000B", Color.BLACK,
                        20, 700, 200, 20, true, HorizontalAlignment.LEFT, VerticalAlignment.TOP);
            }
        }
    }

    @Test
    void shouldConvertTextWithNonBmpCharacterThatCjkFontCannotWrite() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 30 * 256);
            sheet.createRow(0).createCell(0).setCellValue("\uD83C\uDD55 达能");

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, null).convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                assertTrue(extractText(document, 1, 1).contains("达能"), "字体写不了的非 BMP 字符应被丢弃，其余文字照常输出");
            }
        }
    }

    @Test
    void shouldConvertWatermarkWithNonBmpCharacter() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("sheet");
            sheet.setColumnWidth(0, 30 * 256);
            sheet.createRow(0).createCell(0).setCellValue("内容");

            ByteArrayOutputStream pdfBytes = new ByteArrayOutputStream();
            new ExcelToPdfConverter(workbook, "\uD83C\uDD55 水印").convertToPdf(pdfBytes);

            try (PDDocument document = Loader.loadPDF(pdfBytes.toByteArray())) {
                String all = extractText(document, 1, 1).replaceAll("\\s", "");
                assertTrue(all.contains("水印"), "水印里出现字体写不了的字符时不应整块水印丢失");
            }
        }
    }

    private XSSFWorkbook createGrWorkbook(int listRows) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("sheet");
        sheet.setColumnWidth(0, 30 * 256);
        sheet.setColumnWidth(1, 20 * 256);
        sheet.setColumnWidth(2, 60 * 256);

        CellStyle wrapStyle = workbook.createCellStyle();
        wrapStyle.setWrapText(true);

        Row header = sheet.createRow(0);
        header.createCell(0).setCellValue("序号");
        header.createCell(1).setCellValue("达人");
        header.createCell(2).setCellValue("作品链接");

        for (int index = 0; index < listRows; index++) {
            Row row = sheet.createRow(index + 1);
            row.createCell(0).setCellValue(index + 1);
            row.createCell(1).setCellValue("达人" + index);
            Cell linkCell = row.createCell(2);
            linkCell.setCellStyle(wrapStyle);
            linkCell.setCellValue(CONTENT_URL);
        }
        return workbook;
    }

    private int countImages(PDPage page) {
        PDResources resources = page.getResources();
        if (resources == null) {
            return 0;
        }
        int count = 0;
        for (COSName ignored : resources.getXObjectNames()) {
            count++;
        }
        return count;
    }

    /**
     * 抽取 PDF 文本。
     *
     * <p>结果做了 NFKC 归一化：中文字体里「一」与康熙部首「⼀」共用字形，PDFBox 生成 ToUnicode 时
     * 取了码位较小的部首码位，抽取出来是「⼀」。归一化后仍是「一」，便于断言。</p>
     */
    private String extractText(PDDocument document, int startPage, int endPage) throws Exception {
        PDFTextStripper stripper = new PDFTextStripper();
        stripper.setStartPage(startPage);
        stripper.setEndPage(endPage);
        stripper.setSortByPosition(true);
        return Normalizer.normalize(stripper.getText(document), Normalizer.Form.NFKC);
    }

    private TextPosition findFirstCharacterPosition(PDDocument document, String character) throws Exception {
        return readTextPositions(document).stream()
                .filter(position -> character.equals(position.getUnicode()))
                .findFirst()
                .orElseThrow(() -> new AssertionError("PDF 中未找到字符：" + character));
    }

    private List<TextPosition> readTextPositions(PDDocument document) throws Exception {
        List<TextPosition> positions = new ArrayList<>();
        PDFTextStripper stripper = new PDFTextStripper() {
            @Override
            protected void writeString(String text, List<TextPosition> textPositions) {
                positions.addAll(textPositions);
            }
        };
        stripper.setSortByPosition(true);
        stripper.getText(document);
        return positions;
    }
}
