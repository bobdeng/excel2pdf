package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.graphics.image.LosslessFactory;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFPicture;

import javax.imageio.ImageIO;
import java.awt.image.BufferedImage;
import java.io.ByteArrayInputStream;
import java.util.List;
import java.util.Map;

public class ImageRenderer {
    private static final float EXCEL_TO_PDF_RATIO = 1.0f; // Excel和PDF都使用点作为单位
    private static final float IMAGE_SCALE_FACTOR = 1.0f;
    // Excel EMU转点的精确转换：考虑到实际的Excel渲染上下文
    // 1 inch = 72 points, 1 inch = 914400 EMUs，但Excel实际使用时可能有细微差异
    private static final float ANCHOR_CONVERSION_RATIO = 12700.0f * 1.05f; // 微调后的转换比例

    private final PDPageContentStream contentStream;
    private final PDDocument document;

    public ImageRenderer(PDPageContentStream contentStream, PDDocument document) {
        this.contentStream = contentStream;
        this.document = document;
    }

    public void renderImages(List<XSSFPicture> pictures, Sheet sheet, PDPage page,
                           float margin, float[] columnWidths, Map<Integer, Float> rowTopYs) {
        for (XSSFPicture picture : pictures) {
            try {
                renderSingleImage(picture, sheet, page, margin, columnWidths, rowTopYs);
            } catch (Exception e) {
                // Continue rendering other images if one fails
            }
        }
    }

    private void renderSingleImage(XSSFPicture picture, Sheet sheet, PDPage page,
                                 float margin, float[] columnWidths, Map<Integer, Float> rowTopYs) throws Exception {
        XSSFClientAnchor anchor = (XSSFClientAnchor) picture.getAnchor();
        PDImageXObject pdfImage = createPDImageWithTransparency(picture);

        ImageDimensions dimensions = calculateImageDimensions(anchor, sheet, columnWidths, pdfImage);
        ImagePosition position = calculateImagePosition(anchor, page, margin, columnWidths, dimensions.height(), rowTopYs);

        contentStream.drawImage(pdfImage, position.x(), position.y(), dimensions.width(), dimensions.height());
    }

    private PDImageXObject createPDImageWithTransparency(XSSFPicture picture) throws Exception {
        byte[] imageData = picture.getPictureData().getData();
        String fileExtension = picture.getPictureData().suggestFileExtension();

        try {
            // 读取图片并检查透明度
            BufferedImage bufferedImage = ImageIO.read(new ByteArrayInputStream(imageData));

            if (bufferedImage != null && hasTransparency(bufferedImage)) {
                // 对于有透明度的图片，使用LosslessFactory以确保透明度保持
                return LosslessFactory.createFromImage(document, bufferedImage);
            } else {
                // 对于没有透明度的图片，使用字节数组方法
                return PDImageXObject.createFromByteArray(document, imageData, fileExtension);
            }
        } catch (Exception e) {
            // 如果读取失败，回退到原始方法
            try {
                return PDImageXObject.createFromByteArray(document, imageData, fileExtension);
            } catch (Exception fallbackException) {
                return PDImageXObject.createFromByteArray(document, imageData, null);
            }
        }
    }

    private boolean hasTransparency(BufferedImage image) {
        // 检查图片是否有透明度通道
        return image.getColorModel().hasAlpha() &&
               (image.getType() == BufferedImage.TYPE_INT_ARGB ||
                image.getType() == BufferedImage.TYPE_4BYTE_ABGR ||
                image.getColorModel().getTransparency() != java.awt.Transparency.OPAQUE);
    }

    private ImagePosition calculateImagePosition(XSSFClientAnchor anchor, PDPage page,
                                               float margin, float[] columnWidths, float imageHeight,
                                               Map<Integer, Float> rowTopYs) {
        float x = calculateImageX(anchor, margin, columnWidths);
        float y = calculateImageY(anchor, page, margin, imageHeight, rowTopYs);
        return new ImagePosition(x, y);
    }

    private float calculateImageX(XSSFClientAnchor anchor, float margin, float[] columnWidths) {
        float x = margin;
        int targetCol = Math.min(anchor.getCol1(), columnWidths.length);

        // 累加前面列的宽度
        for (int i = 0; i < targetCol; i++) {
            x += columnWidths[i];
        }

        // 添加Excel列内偏移
        x += (anchor.getDx1() / ANCHOR_CONVERSION_RATIO);
        return x;
    }

    private float calculateImageY(XSSFClientAnchor anchor, PDPage page, float margin,
                                  float imageHeight, Map<Integer, Float> rowTopYs) {
        Float rowTop = rowTopYs.get(anchor.getRow1());
        float y = rowTop != null ? rowTop : page.getMediaBox().getHeight() - margin;

        // 添加Excel行内偏移
        y -= (anchor.getDy1() / ANCHOR_CONVERSION_RATIO);

        // 调整Y坐标，因为PDFBox的Y坐标是从下往上的，需要减去图片高度
        y -= imageHeight;

        return y;
    }

    private ImageDimensions calculateImageDimensions(XSSFClientAnchor anchor, Sheet sheet,
                                                   float[] columnWidths, PDImageXObject pdfImage) {
        float width = calculateImageWidth(anchor, columnWidths);
        float height = calculateImageHeight(anchor, sheet);

        return scaleImageToFit(width, height, pdfImage);
    }

    private float calculateImageWidth(XSSFClientAnchor anchor, float[] columnWidths) {
        int startCol = Math.min(anchor.getCol1(), columnWidths.length - 1);
        int endCol = Math.min(anchor.getCol2(), columnWidths.length - 1);

        // 使用锚点偏移计算实际宽度
        float leftOffset = anchor.getDx1() / ANCHOR_CONVERSION_RATIO;
        float rightOffset = anchor.getDx2() / ANCHOR_CONVERSION_RATIO;

        if (startCol == endCol) {
            // 单个单元格内的图片：只使用偏移差值
            return rightOffset - leftOffset;
        } else {
            // 跨多列的图片：计算跨列总宽度，然后调整偏移
            float totalColWidth = 0;
            for (int i = startCol; i <= endCol && i < columnWidths.length; i++) {
                totalColWidth += columnWidths[i];
            }
            return totalColWidth - leftOffset + rightOffset;
        }
    }

    private float calculateImageHeight(XSSFClientAnchor anchor, Sheet sheet) {
        int startRow = anchor.getRow1();
        int endRow = anchor.getRow2();

        // 使用锚点偏移计算实际高度
        float topOffset = anchor.getDy1() / ANCHOR_CONVERSION_RATIO;
        float bottomOffset = anchor.getDy2() / ANCHOR_CONVERSION_RATIO;

        if (startRow == endRow) {
            // 单个单元格内的图片：只使用偏移差值
            return bottomOffset - topOffset;
        } else {
            // 跨多行的图片：计算跨行总高度，然后调整偏移
            float totalRowHeight = 0;
            for (int i = startRow; i <= endRow; i++) {
                Row row = sheet.getRow(i);
                if (row != null) {
                    totalRowHeight += row.getHeightInPoints();
                } else {
                    totalRowHeight += sheet.getDefaultRowHeightInPoints();
                }
            }
            return totalRowHeight - topOffset + bottomOffset;
        }
    }

    private ImageDimensions scaleImageToFit(float maxWidth, float maxHeight, PDImageXObject pdfImage) {
        float scaledMaxWidth = maxWidth * IMAGE_SCALE_FACTOR;
        float scaledMaxHeight = maxHeight * IMAGE_SCALE_FACTOR;

        float originalWidth = pdfImage.getWidth();
        float originalHeight = pdfImage.getHeight();
        float aspectRatio = originalWidth / originalHeight;

        float finalWidth, finalHeight;
        if (scaledMaxWidth / aspectRatio > scaledMaxHeight) {
            finalWidth = scaledMaxHeight * aspectRatio;
            finalHeight = scaledMaxHeight;
        } else {
            finalWidth = scaledMaxWidth;
            finalHeight = scaledMaxWidth / aspectRatio;
        }

        return new ImageDimensions(finalWidth, finalHeight);
    }

    private record ImagePosition(float x, float y) {}
    private record ImageDimensions(float width, float height) {}
}
