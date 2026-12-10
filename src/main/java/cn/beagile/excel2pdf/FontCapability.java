package cn.beagile.excel2pdf;

import org.apache.fontbox.ttf.model.GsubData;
import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.pdfbox.pdmodel.font.PDType0Font;

/**
 * 判断字体能否真正渲染某个字符。
 *
 * <p>带 GSUB 数据的字体在写文本时由 PDFBox 按 char 逐个查 cmap(见 PDAbstractContentStream#encodeForGsub)，
 * 代理对必然查不到字形并抛 IllegalStateException，因此这类字体只能输出 BMP 字符；
 * 非 BMP 字符只有在没有 GSUB 数据的字体(内置 Emoji 字体)上才是安全的。</p>
 */
final class FontCapability {

    private FontCapability() {
    }

    static boolean canRenderCharacter(PDFont font, String character) {
        if (font == null || character == null || character.isEmpty()) {
            return false;
        }
        if (Character.charCount(character.codePointAt(0)) > 1 && requiresBmpCharacters(font)) {
            return false;
        }
        try {
            font.encode(character);
            return true;
        } catch (Exception e) {
            return false;
        }
    }

    private static boolean requiresBmpCharacters(PDFont font) {
        if (!(font instanceof PDType0Font type0Font)) {
            return false;
        }
        GsubData gsubData = type0Font.getGsubData();
        return gsubData != null && gsubData != GsubData.NO_DATA_FOUND;
    }
}
