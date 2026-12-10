package cn.beagile.excel2pdf;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.font.PDFont;
import org.apache.pdfbox.pdmodel.font.PDType0Font;

import java.io.File;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;

/**
 * 字体加载器。
 *
 * <p>加载顺序：调用方指定的额外字体 -> 内置中文字体(Noto Sans SC) -> 内置 Emoji 字体(Noto Emoji)
 * -> 系统字体(PingFang / Noto Sans CJK / SimSun)。</p>
 *
 * <p>内置字体随 jar 一起发布，中文与 Emoji 无需依赖操作系统字体即可正确渲染。</p>
 */
public class FontLoader {

    private static final String[] SYSTEM_FONT_PATHS = {
            "/System/Library/Fonts/PingFang.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/TTF/simsun.ttf"
    };

    private static final String EMBEDDED_CJK_FONT = "fonts/NotoSansSC-Regular.ttf";
    private static final String EMBEDDED_EMOJI_FONT = "fonts/NotoEmoji-VariableFont_wght.ttf";

    /** 加载中文字体：优先内置字体，其次系统字体。 */
    public static PDFont loadChineseFont(PDDocument document) throws Exception {
        PDFont font = tryLoadEmbeddedFont(document);
        if (font != null) {
            return font;
        }

        return tryLoadSystemFont(document);
    }

    /** 加载内置中文字体 + Emoji 字体。 */
    public static List<PDFont> loadAllFonts(PDDocument document) throws Exception {
        return loadAllFonts(document, Collections.emptyList());
    }

    /**
     * 加载全部可用字体。
     *
     * @param document       PDF 文档
     * @param extraFontPaths 额外的字体文件路径(可为 null)，优先于内置字体加载
     */
    public static List<PDFont> loadAllFonts(PDDocument document, List<String> extraFontPaths) throws Exception {
        List<PDFont> fonts = new ArrayList<>();

        if (extraFontPaths != null) {
            for (String fontPath : extraFontPaths) {
                PDFont font = loadFontFile(document, fontPath);
                if (font != null) {
                    fonts.add(font);
                }
            }
        }

        PDFont chineseFont = loadChineseFont(document);
        if (chineseFont != null) {
            fonts.add(chineseFont);
        }

        PDFont emojiFont = loadEmojiFont(document);
        if (emojiFont != null) {
            fonts.add(emojiFont);
        }

        return fonts;
    }

    /** 加载指定的字体文件，失败时返回 null。 */
    public static PDFont loadFontFile(PDDocument document, String fontPath) {
        if (fontPath == null || fontPath.isBlank()) {
            return null;
        }
        try {
            File file = new File(fontPath);
            if (file.exists() && file.isFile()) {
                return PDType0Font.load(document, file);
            }
        } catch (Exception e) {
            // 忽略加载失败，回退到内置字体
        }
        return null;
    }

    /** 加载内置 Emoji 字体，不存在时返回 null。 */
    public static PDFont loadEmojiFont(PDDocument document) {
        try {
            InputStream fontStream = FontLoader.class.getClassLoader()
                    .getResourceAsStream(EMBEDDED_EMOJI_FONT);
            if (fontStream != null) {
                return PDType0Font.load(document, fontStream);
            }
        } catch (Exception e) {
            // Emoji font not available, will be skipped
        }
        return null;
    }

    private static PDFont tryLoadEmbeddedFont(PDDocument document) {
        try {
            InputStream fontStream = FontLoader.class.getClassLoader()
                    .getResourceAsStream(EMBEDDED_CJK_FONT);
            if (fontStream != null) {
                return PDType0Font.load(document, fontStream);
            }
        } catch (Exception e) {
            // Fall back to system fonts
        }
        return null;
    }

    private static PDFont tryLoadSystemFont(PDDocument document) {
        for (String fontPath : SYSTEM_FONT_PATHS) {
            try {
                if (new File(fontPath).exists()) {
                    return PDType0Font.load(document, new File(fontPath));
                }
            } catch (Exception e) {
                // Try next font
            }
        }
        return null;
    }
}
