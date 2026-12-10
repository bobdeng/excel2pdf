package cn.beagile.excel2pdf;

import java.util.ArrayList;
import java.util.Collections;
import java.util.List;

/**
 * Excel -> PDF 转换参数。
 *
 * <p>所有参数都有合理默认值，直接使用 {@link ExcelToPdfOptions#defaults()} 即可得到与原实现一致的输出。</p>
 */
public class ExcelToPdfOptions {

    public static final float DEFAULT_BASE_FONT_SIZE = 10f;
    public static final float DEFAULT_MARGIN = 20f;
    public static final float DEFAULT_MAX_PAGE_CONTENT_HEIGHT = 14000f;

    private final String watermark;
    private final float baseFontSize;
    private final float margin;
    private final float maxPageContentHeight;
    private final int sheetIndex;
    private final List<String> extraFontPaths;

    private ExcelToPdfOptions(Builder builder) {
        this.watermark = builder.watermark;
        this.baseFontSize = builder.baseFontSize;
        this.margin = builder.margin;
        this.maxPageContentHeight = builder.maxPageContentHeight;
        this.sheetIndex = builder.sheetIndex;
        this.extraFontPaths = Collections.unmodifiableList(new ArrayList<>(builder.extraFontPaths));
    }

    /** 默认参数，无水印。 */
    public static ExcelToPdfOptions defaults() {
        return builder().build();
    }

    public static Builder builder() {
        return new Builder();
    }

    /** 水印文本，为空或空白时不绘制水印。 */
    public String getWatermark() {
        return watermark;
    }

    /** 正文字号(磅)。 */
    public float getBaseFontSize() {
        return baseFontSize;
    }

    /** 页面边距(磅)。 */
    public float getMargin() {
        return margin;
    }

    /** 单页可容纳的最大内容高度(磅)，超出后自动分页。 */
    public float getMaxPageContentHeight() {
        return maxPageContentHeight;
    }

    /** 需要转换的工作表下标，越界时回退到第一个工作表。 */
    public int getSheetIndex() {
        return sheetIndex;
    }

    /** 额外的字体文件路径，优先于内置字体加载，用于满足特殊字体需求。 */
    public List<String> getExtraFontPaths() {
        return extraFontPaths;
    }


    public static class Builder {
        private String watermark;
        private float baseFontSize = DEFAULT_BASE_FONT_SIZE;
        private float margin = DEFAULT_MARGIN;
        private float maxPageContentHeight = DEFAULT_MAX_PAGE_CONTENT_HEIGHT;
        private int sheetIndex;
        private final List<String> extraFontPaths = new ArrayList<>();

        public Builder watermark(String watermark) {
            this.watermark = watermark;
            return this;
        }

        public Builder baseFontSize(float baseFontSize) {
            this.baseFontSize = baseFontSize;
            return this;
        }

        public Builder margin(float margin) {
            this.margin = margin;
            return this;
        }

        public Builder maxPageContentHeight(float maxPageContentHeight) {
            this.maxPageContentHeight = maxPageContentHeight;
            return this;
        }

        public Builder sheetIndex(int sheetIndex) {
            this.sheetIndex = sheetIndex;
            return this;
        }

        public Builder extraFontPaths(List<String> extraFontPaths) {
            this.extraFontPaths.clear();
            if (extraFontPaths != null) {
                this.extraFontPaths.addAll(extraFontPaths);
            }
            return this;
        }

        public Builder extraFontPath(String extraFontPath) {
            if (extraFontPath != null && !extraFontPath.isBlank()) {
                this.extraFontPaths.add(extraFontPath);
            }
            return this;
        }

        public ExcelToPdfOptions build() {
            return new ExcelToPdfOptions(this);
        }
    }
}
