# excel2pdf

把 Excel 工作表转换成 PDF 的 Java 类库，基于 Apache POI 读取单元格内容与样式，用 Apache PDFBox 直接绘制。

代码抽取自 danone-kolytics 项目的 `influze.util.pdf` 包，行为与原实现保持一致。

## 特性

- 单元格背景色、边框（上下左右）、字体颜色、水平/垂直对齐
- 自动换行与超长单词智能断行，行高按换行后的实际行数计算
- 合并单元格（只在左上角绘制文本，宽度按跨列计算）
- 公式计算（复用 POI 的 FormulaEvaluator，失败时回退到缓存值）
- 内嵌图片（按锚点所在行落到对应页面）
- 水印（30° 倾斜平铺，半透明）
- 中文字体随包分发，不依赖操作系统字体；emoji 由内置 Emoji 字体回退渲染，字体写不了的字符自动丢弃而不是中断转换
- 页面高度随内容自适应，超出上限自动分页且不拆行
- 只内嵌用到的字形，PDF 体积可控

## 坐标

```groovy
implementation 'cn.beagile.lib:excel2pdf:1.0.2'
```

经 JitPack 使用：

```groovy
repositories {
    maven { url 'https://jitpack.io' }
}

dependencies {
    implementation 'com.github.bobdeng:excel2pdf:1.0.2'
}
```

依赖：Java 17、`org.apache.poi:poi:5.4.0`、`org.apache.poi:poi-ooxml:5.4.0`、`org.apache.pdfbox:pdfbox:3.0.1`。

## 快速开始

```java
import cn.beagile.excel2pdf.ExcelToPdfConverter;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

try (XSSFWorkbook workbook = new XSSFWorkbook(inputStream)) {
    ByteArrayOutputStream out = new ByteArrayOutputStream();
    new ExcelToPdfConverter(workbook, "内部资料").convertToPdf(out);
}
```

静态方法写法：

```java
ExcelToPdfConverter.convert(workbook, outputStream);              // 无水印
ExcelToPdfConverter.convert(workbook, outputStream, "内部资料");   // 带水印
```

## 配置项

需要更细的控制时用 `ExcelToPdfOptions`：

```java
ExcelToPdfOptions options = ExcelToPdfOptions.builder()
        .watermark("内部资料")      // 水印文本，空则不绘制
        .baseFontSize(10f)          // 正文字号（磅）
        .margin(20f)                // 页面边距（磅）
        .maxPageContentHeight(14000f) // 单页最大内容高度（磅），超出自动分页
        .sheetIndex(0)              // 转换哪个工作表，越界回退到第一个
        .extraFontPath("/path/to/font.ttf") // 额外字体，优先于内置字体
        .build();

ExcelToPdfConverter.create(workbook, options).convertToPdf(outputStream);
```

> `ExcelToPdfConverter.create(workbook, options)` 用静态工厂而不是公开构造器，是为了避免
> `new ExcelToPdfConverter(workbook, null)`（不设置水印）这种写法因重载歧义而编译不过。

## 已知限制

- **文本抽取的码位**：中文字体里「一」和康熙部首「⼀」（U+2F00）共用同一个字形，PDFBox 生成 ToUnicode 时
  取了码位较小的部首码位，所以从 PDF 里抽取/复制出的文本会是「⼀」「⼆」。**显示效果完全正常**，
  需要精确码位时对抽取结果做一次 NFKC 归一化即可。
- **只转换单个工作表**：一次转换只处理一个 sheet（默认第一个），多 sheet 需要分别调用。
- **图片仅支持 xlsx**：图片渲染依赖 `XSSFPicture`，xls 格式的图片不会输出。
- **Emoji 是黑白轮廓**：Noto Emoji 只有矢量轮廓，PDFBox 不支持位图(sbix/CBDT)与彩色表(COLR/CPAL)字体，
  所以系统自带的彩色 emoji 字体（Apple Color Emoji、Segoe UI Emoji）用不了。
- **组合序列不会合成**：PDFBox 不做字形整形（GSUB），`👨‍👩‍👧` 会显示成三个并排的图形，
  `🇨🇳` 会显示成两个字母 `C N`，`👍🏽` 的肤色修饰符会显示成方块。
- **体积**：用到的 emoji 字形会被内嵌进字体子集，emoji 密集的表格 PDF 体积会明显变大。

## 字体

字体文件放在 `src/main/resources/fonts/`，随 jar 一起发布：

| 文件 | 用途 |
| --- | --- |
| `NotoSansSC-Regular.ttf` | 中文字体（Noto Sans SC，SIL OFL 1.1） |
| `NotoEmoji-VariableFont_wght.ttf` | Emoji 字体（Noto Emoji，SIL OFL 1.1） |

加载顺序：调用方指定的额外字体 → 内置中文字体 → 内置 Emoji 字体 → 系统字体
（PingFang / Noto Sans CJK / SimSun）。详见 [fonts/README.md](src/main/resources/fonts/README.md)。

## 构建与发布

```bash
./gradlew build              # 编译 + 测试
./gradlew publishToMavenLocal
./gradlew publish            # 发布到 mavenLocal 之外的仓库（按需配置）
```

发布坐标：`cn.beagile.lib:excel2pdf:1.0.2`。

JitPack 发布需要仓库根目录有 `jitpack.yml`（已包含，指定 JDK 17），并打上同名版本标签：

```bash
git tag 1.0.2 && git push origin 1.0.2
```

JitPack 首次构建需要几分钟，之后会缓存；构建成功后即可通过上面的坐标引用。

## 目录结构

```
src/main/java/cn/beagile/excel2pdf/
├── ExcelToPdfConverter.java     # 入口：编排分页、渲染、保存
├── ExcelToPdfOptions.java       # 转换参数
├── FontLoader.java              # 字体加载
├── CellStyleExtractor.java      # 读取单元格样式（颜色/对齐/合并区域）
├── CellValueFormatter.java      # 单元格取值（公式求值 + 格式化）
├── RowHeightCalculator.java     # 按换行结果计算行高
├── TableRenderer.java           # 表格绘制（背景、边框、文本）
├── CellTextRenderer.java        # 单元格文本绘制（换行、对齐、字体回退）
├── BorderRenderer.java          # 边框绘制
├── ImageRenderer.java           # 内嵌图片绘制
└── WatermarkRenderer.java       # 水印绘制
```
