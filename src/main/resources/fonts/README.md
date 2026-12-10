# 中文字体文件

本目录下的字体随 jar 一起发布，用于 PDF 导出时的中文与 Emoji 显示。

## 内置字体

| 文件 | 覆盖 | 授权 |
| --- | --- | --- |
| `NotoSansSC-Regular.ttf` | 简体中文 | SIL OFL 1.1 |
| `NotoEmoji-VariableFont_wght.ttf` | Emoji | SIL OFL 1.1 |

两个字体均来自 Google Noto 项目（https://github.com/notofonts/noto-cjk）。

## 加载顺序

1. 调用方通过 `ExcelToPdfOptions#extraFontPath` 指定的字体
2. 内置中文字体 `NotoSansSC-Regular.ttf`
3. 内置 Emoji 字体 `NotoEmoji-VariableFont_wght.ttf`
4. 系统字体：`/System/Library/Fonts/PingFang.ttc`、`/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc`、`/usr/share/fonts/TTF/simsun.ttf`

## 替换字体

需要特定字体（如公司 VI 字体）时，把字体文件放进本目录并修改 `FontLoader` 中的常量，
或直接通过 `ExcelToPdfOptions#extraFontPath` 在运行时指定。

## 注意事项

- 字体文件较大（Noto Sans SC 约 10MB），会增加 jar 体积
- 确保字体的授权允许嵌入到 PDF 中分发
