# 校徽图片占位说明（University Logo Slot）

本开源仓库默认不包含任何高校版权校徽图片，以保持通用性与合规性。

如需在 Word 封面上自动显示你所在学校的校徽，只需将校徽图片放入本目录，并命名为以下任意一种格式即可：

- `school_logo.png`
- `school_logo.jpg`
- `school_logo.jpeg`

`scripts/report_kit.py` 会按上述顺序自动查找校徽图片；若未放置任何校徽文件，脚本会自动跳过插图并生成干净的纯文字封面，不会报错。
