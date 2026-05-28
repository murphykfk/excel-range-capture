# Excel Range Capture（Excel 表格区域截图工具）

Excel Range Capture，中文名“Excel 表格区域截图工具”，是一个本地/自托管的 Excel 截图工具。上传 `.xlsx` 或 `.xlsm` 文件，输入 `Sheet2!A1:D52` 这类标准范围，即可生成高清 PNG 长图。

它不依赖 Microsoft Excel、LibreOffice、AI 或 OCR，而是直接读取工作簿中的单元格值和样式进行服务端渲染。

关键词：Excel 截图、表格截图、Excel 转图片、单元格区域截图、工作表截图、xlsx 截图、xlsm 截图。

## 功能

- 支持 `.xlsx` 和 `.xlsm`
- 支持标准范围输入，例如 `Sheet2!A1:D52`、`'Sheet 1'!$A$1:$D$20`
- 输出 PNG 图片，只包含选定单元格区域
- 支持文字、填充色、边框、对齐、行高列宽和合并单元格
- 支持 1x 到 5x 清晰度倍率
- 上传的原始工作簿会在渲染后删除
- 生成的 PNG 会保存在本地 `instance/outputs/`，默认按 24 小时清理

## 截图范围怎么填

范围格式是：

```text
工作表名!左上角单元格:右下角单元格
```

例如 `Sheet2!A1:D52` 表示在 `Sheet2` 这个工作表中，从左上角单元格 `A1` 到右下角单元格 `D52` 之间形成一个矩形区域，工具会截图这个矩形区域。

如果工作表名里有空格或特殊字符，请用单引号包起来：

```text
'销售 数据'!B2:H30
```

也可以只输入一个单元格，例如 `Sheet1!C3`，此时只截取这个单元格。

## 安装运行

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python server.py
```

打开：

```text
http://127.0.0.1:5179
```

如果端口被占用，可以换端口：

```bash
PORT=5180 python server.py
```

## 测试

```bash
python -m unittest discover -s tests
```

## 生产部署

默认启动方式使用 Flask 开发服务器，只适合本地使用。公网部署时请放在正式 WSGI 服务器后面，并自行配置：

- HTTPS
- 访问控制或认证
- 请求限流
- 文件大小和并发限制
- 定期清理 `instance/outputs/`

## 隐私说明

应用会把上传的 Excel 文件临时保存到 `instance/uploads/`，渲染结束后立即删除。生成的 PNG 会保存在 `instance/outputs/`，供页面预览和下载。请不要把 `instance/`、`logs/`、`.venv/` 提交到 Git。

## 已知限制

- 不渲染图表、图片对象、形状、批注和复杂条件格式。
- 公式单元格使用 Excel 文件里保存的缓存值；如果文件从未被 Excel 或兼容软件计算保存过，可能显示为空或旧值。
- 字体渲染依赖运行环境中可用的字体，跨系统输出可能有细微差异。
- 本工具不包含 Excel 的完整排版引擎，目标是生成可用的区域截图，而不是逐像素复刻 Excel。

## License

MIT
