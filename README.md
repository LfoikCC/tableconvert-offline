# Vault Table Convert

一个面向 Windows 用户的离线表格转换工具，功能目标参考 `tableconvert.com` 的表格转换体验，但所有处理都在本地完成，适合对数据安全有要求的场景。

## 运行

1. 进入目录：`cd bi-platform/tableconvert-offline`
2. 启动本地页面：`npm start`
3. 打开：`http://localhost:5174`

也可以直接双击 `index.html`，但推荐走本地 server，兼容性更稳定。

## 已实现

- 导入：Excel、CSV、TSV、JSON Array、Markdown Table、HTML Table、XML Table、Insert SQL
- 导出：Markdown、CSV、TSV、JSON、HTML、XML、YAML、SQL、Excel
- 多工作表切换
- 本地可编辑表格
- 转置、去空行列、去重、大小写转换、全部替换
- CLI 批量转换

## CLI

```powershell
node cli.js --input ..\data\marketing_kpi_demo.xlsx --to markdown --output .\out.md
node cli.js --input .\sample.sql --to json
```

## 关于“无损”

这个项目把“无损”定义为结构化表格内容的保真：

- 保留列顺序、行顺序、单元格文本内容、空值、多工作表
- Excel 的样式、公式、批注、合并单元格，不会在跨格式导出时完整保留

这是表格文本格式转换的物理边界，不是实现偷工减料。
