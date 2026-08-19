# Excel 字段解析器

本地优先的 Excel 工作簿查看与字段计算工具。支持可复用、可版本化的 List / Number 字段集。

## Windows 本地启动（推荐）

直接双击 `启动本地服务.cmd`。服务启动后，浏览器会自动打开：

```text
http://127.0.0.1:3000/
```

关闭启动窗口或按 `Ctrl+C` 即可停止服务。Excel 文件仅在浏览器本地解析，字段集保存在当前浏览器中。

## 命令行启动

需要 Node.js 22 或更高版本：

```bash
npm install
npm run dev
```

## 验证

```bash
npm test
```
