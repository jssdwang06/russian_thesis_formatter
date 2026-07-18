# ГОСТ Формат

一个可直接运行的俄语学位论文 DOCX 排版工具。后端使用 FastAPI 和 `python-docx`，前端使用 React + Vite；排版规则由代码生成，不依赖外部 Word 模板。

当前默认配置参考 ГОСТ 7.32-2017：A4 页面、左 30 mm、右 15 mm、上下 20 mm、Times New Roman、正文 14 pt、1.5 倍行距和 1.25 cm 首行缩进。

## 已实现

- 识别封面、目录、章/节标题、图表题注、参考文献和附录。
- 保留正文加粗、斜体等语义强调，同时清除冲突的字体和字号直接格式。
- 格式化表格、重复表头并禁止跨页拆分表格行。
- 首页计入页数但不显示页码，其余页面连续显示页码。
- 校验真实 DOCX 包、上传大小和安全文件名，拒绝伪造或损坏文件。
- 支持 DOCX 下载；安装 Microsoft Word 或 LibreOffice 后可选 PDF。
- 结果文件默认保留 24 小时，并在后续请求到来时清理过期文件。

## 快速启动（Windows）

首次运行：

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
npm.cmd install --prefix frontend
```

之后在项目根目录执行：

```powershell
.\start.ps1
```

浏览器访问 `http://127.0.0.1:5173`。停止前端进程时，脚本也会停止后端。

如果 PowerShell 禁止执行本地脚本，可使用：

```powershell
powershell -ExecutionPolicy Bypass -File .\start.ps1
```

## 分别启动

后端：

```powershell
.\.venv\Scripts\python.exe app.py
```

前端：

```powershell
cd frontend
npm.cmd run dev
```

开发服务器会把 `/api` 代理到 `http://127.0.0.1:8000`。接口文档位于 `http://127.0.0.1:8000/docs`。

## 测试与构建

```powershell
.\.venv\Scripts\python.exe -m unittest discover -v
cd frontend
npm.cmd run lint
npm.cmd run build
```

命令行也可以单独处理文档：

```powershell
.\.venv\Scripts\python.exe formatter.py thesis.docx -o thesis_formatted.docx
```

## 配置

后端环境变量：

| 变量 | 默认值 | 作用 |
| --- | --- | --- |
| `HOST` | `127.0.0.1` | API 监听地址 |
| `PORT` | `8000` | API 端口 |
| `RELOAD` | `0` | 设为 `1` 启用后端热重载 |
| `MAX_UPLOAD_MB` | `25` | 单文件上传上限 |
| `OUTPUT_TTL_HOURS` | `24` | 输出文件保留时间 |
| `FRONTEND_ORIGINS` | 本地 Vite 地址 | 逗号分隔的 CORS 来源 |

前后端分开部署时，在前端构建前设置 `VITE_API_BASE_URL`，例如 `https://formatter-api.example.com`。

## 注意

各高校通常会在 ГОСТ 基础上增加本校要求。生成结果应重点复核封面、公式、文本框、脚注和学校特有的标题规则；工具不会改写论文正文，也不会替代最终的人工格式审查。
