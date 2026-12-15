ExcelTranslator Web（离线浏览器版 POC）
=====================================

这是一个纯网页版：没有 exe、没有 Python、没有管理员权限，也不联网。
所有翻译都在浏览器里用本地 ONNX 模型 + WebAssembly 完成。

一、怎么用
----------
1. 把整个文件夹解压到自己的用户目录（例如桌面）。
2. 双击 start_browser.bat（注意：不要直接双击 index.html）。
   它会用 PowerShell 在本机 127.0.0.1 启动一个临时静态服务器，并自动打开默认浏览器。
   端口默认 8765，被占用时自动尝试 8765-8775。
   这个 bat 不是 exe，只负责起本地 HTTP 服务；关闭黑色窗口即停止服务。
   如果直接双击 index.html，页面会显示红色提示，且按钮/拖拽都不会工作（浏览器安全限制）。
3. 页面打开后，点击“初始化翻译模型”，等待模型加载完成。
4. 把 .xlsx 文件拖进页面，或点击区域选择文件。
5. 浏览器会下载“<原文件名>_EN.xlsx”。

二、术语表
----------
- 页面会自动读取同目录的 glossary.json，覆盖内置默认术语和内置短语。
- 可以编辑 glossary.json；格式与桌面版一致：{"中文": "English"}。
- 没有 glossary.json 也能运行：内置 35 条常用业务术语、466 条银行/软件测试精确短语和 116 条句级修正规则。短词整格（如“不影响”“测试用例”“缺陷编号”）直接输出标准英文；长句按中文原文修正已知误译（如 without prejudice → with no impact on）。

三、限制（POC）
---------------
- 使用 ONNX q8 量化模型（约 246MB，打包后约 202MB），翻译质量与桌面版 CTranslate2 版本略有差异；中英混合文本已按 source.spm 修正分词，效果接近桌面版。
- 逐条翻译（该 ONNX 导出对混合长度批量解码会出错），大表格会慢一些；通过 start_browser.bat 启动时会自动启用多线程 WASM（最多 4 线程）。
- 超过 480 token 的长文本会自动按标点分段翻译再拼接；整行都是术语/字面量时直接还原，不调用模型。
- 浏览器端模型加载和推理依赖 WebAssembly，建议 64 位 Chrome/Edge、4GB 以上内存；内存较小的机器建议关闭多余标签页，或直接使用桌面 exe 版（更快更省内存）。
- 工作簿的读取与写回在后台 Worker 中进行；复杂或较大的表格不会让页面直接卡死，状态栏会显示“正在后台读取工作簿/生成文件”。
- ExcelJS 能保留大部分样式、合并单元格、公式、列宽，但图表/图片/透视表不保留。
- 富文本单元格会扁平化为翻译后的普通字符串（保留单元格级样式）；超链接单元格保留链接并翻译显示文本。
- 需要本机有 PowerShell 和 Edge/Chrome；如果公司策略禁止 PowerShell 或本地端口，需要 IT 放行。
- 模型文件较大（解压后约 260MB），首次加载需要几秒到几十秒。

四、文件说明
------------
index.html          页面
app.js              前端翻译/Excel 逻辑
vendor/             transformers.js、ONNX Runtime Web、ExcelJS
models/opus-mt-zh-en/  ONNX 量化模型 + tokenizer
serve.ps1           本地静态服务器（PowerShell）
start_browser.bat   启动器（无 exe）
glossary.json       用户术语表
