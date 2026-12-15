# ExcelTranslator

离线 Excel 表格中译英工具：把 `.xlsx` 拖到 `ExcelTranslator.exe` 上，自动把表格里含中文的文本单元格翻译为英文，输出 `<原文件名>_EN.xlsx`。

目标运行环境是 **Windows 10/11 x64**，**不需要安装 Python、不需要联网、不需要管理员权限**。交付物是一个解压即用的绿色文件夹（zip 压缩包）。

## 功能特性

- 翻译引擎：`CTranslate2`（纯 CPU，int8 量化）+ `Helsinki-NLP/opus-mt-zh-en`，运行时不依赖 `torch` / `transformers`。
- 拖拽交互：支持把一个或多个 `.xlsx` 拖到 exe 图标上；双击无参数时会提示把文件拖入窗口后按回车。
- 精准过滤：只翻译包含中文的字符串单元格；跳过 `=` 开头的公式、纯英文、数字、日期、符号。
- 多行保护：按 `\n` / `\r\n` 拆行，只翻译含中文的行，换行符和行首行尾空白保留。
- 中英混杂：整行送入模型，不把中文单独抠出来翻译。
- 全局去重 + 批处理：跨工作表按行去重，默认 `batch_size=32`；线程数按 CPU 核心数自动设置。
- 可选术语表：读取程序目录下的 `glossary.json`，用占位符保护术语；如果模型把占位符弄丢或重复，会自动降级为“固定英文 + 分段翻译拼接”，保证术语生效。
- 默认业务术语：内置一批常见表格术语（产品名称、负责人、状态、合同金额等），用户 `glossary.json` 可覆盖同名条目；绿色包内附 `glossary.default.json` 可查看内置条目。
- 银行/软件测试领域词典：内置 466 条精确短语（如“不影响”→“No impact”、“测试用例”→“Test Case”、“缺陷编号”→“Defect ID”、“回归测试”→“Regression Test”、“提现”→“Withdrawal”、“清算”→“Clearing”等），整格命中时直接输出、不经过小模型；另内置 116 条按中文原文条件触发的句级修正（如句中出现“不影响”但模型给出 `without prejudice` 时改为 `with no impact on`），避免占位符破坏句子语法。用户 `glossary.json` 可覆盖同名内置短语。
- 字面量保护：自动保护并原样还原电话、日期、金额（`元` → `CNY`）、邮箱、URL、订单号、版本号、长数字等，避免 NMT 改坏数字和编号。
- 术语候选建议：`ExcelTranslator.exe --suggest-glossary 文件.xlsx` 会扫描高频中文短语并生成 `glossary.suggestions.json`，人工填英文后即可作为术语表使用。
- 诊断模式：双击包内 `diagnose.bat`（或运行 `ExcelTranslator.exe --diagnose`）会检查环境、路径可访问性、模型文件、写入测试和翻译引擎，并把结果保存到 `diagnose_console.txt` / `diagnose.log`，可直接发给 IT 排查。
- BAT 启动器：包内 `start.bat` 可作为替代入口；双击它或把 xlsx 拖到它上面，等价于启动 exe，适合部分对“直接双击 exe”有限制的机器。若 IT 按文件哈希/路径拦截 exe，bat 也不能绕过，仍需 IT 放行或代码签名。
- 进度显示：控制台实时显示文件名、待翻译单元格数、去重后条目数、ASCII 进度条；结束或出错都会暂停等待按回车（CI 可用 `--no-pause`）。
- 样式保留：使用 `openpyxl` 默认模式加载并原地改写 `cell.value`，保留字体、填充、边框、对齐、列宽、行高、合并单元格、公式和工作表结构。

## 目录结构

```text
translate/
├─ src/
│  ├─ __init__.py
│  └─ translator.py            # 核心翻译 + Excel 处理 + CLI 入口
├─ scripts/
│  ├─ prepare_model.py         # 下载 opus-mt-zh-en 并转 CTranslate2 int8
│  └─ build.py                 # 共享构建脚本：测试 → PyInstaller onedir → 复制资源 → zip
├─ tests/
│  ├─ sample_builder.py        # 生成覆盖各类单元格/样式的演示工作簿
│  ├─ test_translator.py       # 逻辑测试（假引擎，确定性断言）
│  └─ test_real_model.py       # 真实模型 smoke test（模型不存在时自动跳过）
├─ .github/workflows/build-win-x64.yml
├─ build_win.bat               # Windows 本地一键构建
├─ requirements-runtime.txt    # 运行时依赖（只有 ctranslate2 / sentencepiece / openpyxl）
├─ requirements-build.txt      # 构建依赖（额外含 torch / transformers / huggingface_hub / pyinstaller）
├─ glossary.example.json       # 术语表示例（构建时复制为输出目录的 glossary.json 并保留示例文件）
├─ 使用说明.txt                 # 给最终用户的说明，会复制进绿色包
├─ THIRD_PARTY_NOTICES.txt     # 第三方组件与模型许可说明
└─ README.md
```

## 给最终用户的使用方式

1. 解压 `ExcelTranslator-win-x64.zip`，得到 `ExcelTranslator/` 文件夹。
2. 把 `.xlsx` 文件拖到 `ExcelTranslator.exe` 图标上（可一次拖多个）。
3. 程序在原文件同目录生成 `<原文件名>_EN.xlsx`，结束后按回车退出。

绿色包结构：

```text
ExcelTranslator/
├─ ExcelTranslator.exe
├─ _internal/                  # Python 运行时与依赖库
├─ models/zh-en/               # model.bin / config.json / source.spm / target.spm 等
├─ glossary.json               # 用户术语表（覆盖默认术语）
├─ glossary.default.json       # 内置默认业务术语
├─ glossary.example.json       # 术语表示例
├─ 使用说明.txt
└─ THIRD_PARTY_NOTICES.txt
```

> 必须保留 `_internal/` 和 `models/`，不要只单独复制 exe。

## 术语表 glossary.json

格式为 JSON 对象（UTF-8 编码），键是原文，值是指定英文：

```json
{
  "星河智算": "Galaxy Compute",
  "发票抬头": "Invoice Title",
  "华东大区": "East China Region",
  "负责人": "Owner"
}
```

- 实际生效的术语 = 内置默认术语（`glossary.default.json`）+ 用户 `glossary.json`；用户文件里的同名条目覆盖默认值。
- 文件位于 exe 同目录；用户 `glossary.json` 不存在时使用内置默认术语表。
- 匹配时按词长从长到短优先（`发票抬头` 优先于 `发票`）。
- 占位符使用 `XQZ0QX` 这类纯 ASCII token；模型若丢失/重复占位符，会自动走分段翻译降级路径，术语仍保持固定英文。
- JSON 写错时，命令行会打印警告并忽略用户术语表，继续使用默认术语表。
- 生成候选：`ExcelTranslator.exe --suggest-glossary 文件.xlsx`；输出 `glossary.suggestions.json`，把 value 填成英文、改名为 `glossary.json` 放到 exe 同目录即可。
- 高级开关：`--no-default-glossary` 只用用户术语表，`--no-literal-protection` 关闭字面量保护。

## 在 GitHub Actions 上出 Windows 包（推荐）

当前仓库已包含 `.github/workflows/build-win-x64.yml`，在 `windows-latest` 上自动完成：

1. 安装 Python 3.11 x64 和 CPU 版 PyTorch；
2. 下载 `Helsinki-NLP/opus-mt-zh-en` 并转换为 CTranslate2 int8；
3. 运行全部测试（逻辑测试 + 真实模型测试）；
4. 用 PyInstaller `--onedir` 打包，复制模型、术语表和使用说明；
5. 对打包后的 `ExcelTranslator.exe` 做一次冒烟测试；
6. 上传 `ExcelTranslator-win-x64.zip` Artifact。

操作步骤：

1. 把本项目推到 GitHub 仓库（`models/`、`dist/`、`build/` 已在 `.gitignore` 中，不会被提交）。
2. 打开仓库的 **Actions** 页面，选择 **Build Windows x64 portable package**。
3. 点击 **Run workflow**，选择分支后运行。
4. 等待完成后，在本次运行页面底部下载 Artifact `ExcelTranslator-win-x64`（下载下来是一个外层 zip）。
5. 解压外层 zip 得到 `ExcelTranslator-win-x64.zip`，再解压一次就是绿色目录 `ExcelTranslator/`，发给朋友即可。

说明：

- 工作流支持 `workflow_dispatch` 手动触发，也会在推送 `v*` 标签时触发。
- 模型目录用 `actions/cache` 缓存，后续构建会跳过下载和转换。
- 模型下载默认禁用 Xet（脚本内设置 `HF_HUB_DISABLE_XET=1`）；若网络访问 Hugging Face 困难，可在构建环境设置 `HF_ENDPOINT=https://hf-mirror.com`。

## Windows 本地一键构建

需要一台安装了 **64 位 Python 3.11** 的 Windows 10/11 电脑：

```bat
build_win.bat
```

脚本会：

1. 创建隔离虚拟环境 `.venv-build`；
2. 安装 CPU 版 PyTorch 和 `requirements-build.txt`；
3. 调用 `scripts/build.py`：准备模型 → 运行测试 → PyInstaller `--onedir` 打包 → 复制模型与示例 `glossary.json` → 压缩；
4. 输出：
   - 绿色目录：`dist\ExcelTranslator\`
   - 压缩包：`dist\ExcelTranslator-win-x64.zip`

也可以向 `build_win.bat` 追加参数，例如 `build_win.bat --skip-tests`。

## 开发与测试

需要 64 位 Python 3.11（构建依赖 torch 2.15 / transformers 5.x 的最低要求）。

```bash
python -m venv .venv
# Windows 上建议先装 CPU 版 torch：
# python -m pip install torch==2.15.0 --index-url https://download.pytorch.org/whl/cpu
python -m pip install -r requirements-build.txt

# 下载并转换模型到 models/zh-en（已存在可用模型时自动跳过）
python scripts/prepare_model.py

# 运行全部测试
python -m unittest discover -s tests -t . -v

# 直接以源码运行
python src/translator.py --no-pause path/to/demo.xlsx

# 本地打包（Windows 上可省略 --allow-non-windows）
python scripts/build.py
```

- `tests/test_translator.py` 用确定性假引擎断言公式、纯英文、数字、日期、多行、重复去重、合并单元格、样式、术语表占位符与降级拼接、CLI 流程等。
- `tests/test_real_model.py` 在 `models/zh-en` 存在时自动运行真实模型 smoke test；否则跳过。
- 打包脚本显式排除 `torch`、`transformers`、`huggingface_hub` 等构建期包，避免它们进入运行时。

### 本机（非 Windows）冒烟验证

PyInstaller 不支持交叉编译，macOS/Linux 上不能用 `scripts/build.py` 直接产出 Windows exe。但可以用 `--allow-non-windows` 验证打包链路（产物是当前系统可执行文件，仅用于验证依赖是否齐全）：

```bash
python scripts/build.py --allow-non-windows --no-zip --dist-dir /tmp/translate_dist --work-dir /tmp/translate_build
/tmp/translate_dist/ExcelTranslator/ExcelTranslator --no-pause /tmp/demo.xlsx
```

## 纯网页离线版（POC，不依赖 exe）

`web/` 下是一个纯浏览器方案：**没有任何 exe、没有 Python、没有管理员权限**，翻译在浏览器里用 ONNX Runtime Web + transformers.js 完成。

- 生成资源：`python scripts/prepare_web.py`（下载 `onnx-community/opus-mt-zh-en` 量化 ONNX 模型、transformers.js/ORT Web/ExcelJS 到 `web/vendor` 与 `web/models`，并打包 `dist/ExcelTranslatorWeb.zip`）。
- 云端打包：GitHub Actions 的 **Build browser offline package**（`.github/workflows/build-web.yml`）支持手动触发，成功后下载 Artifact `ExcelTranslatorWeb`（外层 zip 解压后得到 `ExcelTranslatorWeb.zip`，再解压即可）。
- 使用：解压 `ExcelTranslatorWeb.zip`，**双击 `start_browser.bat`**（不要直接双击 `index.html`，file:// 方式会被浏览器拦截模块脚本，表现为点击无反应、拖入文件变成浏览器直接打开文件）。它只用 Windows 自带 PowerShell 在 `127.0.0.1:8765`（被占用时自动尝试 8765-8775）起一个本地静态服务器并打开浏览器（不是 exe）；页面里拖入 xlsx，翻译后由浏览器下载 `<原名>_EN.xlsx`。
- 页面支持：中文过滤、多行、去重、内置/用户术语表、电话/日期/金额等字面量保护、样式/合并单元格/公式保留（ExcelJS）。
- 银行/测试领域优化：与桌面版共用同一套银行/软件测试精确短语表与句级修正规则（如“不影响”不再翻成 `without prejudice`，“回归测试/缺陷编号/复现步骤/提现/清算/幂等”等使用标准测试与银行英文）；整格命中时直接输出，不调用模型。
- 单元格兼容：富文本单元格（richText）会合并文本后翻译并扁平化为普通字符串（保留单元格级样式）；超链接单元格保留原链接并翻译显示文本；含前导换行、连续空行的多行文本按原始行序正确识别。
- 中英混合：`prepare_web.py` 会按原始 `source.spm` 重写 `tokenizer.json` 的词表分数，使浏览器端分词与桌面版 CTranslate2 一致（上游 `tokenizer.json` 会把英文词合并成模型源端未见过的 token，导致中英混合输出乱码）；占位符还原失败时与桌面版一样按固定英文/中文片段分段翻译再拼接。
- 性能与长文本：本地服务带 COOP/COEP 时自动启用多线程 WASM（最多 4 线程，否则回退单线程）；整行被术语/字面量覆盖时直接还原不调用模型；超过 480 source token 的长行按桌面版规则在句号/逗号处切分后分段翻译再拼接。
- 大工作簿：xlsx 的读取与写回放到 Web Worker 中执行，避免 ExcelJS 在主线程解析复杂工作簿时卡死浏览器；页面会显示“正在后台读取工作簿/生成文件”阶段状态。
- POC 限制：ONNX 量化模型质量略低于桌面 CTranslate2 版；该 ONNX 导出混合长度批量解码会退化，目前逐条翻译（WASM CPU 较慢）；图表/图片/透视表不保留；需要本机允许 PowerShell 监听本地端口。
- 模型：`onnx-community/opus-mt-zh-en` @ `8e3032ebeebbacda779fe95efa64c03b962f83f3`（CC-BY-4.0），ONNX q8 约 246MB，完整网页包约 202MB。

## 实现要点

- **EOS 标记**：转换后的模型 `config.json` 中 `add_source_eos=false`，因此编码后手动追加 `</s>`；不加会导致模型输出严重重复。
- **长行切分**：模型最大位置长度为 512，单行超过 480 个 source token 时会按句号/逗号切分并分批翻译，避免截断或质量下降；普通行保持整行送入。
- **全局去重**：先拆行并去掉行首尾空白，按“行文本”去重，再批量翻译并映射回单元格；重复文本只翻一次。
- **线程策略**：CPU 少于 12 核时 `intra_threads=min(cores, 8), inter_threads=1`；12 核及以上时 `inter_threads=2, intra_threads=min(8, cores//2)`。可用 `--intra-threads` / `--inter-threads` 覆盖。
- **原子写入**：先写同目录临时文件再 `os.replace`，避免异常时留下半个输出文件。
- **无中文工作簿**：不加载模型、不重写 Excel，直接复制原文件为 `<原名>_EN.xlsx`。
- **路径兼容**：冻结后从 `sys.executable` 所在目录查找 `models/zh-en` 和 `glossary.json`；源码运行时从项目根目录查找。
- **中文路径安全**：模型文件先由 Python 以字节读入，再通过 `CTranslate2(files=...)` 和 `SentencePieceProcessor(model_proto=...)` 在内存中加载，避免 Windows 下 C++ 库直接打开中文/空格路径时可能出现的编码问题。
- **Windows DLL 收集**：`sentencepiece` 的 Windows wheel 依赖 `sentencepiece.libs/` 里的 `msvcp140-*.dll`、`vcomp140-*.dll`，构建脚本会额外把它们放到 `_internal/` 顶层，避免冻结后导入 `_sentencepiece` 时报 `DLL load failed`。

## 已知限制

- `openpyxl` 不是对任意 xlsx 都“字节级无损”：它通常不保留图表、图片、形状、透视表、切片器；单元格内富文本 run 的局部格式也可能丢失。普通数据表、样式、合并单元格、公式没有问题。如果表格含图表/图片/透视表，请先复制测试。
- 公式单元格整体跳过（包括公式字符串里的中文），不做公式内文本替换。
- 只支持 `.xlsx`，不支持 `.xls` / `.xlsm` / `.csv`；工作表名称不翻译。
- `Helsinki-NLP/opus-mt-zh-en` 是句级离线模型，质量不适合要求母语级润色的正式文书；除内置的银行/软件测试词典外，公司内部术语请写进 `glossary.json`。
- 打包后的 exe 清单明确设置为 `asInvoker`，正常双击或拖拽运行不需要管理员密码；若仍弹出 UAC，请检查是否右键选了“以管理员身份运行”、exe 属性 → 兼容性里是否勾选了管理员权限，或电脑是否有公司安全策略。`使用说明.txt` 中有给最终用户的排查步骤。
- 模型许可证为 **CC-BY-4.0**，对外分发请保留 `THIRD_PARTY_NOTICES.txt` 中的署名信息。
- 未签名的 PyInstaller exe 在部分 Windows 机器上可能触发 SmartScreen 或杀毒软件误报，首次运行需选择“更多信息 → 仍要运行”或加入信任区。
- 本机开发环境为 macOS：已完成逻辑测试、真实模型测试，以及 macOS 上的 PyInstaller `--onedir` 打包与冻结程序冒烟验证；Windows 上的构建、打包后 exe 冒烟测试与 Artifact 上传已通过 GitHub Actions `windows-latest` 工作流验证（最新成功 run `49451196671`，包含 `start.bat` / `diagnose.bat` 与诊断日志；CI 已用非管理员标准用户实测：`whoami=...\xltransstd`、管理员组 `NO`、诊断和翻译退出码均为 `0`）。

## 模型与依赖版本

- 模型：`Helsinki-NLP/opus-mt-zh-en` @ `cf109095479db38d6df799875e34039d4938aaa6`（CC-BY-4.0）
- 运行时：`ctranslate2==4.9.3`、`sentencepiece==0.2.3`、`openpyxl==3.1.5`
- 构建期：`torch==2.15.0`、`transformers==5.27.1`、`huggingface_hub==2.7.0`、`pyinstaller==6.22.3`
