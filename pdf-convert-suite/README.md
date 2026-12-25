# PDF 转换工具（客户端 / 服务端）

当前版本 v1.13.1。一套本地部署的 PDF 与 Office 双向转换工具：FastAPI 服务端负责转换并托管网页端，Vue 3 前端在浏览器里完成上传、选格式、看进度与下载，另带一个命令行客户端。整个链路在自己电脑或内网里跑，文件不出本机。

## 能转什么

| 源文件 | 可转为 | 说明 |
|---|---|---|
| PDF | PNG / JPG 图片 | 按页导出，分辨率 72–600 DPI 可调，多页自动打包成 zip |
| PDF | Word（.docx） | 同一行的片段先拼成整行再聚段落，识别到的表格按原网格重建为 Word 表格；字号、加粗、分页保留 |
| PDF | Excel（.xlsx） | 表格写入工作表，列宽按内容自适应并换行；表格之外的文字另存「文本」工作表，不再丢弃 |
| PDF | PPT（.pptx） | 每块文字按原始坐标单独成框并留出宽度余量，不再互相压字；可切换成整页图片模式保真 |
| Word / Excel / PPT | PDF | 优先调 LibreOffice，Windows 上可改用本机 WPS/Office；两者都用不了时自动改用内置渲染器重排成 PDF |

## 目录结构

```
pdf-convert-suite/
├── server/
│   ├── convert.py        转换引擎（五类转换 + 异常处理）
│   ├── pdfout.py         PDF → Word / Excel / PPT 的内容重建
│   └── main.py           HTTP 接口：健康检查、提交任务、查进度、下载
├── client/
│   └── cli.py            命令行客户端
├── web/
│   ├── src/              Vue 3 前端源码（App.vue、FileRow.vue、样式）
│   ├── dist/             已构建的前端，由服务端直接托管
│   └── package.json      Vite + Vue 工程配置
├── tests/
│   └── smoke_test.py     端到端自检（构造样例 PDF，跑全部转换与接口）
├── scripts/              启动脚本（Windows 批处理 / Linux·macOS 脚本）
├── requirements.txt
└── README.md
```

## 安装

要求 Python 3.10 及以上。前端已经构建好放在 `web/dist`，直接用不需要装 Node；只有要改前端界面时才需要 Node 18 以上。

系统自带的 Python 直接 `pip install` 会被 PEP 668 拦住，报 `externally-managed-environment`。用虚拟环境装，脚本已经代劳：

```bash
bash scripts/setup.sh          # Linux / macOS
scripts\setup.bat              # Windows
```

脚本会在项目里建 `.venv` 并装好全部依赖，之后启动脚本会自动优先用 `.venv` 里的 Python。手动等价步骤：

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt        # Windows：.venv\Scripts\pip install -r requirements.txt
```

装完确认依赖落在虚拟环境里：

```bash
.venv/bin/python -c "import fastapi, fitz, docx, openpyxl, pptx, pdfplumber; print('依赖就绪')"
```

## 一键安装与卸载

装好依赖后可以再跑一次安装脚本，把启动入口和快捷方式建好：

```bash
bash scripts/install.sh      # 建虚拟环境、装依赖、安装 pdf-convert 命令与应用菜单项
scripts\install.bat          # Windows：建依赖并创建桌面快捷方式
```

装完 Linux 终端直接敲 `pdf-convert` 就能启动；Windows 桌面会出现「PDF转换工具」快捷方式，双击即起服务，再打开浏览器访问 `http://127.0.0.1:8000/`。

不再用了就卸载：

```bash
bash scripts/uninstall.sh    # 移除命令入口、应用菜单项、虚拟环境与运行产物
scripts\uninstall.bat
```

卸载只删运行环境与产物，源码目录保留；要彻底清掉直接删文件夹。

## 引擎自检

首页页脚显示当前用的是哪个 Office 转 PDF 引擎，旁边有「测试引擎」按钮：点一下会真的转一份临时文档，几秒内返回「LibreOffice 可用，耗时 X 秒」或具体失败原因。命令行同样能验：

```bash
curl -X POST http://127.0.0.1:8000/api/engines/test
```

返回值里 `engine` 是实际生效的引擎，`message` 是结果说明。转 Office 文件报错时先点这个按钮，比翻日志快。

Office 转 PDF 还要有外部引擎，二选一：

- **LibreOffice**：装好后把 `soffice` 放进 PATH，Linux / macOS 与 Windows 通用。
- **Windows + WPS 或 Office**：再装 `pip install pywin32`。服务端会先试 LibreOffice，失败后自动改用本机 WPS/Office 的接口转换。

## 启动

在项目根目录下，先起服务端（默认只监听本机 8000 端口）：

```bash
bash scripts/run_server.sh                    # Linux / macOS
.venv/bin/python -m server.main               # 手动等价写法
```

服务端起来后，浏览器打开 `http://127.0.0.1:8000/` 就是界面。不想手敲地址就运行：

```bash
bash scripts/run_client.sh                    # 调起默认浏览器
.venv/bin/python -m client.cli health         # 命令行检查服务
```

Windows 直接双击 `scripts\run_server.bat`，再双击 `scripts\run_client.bat`（会自动打开浏览器），批处理会自动用 `.venv` 里的解释器。

命令要在项目根目录（`pdf-convert-suite/`）下执行，否则会报找不到模块。

要让同一局域网里的其他电脑用，把服务端启动地址改成 `0.0.0.0`，别人浏览器访问 `http://服务端IP:8000/`。

## 一键启动与停止

整套东西按客户端 / 服务端两层分发，两条命令跑起来：

```bash
bash scripts/start.sh      # 起服务端（已在跑就跳过），等健康检查通过并打开浏览器
bash scripts/stop.sh       # 停掉占用 8000 端口的服务进程
```

Windows 用 `scripts\start.bat`、`scripts\stop.bat`。

`start.sh` 在后台启动，日志写到 `runtime/server.log`；端口被占或启动失败时会把日志末尾直接打出来。换端口用 `PDFCONV_PORT=8010 bash scripts/start.sh`。

## 服务端与客户端各是什么

- **服务端**：FastAPI，接收文件、排队转换、返回产物，同时把网页客户端托管在同一端口（静态资源来自 `web/dist`）。
- **网页客户端**：浏览器打开 `http://127.0.0.1:8000/`，拖拽上传、选格式、看进度、下载，不用装任何东西。
- **命令行客户端**：`python -m client.cli convert 文件.pdf --to png`，适合批量与脚本调用。

三者共用同一套接口，网页端与命令行只是两个不同的消费者。

## 网页端怎么用

1. 打开页面，右上角显示「服务正常 · v1.0.0」说明后端已连上；没连上点「重新检测」。
2. 把文件拖进中间虚线框，或点框内选择；PDF 与 Office 文件可以混着选，一次加多个。
3. 每个 PDF 文件在行内选自己的目标格式（PNG / JPG / Word / Excel / PPT），Office 文件固定「转为 PDF」。
4. 上方滑块调分辨率（只影响图片与 PPT），默认 150 DPI。
5. 点「开始转换」，每行状态从排队变成转换中、已完成；完成后行尾出现「下载」，也可以点「下载全部」。
6. 想换格式重转，改行内下拉框会把那一行重置成待转换，再点一次「开始转换」即可。
7. 「打开输出文件夹」会在服务端这台机器的文件管理器里弹出最后一份结果所在目录；浏览器自身受限，打不开本地路径。

改了前端源码要重新构建：`cd web && npm install && npm run build`。开发时用 `bash scripts/run_web_dev.sh`，改完即时刷新，接口请求自动转发到 8000。

## 命令行客户端

```bash
python -m client.cli convert 报告.pdf --to png --dpi 200 --out ./out
python -m client.cli convert 报价单.xlsx --to pdf --out ./out
python -m client.cli convert a.pdf b.pdf --to docx --out ./out
```

`--server` 可指定服务端地址，默认 `http://127.0.0.1:8000`。

## 接口

| 方法 | 路径 | 用途 |
|---|---|---|
| GET | `/api/health` | 服务状态、支持格式、Office 引擎检测结果 |
| POST | `/api/jobs` | 表单上传 `file`，参数 `target`、`dpi`，返回 `job_id` |
| GET | `/api/jobs/{job_id}` | 任务状态：`queued` / `running` / `succeeded` / `failed`，含产物清单 |
| GET | `/api/jobs/{job_id}/download?name=文件名` | 下载产物 |
| POST | `/api/engines/test` | 现场跑一次真实转换，检测 Office 转 PDF 引擎 |
| POST | `/api/folders/open` | 在服务端机器上打开输出目录，仅本机可调用 |

提交示例：

```bash
curl -F "file=@报告.pdf" -F "target=png" -F "dpi=200" http://127.0.0.1:8000/api/jobs
```

转换失败时 `message` 里是可直接展示给用户的原因（文件加密、表格没识别到、缺少 Office 引擎等）。

## 环境变量

| 变量 | 默认 | 作用 |
|---|---|---|
| `PDFCONV_HOST` / `PDFCONV_PORT` | `127.0.0.1` / `8000` | 服务端监听地址 |
| `PDFCONV_RUNTIME` | 项目下 `runtime/` | 上传与产物的存放目录 |
| `PDFCONV_MAX_MB` | `100` | 单文件大小上限 |
| `PDFCONV_WORKERS` | `2` | 同时转换的任务数 |
| `PDFCONV_JOB_TTL` | `21600` | 任务与产物保留秒数，过期自动清理 |
| `PDFCONV_SERVER` | `http://127.0.0.1:8000` | 客户端默认连接的服务端 |

## 自检

```bash
python tests/smoke_test.py
```

脚本会现场生成一份 3 页、含中文与表格的样例 PDF，依次验证：PDF 转图片、Word、Excel、PPT，同格式转换被拒绝，Office 转 PDF（有引擎则验证产物，无引擎则验证错误提示是否清楚），网页端首页与前端脚本是否正常加载、引擎自检接口是否返回有效结果，以及四个接口的提交、轮询、下载全流程。

## 常见问题

**安装报 `externally-managed-environment`**：系统 Python 受 PEP 668 保护，不要用 `--break-system-packages` 硬装，改用 `scripts/setup.sh`（Windows 用 `scripts/setup.bat`）建虚拟环境。

**启动报 `ModuleNotFoundError: No module named 'fastapi'`**：依赖装到了别的解释器里。确认服务端是用 `.venv/bin/python` 起的，或者直接跑启动脚本。

**`python` 和 `pip` 装到了不同版本上**：常见于系统里并存多个 Python，`python` 是 3.14、`pip` 是 3.12，装完依赖仍然报找不到模块。统一用 `.venv` 里的解释器就不会出现这个问题。

**页面打不开或右上角显示服务未连接**：先确认服务端终端还在跑，再看端口是否被占用（可用 `PDFCONV_PORT` 改端口）。

**改了前端没生效**：`web/dist` 是构建产物，源码改完要重新 `npm run build`；浏览器按 Ctrl+F5 强刷缓存。

## 已知限制

- **PDF 转 Word** 是按文字层重建段落：字号与加粗保留，但原始分栏、页眉页脚位置、文本框与图片不会原样还原。扫描件没有文字层，需要先做 OCR 再转。
- **PDF 转 Excel** 依赖 PDF 里能识别出的表格线；纯图片式表格会退化成文本逐行写入。
- **PDF 转 PPT** 默认是可编辑文字模式：文字按原位置落成文本框，图片按原位摆放，表格线与矢量图形不会还原。需要一字不差的保真效果时，把「PPT 输出」切成「整页图片」；扫描件没有文字层时会自动按图片出版。
- **Office 转 PDF** 优先用 LibreOffice / WPS，排版保真；两者都不可用时走内置渲染器，它能保证文字、表格、图片不丢，但版式是按顺序重排的，复杂排版（分栏、重叠文本框、文本框内旋转）会被简化。要原样还原，还是得让外部引擎正常工作。
- 只装了 `libreoffice-core` 而没装 `libreoffice-writer` 时，LibreOffice 会报 `Error: source file could not be loaded`——这不是权限问题，是缺组件，装 `libreoffice-writer` 即可。
- 网页端按文件依次提交，多文件时排队处理；大文件建议调低 `PDFCONV_WORKERS` 避免内存吃紧。
- 产物保留 6 小时后自动清理，下载要及时；下载走浏览器的默认下载目录。
- snap 版 LibreOffice 受沙箱限制，只能读家目录下的非隐藏目录；暂存目录就是为此准备的。若仍报 `source file could not be loaded`，把源文件放到 `~/Documents` 再试一次，或改装 deb 版 LibreOffice。

## 开机自启

装成用户级 systemd 服务，开机后自动拉起，不需要先登录桌面，也不用再记得跑启动脚本：

```bash
bash scripts/install-service.sh            # 安装并立即启动
bash scripts/install-service.sh --remove   # 取消开机自启并停止
```

端口默认 8000，换端口用 `PDFCONV_PORT=8010 bash scripts/install-service.sh`；日志追加到 `runtime/server.log`；状态用 `systemctl --user status pdf-convert.service` 查。装成服务后不必再跑 `scripts/start.sh`，两者监听同一个端口。

## 更新日志

**v1.13.1**

- 撤销 v1.13.0 的整页光栅化：形状一律回到 Word 原生形状（可选中、改色、移位），不再把整页图形变成一张图片。
- 已知取舍：渐变、半透明叠加、非椭圆曲线会退化为实心/描边的矩形或椭圆，视觉上不如原 PDF 精细；换取的是可编辑、体积小、算法简单。
- 复杂页判定与整页渲染相关代码一并删除，PDF 转 Word 只剩三条路径：文字段落、Word 表格、原生形状与按坐标图片。

**v1.13.0**

- 复杂图形不再退化成矩形/椭圆：含渐变、半透明、非椭圆曲线的页面，改为把整页矢量层渲染成带透明通道的 PNG（渲染前剔除文字）后置底，视觉与原 PDF 一致；文字仍是可编辑文本。
- 检测依据：图元 fill/stroke 透明度低于 0.99、存在非椭圆曲线、内容流含 PDF 着色操作符 sh（本机 PyMuPDF 2.3 没有 get_shadings 接口，只能读内容流判断）。
- 简单页面继续用原生 Word 形状（可选中改色移位），含位图的页面继续按坐标插图，二者不受影响。
- 代价：被判为复杂的页面，图形以整页图片呈现，不能逐个形状编辑，以此避免重复绘制。

**v1.12.0**

- PDF 转 Word 保留位图：照片、印章、二维码等页面图片按原坐标与尺寸插入为浮动图片（相对页面锚定、可移动缩放），不再丢失。
- 透明处理：带 SMask 的图片（透明底印章最常见）用 Pillow 合并出带 alpha 的 PNG，印章盖在文字上不会出现白底方块。
- 大面积背景图（超过页面 35%）置于文字之下，普通配图置于文字之上；单页上限 40 张。

**v1.11.0**

- PDF 转 Word 保留线条与形状：页面上独立于表格的直线、分隔线、色块、边框矩形、圆/椭圆按页坐标锚定为 Word 形状（置于文字之下），不再只留下一堆文字；表格内的线条仍由 Word 表格本身绘制，避免重复。
- 细直线按 1pt 扁矩形还原；曲线闭合且宽高接近的图元识别为椭圆；空白实心块跳过；单页上限 220 个形状，防止复杂页把文档撑爆。

**v1.10.1**

- 修缺陷：扫描件/空页转 Word 会静默输出只有空白页的 docx 并报“转换完成”，现改为明确失败并提示改用图片或 PPT 图片模式。
- 修缺陷：任务过期只从内存清单删除，outputs/ 与 uploads/ 下的文件从未清理（与注释不符），长时间运行会占满磁盘；现按 TTL 一并删除。
- 修缺陷：Excel 里形如 007、012 的编码被当成数字，前导零丢失；现保留为文本。
- 转 Excel 遇到扫描件时给出与 Word 一致的引导提示。

**v1.10.0**

- PDF 转 PPT 的表格改为原生 PowerPoint 表格：识别到表格区域后直接生成可编辑的行列（含表头底色、隔行浅底、合并单元格、字号与对齐），不再拆成一堆线段形状＋散落文本框。
- 排除“假表格”：整页底色板、单列表格会被 pdfplumber 误判为表格，现已按列数/行数过滤，避免整页文字被塞进一个单元格。
- 表格区域内的线条与文字不再重复绘制，表格外的文字仍按坐标落文本框；柱形图这类形状＋文本框组合保持矢量形状与文本，不改造成失真的对象。

**v1.9.2**

- PDF 转 PPT 保留版面：把 PDF 里的底色、色块、表格线与分隔线画成 pptx 形状，深底白字不再“消失”；条形图、KPI 卡片、封面底色可原样回填。
- PDF 转 Excel 保留样式：表头底色与白字、隔行浅色底、细边框、合并单元格、数字格式（#,##0.00）与列宽均按 PDF 坐标还原，并设成按页宽缩放打印。
- 合并格里“合计 19,742.50”这类标签与金额会被拆回两格，不再挤在一个单元格里换行。

**v1.9.0**

- PDF 转 PPT 增加页面底色与矢量形状还原；PDF 转 Excel 改为按单元格坐标重建网格，不再依赖纯文字表。
- 单元格数值型内容转为数字并套用数字格式，日期与编码保持文本。

**v1.8.0**

- PDF 转 Word 补齐格式与样式：同一段落按原件的断行还原（用换行符保留断点），不再把相邻两行粘成一句。
- 文字样式按 PDF 原样写入：字号、加粗、颜色（标题深蓝 1F4E79、正文 333333、辅助文字 666666）、字体（无衬线的 PDF 字体统一落到本机可用的 Noto Sans CJK SC），标题按水平居中判定自动居中。
- 表格按 PDF 原网格重建：保留合并单元格（如通栏的“1. 基本信息”标题带）、单元格底色（深蓝表头配白字、浅蓝数据行）、细边框（D9D9D9）、单元格内边距与垂直居中；列宽直接取自 PDF 列坐标，不再按内容长度平均分配。
- 单元格文字改为直接取单元格内的文字片段，保留格内换行、字号与加粗。

**v1.7.0**

- PDF 转 Word 重写：同一水平线的文字片段先拼成整行、再按行距聚成段落，不再出现“表格里一格一个字”“竖线单独成段”；识别到的表格按原网格重建为真正的 Word 表格，列宽按内容分配并固定为固定布局，成品页数与原件基本一致。
- PDF 转 Excel 重写：去掉整列/整行为空的伪列与空行，列宽按内容自适应、单元格自动换行，长文本不再被列宽截断；有表格的页面也会把表格之外的文字写入「N 页-文本」工作表，不再因为页里有表格就整页丢弃文字。
- PDF 转 PPT 重写：每块文字按原始坐标单独成文本框，宽度按内容与字号留余量，修掉此前文本框互相压字的问题；表格单元格文字回到各自单元格的位置。
- 起因：1.6.1 及更早版本这三个方向都能“跑通”，但成品不可用（Word 文字碎片化且无表格、Excel 缺列缺字、PPT 压字）。

**v1.6.1**

- 新增 `scripts/install-service.sh`：一条命令把服务装成开机自启的用户级 systemd 服务，`--remove` 可取消；自动开启 linger，未登录桌面也能在开机阶段拉起。
- 说明文档新增「开机自启」一节。

**v1.6.0**

- 内置渲染器按 Word 里的真实位置与尺寸放图：浮于文字上方、相对页面定位的图片落在原坐标，不再被按整行宽放大、顶到下一页。
- 中英混排不再丢字：西文字符单独用西文字体绘制，修正此前 Java、HTML、邮箱、手机号等英文与数字在内置渲染器里变成空白的问题。
- 图片跳过不再静默：无法识别的矢量图、链接到外部文件的图片、表格单元格内的图片都会记入任务结果，提示语写“转换完成，N 处内容未输出”。
- 任务接口返回新增 `warnings` 字段。

**v1.5.0**

- PDF 转 PPT 不再只有图片：新增可编辑文字模式，页面上的文字按位置建成文本框，保留字号、加粗与颜色，图片按原位置摆放。
- 「PPT 输出」三档可选：自动（有文字层就出可编辑版）、可编辑文字、整页图片。扫描件无文字层时自动按图片出版，不会出现空白页。
- 接口新增 `pptx_mode` 参数（`auto` / `text` / `image`）。

**v1.4.0**

- 新增内置渲染器（reportlab）：LibreOffice 与 WPS 都不可用时，直接用 Python 重排 Word / Excel / PPT 成 PDF，不再因为外部引擎坏了而彻底转不了。
- 转换链路变成三级：LibreOffice → WPS/Office（Windows）→ 内置渲染器，逐级尝试，任务结果里写明实际用的是哪个。
- 引擎自检现在会报“引擎可用，产出 X 字节 PDF”，能直接分辨“装是装了但不能用”的情况。
- 依赖里加上 `reportlab`。

**v1.3.0**

- Office 转 PDF 改走暂存目录：先把文件复制到家目录下的 `pdfconv-stage`（非隐藏）并改用纯 ASCII 文件名，转完再搬回输出目录。这是为了绕开 snap 版 LibreOffice 读不到隐藏目录（如 `~/.qianfan`、`~/.config`）导致的 `source file could not be loaded`。
- 引擎信息里增加 `snap` 标记，一眼看出装的是不是 snap 版。
- 失败信息不再被截断：点行内红色错误文字会弹出完整报错，可一键复制。

**v1.2.0**

- 新增「打开输出文件夹」按钮：网页端调用 `/api/folders/open`，由服务端在所在机器上弹目录（Linux `xdg-open` / `gio`，macOS `open`，Windows `explorer`）。
- 该接口只接受本机调用，只允许打开输出目录，不能传任意路径，避免被当成任意目录或命令的执行入口。
- 优先打开最后一份结果的任务目录；任务已被清理时提示并给出手动路径。

**v1.1.0**

- 新增 Office 转 PDF 引擎自检：「测试引擎」按钮与 `/api/engines/test` 接口，直接告诉你 WPS 或 LibreOffice 能不能用、具体报什么错。
- 健康检查返回引擎明细：LibreOffice 路径与版本、WPS 依赖状态、优先使用的引擎。
- 转换结果带上实际生效的引擎，出问题时一眼看出走的是哪条路。
- 新增一键安装与卸载脚本：Linux 生成 `pdf-convert` 命令与应用菜单项，Windows 生成桌面快捷方式。
- 版本号升到 1.1.0，界面右上角可直接看到。

**v1.0.0** 首次交付：PDF 转图片/Word/Excel/PPT、Office 转 PDF、Vue 网页端、命令行客户端、端到端自检。