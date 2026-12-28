# WPS Live MCP for macOS

让 Codex、Claude Code、Antigravity 等 MCP 客户端直接编辑 Mac 上打开的 WPS 文件。你可以在 WPS 中看到修改，审阅文字修订，检查版面，再决定是否保存。

**[下载 1.3.4 安装包](https://github.com/julencn/wps-live-mcp/raw/main/releases/v1.3.4/wps-live-mcp-1.3.4.zip)** · [备用下载](https://github.com/julencn/wps-live-mcp/releases/download/v1.3.4/wps-live-mcp-1.3.4.zip) · [SHA-256 校验值](releases/v1.3.4/SHA256SUMS) · [版本记录](CHANGELOG.md)

## 让 AI 帮你安装

先保存手头的 WPS 文件。把下方整段指令复制到 Mac 上能执行终端命令的 **Codex、Claude Code 或 Antigravity** 中。普通 ChatGPT 网页对话无法直接完成本机安装。

如果已经收到 `wps-live-mcp-1.3.4.zip`，请同时告诉 AI 文件保存在什么位置。安装后若提示重开会话，请把第 6 至 8 步复制到新会话中继续测试。

```text
请帮我在这台 Mac 上全自动安装并配置 WPS Live MCP v1.3.4，让你能够直接操作我的 WPS 文字、表格和演示。

GitHub 项目地址：
https://github.com/julencn/wps-live-mcp

请你自行完成以下全部操作：

1. 阅读项目 README，检查 macOS、WPS Office 和 Node.js 环境，缺少依赖时帮我安装，Node.js 要求 20 或以上版本。
2. 从 GitHub 下载 v1.3.4 正式安装包。如果下载失败，尝试备用地址，或使用我提供的 ZIP 安装包，并核对 SHA-256。
3. 解压到固定的本地目录，执行 node setup.mjs install 完成安装。
4. 将 wps-live MCP 全局注册到当前使用的 AI 客户端，保留其他已有的 MCP 配置，确保以后新建会话也能使用。
5. 保存工作后重启 WPS，执行 node setup.mjs doctor 检查连接状态。
6. 实际调用 wps_info 验证连接，并新建一个测试文档，测试文字写入、字体字号、加粗、段落排版、表格、批注和修订功能，保存后重新打开验证。
7. 遇到问题请自行排查并解决，不要修改我已有的办公文件，不要泄露令牌或个人信息。
8. 全部完成后，用中文告诉我安装结果、测试结果以及以后如何使用。

请直接动手执行，不要只给我安装教程。除非必须由我授权、登录或重启客户端，否则请自行完成整个流程。
```

## 功能一览

| 应用 | 可以做什么 |
| --- | --- |
| WPS 文字 | 批注与修订、排版、自动题注、交叉引用、行内公式、目录和页码 |
| WPS 表格 | 写入数据、管理公式、排序筛选、制作图表、冻结窗格 |
| WPS 演示 | 制作幻灯片、修改文本和表格、编写备注、导出可见页 |
| 通用 | 查看打开的文件、预览、保存、导出 PDF、打印预检 |

共 65 个工具。文字修改默认启用修订。表格和演示的修改会直接生效，第一次试用请用文件副本。

## 快速安装

需要 macOS、安装在应用程序目录中的 WPS Office、Node.js 20 或更高版本，以及支持本地 stdio 的 MCP 客户端。请先启动一次 WPS。当前版本仅支持 Mac，无需安装额外的 npm 依赖。

1. 下载上方的 ZIP，解压并把整个文件夹移到一个固定的、自己有写入权限的本地目录。请使用全新的目录，避免覆盖已有备份。
2. 在“终端”输入 `cd` 和一个空格，把解压后的文件夹拖进终端，按回车。确认该目录中有 `setup.mjs`，然后运行下面两行。

```sh
node --version
node setup.mjs install
```

3. 保存手头的工作，完全退出并重新启动 WPS。按提示允许加载本项目的加载项，打开一个测试文档。在刚才的终端运行自检。

```sh
node setup.mjs doctor
```

安装会写入当前用户的 WPS 加载项配置，并设置登录时自动运行的本机服务。移动文件夹或更新程序后请在新位置重新执行安装。更换目录后，客户端中的启动路径也要同步更新。

### 连接 MCP 客户端

- **Claude Code**　如果终端能找到 `claude` 命令，安装脚本会在用户范围注册或替换名为 `wps-live` 的配置。
- **Codex**　在安装目录运行以下命令。如果已有同名配置，请先检查原路径。

```sh
codex mcp add wps-live -- "$(command -v node)" "$PWD/mcp.mjs"
```

- **Antigravity 和其他支持 JSON 配置的客户端**　安装完成后，终端会打印带有本机绝对路径的 JSON。将其中的 `wps-live` 条目合并到客户端的 `mcpServers` 下，保留现有服务。选择图形界面配置时，使用相同的 `command` 和 `args`。

重新连接 MCP 或新开会话。可以先用下面这句话检查连接。

> 请调用 wps_info，列出 WPS 当前打开的文件，暂时不要修改。

### 写作示例

> 只修改我指定的测试文档。把第二段的“周五”改为“周三”，开启修订，给修改处加一条备注。导出批注对照页，等我确认后再接受修订。

### 文件与隐私

服务仅监听本机。客户端可以读取和修改文件，内容会按客户端、模型服务和 WPS 云同步的设置处理。请先确认材料允许在所选环境中使用。不要把安装后生成的 `.token`、`backups/`、`server.log`、审阅快照或个人文档分享出去。要转发给朋友，请直接分享本仓库或原始 ZIP。

1.3.4 在一台 Mac 的 WPS 12.1.25201 上通过了 51 项离线检查和 1,221 项真机检查。计数包含预期拒绝与重复压力检查。打印只做预检。其他 WPS 版本的兼容性请先用副本确认。

### 卸载

仅在需要移除本机服务和加载项时运行下面的命令。之后重启 WPS。脚本保留程序和备份，手动添加的客户端配置需要在对应客户端中移除。

```sh
node setup.mjs uninstall
```

## 可以怎么说

- “把 WPS 里这份文档改成 A4，上下 2.5、左 3、右 2.5 厘米，正文宋体小四、1.5 倍行距、首行缩进 2 字符”
- “一级标题黑体三号，二级标题黑体四号，加页眉和‘第 X 页 共 Y 页’”
- “在标题后插入目录，把讨论部分设成横向”
- “先给我看第 1 到 3 页的打印效果，再导出 PDF”
- “把手打的图1、表1换成自动编号，正文里的‘如图1’改成交叉引用”
- “在这段后面插入带编号的公式 \mathcal{L}=\frac{1}{N}\sum_i (y_i-\hat y_i)^2”
- “把这张表按均值从高到低排，超过 18 的标黄，再画一张柱状图”
- “按这份提纲做 8 页组会 PPT，标题黑体 32，每页写好备注”
- “准备打印第 1-5 页，双面两份”（确认后才会真正打印）

## 工具（65 个，均以 `wps_` 开头）

三种文件通用：info、open、new、save、close、preview、export_pdf、print。

| 文字 | 工具 |
|---|---|
| 正文 | read、insert、replace_paragraph、replace_text、delete_paragraph |
| 字体、段落、样式 | format、read_format、clear_format、set_list、set_style、edit_style |
| 题注、引用、公式 | insert_caption、list_captions、cross_reference、insert_equation、update_fields |
| 页面 | read_layout、page_setup、header_footer、insert_break、insert_toc、add_footnote |
| 表格与图片 | insert_table、read_table、set_cell、edit_table、insert_image |
| 审阅 | add_comment、list_review、export_review、resolve_revisions、delete_comment |

| 表格（`sheet_`） | 工具 |
|---|---|
| 内容 | read、find、write、clear、sort |
| 外观 | format、rules（条件格式、下拉选项）、view（冻结、筛选） |
| 结构 | rows_columns、sheets |
| 图表、批注、打印设置 | chart（可导出成图片）、comment、page |

| 演示（`slides_`） | 工具 |
|---|---|
| 内容 | read、add、set_text、replace_text、notes |
| 对象 | add_shape、insert_image、insert_table、format、delete_shape |
| 整份 | arrange、design（母版字体、背景、页脚、页码、切换） |

公式用 LaTeX 写，插入后是可编辑的原生公式。支持常用符号、上下标、分式、根号、求和积分、矩阵、cases、aligned；不认识的命令会报错，不会漏掉一部分。

## 安全设计

- 文字文档的改动默认记为修订。**表格和演示没有修订功能**：覆盖已有内容要明确指定，并返回原内容以便改回；删除行列、工作表前要确认，删除幻灯片前要核对标题。
- **样式、页面设置、页眉页脚不能记为修订**，工具会返回修改前的数值以便改回。
- 改写和删除前核对原文，文字已变就拒绝；含引用域的段落不能整段改写；脚注标记和图片丢失时拒绝。
- 每次会话首次编辑某文件前，把已存盘的版本备份到 `backups/`。备份含原文，不会自动清理。
- 本地服务只监听 `127.0.0.1:38917` 并校验令牌，只接受固定操作，不执行任意代码。
- 打印必须带 `send=true` 才会发送。

## 已知限制

- 修订和批注显示的是当前 WPS 账号名。
- 新建文档要先在 WPS 里手动保存一次，选定位置。
- 样式改动不会覆盖段落上的直接格式；先用 clear_format，但它也会清掉段内的加粗和上标。
- 打开文档时 WPS 可能短暂跳到前面，工具会立即切回原来的程序。
- 带编号的公式放在一行三列的无边框表格里，所以会占一个表格序号。
- 演示里不能插入原生图表（WPS 接口拿不到数据表）；先在表格里画好，用 chart 的 export 导出图片再插入。
- 演示不能改页面比例，也不能做对象动画；表格不支持数据透视表。
- 有人正在表格里输入时，WPS 会拒绝新建工作表或图表；按 Esc 退出输入后重试。
- 没装 Cambria Math 的 Mac 上，WPS 用自带字体显示公式；换到 Word 里字形会不同。

## 结构与开发

`MCP 客户端 → mcp.mjs → server.mjs（登录时启动）→ addin/（WPS 内）→ 文件`

- 改 `addin/` 里的文件后自动热更新；改 `server.mjs` 后重新运行 install；改 `mcp.mjs`、`tools.mjs`、`tex.mjs` 后重开会话。
- `npm test`：逻辑测试。真机测试会在 `test/` 里新建并改写名称含“测试”的文件，建议依次运行：
  `node live/writer.mjs <图片> [输出目录]`（需要 python-docx）、`node live/sheets.mjs [输出目录]`、`node live/slides.mjs <图片> [输出目录]`
- 专项真机测试可运行 node live/xe.mjs、node live/integrity.mjs、node live/large-sheet.mjs、node live/chart-guard.mjs、node live/crash-regression.mjs。文字测试需要 python-docx，图表专项用 PPTX_PYTHON 指向装有 python-pptx 的 Python，均为测试依赖。完整性测试中会用两个独立客户端竞争导出同名测试 PDF。
- `npm run pack`：生成 `dist/` 安装包，不含令牌、日志、备份和测试文档。
- WPS 的坑：`Range.Text` 不含修订删除的字但位置仍占用；`Font.Reset()` 会退回出厂字体；标题会继承正文样式的缩进。
- 表格的坑：写错的公式会被静默丢弃；没显示的工作表设不了图表标题。演示的坑：`LineRuleWithin` 写入和读出相反；原生图表的数据表取不到，还会卡住 WPS。
