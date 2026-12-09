# EX Office

<img src="assets/ex-brand/icon.png" width="80" height="80" alt="EX Office logo" />

[English](README.md) | **简体中文**

自主研发、跨平台、离线优先的开源办公套件，涵盖文字处理、电子表格和演示文稿。

EX Office 使用 TypeScript 开发，作为桌面应用运行。文档模型、编辑命令、撤销重做、排版、公式和 Office 格式适配器由项目自主实现。Electron 与通用开源库提供运行时、压缩、XML 和 PDF 等基础设施，不将 Microsoft Office、LibreOffice 或 ONLYOFFICE 作为内嵌编辑引擎。

## 下载

当前已发布的最新开发预览版为 **[v0.1.0-dev.8](https://github.com/xzcode/ex-office/releases/tag/v0.1.0-dev.8)**。

| 平台 | 安装包 |
| --- | --- |
| Windows x64 | [下载 EXE](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/EX-Office-0.1.0-dev.8-win32-x64-setup.exe) |
| macOS Apple Silicon | [下载 DMG](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/EX-Office-0.1.0-dev.8-darwin-arm64.dmg) |
| Linux x64 | [下载 DEB](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/EX-Office-0.1.0-dev.8-linux-x64.deb) |

查看[全部版本](https://github.com/xzcode/ex-office/releases)、[SHA-256 校验文件](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/SHA256SUMS)及[发布源码](https://github.com/xzcode/ex-office/tree/v0.1.0-dev.8)。

目前为开发预览版，而非正式生产版本。Windows 安装包尚未签名，macOS 应用采用临时签名且未公证。请保持系统安全保护开启，并备份重要文档。

## 套件应用

EX Office 为办公套件及启动入口，包含 **EX DOC**、**EX XLS**、**EX PPT**。已发布的 dev.8 采用新编辑器名称与 V2.5 图标，并为三个编辑器提供真正独立的原生可执行文件、进程、应用身份、配置、文件关联与图标。安装后的套件默认将原生文档交给对应编辑器，仍保留显式标签页模式。macOS 用户可仅将所需编辑器复制到“应用程序”，EX Office 套件入口为可选项；如需 PDF 查看器或套件自身的 OEX/恢复功能，则保留套件。详见[应用身份与分发规划](docs/EX-OFFICE-APPLICATIONS.md)，保留 EX Brand V2.5 已确认的组件图标与现有套件标识。

## 功能

已发布的 dev.8 预览版实现并验证了以下功能的约定子集。

| 模块 | 功能 |
| --- | --- |
| Writer 文字 | DOC / DOCX 编辑、文字样式、表格与合并单元格、分节排版、页眉页脚、自动页码、首页及奇偶页、多段落页眉页脚、段落分页、源书签与生成器格式保留、嵌入工作簿静态预览、符合条件的 DOCX 可编辑导入与保留原格式的跨样式文字修改 |
| Sheets 表格 | XLS / XLSX 编辑、虚拟化单元格网格、格式设置、48 个公式函数、条件格式、基础柱状图、折线图和饼图、富文本及普通命名样式、受支持 XLSX/BIFF8 XLS 的斜线和四边独立边框、符合条件的 XLSX 可编辑导入、原格式单元格样式修改与普通跨表公式重算 |
| Slides 演示 | PPT / PPTX 编辑、文本及图形、图片、组合、原生合并表格、富文本选区与段落编辑、单元格格式、对齐和等距排列、演示模式、符合条件的 PPTX 可编辑导入及原格式文本和表格文字修改 |
| PDF | PDF 阅读与受支持文档的导出 |
| 桌面 | 默认独立文档窗口（可选标签页）、八种文件关联、标题栏拖动及面板调宽、撤销重做、原格式保存与另存、历史备份、崩溃恢复、主题、22 个界面语言区域 |

对符合条件的现代 DOCX、XLSX、PPTX 文件采用可编辑优先导入。经过验证的普通修改可保留原始结构并回写原格式；更广泛的修改可另存为可编辑副本。重构副本可能简化部分不支持的功能，且不能覆盖其授权原件。存在安全风险、受保护或无法可靠表示的输入仍受保护。嵌入式 Office 对象、部分生成器的简化编号、未定义样式引用、旧版二进制格式、高级排版、公式、图表、表格、打印、无障碍与参考 Office 排版精度尚未全面兼容。内部 .oex 草稿不是 Microsoft Office 格式。

## 开发进度

- **M0–M7：** 开发预览版交付完成。
- **M8：** dev.6 已交付可编辑优先导入与保留原格式编辑预览。精确发布源码通过 352 项核心测试、20 组独立互操作脚本、许可证审计及 Windows、macOS、Linux 原生打包安装验收。更广泛的兼容性仍需完善。
- **M9（已合并）：** 参考 Microsoft Office 补齐 EX DOC、EX XLS、EX PPT 日常编辑流程。详见 [M9 功能开发](docs/M9-OFFICE-WORKFLOWS.md)，此开发内容未进入已发布 dev.8 安装包。
- **M10（已合并）：** EX DOC 常用编辑、标题导航、页面设置、原生高亮及表格图片尺寸操作。详见 [M10 编辑功能](docs/M10-WRITER-EDITING.md)，尚未进入已发布 dev.8。
- **M11–M15（集成候选）：** XLSX 公式和统计及图表类型转换、可编辑 PPTX 布局与切换效果、统一命令搜索、稀疏计算优化和源码关联发布门禁。详见[实际范围与正式版阻塞项](docs/M11-M15-INTEGRATED-CANDIDATE.md)。未进入已发布 dev.8，正式版尚未通过验收。
- **正式生产版本：** 尚未达到完整验收门槛；高级 Office 结构、更广泛旧格式兼容、参考 Office 精度、性能、签名、打印、物理 IME 与人工语言审校仍需验证。

详见 [M7 收尾报告](docs/M7-EXIT.md)、[M8 可编辑导入](docs/M8-EDITABLE-IMPORT.md)、[M8 原格式编辑](docs/M8-SOURCE-OVERLAY.md)及[精确发布源码](https://github.com/xzcode/ex-office/tree/v0.1.0-dev.8)。主分支的说明文档可能比已发布的安装包源码更新。

## 从源码构建

使用 Node.js 24.x（至少 24.13.0）。首次安装需要下载 npm 依赖和 Electron，正常文档编辑在本地运行。

```sh
git clone https://github.com/xzcode/ex-office.git
cd ex-office
npm ci --ignore-scripts
npm run setup:desktop
npm run start
```

Linux 需要图形会话、正常工作的 Chromium 沙箱及合适的字体。不要关闭沙箱。

## 开发与验证

Python 用于独立兼容性夹具和文件回读测试，不参与生产编辑引擎运行。

```sh
python -m pip install -r tests/requirements.txt
npm run check
npm run test:interop
npm run audit:licenses
npm run build
npm run smoke:desktop
```

查看当前[开发交接](https://github.com/xzcode/ex-office/blob/master/docs/HANDOFF.md)、[M6 兼容性说明](https://github.com/xzcode/ex-office/blob/master/docs/M6-COMPATIBILITY.md)和 [M7 稳定性工作](https://github.com/xzcode/ex-office/blob/master/docs/M7-STABILITY.md)。

## 开源许可证

原创代码使用 [MIT 许可证](LICENSE)。第三方组件遵循各自的许可证，详见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。EX Office 为独立项目，与 Microsoft 无隶属关系。
