# 依赖、来源和许可证清单（发布前核验）

此清单区分随仓库再分发的代码与用户另行安装的依赖。项目没有根级许可证；本清单不能替代许可授权，也不把某个子目录的许可扩展到全部代码。

## 随仓库保存的内容

| 组件 | 来源与许可状态 |
|---|---|
| `consulting-ppt` 流程与脚本、两个启动文件 | 项目既有文件及本轮新增代码；没有根级许可证。发布前由项目权利人决定许可证及署名，并核对历史提交。不把它们视作已授权再分发。 |
| `.pi/skills/pptx/` 通用 Skill 和验证脚本 | 在项目基线中已存在；`SKILL.md` 指向本目录 [`LICENSE.txt`](.pi/skills/pptx/LICENSE.txt)，文件为 **Apache-2.0** 文本。当前仓库没有可核验的上游仓库及版本/提交记录，不能据推测填写署名、版本或完整授权范围。公开前补齐来源、归属、原始 NOTICE（若适用）并保留既有声明。 |
| `.pi/skills/pptx/scripts/office/schemas/`（39 个文件） | 目录标记为 ISO/IEC 29500、ECMA OPC 及 MCE、Microsoft 扩展 schema。命名和定义来源不等于当前副本的分发许可；尚未核实每组下载来源、条款/声明，以及是否受父级授权覆盖。**这是公开发布的待解决项。** |

## 独立安装的运行依赖

版本为测试环境记录，不代表已发布可复现锁文件。

| 依赖 | 用途 | 来源 / 许可证 |
|---|---|---|
| CPython 3.14.6 | `probe.py`、`qa.py`、测试及相关脚本 | [python.org](https://www.python.org/)，PSF License |
| `openpyxl` 3.1.5 | Excel 读取与嵌入数据核验 | [PyPI](https://pypi.org/project/openpyxl/)，MIT |
| `defusedxml` 0.7.1 | OOXML 安全解析 | [PyPI](https://pypi.org/project/defusedxml/)，包元数据标注 PSFL |
| `lxml` 6.2.1 | PPTX/XSD 验证及测试依赖 | [PyPI](https://pypi.org/project/lxml/)，BSD-3-Clause；二进制分发另见其捆绑库声明 |
| `Pillow` 13.0.0 | PNG 图像检查 | [PyPI](https://pypi.org/project/Pillow/)，MIT-CMU（已安装包声明） |
| `python-pptx` 1.0.2 | 合成 PPT 测试及可选制作脚本 | [PyPI](https://pypi.org/project/python-pptx/)，MIT |
| Windows PowerShell / Microsoft PowerPoint | 本地只读 COM 打开及渲染 | Microsoft 系统/商业产品，按用户已有许可使用；仓库不分发 |
| Node.js 26.15.0、[Pi Web](https://github.com/agegr/pi-web) 0.22.2、[Pi Coding Agent](https://github.com/earendil-works/pi) 1.10.0 | 可选 Web 启动入口 | Node.js 核心 MIT（含各第三方声明）；两 npm 包的本机 `package.json` 标注 MIT |
| [pi-web-access](https://github.com/nicobailon/pi-web-access) 0.49.0、[pi-ask-user](https://github.com/edlsh/pi-ask-user) 0.17.2 | 启动器识别的既有可选集成，本轮未增加 | 本机 `package.json` 标注 MIT，不随仓库分发 |
| LibreOffice / `pptxgenjs` / `jszip` | 通用 Skill 的其他可选路径：替代渲染、新稿制作、主题脚本；不是本轮核心 CLI 或 PowerPoint 渲染依赖 | 分别见 [LibreOffice](https://www.libreoffice.org/about-us/licenses/)（MPL 2.0 等）、[PptxGenJS](https://github.com/gitbrent/PptxGenJS)（MIT）、[JSZip](https://github.com/Stuk/jszip)（MIT 或 GPLv3） |

**发布前还需做**：核实 vendored XSD 和 Skill 的上游许可；选定项目根许可；复查已跟踪文件与整段提交历史，避免发布本机身份信息、路径、业务输入、成品、临时脚本、日志、会话、密钥或版本备份。依赖不打包，真实业务数据不作为公开回归样例；需要可公开复现时单独制作合成样例。
