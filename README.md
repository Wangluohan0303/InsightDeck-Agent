# PPT Assistant

面向 Pi 的咨询报告 PPT 助手。按 Excel 更新既有版式，用脚本批量探测输入和核验成品。当前版本以「辅助制作、可追溯验收」为目标，不是一键生成任意模板的 PPT 引擎。

## 架构和目录

| 路径 | 职责 |
|---|---|
| `.pi/APPEND_SYSTEM.md` | 项目角色、工作约定和交付要求 |
| `.pi/skills/consulting-ppt/` | 咨询 PPT 流程、快速路径和 Excel→页面数据映射规范 |
| `.../scripts/probe.py` | Excel/PPTX 结构、数据异常线索、图表和内嵌工作簿清单 |
| `.../scripts/qa.py`、`visual_gate.py` | 编排数据与结构检查、候选稿/原稿渲染；以与当前文件绑定的逐页看图记录完成验收 |
| `.../scripts/audit_pptx.py` | 独立核对源表、图表缓存、工作簿和页面；扫描过时标记 |
| `.../scripts/render_qa.ps1` | Windows PowerPoint COM 只读打开、全页渲染及部分文字边界检测 |
| `.../scripts/test_workflow.py` | 不依赖业务文件或 Office 的合成测试 |
| `.pi/skills/pptx/` | 通用 PPTX Skill、文件辅助脚本、OOXML 验证器及 vendored XSD |
| `start-ppt.cmd`、`.pi/start-web.cjs` | 可选 Windows Pi Web 启动入口，依赖既有本地安装 |
| `work/` | 本地暂存日志、渲染、测试明细和版本备份；不进入 Git |

**优化前后。** 基线已有通用 PPTX Skill 和 `audit_pptx.py`，但探测、桌面检查、日志提取主要由模型逐条发起，并现场编写辅助脚本。目前增加了探测与验收两个可重复执行的入口，沿用原审计器和包验证器。模型负责确认业务口径、生成文案和制作页面；程序负责固定规则的读取、复算、比对及渲染。**本轮没有改通用 PPTX Skill、没有新建图表生成引擎，也没有增加 Extension、子智能体或 Plan Mode。**

## 使用

以下命令从仓库根目录执行。测试环境为 Windows、Python 3.14.6；其他 Python 版本或平台未做完整验收。先安装所需 Python 库：`python -m pip install openpyxl defusedxml lxml Pillow`；运行合成测试另需 `python-pptx`。桌面渲染需要 Windows PowerShell 与本机 Microsoft PowerPoint；无 Office 时可用 `--no-render` 诊断，但验收会标记未验证。单独运行下列 CLI 不需要 Pi 或 Node.js；Pi Web 集成及可选工具见 [第三方来源与许可证](THIRD_PARTY.md)。

```sh
python -X utf8 -B .pi/skills/consulting-ppt/scripts/probe.py --xlsx source.xlsx --pptx template.pptx --header-row 2
python -X utf8 -B .pi/skills/consulting-ppt/scripts/qa.py output.pptx --source source.xlsx --template template.pptx --plan plan.json --artifacts work/qa-run-01
python -X utf8 -B .pi/skills/consulting-ppt/scripts/test_workflow.py
```

先创建 `work/`，但不要预建本次 `--artifacts` 子目录。自动检查的退出码 `3` 表示还需打开渲染图，逐页检查并用同目录的 `--review` 完成门槛；要求 WPS 时首轮加 `--require-wps`，不借用 PowerPoint 结果。计划、复核记录格式、退出码及已知限制见 [workflow.md](.pi/skills/consulting-ppt/workflow.md) 和 [audit.md](.pi/skills/consulting-ppt/audit.md)。探测不能替代统计口径判断。QA 不能替代模板保真/视觉复核，也不会在 PowerPoint 中试改图表数据；要求可编辑时仍须单独验证。

## 泛化与边界

本轮对已跟踪生产脚本和两个 Skill 做了关键字及接口静态检查：未看到按 P36、城厢区、某个业务年份或固定成交/供应指标分支。年份和指标字样出现在说明示例与合成测试中，不是运行条件。`work/build.py` 则是案例专用、有业务常量的历史产物，不应发布或用于跨案例测试。

不硬编码业务值不代表覆盖任意文件：探测的表头行是调用参数（一次对全部工作表生效）；日期识别是提示；指标映射、源表引用和残留标记由计划输入；审计聚焦常见 OOXML 图表及内嵌 XLSX；渲染依赖 Windows PowerPoint。这些限制留待跨案例测试，不在本轮改代码。

## 性能与发布状态

同一模型、同一案例、同一原始指令：一次历史对照中，端到端由 **20:06 降至 10:06**；优化后 **8:08** 是扣除约 1:59 连接失败至恢复区间的估计，并非端到端成绩。模型调用由 **106 降至 97**，未达到 40 轮目标。本次回归复用了未跟踪的历史案例制作脚本，并非空工作区盲跑。没有将结果推广至其他模板。详见 [评测记录](BENCHMARK.md)。

发布准备中，尚未配置仓库根项目许可证；请勿仅依据子目录许可证推断整个仓库可再分发。业务输入、业务成品、详细日志、会话记录、运行环境与密钥不属于仓库。跨案例测试及来源核验完成后再决定发布。
