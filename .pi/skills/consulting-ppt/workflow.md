# Excel → 咨询 PPT 快速路径

从项目根目录运行以下命令；示例名称需替换。Python 依赖：`openpyxl`、`defusedxml`、`lxml`、`Pillow`；合成测试另需 `python-pptx`。桌面渲染需要 Windows PowerShell 和 PowerPoint；不安装或修改全局配置。

```sh
python -X utf8 -B .pi/skills/consulting-ppt/scripts/probe.py --xlsx source.xlsx --pptx template.pptx --header-row 2 --limit 5 --detail work/inventory-new.json
python -X utf8 -B .pi/skills/consulting-ppt/scripts/qa.py output.pptx --source source.xlsx --template template.pptx --plan plan.json --artifacts work/qa-new
python -X utf8 -B .pi/skills/consulting-ppt/scripts/test_workflow.py
```

**探测。** `--xlsx` 和 `--pptx` 至少提供一个；`--header-row` 是所有工作表共用的 1-based 行号，表头不同需分别复核。工作表维度、表头/前置说明、日期状值范围与重复提示、零值/缺失/公式缓存错误等和模板形状、图表系列/引用/内嵌表构成结构化线索。标题、单位和日期只做提示；汇总行不自动剔除，重复月可能对应不同维度，空白不是零，不从标题推定业务规则。`--limit` 控制预览；`--detail` 可省略或指定一个新的本地文件，详细清单不输出到对话；标题/文本取片段，附件不会打开外链。探测失败退出 2。

**制作。** 用探测结果确认目标页、样式、统计范围、同比基期及允许修改内容。可原位更新的原生图表优先更新，只有模板图是手工图形或原生结构无法复用时才重建。用 [audit.md](audit.md) 的映射格式定义独立期望：从源表范围复算，而不是拿输出作为答案。保留既有制作路径，本轮不通用化图表生成。为保证格式和业务口径，成稿前检查计划覆盖所有关键数字、图表期间、缺失样例和确实过时的标记。

**验收。** `qa.py` 复用既有审计和通用 PPTX 验证器，串联源数据/图表缓存/内嵌表核对、缓存与嵌入表的引用完整性检查、残留扫描、包结构验证、PowerPoint 只读打开/关闭和全页渲染。`--marker` 可重复；`--source` 可覆盖计划源路径；计划内相对路径从命令当前目录解析。渲染输出验证、纯色提示和普通未旋转文本的边界检测只是辅助；表格单元、组内形状、图表标签、视觉重叠、留白和叙事仍需查看 PNG/桌面，正式要求直接编辑时在 PowerPoint 检查“编辑数据”。脚本不判断模板保真或改动授权，需要对照模板及修改范围。`--timeout` 分别约束包验证与 PowerShell 子进程，超时不杀共享 Office 进程。`--no-render` 只用于诊断，不算完整验收。

**输出与停止条件。** 只在已获准的、新的本地目录写 `qa.log`、`render/slide-*.png`、`render/render.json`。`0` = 已执行自动项无失败/未验证，仍需人工复核；`1` = 查出失败；`2` = 输入无效或必要自动项未验证，包括没配标记、没源数据核对或未渲染。结果保留 `REVIEW`、`FAIL`、`UNVERIFIED` 的区别。默认把修复集中为一批，必要时第二批；之后仍未通过就停、报告待验证项，不以赶时间为由降低标准，不将复核中的稿件当作正式验收。明细中可含业务数据，不提交 Git。

**回归建议。** 新会话用相同模型分别跑基线/优化版，各至少三次，保持相同输入、授权、环境和验收标准，另用异结构模板测试泛化。每次记录墙钟时间、模型轮数、Bash 次数、压缩、人工继续和最终未验证项；先盲审数据、图表编辑和版式，再比较中位数和最慢次。旧模型历史仅作参考，不用于把换模型的收益归到脚本。对历史成品跑 QA 是验收冒烟，不等于重做计时。
