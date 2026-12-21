# 商业 PPT 只读验收

`python -X utf8 -B .pi/skills/consulting-ppt/scripts/audit_pptx.py OUTPUT.pptx --template TEMPLATE.pptx --marker "旧项目名" --plan -`

工具只读 PPTX、源 XLSX 和可选 JSON，不启动 Office，不自动改文件，不写报告或中间文件。也可从已获准的 JSON 文件读 `--plan PLAN.json`；通常直接传标准输入，不单独落盘。`--marker` 可重复，用已不适用的旧项目名、结论短语或特征数字，不要用仍然有效的年份或常见单位。`--template` 会额外标出与原模板完全相同的非空演讲者备注，即使没有输入命中标记。`REVIEW` 是人工复核提醒，不是应删除的内容；先判定内容是否还有效、是否在授权范围内。数字图形、图片、视频、外部链接目标和不受支持的嵌入格式不在全文检测范围内；无法核实的内容单列。

## 校验怎么建

先独立核实期间、口径、基期、单位和缺失约定，再从源表指定范围。对**图表期间标签及起止/关键点、同比基期、关键表格数字、主旨句里的数字、零值和缺失样例**同时建检查。能逐点复算的序列可用程序生成整组清单。对同一指标复用指标名，避免从交付物反抄期望值。也要人工核对源表时间列与选择范围是否对应；脚本不会替你确定统计口径或判断推断是否成立。

最小示例（路径、形状和范围都按任务实填）：

```json
{
  "source": "source.xlsx",
  "markers": ["上期模板的旧项目名"],
  "metrics": {
    "本期万㎡": {"op":"scale","value":{"ref":"数据!D2:D4","reduce":"sum_complete"},"factor":"0.0001"},
    "同比": {"op":"yoy","a":{"ref":"数据!D2:D4","reduce":"sum_complete"},"b":{"ref":"数据!D14:D16","reduce":"sum_complete"}}
  },
  "checks": [
    {"label":"图表本期成交", "metric":"本期万㎡", "target":{"chart":"ppt/charts/chart1.xml","series":2,"point":1}},
    {"label":"图表类别", "literal":"2026 Q1", "target":{"chart":"ppt/charts/chart1.xml","series":2,"point":1,"role":"cat"}},
    {"label":"页面表格同比", "metric":"同比", "target":{"slide":1,"table":1,"row":3,"col":2,"format":"+.1%"}},
    {"label":"主旨句同比", "metric":"同比", "target":{"slide":1,"shape_id":12,"format":"+.1%","display":"同比{value}","contains":true}}
  ]
}
```

- 页、表、行、列、序列、点从 **1** 开始；页按演示顺序，表按页内 XML 顺序，序列按图表 XML 分组顺序（组合图也连续计数）。`shape_id` 是 XML 内部形状 ID，不是序号。页面文本默认精确匹配，允许 `contains` 匹配带上下文的片段；`display` 例：`{value}万㎡`。用 `literal` 核对标签、类别、完整文案等，不代替源数据复算。内嵌表也可直接以 `{"embedding":"ppt/embeddings/book.xlsx","ref":"数据!B2"}` 定位。数值点需要显式舍入时填 `digits`。
- `ref` 默认单格，支持 `'有 空格的名称'!D2:D4`；`sum_complete` 遇缺失返回空，`sum_known` 合计已知值、全空仍为空。其他计算：`ratio`、`difference`、`yoy` 取 `a/b` 两项，`scale` 取 `value/factor`；可用 `{"metric":"指标名"}` 复用。同比及比例不对零分母给出增幅。数值显示用如 `,.0f`、`+.1%`；缺失文本默认 `—`，可用 `missing` 指定。
- 默认遍历所有标准图表部件；只验收授权修改的图表可显式设 `chart_parts`，并记录哪些未核查。自动比对普通数值/字符串缓存与内嵌表引用范围（缺失点与真实 `0` 分开）；只读取保存的公式结果，不重算公式，无结果、外链或不支持的系列注明 `UNVERIFIED`。如新建图表本应有内嵌表，不应把 `UNVERIFIED` 当作通过。
- 退出码：`0` 未发现已检查项差异，仍要复核 `REVIEW`；`1` 有差异或命中旧标记；`2` 有未验证项或输入无效。未提供标记或 `checks` 时，只能报告实际执行到的检查，不能宣称残留或全链路数据全部通过。脚本不代替包差异、渲染和桌面验收。
