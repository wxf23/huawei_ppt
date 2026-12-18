# 内容锁与绘图交接

字段示例见 [示例大纲](../examples/ai-infra/outline.json)。CyberPPT 在任务对话中承担理解、推理与编辑，脚本负责冻结已写好的内容。示例中的主题、数字和版式只作字段形状说明，不是默认值。先保存原文和证据表。以下字段在导出前形成约束。

| 位置 | 含义 |
|---|---|
| source_pages、audience、decision | 原始页数或新稿上限、读者、要做的决定 |
| storylines、selected | 两至三组 s、c、r、reason。selected 从 1 开始。比较推理、受众、证据和反例，写明选择依据。 |
| evidence | 每项含 source、type、limit、keep。用完整短语保留基线、范围与单位。重要限定词不能只放在讲稿。 |
| slides | slide 从 1 连续递增，source_page 指向对应原页。layout 取母版角色名。 |
| title、subtitle、argument、so_what、notes | 分别写判断、限定范围、论证、行动、讲稿。title、subtitle、so_what 是上屏字符串。非内容页可用空字符串表达缺省。 |
| charts、tables、kpis、annotations、caveats | 各为数组，未使用填空数组。前两者描述图表计划，后三者放上屏文字片段。原生图表数据从证据表逐项复核，决定性数值用正文标注。 |
| evidence_ids、required_components、density | 已登记证据的编号、顶层 SVG 分组 id、区域数量与比例、信息密度和可编辑性说明。 |

每个 SVG 顶层分组声明 id 和 data-pptx-bounds。根元素 data-pptx-page-role 与 layout 一致。页内必须出现锁定标题、副标题、行动、关键指标、注释、限定词和引用的 keep 短语。每个短语应位于同一个文本段落。图片中的文字、讲稿和图表缓存不能代替正文。程序比对文本，作者负责核实原文、逻辑、图表数据和渲染可见性。

流程页另查 [构图规则](flow.md) 和 [视觉审美审查](aesthetic-review.md)。入口节点框、循环回边、循环标签、辅助区数量（如有）、流程/来源间距、容器层级、节点行填充与箭头比例是人工审查项；程序的字号、颜色、节点数检查不能替代这项审查。

原始材料中存在矛盾时保留两个口径。只有分母和期间可比才能计算差值。不同统计窗口的累计时间并排列出并标注待核实，不用同一比例图暗示可比性。

## 复现单页示例

使用 SKILL.md 中的 H、PY 变量。工作副本保存在新目录，原始示例不会被改写。

```bash
D=$(mktemp -d)
cp -r "$H/examples/ai-infra/outline.json" "$H/examples/ai-infra/svg_output" "$D/"
"$PY" "$H/scripts/huawei.py" lock "$D"
"$PY" "$H/scripts/huawei.py" export "$D"
"$PY" "$H/scripts/render.py" "$D/exports/huawei.pptx"
```

本机使用 python-pptx 1.0.2、两套本地上游技能、LibreOffice 和 pdftoppm。Linux 下 soffice 不可用时渲染脚本尝试本地 LibreOfficeKit。无需调用外部图像服务。
