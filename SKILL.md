---
name: huawei-pptx
description: 制作和重写华为风格的可编辑 PPTX，适合中文技术汇报、架构评审、方案决策、研究报告和高密度图。用户指定华为模板、华为视觉、Huawei PPT 或本技能时使用。CyberPPT 负责理解材料、组织论证与专业表达，ppt-master 负责视觉设计、排版、图表、架构图和 PPTX 生成。原稿每页最多输出一页。
---

# 华为技术汇报

把原材料交给 CyberPPT 的内容流程。把定稿的逐页内容交给 ppt-master 的设计与工程流程。只用 [华为母版](templates/huawei_master.pptx) 和 [视觉规范](references/visual.md)。两个上游技能按职责调用，不串行执行两套完整制稿流程。

本技能只规定华为视觉、内容流程和交付方法，不预置行业主题、数字或固定版式。示例只供结构参考，内容必须从新稿材料与证据产生。

## 工作目录与依赖

在用户的任务目录下工作。下文的 `D` 指本次工程的绝对路径。不要在技能目录、上游目录或源材料上直接改稿。

```bash
H="$HOME/.agents/skills/huawei-pptx"
C="$HOME/.dsh/skills/cyber-ppt"
M="$HOME/.dsh/skills/ppt-master"
PY="$HOME/.local/share/pptx-skill/venv/bin/python"
```

先读取 `$C/SKILL.md` 的第一阶段及 `$C/references/source-analysis.md`、`$C/references/storyline.md` 全文。读取 `$M/SKILL.md`，运行 `"$PY" "$M/scripts/attribution_guard.py"`，成功后读取 `$M/workflows/routing.md`。本技能向 ppt-master 直接交付逐页 SVG，采用其 `workflows/profiles/quick-generate.md` 的生成工具。使用 `project_manager.py` 初始化目录，沿用命令实际返回的路径。

```bash
"$PY" "$M/scripts/project_manager.py" init huawei --dir "$PWD" --format ppt169 --quick-generate
```

缺少依赖、模板、手册或上游校验未通过时报告具体缺项。禁止另建空白演示文稿、改用截图铺满全页或绕开校验。

## 一、CyberPPT 负责内容

1. 按原页建立来源清单。改稿时 `source_pages` 等于原稿页数，`source_page` 严格递增，每个原页最多出现一次。默认逐页对应，保留顺序，不增加封面、续页、总结或附录。没有原始页码的任务用约定页数作预算。单页任务固定为 1。
2. 逐项核对目标、实测、估算、推断及反例。按 CyberPPT 的来源表记录位置、单位、时间、可信度、冲突、限制、影响和推荐表达。数据不足写明缺口，不填造数字。证据表中 `keep` 登记本页必须看得到的数值、单位和限定条件。
3. 比较两到三条故事线。按受众决策、证据强度、反例与表达空间选择一条。用 SCR 说明已知背景、冲突、建议。单页也要能读出这条因果链。用户要求先审大纲时，先交付故事线与逐页计划供确认。
4. 每页用可检验的判断作标题。只读标题应能推到决策。写清机制、基线、边界、行动和与下一页的关系。比如“等待占比”不能写成“可提速比例”。同页信息多时合并重复主语、对齐口径，保留流程、证据和验收的同屏关系。
5. 按 [交接格式](references/handoff.md) 写 `$D/outline.json`，运行 CyberPPT 内容锁。内容变动需要重新锁定。内容确认后不再调用 CyberPPT 的样张、图像蓝图或制稿阶段。

```bash
"$PY" "$H/scripts/huawei.py" lock "$D"
```

## 二、ppt-master 负责设计与绘制

读取 `$M/references/executor-base.md`、`shared-standards-core.md`、`semantic-svg.md`，并查阅 `$M/templates/charts/chart-vocabulary.md` 和 `$M/templates/tables/table-vocabulary.md`。遵守 [华为视觉与母版约束](references/visual.md)。先校准字号，再按内容锁手写 `$D/svg_output/01_页名.svg` 等文件。图表库只提供构图参考，不引入其他品牌模板。

```bash
"$PY" "$M/scripts/text_measure.py" calibrate "$D" --role 'title:Microsoft YaHei:34:bold' --role 'head:Microsoft YaHei:18:bold' --role 'body:Microsoft YaHei:15'
```

- **字号底线**：所有上屏内容（正文、数据标签、注释和来源）不得小于 **10pt**；在 1280×720 画布上按 1px≈0.75pt 换算，即不得小于 **13.33px**。不得把 10px 当作 10pt。空间不足时删减重复信息、重排结构或拆页，不得压缩字号。`huawei.py export` 会同时校验 SVG 和最终 PPTX 的字号。
- **流程可读性**：单条流程的主节点不超过 **9 个**。主节点指流程中的动作框；不参与执行动作的信息，如图例、口径、约束和状态，只做辅助带，不计入主节点，也不得用来绕开上限。超过 9 个时合并动作或删减。正式绘制前按 [流程与循环构图](references/flow.md) 比较 2–3 张骨架不同的缩略构图；画一条连续主路径，入口与主循环、回路终点必须用箭头连接。动作节点一律有可见的 1 px 描边，入口阶段的动作节点也不能做成无框文字；节点按最长文本行加 8–16 px 左右 padding 定宽，最长行填充内宽不得低于 75%。连接线用 1 px 细线，箭头用开式箭头，`markerWidth` 取 4.6–5.2，节点边到边间隙至少 16 px；箭头不得占满节点间隙。循环标签放在入口节点一侧或回路中心；来源/限定区与流程组、右栏至少留 8px 空隙。
- **高密度页**按关系分区。标题给判断，关键数字就近说明，流程和数据并列，验收条件收尾。根据材料调整比例和阅读路径，参考 [完整示例](examples/ai-infra/outline.json)、[可编辑构图](examples/ai-infra/svg_output/01_AI_Infra需求分析.svg) 与 [预览](examples/ai-infra/preview.png)。示例只展示字段形状与构图，不要复用其中的主题、数字或固定版式参数；也不要把整个工作流固化为一种双栏布局。
- **数据图与表格**读取 `executor-chart.md`、`executor-table.md` 和 `native-data-interface.md`。数值决定几何的图按 `$M/workflows/stages/verify-charts.md` 用 `svg_position_calculator.py` 校核。支持的数据对象同步写可见图形和原生元数据，确认一致后运行 `"$PY" "$M/scripts/stamp_native_fallbacks.py" "$D/svg_output" --write`。
- **架构图与流程**读取 [流程与循环构图](references/flow.md)、`executor-structure.md`、`topology-assembly.md` 和 `native-shape-authoring.md`。标明系统边界、模块责任、上下游、箭头方向和数据或控制语义。检查每一条边能否追溯到材料，组件可以独立移动。禁止把架构压成无关系的卡片列表。
- **视觉审美审查**（渲染后、交付前）按 [视觉审美审查](references/aesthetic-review.md) 看全页和 200% 局部裁切，检查节点边框、行填充率、箭头比例、左右栏平衡和容器层级；结论写入 `validation/aesthetic_review.md`。程序校验和缩略图不能代替这一步。

## 三、ppt-master 生成与交付

```bash
"$PY" "$H/scripts/huawei.py" export "$D"
"$PY" "$H/scripts/render.py" "$D/exports/huawei.pptx"
```

导出命令核对锁、原页映射和必保信息，运行 ppt-master 的 SVG 终检与原生转换，绑定内置华为母版，最后运行 `pptx_delivery_check.py`。检查 `validation/svg_quality_report.json`、`validation/native.report.json` 和 `validation/delivery.json`。

放大查看每张 `exports/huawei-NN.png`。按 [视觉审美审查](references/aesthetic-review.md) 逐项检查节点是否有可见边框、节点是否被内容撑满、箭头是否足够大、两栏是否失衡，并实际查看 200% 裁切；再检查字体替代、折行、流程主节点数是否不超过 9、入口和回边是否连通、循环标签是否在入口或回路中心、来源区与流程/右栏是否至少 8px、如有辅助区是否只有一层、图例、数值和母版标志，复核原生图表的工作簿数据、轴和颜色。对照原始材料核查遗漏和因果关系。图形问题改 SVG，内容问题改大纲并重新锁定。每次重跑导出和渲染，交付最新 PPTX、预览和仍需注意的限制。
