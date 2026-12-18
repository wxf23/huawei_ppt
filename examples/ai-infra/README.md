# AI Infra 单页示例

这是一个完整实例，不是默认模板。主题、数字和 760/430 等栏宽只属于本页；技能规则不依赖这些内容。这个例子演示华为流程页的视觉审查版构图：

- A 段是 3 个有可见 1 px 边框、按内容定宽的入口节点；不再使用无框文字。
- B 段是 6 个按内容定宽的闭合回路节点；深灰/红色开式箭头，`markerWidth=5.0`。
- 节点标题 16 px、正文 15 px；状态、Swarm 和验证证据合并成一个脚注区。
- 9 个 Agent 动作节点；传统流程 4 步；左右栏重排为流程 760 px + 痛点栏 430 px。
- 最长行填充率 78.1%–100%，箭头间隙 20.6–32.6 px；最小字号 13.5 px。

本示例的校准来源：早期版本入口节点无框、传统节点内容只占内宽 52%–97%、箭头间隙 7–10 px、`markerWidth=3.4`；新版把入口节点全部加框、按内容定宽，并把传统流程区从 872 px 收至 760 px、痛点栏从 338 px 扩至约 430 px，箭头放大到 5.0。这些数值用于说明该示例的取舍，不是通用版式要求。

先看 [视觉审美审查](../../references/aesthetic-review.md)，再复现：

```bash
D=$(mktemp -d)
cp outline.json "$D/"
cp -r svg_output "$D/"
H="$HOME/.agents/skills/huawei-pptx"
PY="$HOME/.local/share/pptx-skill/venv/bin/python"
"$PY" "$H/scripts/huawei.py" lock "$D"
"$PY" "$H/scripts/huawei.py" export "$D"
"$PY" "$H/scripts/render.py" "$D/exports/huawei.pptx"
```
