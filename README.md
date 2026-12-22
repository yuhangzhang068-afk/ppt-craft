# ppt-craft

让 AI 助手按“学校/单位模板 + 图优先 + 大字短句”制作**可编辑 PPT**的技能包（Agent Skill）。

- 尊重已有 `.pptx` 模板：沿用版式、配色和字体，不另起一套风格
- 每页一个视觉焦点，版式多样，避免整套 PPT 千篇一律
- 原生可编辑形状与图表，中英文字体同时设置
- 配套命令行：`inspect`（读模板）、`audit`（审计字号/配色/事实/残留）、`render`（逐页渲染成图片检查）

## 使用
1. 把本仓库放进 AI 助手的 skills 目录，目录名 `ppt-craft`（例如 Claude Code：`~/.claude/skills/ppt-craft`）。
2. 对助手说：“用 ppt-craft，按 xxx.pptx 模板，把这份材料做成 PPT。”
3. 依赖：Python 3、`python-pptx`；渲染需要 LibreOffice。

详细工作流见 [SKILL.md](SKILL.md) 与 `references/`。
