# full-day-chronicle

把一整天的会议素材，整理成一份版式统一、忠于事实的《全天纪实》Word 文档。这是一个 [Agent Skill](https://agentskills.io)，可用于 Claude 等支持 `SKILL.md` 的智能体。

*An agent skill that turns a full day of meeting material (transcripts, AI notes, whiteboards, slides, recordings) into one consistently formatted Chinese Word chronicle.*

## 它解决什么
- 自动纪要会漏段、听错数字、标错发言人。本 skill 要求先查时间断档、核对投屏、再动笔。
- 每天重新排版很费时。版式已固化在 Python 库里，只需填内容。
- 适用两类场合：连续多天的工作坊或训练营，以及年终总结、启动会这样的单次大会。

## 安装
**Claude 应用**：把本仓库内容打包成 zip，在技能设置里上传（入口以你的客户端为准）。

**Claude Code**：
```bash
git clone https://github.com/zhanglunet/full-day-chronicle ~/.claude/skills/full-day-chronicle
```

依赖：
```bash
pip install python-docx
```
自检另需 LibreOffice 和 poppler；做信息图另需 Playwright 和中文字体。

## 使用
给出当天的素材文件夹，说一句“整理今天的全天纪实”。

单独试用排版库：
```bash
python examples/demo.py demo.docx
```

## 目录
| 路径 | 内容 |
|---|---|
| `SKILL.md` | 流程与红线 |
| `reference/materials_checklist.md` | 素材读取、录像核对、已知坑 |
| `reference/structure_outline.md` | 两套内容骨架 |
| `reference/style_spec.md` | 字体、配色、间距、表格规范 |
| `reference/infographic.md` | 信息图做法 |
| `scripts/build_chronicle.py` | Word 排版库 |
| `examples/demo.py` | 虚构内容样例 |

## 定制
新建 `reference/series_preset.md`，写入你的系列名称、常见人物和命名习惯，skill 会优先读取。该文件已列入 `.gitignore`，避免误传内部信息。

## 注意
会议素材常含敏感信息。请确认你有权处理这些材料，并在分享成稿前检查内容。

## 许可
[MIT](LICENSE)
