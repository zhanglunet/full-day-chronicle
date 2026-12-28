# full-day-chronicle

把会议素材整理成忠于事实、版式统一的 Word 文档：单场纪要、全天纪实，或带目录的合集。这是一个 [Agent Skill](https://agentskills.io)，可用于 Claude 等支持 `SKILL.md` 的智能体。

*An agent skill that turns meeting material (transcripts, AI notes, whiteboards, slides, recordings) into consistently formatted Chinese Word documents: single-meeting minutes, full-day chronicles, or merged collections with a real page-numbered table of contents.*

## 它解决什么
- 自动纪要会漏段、听错数字、标错发言人。本 skill 要求先查时间断档、核对投屏、再动笔。
- 每天重新排版很费时。版式已固化在 Python 库里，只需填内容。

## 三种模式
| 模式 | 适用 | 成品 |
|---|---|---|
| 单场纪要 | 一场会议 | 结论在前、按主题重组、附待办，篇幅精简；可选逐字整理 |
| 全天纪实 | 工作坊、训练营、年会、启动会 | 能连读的长文，可附信息图 |
| 合集 | 多场或多天的成稿 | 封面、真实页码目录、统一页脚 |

## 安装
**Claude 应用**：把本仓库内容打包成 zip，在技能设置里上传（入口以你的客户端为准）。

**Claude Code**：
```bash
git clone https://github.com/zhanglunet/full-day-chronicle ~/.claude/skills/full-day-chronicle
```

依赖：
```bash
pip install python-docx pypdf
```
合集和自检需要 LibreOffice，自检另需 poppler；做信息图另需 Playwright 和中文字体。

## 使用
给出素材，说一句“整理这场会的纪要”“整理今天的全天纪实”或“把这几天合成合集”。

单独试用排版库：
```bash
python examples/demo.py demo.docx
```

单独合并文档：
```bash
python scripts/merge_docs.py a.docx b.docx -o 合集.docx --title "合集标题"
```

## 目录
| 路径 | 内容 |
|---|---|
| `SKILL.md` | 流程与红线 |
| `reference/materials_checklist.md` | 素材读取、录像核对、已知坑 |
| `reference/mode_single.md` | 单场纪要 |
| `reference/mode_full_day.md` | 全天纪实的两套骨架 |
| `reference/mode_collection.md` | 合集做法与限制 |
| `reference/style_spec.md` | 字体、配色、间距、表格规范 |
| `reference/infographic.md` | 信息图做法 |
| `scripts/build_chronicle.py` | Word 排版库 |
| `scripts/merge_docs.py` | 合并多份 docx，生成目录页码 |
| `examples/demo.py` | 虚构内容样例 |

## 定制
新建 `reference/series_preset.md`，写入你的系列名称、常见人物和命名习惯，skill 会优先读取。该文件已列入 `.gitignore`，避免误传内部信息。

## 注意
会议素材常含敏感信息。请确认你有权处理这些材料，并在分享成稿前检查内容。

## 许可
[MIT](LICENSE)
