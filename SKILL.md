---
name: full-day-chronicle
description: 把会议素材（录音逐字稿、智能纪要、白板、截图、录像投屏、共享文档）整理成结构清晰、忠于事实、排版统一的 Word 文档。支持三种成品：单场会议纪要、一整天的《全天纪实》（工作坊、训练营、年会、启动会）、多场或多天合并的合集（封面加真实页码目录），并可另附信息图。当用户说"整理会议纪要""把录音或逐字稿整理成 Word""整理今天的全天纪实""写 DayN 纪实""做成合集"，或给出会议素材要求产出文档时使用。只做逐字转写不整理，或目标是 PPT/Excel 时不用。
---

# 会议纪实师（full-day-chronicle）

把零散的会议素材，整理成忠于事实、能直接传阅的 Word 文档。核心顺序：**先调研、后动笔、再校验**。

## 第一步：选模式

| 素材与要求 | 模式 | 接着读 |
|---|---|---|
| 一场会议，要纪要或记录 | 单场纪要 | `reference/mode_single.md` |
| 一整天、多个议程，或说了"全天纪实""DayN" | 全天纪实 | `reference/mode_full_day.md` |
| 多份成稿要合并 | 合集 | `reference/mode_collection.md` |

- 能从素材和说法判断就直接选，并用一句话告诉用户选了哪种；确实两可才问。
- **篇幅跟着会议走**：单场短会不要写成全天长文。
- 如果有 `reference/series_preset.md`，先读它，里面是用户自己的系列名称、人物和命名习惯，只用于对应系列。

## 第二步：调研，读全素材，交叉印证

按 `reference/materials_checklist.md` 逐类读取。不要只读智能纪要。三个必查项：
- **查时间断档**：排一遍逐字稿的时间戳，超过几分钟的空白都要弄清原因，用截图或录像补。
- **查发言人**：共用一台设备时声纹标注经常错，用称呼、第三人称提及和职责判断。
- **查数字**：口述与投屏不一致时，以投屏或共享文档为准，并注明差异。

## 第三步：提炼三层

事实层（谁说了什么、数字、结论、待办）→ 结构层（归拢成主题，每个主题自成闭环）→ 金句层（生动比喻与原声）。

- 需求类主题：现状与痛点 → 方案与落地。
- 方法论类主题：观点 → 论据或案例 → 金句。

## 第四步：生成 Word

用 `scripts/build_chronicle.py`，不要手工排版。视觉规范见 `reference/style_spec.md`，完整例子见 `examples/demo.py`。

```python
import sys; sys.path.insert(0, "scripts")
from build_chronicle import ChronicleBuilder
c = ChronicleBuilder()
c.cover("主办单位", "会议或系列标题", "关键词一 · 关键词二 · 关键词三")
c.meta("时间", "…")
c.heading("一、…"); c.subhead("1.1　…"); c.body("…")
c.table(["列一", "列二"], [["a", "b"]], [1500000, 4536310])
c.todo("负责人：动词开头的待办，含时间。")
c.save("输出.docx")
```

构件：`cover / meta / contline / heading / secsub / subhead / biz / body / quote / note / point / todo / table / picture / page_break / footer / save`。

用户要信息图时，见 `reference/infographic.md`。

## 第五步：交付前自检

转成 PDF 逐页查看：数字准确、待办完整、人名前后一致、表格不溢出、标题不落在页尾、目录页码正确。

```bash
soffice --headless --convert-to pdf --outdir /tmp "成稿.docx" -env:UserInstallation=file:///tmp/lo_check
pdftoppm -png -r 90 /tmp/成稿.pdf /tmp/pg
```

## 红线
- 不编造数字或结论。拿不准写「约」或「据现场」；录音音记的名称标「（音记，待核）」。
- 补不回来的内容要明说，例如「该时段录像无声音，据投屏整理」，不要用推测填满。
- 引号里只放原话；转述不加引号，或注明「据录音整理」。
- 口语清洗成书面语，但不改原意。
- 诉讼、薪酬、人员调整、采购金额等敏感内容，在文首提示控制传阅；茶歇闲聊和个人隐私不收入。
- 会上出现涉及合规或对外披露的敏感表态时，不擅自写入，也不悄悄略过，单独告诉用户，由其决定。
- 以段落为主，表格只用于全景、对比和清单；不过度加粗、罗列和堆标题。

## 依赖
`python-docx`（生成）、`pypdf`（合集页码）、LibreOffice 与 poppler（自检）。信息图另需 Playwright 与中文字体。
