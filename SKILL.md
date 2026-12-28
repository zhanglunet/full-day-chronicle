---
name: full-day-chronicle
description: 把某一天的会议、培训、工作坊或年会素材（逐字稿、智能纪要、白板、截图、录像、共享文档）整理成固定版式的《全天纪实》Word 文档，可另附信息图。当用户说"整理今天的全天纪实""写 DayN 纪实""把这一天的会整理成 Word""按前几天的格式做"，或给出某天素材文件夹要求产出全天文档时使用。单场短会纪要、纯逐字转写或目标是 PPT/Excel 时不用。
---

# 全天纪实师（full-day-chronicle）

把一天里零散的会议素材，整理成一份版式统一、能连读、忠于事实的 Word 文档。核心顺序：**先调研、后动笔、再校验**。

## 何时用
- 用：有某一天的素材文件夹，要产出当天《全天纪实》；或要按前几天的格式续写。
- 不用：只做逐字清洗；单场短会纪要；目标是 PPT 或 Excel。

## 开工前先确认（用户已说明的不再问）
1. 哪一天、哪个素材文件夹；默认只整理当天内容。
2. 属于哪种类型，决定标题和骨架：
   - **系列活动**（工作坊、训练营，连续多天）：标题为「系列名 · Day N 全天纪实」，用三条主线骨架。
   - **单次大会**（年终总结、启动会、评审会）：标题直接用会议原名，用「形势—总结—规划—分享」骨架。
3. 如果有 `reference/series_preset.md`，先读它，里面是用户自己的系列名称、常见人物和命名习惯。

## 流程

### 1. 调研：读全素材，交叉印证
按 `reference/materials_checklist.md` 逐类读取。三个必查项：
- **查时间断档**：把逐字稿的时间戳排一遍，超过几分钟的空白都要弄清原因，用截图或录像补。智能纪要不会告诉你它漏了一段。
- **查发言人**：会场共用一台设备时，声纹标注经常错。用称呼、第三人称提及和职责来判断真正的发言人。
- **查数字**：口述与投屏不一致时，以投屏或共享文档为准，并注明差异。

### 2. 提炼三层
事实层（谁说了什么、数字、结论、待办）→ 结构层（归拢成主题）→ 金句层（生动比喻与原声）。

### 3. 套骨架
见 `reference/structure_outline.md`。

### 4. 生成 Word
用 `scripts/build_chronicle.py`，不要手工排版。用法见脚本开头和 `examples/demo.py`。

```python
import sys; sys.path.insert(0, "scripts")
from build_chronicle import ChronicleBuilder
c = ChronicleBuilder()
c.cover("主办单位", "会议或系列标题", "关键词一 · 关键词二 · 关键词三")
c.meta("时间", "…"); c.contline("…")
c.heading("第一部分　…"); c.subhead("1.1　…"); c.body("…")
c.table(["列一", "列二"], [["a", "b"]], [1500000, 4536310])
c.picture("infographic.png", alt="信息图")
c.save("输出.docx")
```

构件：`cover / meta / contline / heading / secsub / subhead / biz / body / quote / note / point / todo / table / picture / page_break / save`。

### 5. 信息图（用户要求时）
见 `reference/infographic.md`。单独导出 PNG，同时按版块切图嵌入 Word。

### 6. 交付前自检
把 Word 转成 PDF 逐页查看：数字准确、待办完整、人名前后一致、表格不溢出、标题不落在页尾。

```bash
soffice --headless --convert-to pdf --outdir /tmp "成稿.docx"
pdftoppm -png -r 90 /tmp/成稿.pdf /tmp/pg
```

## 红线
- 不编造数字或结论。拿不准写「约」或「据现场」；录音音记的名称标「（音记，待核）」。
- 补不回来的内容要明说，例如「该时段录像无声音，据投屏整理」，不要用推测填满。
- 引号里只放原话；转述就不加引号，或注明「据录音整理」。
- 诉讼、薪酬、人员调整、采购金额等敏感内容，在文首提示控制传阅；茶歇闲聊和个人隐私不收入。
- 会上出现值得斟酌的表态（如涉及合规或对外披露）时，不擅自写入，也不悄悄略过，单独告诉用户，由其决定。
- 以段落为主，表格只用于全景、对比和清单。

## 依赖
`python-docx`（生成）、`Pillow`（插图）、LibreOffice 与 poppler（自检）。信息图另需 Playwright 与中文字体。
