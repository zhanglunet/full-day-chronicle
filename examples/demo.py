# -*- coding: utf-8 -*-
"""生成一份虚构内容的样例，用来验证环境与版式：python examples/demo.py [输出.docx]"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from build_chronicle import ChronicleBuilder

c = ChronicleBuilder()
c.cover("示例公司 · 产品训练营", "Day 2 全天纪实", "需求 · 共识 · 交付")
c.meta("时间", "20XX 年 X 月 X 日（周二）")
c.meta("牵头", "甲（业务）、乙（技术）")
c.meta("范围", "上午需求讨论；下午分组实现；傍晚复盘")
c.contline("本文据录音、智能纪要与白板整理，内容均为虚构。")
c.heading("写在前面"); c.secsub("从“想做什么”到“先做哪一个”")
c.body("第一天收集了十二条需求，这一天只回答一个更靠前的问题：哪三条值得先做。")
c.quote("“先跑通一条，再谈平台。”——甲")
c.heading("第一部分　需求：从清单到优先级")
c.subhead("1.1　当天推进的场景全景")
c.table(["场景", "归组", "当天进展", "承接"],
        [["报销问答", "一组", "完成原型，待接入制度库", "丙"],
         ["会议室预定", "二组", "流程已跑通", "丁"]],
        [1500000, 1100000, 2436310, 1000000])
c.note("“制度库”的正式名称为录音音记，待核。")
c.subhead("1.2　分业务线")
c.biz("▍ 报销 · 制度分散，答案口径不一")
c.body("员工要在多份文件之间来回查找，方案是先统一制度来源，再提供问答。")
c.heading("第二部分　共识：把经验写成规则")
c.point("先定验收", "没有验收标准的需求不进入开发。")
c.heading("第三部分　交付：两个可演示的原型")
c.body("两组均在傍晚完成现场演示。")
c.heading("结语与次日计划"); c.biz("▍ 待办")
c.todo("丙：次日中午前补齐制度文件。")
c.todo("丁：次日收盘前完成十人试用。")
out = sys.argv[1] if len(sys.argv) > 1 else "demo.docx"
c.save(out); print("已生成", out)
