# de-ai-chinese（中文写作与 PPT 去 AI 味 Skill）

消除中文演示文稿（PPTX）、专业课汇报、技术报告与文章中常见大模型生成痕迹的 Agent Skill，附带一个零第三方依赖的本地静态检测脚本 `scripts/audit_ai_tells.py`。

## 主要解决哪几类“AI 味”

1. **标题带一页的客话 / 正确的废话 / 故作设问**
   - 反例：`没有放之四海皆准的“万能技术”，只有因地制宜的精准匹配。`、`技术可以隐入地下，建设成本与维护门槛不会消失。`、`把垃圾移到地下，换来了什么？`、`结合国内外经验，落地前重点看三点：`
   - 改法：删掉空泛感慨、句号金句和设问句，直接用名词或判断短语写实指内容与结论。
2. **刻意突出某一个孤立大数字 & 标题强行凑数字**
   - 反例：页面角落单列 37pt 的 `70 km/h`、35pt 的 `1961`、悬空的 `约减 60%` 再配一行小字找补“仅供参考/未披露基线”；或连续多页标题凑 `四个日常痛点`、`四类问题`、`四项制约因素`。
   - 改法：取消营销看板式孤立大数字，数值与年份回归常规字号并自然嵌入正文句子；标题去掉非必要的计数词。
3. **满篇乱打双引号与自造伪概念**
   - 反例：`地面收运的“表层困局”`、`一袋垃圾的“地下接力”`，以及未引用任何人却给自己的句子加双引号充当金句。
4. **强行凑字数的四六对仗**
   - 反例：四个并列卡片硬凑成字数、逗号完全一致的 `XXXX，XXXXXX` 句式，甚至为了凑字数硬塞“周而复始”“裹挟”等书面词。
5. **翻译腔、公文黑话与同页高频词重复**
   - 拦截 `赋能`、`抓手`、`困局`、`现实边界`、`固有约束`、`理性适配`、`系统解剖`、`核心模块如何协同`、`定性对照`、`审慎选型`、`厘清承担主体` 等典型生成词，以及同一页反复出现三四次“因地制宜”“评估”的问题。

## 目录结构

```text
de-ai-chinese/
├── SKILL.md                              # Agent 技能主指令（含诊断标准与改写流程）
├── references/
│   └── before-after-examples.md          # 原稿 → 伪润色二次陷阱 → 去 AI 味终稿对照集
├── scripts/
│   └── audit_ai_tells.py                 # 零依赖 Python 检测脚本（支持 .pptx / .docx / .md / .txt）
├── LICENSE
└── README.md
```

## 安装方式

### Antigravity / Gemini
克隆到全局技能目录（对所有项目生效）或当前项目的 `.agents/skills/` 目录：

```bash
git clone https://github.com/MOOM-hhh/de-ai-chinese.git ~/.gemini/config/skills/de-ai-chinese
```

### Claude Code / Cursor / Codex
克隆到对应的技能目录：

```bash
# Claude Code
git clone https://github.com/MOOM-hhh/de-ai-chinese.git ~/.claude/skills/de-ai-chinese

# 项目级通用 Agent Skills 目录
git clone https://github.com/MOOM-hhh/de-ai-chinese.git .agents/skills/de-ai-chinese
```

## 单独运行检测脚本

无需安装任何第三方库（仅使用 Python 3 标准库），可直接扫描 `.pptx`、`.docx`、`.md` 或 `.txt` 文件：

```bash
python scripts/audit_ai_tells.py path/to/slides.pptx
python scripts/audit_ai_tells.py path/to/article.md --json
```

## License

MIT
