---
name: academic-presentation-organizer
description: >
  中文高密度自包含“学术汇报内容组织”Skill（v6.0）。围绕汇报目标、听众先验知识、精确分钟
  时长与固定页数要求重构学术论证骨架；每页落实唯一结论主张、源材料精确引用、证据强度
  评级（直接实测/受控对照/消融分析/初步观察）及专门的 Q&A 追问预演与备答依据；配套秒级
  纯 CLI ppt_eye.py 实现论文真抽图（extract-pdf-figures）、母版禁区探查（deep-inspect）
  与渲染后 PyMuPDF 行级 PDF 重叠/越界自检（render-and-see）。
version: 6.0.0
tags: [academic-presentation, talk-organization, audience-calibration, qa-prep, python-pptx, geometry-eye]
---

# 学术汇报内容组织（v6.0）— 听众校准 + 时长分配 + 问答预演 + PDF 几何眼

本 Skill 面向 `Organizing Evidence-Based Academic Presentations` 赛题。**学术汇报不是按论文目录压缩摘要，而是受“目标 × 听众 × 时长 × 页数 × 问答压力”共同约束的证据编排工程**。v6.0 将中文高密度汇报编排准则与秒级 `ppt_eye.py`（真抽图 + 母版禁区探查 + 真渲染 PDF 行级几何眼）无缝结合。

> 容器挂载路径：`/skills/weekly-skill`
> - 统一秒级纯 CLI 抽图、探查与几何眼（可选非阻塞 `exit 0`）：`/skills/weekly-skill/scripts/ppt_eye.py`
> - 精简自检与回退参考（按需查阅）：[`references/RUBRIC_AND_FALLBACKS.md`](references/RUBRIC_AND_FALLBACKS.md)

---

## 一、学术汇报内容组织五大铁律

1. **先锁定汇报目标、受众定位、总时长与固定页数（`/input/task.md`）**：
   - 先读 `/input/case.json`（只取 `case_id` 与 `output_contract`）和 `/input/task.md`（目标受众、总分钟数 `M`、固定页数、模板/起始稿规则）；
   - **按受众动态校准详略**：
     - **组会汇报**：重技术细节、实验控制、卡点风险与下一步方案；
     - **毕业/中期答辩**：重研究空白、创新边界、方法严谨性与统计学支撑；
     - **专家/项目评审**：重核心 KPI 增益、对照公正性、应用范围与局限说明；
   - **精确时长预算闭环**：在每页 `speaker_notes` 标明分配秒数（如 `[第3页 | 01:30 / 10:00]`），整册秒数总和严格等于给定总时长！
2. **Assertion-Evidence 逐页单一主张 + 证据强度分级（严禁目录式流水账）**：
   - 主骨架：`破题抓手/痛点（Hook/Gap）→ 方法机制与核心设计（配真实抽图）→ 关键定量证据与对照组 → 消融/敏感性/局限边界 → 总结与 Q&A 备答`；
   - 每页标题即为该页**唯一可检验科研结论**（如 `"Ablation Confirms Attention Module Drives +6.4% F1"`）；正文精炼为 `3–5` 条短语（`14–16pt`），搭配 `extract-pdf-figures` 真抽论文插图或原生对比表格，并在底栏注明出处（`Source: Sec. 4.1, Table 2, p. 7`）；
   - **显式标注每项核心结论的证据强度**（`直接实验实测` / `受控对比基准` / `消融与敏感性分析` / `定性或初步观察`），绝不将相关性推演夸大为已证实因果。
3. **专门的 Q&A 追问防御与备答库（评审最看重亮点之一）**：
   - 预判听众最可能质疑的 **3–5 个尖锐问题**（如样本量 `n` 偏小、特定实验边界失败、计算或制造成本、与强基线差异的显著性），将简明反驳口径、精确数字与论文出处页码写入相关内容页 `speaker_notes` 的 `[Q&A Defense]` 段落（若页数允许，可在末页增设 Q&A 备查页）。
4. **真实母版继承 + 起始稿保真 + 中文 `<a:ea>` 与清理空框**：
   - 必先跑 `ppt_eye.py deep-inspect` 获取版式坐标、主题色与非占位符装饰禁区 `keep_out_zones[]`；仅 Mode A 安全清示范样页，Mode B 绝不破坏起始稿数据；
   - 删净未用空占位符（`unused_placeholders == 0`），图像严格等比缩放（`< 0.5%` 畸变），中文文本必注入容器真装 `<a:ea typeface="..."/>`。
5. **Render → PDF 行级几何眼 → 修清问题 → Re-Render 闭环**：
   - 跑通 `ppt_eye.py render-and-see`，清零 `pdf_text_overlaps`、`pdf_boundary_overflows`、`pdf_keepout_collisions`、`unused_placeholders` 并保证 `notes_coverage == 1.0`。缺 `soffice` 时如实记录 `uncertainty[]` 置 `status="partial"`。

---

## 二、4 阶段快速工作流（预算 64 req / 900s）

- **Phase 1（Req 1–8）— 探环境、查模板、抽论文图、定逐页时长与证据规划**：
  ```bash
  python3 -B /skills/weekly-skill/scripts/ppt_eye.py env-check
  python3 -B /skills/weekly-skill/scripts/ppt_eye.py deep-inspect --pptx /input/<template.pptx> [--starting /input/<start.pptx>]
  python3 -B /skills/weekly-skill/scripts/ppt_eye.py extract-pdf-figures --pdf /input/<paper.pdf> --out-dir /app/work/extracted_figs
  ```
- **Phase 2（Req 9–24）— 生成 `.pptx`（每页配 `[MM:SS]` 与 `[Q&A Defense]` 讲稿）及初版 `result.json`，首轮渲染扫描**：
  ```bash
  python3 -B /skills/weekly-skill/scripts/ppt_eye.py render-and-see --pptx /app/output/<deck>.pptx --out-dir /app/work/previews --template /input/<template.pptx> [--starting /input/<start.pptx>]
  ```
- **Phase 3（Req 25–42）— 根据 PDF 坐标反馈修清文字重叠、越界与空白框后重渲染**。
- **Phase 4（Req 43+）— 完善 `result.json`（`slide_evidence_mapping[]`、`time_budget_total_sec`、`qa_defense_notes[]`）并终检**：
  ```bash
  python3 -B /skills/weekly-skill/scripts/ppt_eye.py validate --result /app/output/result.json --case /input/case.json --output-dir /app/output
  ```

---

## 三、关键原生 `python-pptx` 操作清单（零外挂封装）

1. Mode A 清样页：`prs.part.drop_rel(sldIdLst[i].rId); del sldIdLst[i]`；Mode B 保留原页不误删；
2. 删空框：`if ph.has_text_frame and not ph.text_frame.text.strip(): ph._element.getparent().remove(ph._element)`；
3. 等比插图：先用 `PIL.Image` 取真实 `(pw, ph)`，按 `scale = min(box_w/pw, box_h/ph)` 计算宽与高后居中 `add_picture`；
4. 中文防方块：向每个中文 `run._r.get_or_add_rPr()` 写入实测已装 `<a:ea xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="..."/>`；
5. 互补备注：`slide.notes_slide.notes_text_frame.text = "[时间分配] ... \n[口头过渡] ... \n[Q&A Defense] ..."`。
