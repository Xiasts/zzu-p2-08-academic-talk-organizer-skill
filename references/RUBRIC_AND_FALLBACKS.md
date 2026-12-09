# 学术汇报内容组织自检矩阵与回退指南（Skill 08 v6.0）

## 一、16 项交付前自检表（对应 `Original16rubric`）
1. 汇报目标、叙事详略与术语深度精准适配指定受众（组会 / 答辩 / 评审）。
2. 严格遵守 `/input/task.md` 总分钟数（逐页秒数和 == 目标时长）与固定总页数。
3. 采用“问题—方法—核心证据—对照—局限—结论”逻辑弧线，非流水账摘要。
4. 每页设置 Assertion-Evidence 结论式标题并聚焦唯一核心主张。
5. 明确标注关键结论的证据强度（直接实测/受控对照/消融/初步），绝不夸大因果。
6. 页内数字、单位与图号可精确回溯到 `/input` 源材料。
7. 使用 `extract-pdf-figures` / 200 DPI 裁剪提取真实图表（零空白占位框）。
8. 准备专门的 3–5 项 `[Q&A Defense]` 追问预演及带出处数字备答。
9. 全册演讲备注互补不复读正文（`notes_coverage == 1.0`）。
10. 真实继承 `SlideMaster`/`SlideLayout`（零整册 `Blank` 伪适配）。
11. 清除全部未用空占位符（`unused_placeholders == 0`）且 Mode B 起始数字零丢失。
12. `PyMuPDF` 核查真 PDF 零重叠（`pdf_text_overlaps == []`）与零出界（`pdf_boundary_overflows == []`）。
13. 图像严格等比适配（`max_aspect_distortion_pct < 0.5%`）。
14. 中文字符已注入系统真装 `<a:ea>` 字体（`ea_font_ok == True`）。
15. `/app/output/result.json` 含 `case_id`、全量 `output_contract`、`slide_evidence_mapping[]` 与 Q&A 记录。
16. 材料缺图或环境无 `soffice` 时如实披露于 `uncertainty[]` 并置 `status="partial"`。

## 二、合成教学示例与分级回退（【合成教学示例】，切勿带入正式病例）
- **规划示例**：10 分钟硕博答辩 8 页：`P1 封面(30s)` → `P2 临床瓶颈与研究目标(75s)` → `P3 核心设计+Fig.1(90s)` → `P4 主试验+Fig.2(120s, 直接实测)` → `P5 消融对照表(90s)` → `P6 失效边界与局限(75s)` → `P7 核心结论(60s)` → `P8 Q&A 备查矩阵(60s, 预设 4 个评委追问)`，经 `render-and-see` 验证零重叠零出界。
- **回退原则**：源材料纯文字缺图时，改用原生 `python-pptx` 定量指标对比表或结构流程框作视觉锚点，绝不编造图片并在 `uncertainty[]` 注明。
