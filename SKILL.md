---
name: digitalization-evaluation-report
description: "根据评测报告模板、现场评测打分表和企业评测验收汇编生成含数字化成效计算说明的中小企业数字化水平评测报告。可通过 /digitalization-evaluation-report 调用；适用于15个基础采集项、16个经营场景、3.3定级表、第四章分数、佐证图片及严格模板格式任务。"
---

# 数字化水平评测报告编制

用确定性脚本处理大体积旧版Word、图片锚点、分数勾稽和模板格式，避免手工抄录或重写模板。

在支持斜杠命令列表的 Codex 中输入 `/digitalization-evaluation-report`，从列表选择本 Skill。

开始前完整读取 [references/report_rules.md](references/report_rules.md)。生成 `project_config.json` 前读取 [references/project_config.md](references/project_config.md)。

## 必需输入

- 评测报告模板：`.docx`
- 现场评测打分表：`.xlsx`
- 企业评测验收汇编：`.doc` 或 `.docx`，由Skill自动识别格式并提取为统一数据模式，不得改变段落和图片锚点顺序

运行环境需有Python以及`python-docx`、`openpyxl`、`Pillow`。旧版`.doc`使用Skill自带解析器，不要求LibreOffice；仅当环境提供Office/LibreOffice时做最终逐页渲染。

## 执行流程

### 1. 准备只读副本

```bash
python scripts/prepare_inputs.py \
  --template <模板.docx> \
  --scorebook <打分表.xlsx> \
  --compilation <汇编.doc> \
  --workdir <任务工作目录>
```

输出`workdir/inputs`和`workdir/extracted`。原文件不得改写。阅读`template_structure.txt`和`score_workbook.txt`确认版本。

### 2. 解析汇编

```bash
python scripts/extract_compilation.py \
  --input <workdir/inputs/汇编.doc或汇编.docx> \
  --outdir <workdir/extracted/compilation>
```

检查三项计数：

- `source_paragraphs.json`中的图片锚点总数；
- `image_index.json`中非`INVALID`的图片出现次数；
- 人工抽查重复图片和缺图位置。

脚本对`.doc`和`.docx`输出相同模式。旧版`.doc`直接按OfficeArt BLIP记录头读取PNG/JPEG，不按图片文件头扫描；正常情况下图片记录数必须与锚点数完全相等，一一映射。仅当源文件确有损坏或外链缺图时，才允许通过`--missing-anchor`记录明确缺失；不得人工猜测缺图位置后顺延映射。标题串段时用`--caption-override`。生成后必须确认15个基础项与16个场景的每个图片项数量等于各题锚点数。

### 3. 生成报告数据

```bash
python scripts/build_report_data.py \
  --extracted <workdir/extracted/compilation> \
  --scorebook <workdir/inputs/打分表.xlsx> \
  --out <workdir/extracted/compilation/report_data.json> \
  [--missing-anchor 段落号:数量 ...] \
  [--caption-override "段落号|图片标题" ...] \
  [--effect-calc-file <可选的计算说明JSON>]
```

核对输出中的`totals`、15个基础项、16个场景和`effect_calculations`。脚本会从汇编识别绿色低碳、产品质量、市场表现、价值效益的改造前后数据，计算指标和升降结论；同时识别或计算第11题资金保障的近三年数字化投入占比。汇编数据不足时不生成该说明，也可用`--effect-calc-file`人工补充。所有对外展示的采集项得分、选项分值和汇总分均四舍五入保留两位小数。

### 4. 生成项目配置

从汇编申请表、项目改造内容和打分表事实起草`project_config.json`，字段见 [references/project_config.md](references/project_config.md)。不得虚构财务、资质、投资或系统事实。

### 5. 生成DOCX

```bash
python scripts/build_report.py \
  --template <workdir/inputs/模板.docx> \
  --data <workdir/extracted/compilation/report_data.json> \
  --images <workdir/extracted/compilation/images> \
  --config <workdir/project_config.json> \
  --output <交付目录/企业名称+数字化水平评测报告.docx>
```

脚本从模板副本修改，保留未涉及内容的OOXML；不得改用空白文档重建。

### 6. 校验与修正

```bash
python scripts/validate_report.py \
  --report <输出的docx> \
  --data <report_data.json> \
  --template <模板.docx> \
  --config <project_config.json> \
  --out <任务工作目录/validation.json>
```

`validate_report.py`未通过时不能交付。修正后重跑直至通过。若环境有Office/LibreOffice，再渲染PDF/PNG逐页检查；无渲染器时在交付说明中明确，并已完成结构、格式和OOXML校验。

## 关键决策

- 15个基础题和第四章分数：打分表。
- 16个经营场景汇总表和判定依据：汇编。
- 模板已有格式：只替换文字/数字，不主动设置字体、字号、加粗或下划线。
- 第二章正文：Normal正文样式，禁止outlineLvl/大纲级别；仿宋_GB2312、三号、首行缩进2字符、单倍行距；两节合占1页。
- 基础题具体选项：打“√”的原文，不加“☑”和分值，仿宋_GB2312三号。
- 基础题得分：只写一个阿拉伯数字。
- 15个基础题及汇总得分最多保留两位小数，超过两位时四舍五入到两位。
- 附件2一般只放图片标题和图片；场景正文只放判定等级、判定依据、图片标题和图片。
- 场景“判定依据”整行为仿宋_GB2312三号、首行缩进2字符、单倍行距；仅“判定依据：”加粗，后面的文字不加粗。
- 数字化成效四项在汇编包含足够改造前后数据时，于“证明材料：”下增加计算说明；文字为仿宋_GB2312三号、首行缩进2字符、单倍行距。
- 数字化成效四项按计算结果选择“增加/降低/持平”；相对变化绝对值不超过1%时一律选择“持平”，不得选择增加或降低，并按打分表中“持平”档计算得分。与打分表原勾选不一致时，在计算说明中记录原选项、原得分及调整后的选项和得分。
- 第11题资金保障在“证明材料：”下增加近三年数字化投入占比说明；汇编已计算时直接带入，未计算时依据近三年营业收入/利润表数据和数字化投入计算。
- 16个场景中等级为“无”时，描述统一为“企业不涉及该场景”，不得写“原有场景”。
- 经营场景描述中的“原有场景/改造场景”：仿宋_GB2312五号加粗，其余五号不加粗。
- 图片居中、单倍行距，保持比例；图片段落清除左右缩进、首行缩进、悬挂缩进等特殊格式，所有缩进均为0。

完整规则以 [references/report_rules.md](references/report_rules.md) 为准。
