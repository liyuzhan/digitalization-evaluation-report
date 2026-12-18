# 数字化水平评测报告编制 Skill

`digitalization-evaluation-report` 是一个用于生成中小企业数字化水平评测报告的标准 Codex Skill。它根据：

- 评测报告模板（`.docx`）
- 现场评测打分表（`.xlsx`）
- 企业评测验收汇编（`.doc` 或 `.docx`）

自动完成15个数字化基础、管理及成效采集项、16个数字化经营场景、3.3定级表、第四章分数和佐证材料，并保持模板原有字体、字号、加粗、下划线及表格格式。

## 主要能力

- 解析旧版 Word 97 `.doc` 或 OpenXML `.docx` 的正文、段落图片锚点和嵌入图片；`.doc`直接读取OfficeArt BLIP记录，避免按图片文件头扫描造成漏图和跨题错位
- 从现场打分表提取打“√”的选项、单项分、汇总分和综合等级
- 按模板生成完整 DOCX
- 识别绿色低碳、产品质量、市场表现、价值效益的改造前后数据，自动计算每百元营业收入综合能源消费量、月均产品合格率、人均营业收入和每百元营业收入成本；相对变化不超过1%时按持平处理
- 带入或计算资金保障题近三年数字化投入占营业收入比例
- 所有展示分数四舍五入保留最多两位小数；经营场景等级为“无”时描述为“企业不涉及该场景”
- 生成前检查图片锚点差值，防止缺图导致后续图片整体错位
- 逐题核对图片锚点覆盖率，15个基础题和16个经营场景均不得静默丢图
- 生成后校验分数、字段、字体、场景描述、图片居中、单倍行距和 OOXML 完整性

## 环境依赖

- Python 3.10+
- `python-docx`
- `openpyxl`
- `Pillow`

安装依赖：

```bash
python -m pip install python-docx openpyxl Pillow
```

## 安装

### Windows PowerShell

```powershell
New-Item -ItemType Directory -Force "$env:USERPROFILE\.codex\skills"
git clone https://github.com/liyuzhan/digitalization-evaluation-report.git `
  "$env:USERPROFILE\.codex\skills\digitalization-evaluation-report"
```

### macOS / Linux

```bash
mkdir -p ~/.codex/skills
git clone https://github.com/liyuzhan/digitalization-evaluation-report.git \
  ~/.codex/skills/digitalization-evaluation-report
```

重新启动 Codex 后即可发现该 Skill。

## 使用

在 Codex 输入框中键入 `/digitalization-evaluation-report`，从命令列表中选择该 Skill，再附上三份文件并补充：

```text
根据附件中的评测报告模板、现场打分表和验收汇编生成完整评测报告。
```

详细执行规则、脚本调用方式及异常处理见 [SKILL.md](SKILL.md)。

## 更新

```bash
cd ~/.codex/skills/digitalization-evaluation-report
git pull --ff-only
```

## 许可

本项目采用 [MIT License](LICENSE)。任何人都可以免费使用、复制、修改、合并、发布、分发、再许可和销售本软件，但需保留版权和许可声明。
